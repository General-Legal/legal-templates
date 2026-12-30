"""
Sync the approved Word templates to the website's Template Library (Sanity).

For each repo template listed in sanity_targets.json, uploads its approved
Word file from docx-originals/ and points the matching Sanity "template"
entry at it, so general.legal/library serves exactly the attorney-approved
file this repository holds. The Word files are the source of truth;
template.md is a readable copy for review on GitHub, checked against them by
check_conversion.py. Nothing flows the other way.

Usage:
    python3 scripts/sync_sanity.py                 # dry run: show what would change
    SANITY_WRITE_TOKEN=... python3 scripts/sync_sanity.py --apply

Environment:
    SANITY_WRITE_TOKEN  Editor token for the Sanity project (required with --apply)
    SANITY_PROJECT_ID   default xv4zxkne
    SANITY_DATASET      default production

Behaviour:
- Only the download fields are touched: "file" for a single template;
  "documents", "documentCount" and "zipFile" for a pack. Titles,
  descriptions, page copy and SEO fields are left to editors.
- "sourceUrl" is set to the template's folder in this repository.
- A file whose bytes match what Sanity already serves (same SHA-1) is not
  re-uploaded, so an unchanged template is a no-op.
- If an editor has an unpublished draft of an entry open, the draft gets
  the same change, so publishing it later does not undo the sync.
- An entry missing from Sanity is reported and skipped, never created:
  a new template needs its page copy written in the Studio first.

Uses only the Python standard library.
"""

import argparse
import hashlib
import io
import json
import os
import sys
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from pathlib import Path

API_VERSION = "v2024-01-01"
DOCX_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
REPO_TREE = "https://github.com/General-Legal/legal-templates/tree/main/templates/"
FIXED_ZIP_TIME = (2026, 1, 1, 0, 0, 0)


class Sanity:
    def __init__(self, project, dataset, token):
        self.base = f"https://{project}.api.sanity.io/{API_VERSION}"
        self.dataset = dataset
        self.token = token

    def _request(self, url, data=None, content_type=None, method=None):
        headers = {"User-Agent": "legal-templates-sync/1.0"}
        if self.token:
            headers["Authorization"] = f"Bearer {self.token}"
        if content_type:
            headers["Content-Type"] = content_type
        req = urllib.request.Request(url, data=data, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                return json.loads(resp.read())
        except urllib.error.HTTPError as err:
            raise SystemExit(f"Sanity API error {err.code} for {url.split('?')[0]}: "
                             f"{err.read().decode(errors='replace')[:500]}")

    def query(self, groq, params=None):
        qs = {"query": groq, "perspective": "raw"}
        for key, value in (params or {}).items():
            qs[f"${key}"] = json.dumps(value)
        url = f"{self.base}/data/query/{self.dataset}?{urllib.parse.urlencode(qs)}"
        return self._request(url)["result"]

    def upload(self, data, filename, content_type):
        url = (f"{self.base}/assets/files/{self.dataset}?"
               f"{urllib.parse.urlencode({'filename': filename})}")
        return self._request(url, data=data, content_type=content_type, method="POST")["document"]["_id"]

    def mutate(self, mutations):
        url = f"{self.base}/data/mutate/{self.dataset}?returnIds=true"
        body = json.dumps({"mutations": mutations}).encode()
        return self._request(url, data=body, content_type="application/json", method="POST")


def file_ref(asset_id):
    return {"_type": "file", "asset": {"_type": "reference", "_ref": asset_id}}


def sha1(data):
    return hashlib.sha1(data).hexdigest()


def cover_title(root, slug):
    md = (root / "templates" / slug / "template.md").read_text(encoding="utf-8")
    first = next((l.strip() for l in md.splitlines() if l.strip()), slug)
    return first.replace("**", "").strip()


def build_zip(members):
    """A reproducible zip of (filename, bytes) pairs."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as out:
        for name, data in members:
            info = zipfile.ZipInfo(name, date_time=FIXED_ZIP_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            out.writestr(info, data)
    return buffer.getvalue()


def template_map(root):
    """convert_docx.py's TEMPLATE_MAP ({.docx name: template folder}), read
    without importing it, so this script keeps to the standard library."""
    import ast
    tree = ast.parse((root / "scripts" / "convert_docx.py").read_text(encoding="utf-8"))
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(getattr(t, "id", "") == "TEMPLATE_MAP" for t in node.targets):
            return ast.literal_eval(node.value)
    raise SystemExit("TEMPLATE_MAP not found in convert_docx.py")


def main():
    root = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--source", default="docx-originals", help="directory holding the approved Word files")
    parser.add_argument("--apply", action="store_true", help="make the changes (default: dry run)")
    args = parser.parse_args()

    token = os.environ.get("SANITY_WRITE_TOKEN", "")
    if args.apply and not token:
        print("SANITY_WRITE_TOKEN is not set; nothing synced.", file=sys.stderr)
        return 1
    sanity = Sanity(os.environ.get("SANITY_PROJECT_ID", "xv4zxkne"),
                    os.environ.get("SANITY_DATASET", "production"), token)

    targets = json.loads((root / "scripts" / "sanity_targets.json").read_text())
    docx_dir = (root / args.source) if not Path(args.source).is_absolute() else Path(args.source)
    stem_of = {slug: stem for stem, slug in template_map(root).items()}

    def docx(slug):
        path = docx_dir / f"{stem_of.get(slug, slug)}.docx"
        if not path.exists():
            raise SystemExit(f"{path} not found")
        return path.read_bytes()

    entries = sanity.query(
        '*[_type == "template" && slug.current in $slugs]{'
        '_id, "slug": slug.current, sourceUrl,'
        '"fileSha": file.asset->sha1hash, "zipSha": zipFile.asset->sha1hash,'
        '"docs": documents[]{title, "sha": file.asset->sha1hash}}',
        {"slugs": list(targets["file"].values()) + list(targets["pack"].keys())},
    )
    # Published and draft copies of the same entry share a slug.
    by_slug = {}
    for entry in entries:
        by_slug.setdefault(entry["slug"], []).append(entry)

    uploads = {}

    def asset(data, filename, content_type=DOCX_TYPE):
        digest = sha1(data)
        if digest not in uploads:
            uploads[digest] = sanity.upload(data, filename, content_type) if args.apply else f"(new {filename})"
        return uploads[digest]

    changes, missing = 0, []

    def patch(copies, fields, label):
        nonlocal changes
        changes += 1
        print(f"  update {label}: {', '.join(sorted(fields))}"
              f"{' (published + draft)' if len(copies) > 1 else ''}")
        if args.apply:
            sanity.mutate([{"patch": {"id": c["_id"], "set": fields}} for c in copies])

    for repo_slug, sanity_slug in targets["file"].items():
        copies = by_slug.get(sanity_slug)
        if not copies:
            missing.append(sanity_slug)
            continue
        data = docx(repo_slug)
        fields = {}
        if any(c.get("fileSha") != sha1(data) for c in copies):
            fields["file"] = file_ref(asset(data, f"{cover_title(root, repo_slug)} - General Legal.docx"))
        source = REPO_TREE + repo_slug
        if any(c.get("sourceUrl") != source for c in copies):
            fields["sourceUrl"] = source
        if fields:
            patch(copies, fields, sanity_slug)
        else:
            print(f"  unchanged {sanity_slug}")

    for sanity_slug, pack in targets["pack"].items():
        copies = by_slug.get(sanity_slug)
        if not copies:
            missing.append(sanity_slug)
            continue
        members, docs_wanted = [], []
        for doc in pack["documents"]:
            data = docx(doc["template"])
            name = f"{cover_title(root, doc['template'])} - General Legal.docx"
            members.append((name, data))
            docs_wanted.append({"title": doc["title"], "sha": sha1(data)})
        zip_data = build_zip(members)
        current = [{"title": d.get("title"), "sha": d.get("sha")} for d in (copies[0].get("docs") or [])]
        fields = {}
        if current != docs_wanted or any(c.get("docs") != copies[0].get("docs") for c in copies):
            fields["documents"] = [
                {"_key": f"doc{i}", "_type": "packDocument", "title": doc["title"],
                 "file": file_ref(asset(data, name))}
                for i, (doc, (name, data)) in enumerate(zip(pack["documents"], members))
            ]
            fields["documentCount"] = len(members)
        if any(c.get("zipSha") != sha1(zip_data) for c in copies):
            fields["zipFile"] = file_ref(asset(zip_data, f"{pack['zip_name']}.zip", "application/zip"))
        source = REPO_TREE + pack["documents"][0]["template"]
        if any(c.get("sourceUrl") != source for c in copies):
            fields["sourceUrl"] = source
        if fields:
            patch(copies, fields, sanity_slug)
            if args.apply and any(c.get("fileSha") for c in copies):
                # A pack downloads as its zip; drop the old single file.
                sanity.mutate([{"patch": {"id": c["_id"], "unset": ["file"]}} for c in copies])
        else:
            print(f"  unchanged {sanity_slug}")

    for slug in missing:
        print(f"  missing in Sanity, skipped: {slug} (create it in the Studio first)")
    mode = "Applied" if args.apply else "Dry run:"
    print(f"\n{mode} {changes} entr{'y' if changes == 1 else 'ies'} to update, "
          f"{len(uploads)} file(s) to upload.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
