# Legal Templates

Attorney-drafted legal templates for startups and technology companies, released by [General Legal, Inc.](https://general.legal) under [CC0 1.0](LICENSE). Free for anyone to use, modify, and distribute for any purpose, without attribution.

Each template is an attorney-approved Word file, which is what general.legal/library serves, with a markdown copy for reading and reviewing on GitHub. Text in [square brackets] marks fields to fill in or optional wording to keep or delete. Bracketed drafting notes explain choices to make and should be deleted when the template is completed.

## Attribution

Each template opens with a cover page stating that it is released by General Legal, Inc. under CC0, the date the template was last updated, and a disclaimer. Remove the cover page when you use a template to document a deal. The templates are released under CC0 1.0 Universal, so attribution isn't a legal requirement, but we ask that you keep the cover page in place when reproducing or redistributing the templates themselves.

## Templates

| Template | Description |
|----------|-------------|
| [Advisor Agreement](templates/advisor-agreement/) | Advisor agreement covering advisory services, equity compensation, IP assignment, and confidentiality |
| [Business Associate Addendum (BAA)](templates/business-associate-agreement/) | HIPAA business associate addendum for AI SaaS companies that offer HIPAA-eligible services |
| [Cookie Notice](templates/cookie-notice/) | Disclosure of cookie and tracking technology practices for websites and apps |
| [Employee Offer Letter (California Exempt)](templates/employee-offer-letter/) | Offer letter for California exempt hires covering compensation, exempt-employee policies, and arbitration |
| [Global Data Processing Addendum (DPA)](templates/dpa-global/) | Processor-friendly DPA for U.S., EU/EEA, UK, and Switzerland with GDPR-aligned obligations |
| [Global Privacy Policy](templates/privacy-policy-gdpr/) | Privacy policy for a U.S. company covering U.S. state privacy laws plus the EU GDPR and UK GDPR |
| [Master Services Agreement (MSA)](templates/master-services-agreement/) | Tech-oriented MSA for companies deploying software and providing platform or integration services |
| [Mutual Non-Disclosure Agreement (Long Form)](templates/mutual-nda/) | Two-way confidentiality agreement for parties sharing sensitive information while exploring a business relationship |
| [Mutual Non-Disclosure Agreement (Short Form)](templates/mutual-nda-short-form/) | Shorter two-way confidentiality agreement for exploratory discussions |
| [One-Way Non-Disclosure Agreement (Long Form)](templates/one-way-nda/) | One-way confidentiality agreement protecting a single disclosing party's information |
| [One-Way Non-Disclosure Agreement (Short Form)](templates/one-way-nda-short-form/) | Shorter one-way confidentiality agreement protecting a single disclosing party's information |
| [Terms of Use](templates/terms-of-use/) | Website terms of use covering access rights, IP protections, liability limits, and dispute resolution |
| [U.S. Data Processing Addendum (DPA)](templates/dpa-us/) | Processor-friendly DPA for U.S. personal data with security measures and state-privacy-law compliance |
| [U.S. Privacy Policy](templates/privacy-policy-us/) | Privacy policy covering U.S. federal and state privacy laws including CCPA/CPRA |

## Repository Structure

```
legal-templates/
  templates/                  # One directory per template
    advisor-agreement/
    business-associate-agreement/
      README.md               # Template overview, use cases, and key provisions
      template.md             # Full template text in LLM-optimized markdown
    cookie-notice/
    dpa-global/
    dpa-us/
    employee-offer-letter/
    master-services-agreement/
    mutual-nda/
    mutual-nda-short-form/
    one-way-nda/
    one-way-nda-short-form/
    privacy-policy-gdpr/
    privacy-policy-us/
    terms-of-use/
  docx-originals/             # The approved Word files (what the website serves)
  scripts/
    convert_docx.py           # Turns a Word file into its template.md
    word_numbering.py         # Works out the clause numbers Word shows
    check_conversion.py       # Fails if a template.md doesn't match its Word file
    apply_markdown.py         # Makes a redline of a suggestion made in template.md
    use_word_file.py          # Puts a reviewed Word file in place, with its template.md
    sync_sanity.py            # Uploads the Word files to general.legal/library (Sanity)
    sanity_targets.json       # Which website entry each template feeds
  .github/workflows/
    templates.yml             # Checks every PR; syncs the website on merge
  LICENSE                     # CC0 1.0 Universal
```

## How changes reach the website

The approved Word file in `docx-originals/` is the source of truth for the downloads at [general.legal/library](https://general.legal/library). `templates/<slug>/template.md` is a copy of it for reading, commenting and suggesting changes on GitHub.

There are two ways to change a template.

**Suggest it in the markdown** (anyone can). Edit `template.md` in a pull request, as you would any text on GitHub.
1. The **Check templates and sync the website** workflow attaches a redline to the run: the approved Word file with the suggested edits as tracked changes (`scripts/apply_markdown.py`). New text takes the formatting around it and Word numbers any new clause. A change it can't show safely, such as a new table row or link, is reported: that one is made in Word.
2. The pull request is held (the **Attorney-approved Word file** check fails) until a reviewer accepts or rejects each change in the redline, in Word.
3. The reviewed file is added to the pull request with `python3 scripts/use_word_file.py <slug> <reviewed file>.docx`, which refuses a file with tracked changes or comments left and regenerates `template.md` from it, so the markdown shows exactly what was approved.
4. When the pull request merges, the Word file goes to the website. The contributor's commits stay in the pull request, so they are credited as a contributor even when part of a suggestion is changed or not accepted.

**Make it in Word.** Edit the Word file (attorneys usually do), regenerate the markdown with `python3 scripts/convert_docx.py <slug>`, and put both in one pull request. On merge, the Word file goes to the website.

Either way, the workflow fails if `template.md` and the Word file don't match (wording, links, clause numbers) or if tracked changes are left in the Word file, so only approved text reaches the website. Numbers are always Word's. Page copy (titles, descriptions) is edited in the Sanity Studio, not here.

To check locally: `pip install -r scripts/requirements.txt && python3 scripts/check_conversion.py`. To make a redline of a markdown edit yourself: `python3 scripts/apply_markdown.py <slug> --check --redline-dir build/redlines`. To preview the website sync without changing anything: `python3 scripts/sync_sanity.py`.

## Star History

<a href="https://www.star-history.com/?repos=General-Legal%2Flegal-templates&type=date&logscale=&legend=top-left">
 <picture>
   <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/chart?repos=General-Legal/legal-templates&type=date&theme=dark&logscale&legend=top-left&sealed_token=Fjg32xCkRYVfSrHwj6RQHcqcGYdmUdM57Gc-Us8bj03v9KL4gTqa2etIJhLFcS5uSBTLz4SIr2i2rCRv_g17rokACjm59cvgmoF8dbETKCEeNJzuU_Fosg" />
   <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/chart?repos=General-Legal/legal-templates&type=date&logscale&legend=top-left&sealed_token=Fjg32xCkRYVfSrHwj6RQHcqcGYdmUdM57Gc-Us8bj03v9KL4gTqa2etIJhLFcS5uSBTLz4SIr2i2rCRv_g17rokACjm59cvgmoF8dbETKCEeNJzuU_Fosg" />
   <img alt="Star History Chart" src="https://api.star-history.com/chart?repos=General-Legal/legal-templates&type=date&logscale&legend=top-left&sealed_token=Fjg32xCkRYVfSrHwj6RQHcqcGYdmUdM57Gc-Us8bj03v9KL4gTqa2etIJhLFcS5uSBTLz4SIr2i2rCRv_g17rokACjm59cvgmoF8dbETKCEeNJzuU_Fosg" />
 </picture>
</a>
