# Legal Templates

Attorney-drafted legal templates for startups and technology companies, released by [General Legal, Inc.](https://general.legal) under [CC0 1.0](LICENSE). Free for anyone to use, modify, and distribute for any purpose, without attribution.

These templates are provided in LLM-optimized markdown, which is the source of truth, and as Word files built from it. Text in [square brackets] marks fields to fill in or optional wording to keep or delete. Bracketed drafting notes explain choices to make and should be deleted when the template is completed.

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
  docx-originals/             # The .docx files each template was first imported from
  scripts/
    build_docx.py             # Builds a Word file from each template.md
    sync_sanity.py            # Uploads the built Word files to general.legal/library (Sanity)
    sanity_targets.json       # Which website entry each template feeds
    convert_docx.py           # Imports a new .docx as markdown
    check_conversion.py       # Fails if an import dropped any text or link
  .github/workflows/
    templates.yml             # Builds the Word files on every PR; syncs the website on merge
  LICENSE                     # CC0 1.0 Universal
```

## How changes reach the website

The markdown in `templates/<slug>/template.md` is the source of truth for both this repository and the downloads at [general.legal/library](https://general.legal/library).

1. Edit `template.md` in a pull request.
2. The **Build templates and sync the website** workflow builds the Word files and attaches them to the run, so reviewers can download the Word version of the change.
3. When the pull request merges, the same workflow builds them again and uploads any that changed to the website's Template Library. Page copy (titles, descriptions) is edited in the Sanity Studio, not here.

To build locally: `pip install -r scripts/requirements.txt && python3 scripts/build_docx.py`. To preview the website sync without changing anything: `python3 scripts/sync_sanity.py`.

## Star History

<a href="https://www.star-history.com/?repos=General-Legal%2Flegal-templates&type=date&logscale=&legend=top-left">
 <picture>
   <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/chart?repos=General-Legal/legal-templates&type=date&theme=dark&logscale&legend=top-left&sealed_token=Fjg32xCkRYVfSrHwj6RQHcqcGYdmUdM57Gc-Us8bj03v9KL4gTqa2etIJhLFcS5uSBTLz4SIr2i2rCRv_g17rokACjm59cvgmoF8dbETKCEeNJzuU_Fosg" />
   <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/chart?repos=General-Legal/legal-templates&type=date&logscale&legend=top-left&sealed_token=Fjg32xCkRYVfSrHwj6RQHcqcGYdmUdM57Gc-Us8bj03v9KL4gTqa2etIJhLFcS5uSBTLz4SIr2i2rCRv_g17rokACjm59cvgmoF8dbETKCEeNJzuU_Fosg" />
   <img alt="Star History Chart" src="https://api.star-history.com/chart?repos=General-Legal/legal-templates&type=date&logscale&legend=top-left&sealed_token=Fjg32xCkRYVfSrHwj6RQHcqcGYdmUdM57Gc-Us8bj03v9KL4gTqa2etIJhLFcS5uSBTLz4SIr2i2rCRv_g17rokACjm59cvgmoF8dbETKCEeNJzuU_Fosg" />
 </picture>
</a>
