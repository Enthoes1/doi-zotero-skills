# DOI + Zotero Skills for Codex

This repo provides two focused skills for DOI-driven citation workflows.

## What These Skills Do

- `reference-to-doi`
  - Normalize mixed citation/reference formats in `.md` or `.docx`
  - Resolve missing DOI where possible
  - Output a DOI-annotated manuscript plus a DOI resolution report

- `doi-to-zotero-word`
  - Read DOI-annotated manuscript (`.md`/`.docx`)
  - Import resolvable records into an existing Zotero collection
  - Output Word with editable Zotero citation fields (`*_zotero_fields.docx`)

## Install (Recommended)

Use your agent directly with this repository URL.

Tell your agent:

```text
Install skills from https://github.com/Enthoes1/doi-zotero-skills:
- skills/reference-to-doi
- skills/doi-to-zotero-word
```

The agent can use `skill-installer` automatically.

## Typical Usage Order

1. Run `reference-to-doi` to produce `*_doiized.md` and DOI report.
2. Review unresolved DOI entries in the report.
3. Run `doi-to-zotero-word` for Zotero import + final field-enabled DOCX.

## Important Note

Before running `doi-to-zotero-word`, create the target Zotero collection in Zotero Desktop first.
