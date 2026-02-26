---
name: doi-to-zotero-word
description: "Convert DOI-annotated markdown or Word manuscripts into Zotero-linked Word output. Use when the user has numeric in-text citations with DOI in reference entries and wants: (1) DOI-first import into a specific existing Zotero collection, (2) unresolved DOI/failure reporting for manual cleanup, and (3) final DOCX with editable Zotero citation fields."
---

# DOI To Zotero Word

## Overview

Use this skill for one focused handoff job: take a manuscript (`.md` or `.docx`) whose references contain DOI, import resolvable DOI records into a user-specified Zotero collection, and output a Word file with dynamic Zotero fields.

Keep this skill narrow. Do not do full literature writing or review workflows here.

## Upstream Chaining (Recommended)

If the manuscript does not already contain DOI tokens in references, run `reference-to-doi` first and then hand off the generated `*_doiized.md` to this skill.

Use this skill directly only when the input is already DOI-annotated and numbering is parseable.

## Required User Setup

1. Ensure Zotero Desktop is running.
2. Ensure the target Zotero collection already exists (create manually in Zotero UI, then provide collection name/key).
3. Ensure references are numbered (`[n]`) and each reference line includes DOI when available.
4. Confirm local API access to `http://localhost:23119` works.

## Preflight (Mandatory)

Before running import, inspect the input format and normalize to script-compatible structure if needed.

Agent checklist:

1. Detect reference section heading and numbering style.
2. Detect in-text citation style.
3. Detect DOI declaration style in reference lines.
4. Convert/normalize into expected form on a working copy before import.

Expected normalized form:

- In-text citations: square-bracket numeric blocks (e.g., `[12]`, `[12,13]`, `[12-15]`).
- Reference lines: numbered entries parsable as `[n] ...` (or equivalent convertible style such as `n.` or `(n)`).
- DOI in reference text: contains canonical `10.xxxx/...` token.

Current script auto-compatibility includes:

- Reference numbering variants: `[n]`, `n.`, `n)`, `(n)`, `（n）`
- Citation separator variants inside `[]`: `, ; ， ； - – — ~`
- Full-width bracket normalization: `［］`, `【】` -> `[]`

If input still cannot be normalized safely, stop and return a preflight issue list for manual edit.

## Script Entry

Primary script:

- `scripts/doi_to_zotero_word.py`

Companion scripts (called automatically):

- `scripts/md_to_docx_basic.py`
- `scripts/docx_citekey_to_zotero_fields.py`

## Quick Start

### Markdown input

```bash
scripts/doi_to_zotero_word.py \
  --input-md path/to/manuscript.md \
  --collection-name reviewfordoctor \
  --out-prefix path/to/output_prefix
```

### Word input

```bash
scripts/doi_to_zotero_word.py \
  --input-docx path/to/manuscript.docx \
  --collection-name reviewfordoctor \
  --out-prefix path/to/output_prefix
```

Use `--collection-key` if the key is known and unambiguous.

## DOI Resolution Policy

Resolve DOI with a deterministic fallback chain:

1. `doi.org` content negotiation (`application/vnd.citationstyles.csl+json`)
2. Crossref API
3. DataCite API
4. OpenAlex API

Import only when minimum metadata is present (at least title + DOI).

If DOI is missing, invalid, or unresolved, do not fabricate metadata. Keep citation unresolved and report it for manual handling.

See `references/doi-resolution.md`.

## Output Contract

Always provide these outputs:

1. `*_zotero_scan.docx` (marker stage)
2. `*_zotero_fields.docx` (dynamic Zotero field stage)
3. `*_doi_import_report.json` (resolution/import/unresolved summary)
4. `*_zotero_field_report.json` (field replacement result)
5. `*_doi_payload.json` (import payload used)

For markdown input, also provide `*_zotero_scan.md`.

## Failure Handling

If unresolved references exist, include in report:

- reference number
- failure reason (`missing-doi`, `resolve-failed:*`, etc.)
- original reference text
- parsed DOI (if any)

Do not block final field-docx generation because of partial unresolved DOI. Convert what is resolvable and leave the rest for manual follow-up.

Always remind user before run: target Zotero collection must be created manually in Zotero UI first.

## Notes

- This workflow optimizes for repeatability and manual cleanup visibility.
- Zotero Desktop “Add by Identifier” may behave differently from local script-based import; treat this script as DOI-first automation, not a perfect replica of UI translators.
