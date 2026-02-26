---
name: reference-to-doi
description: "Normalize mixed reference/citation styles in markdown or docx and resolve missing DOI before Zotero handoff. Use when manuscripts have numeric citations like [[n]], [n], [n-m], n. entries, or nonstandard reference headers, and you need a DOI-annotated working copy plus a DOI resolution report for downstream doi-to-zotero-word."
---

# Reference To DOI

## Overview

Use this skill as an upstream preflight before `doi-to-zotero-word`.

Goal: convert mixed citation/reference formats into a stable numeric reference block and append DOI tokens where resolvable.

## Workflow

1. Detect citation and reference formats.
2. Normalize in-text citations to square-bracket numeric style (`[n]`, `[n,m]`, `[n-m]`).
3. Parse numbered reference entries from common variants (`[n]`, `[[n]]`, `n.`, `n)`, `(n)`, `（n）`).
4. Keep existing DOI if present; optionally resolve missing DOI by title/bibliographic query.
5. Write DOI-annotated markdown plus machine-readable report.
6. Hand off output to `doi-to-zotero-word`.

## Script Entry

- `scripts/reference_to_doi.py`

## Quick Start

### Markdown input

```bash
python3 scripts/reference_to_doi.py \
  --input-md path/to/manuscript.md \
  --out-prefix path/to/output_prefix
```

### DOCX input

```bash
python3 scripts/reference_to_doi.py \
  --input-docx path/to/manuscript.docx \
  --out-prefix path/to/output_prefix
```

### Disable online DOI inference

```bash
python3 scripts/reference_to_doi.py \
  --input-md path/to/manuscript.md \
  --title-search off \
  --out-prefix path/to/output_prefix
```

## Output Contract

Always produce:

1. `*_doiized.md` (normalized manuscript with DOI-annotated references)
2. `*_doi_resolution_report.json` (coverage, source, unresolved reasons)

If input is DOCX, also produce:

3. `*_source_dump.md` (plain markdown projection used for processing)

## Handoff to DOI To Zotero Word

After DOI normalization, call `doi-to-zotero-word` on `*_doiized.md`:

```bash
# Run from the doi-to-zotero-word skill directory
python3 scripts/doi_to_zotero_word.py \
  --input-md path/to/output_prefix_doiized.md \
  --collection-name your_collection \
  --out-prefix path/to/final_prefix
```

## Failure Policy

- Do not fabricate DOI when confidence is below threshold.
- Keep unresolved entries in report with reason (`missing-doi`, `search-no-match`, `search-low-confidence`, `search-error`).
- Do not block downstream handoff because of partial unresolved references.

## Notes

- This skill prioritizes deterministic normalization and traceable DOI inference.
- For high-stakes submissions, manually verify all inferred DOI from the report before final Zotero field injection.
