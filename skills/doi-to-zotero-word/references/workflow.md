# Workflow

## 0. Preflight

- Confirm user has already created target Zotero collection in desktop UI.
- Inspect citation and reference declaration style.
- If needed, normalize a working copy before import.
- Abort with issue list if normalization cannot be done safely.

## 1. Parse Input

- Input can be markdown (`--input-md`) or Word (`--input-docx`).
- Parse reference section heading (`参考文献` or `References`).
- Parse numbered reference lines (`[n] ... DOI:...`).
- Parse in-text numeric citation markers (`[n]`, `[n,m]`, `[n-m]`).

## 2. Resolve and Import

- Resolve only references actually used in body citations.
- Reuse existing Zotero entries by `citationKey` (`r<n>`) in target collection to keep reruns idempotent.
- Batch import new items via `/connector/saveItems`.

## 3. Marker Conversion

- Convert resolvable numeric citations to `[ @r<n> ]` style markers (`[@r12; @r13]`).
- Keep unresolved citations unchanged as numeric text.

## 4. Word Field Injection

- Build scan docx.
- Inject Zotero field codes using collection-based citekey mapping.
- Produce final field-coded docx.

## 5. Report

- Export JSON report with:
  - used references
  - import count
  - unresolved details
  - output paths

## Rerun Behavior

- Safe rerun expected.
- Existing citation keys should be detected and skipped for import.
