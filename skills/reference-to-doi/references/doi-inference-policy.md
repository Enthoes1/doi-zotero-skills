# DOI Inference Policy

## Purpose

Define deterministic and auditable DOI inference behavior for references that do not already contain DOI tokens.

## Rules

1. Keep any DOI already present in reference text.
2. Query Crossref with full bibliographic text (`query.bibliographic`).
3. Score each candidate with blended confidence:
   - `crossref_score_norm` (0-1)
   - title similarity from normalized string matching (0-1)
4. Accept inferred DOI only when confidence >= `--min-score`.
5. Mark unresolved otherwise (`search-no-match`, `search-low-confidence`, `search-http-*`, `search-error:*`).

## Safety

- Never fabricate DOI.
- Keep unresolved entries in report for manual review.
- Recommend human verification before final submission.
