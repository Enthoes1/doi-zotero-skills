# DOI Resolution Notes

## Goal

Resolve DOI metadata for Zotero import without fabricated fields.

## Resolver Order

1. `https://doi.org/<doi>` with `Accept: application/vnd.citationstyles.csl+json`
2. `https://api.crossref.org/works/<doi>`
3. `https://api.datacite.org/dois/<doi>`
4. `https://api.openalex.org/works/https://doi.org/<doi>`

## Import Gate

Accept import only if:

- DOI exists
- title resolves

Recommended fields when available:

- authors
- date/year
- journal/container title
- volume/issue/pages
- URL

## Common Failure Modes

- `missing-doi`: reference line has no DOI.
- `resolve-failed:doi.org-http-404`: DOI not resolvable via DOI registrar.
- `resolve-failed:*429*`: provider rate limit.
- `resolved-no-title`: payload exists but title missing/empty.

## Behavior Rule

On any failure, leave unresolved reference in report for manual fix. Never invent metadata.
