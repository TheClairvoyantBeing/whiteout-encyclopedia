# Security Policy

## Scope
`whiteout-encyclopedia` is a local Python ETL scraper, Excel workbook generator, and static offline dashboard. It runs no public server, stores no user credentials, and processes public game-wiki data only.

## Reporting a Vulnerability
Please report security issues privately via GitHub Security Advisories on this repository rather than opening a public issue.

## Operational Hygiene
- Respect source wiki terms and rate limits; keep local MD5 caching (`data/cache/`) enabled.
- Serve `dashboard/` only on localhost (`127.0.0.1`) during local previews.
