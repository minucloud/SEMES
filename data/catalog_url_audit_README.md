# Catalogue URL audit — 2026-12-24

The v4 workbook and `harness_parts_db.frontier.json` retain the original 705-URL snapshot. The active deduplicated input is `catalog_url_queue.json` (586 retrieval targets, ordered by priority). The resume script only applies that queue when the source frontier SHA-256 matches; it also canonicalizes known JST cache-buster URLs in future collection.

| Priority | Target | Count |
|---|---|---:|
| 0 | Archived duplicate catalogue path | 119 |
| 1 | Existing observed/direct part, declared mate, or tool manual | 43 |
| 2 | Additional evidence for an active DB part | 111 |
| 3 | Related item / exact identity and relevance unverified | 367 |
| 4 | Supplemental 3D drawing | 65 |

All 705 original URL records and provenance are preserved in `catalog_url_audit.csv`. The 119 removed retrieval targets are the two static JST catalogue paths with previously identical PDF SHA-256 values (41 Japanese and 2 English prior successful downloads). Other URL query parameters are preserved. In particular 48 alternate language/series document selectors have prior HTML responses, not verified PDF files; these are retained, not assumed duplicate documents.

`catalog_url_priority_review.json` records the limited targeted web-source check of seven declared mate leads, including access failures and a voltage conflict. It is review material, not new validated database facts. No compatibility, part records or executable files were modified by this audit. All remaining retrieval targets stay OPEN; new URL identity does not prove new content or compatibility.

Reproduce using `python tools/catalog_url_audit.py --index <pass2-evidence.zip> --workbook data/harness_parts_db.xlsx --output data`. Tests: `python -m unittest discover -s tests -p test_catalog_url_audit.py -v`.

## Pass 3
The 705-link v4 audit and its 586-target queue are historical snapshots. The live queue is `harness_parts_db.frontier.json`. See `catalog_pass3_summary.json`. HTTP responses and downloaded PDFs do not alone prove compatibility. New leads and failed retrievals remain open.
