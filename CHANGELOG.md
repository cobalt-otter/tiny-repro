# Changelog

## 1.1.0

- Added a third output file in reduction bundles: `report.html`, a self-contained offline HTML summary with strict CSP, HTML escaping, row/byte/SHA-256 comparisons and search outcome counts. It deliberately omits cell values, input paths, working directory and rerun arguments; `report.json` and the reduced fixture retain the full reproducibility data. `--verify-only` still writes nothing.
- Added `search.exhausted_without_uncertainty` as an accurately named field for `stop == "exhausted" and no uncertain/unstable outcomes`. The legacy `one_row_minimal_verified` field and its value are retained unchanged for compatibility, but like the new field it does not prove global single-row minimality (multi-row local minima are possible).

## 1.0.0 · 2026-12-03

- Reduce ordered data rows in UTF-8 CSV and a restricted plain, single-sheet XLSX profile. Preserve header order, declared keys, exact text and supported cell types.
- Check the original, each accepted deletion and the final artifact against a caller-selected logical failure signature in disposable workspaces.
- Write the reduced file and a JSON report with row counts, byte sizes, schema, retention notice, SHA-256, checker outcomes and rerun arguments. Preserve a confirmed checkpoint when the check budget runs out.
- Include two synthetic import examples, Chinese offline quickstart, standard-library test suite and reproducible Python zipapp.
