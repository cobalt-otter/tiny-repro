# Changelog

## 1.0.0 · 2026-12-03

- Reduce ordered data rows in UTF-8 CSV and a restricted plain, single-sheet XLSX profile. Preserve header order, declared keys, exact text and supported cell types.
- Check the original, each accepted deletion and the final artifact against a caller-selected logical failure signature in disposable workspaces.
- Write the reduced file and a JSON report with row counts, byte sizes, schema, retention notice, SHA-256, checker outcomes and rerun arguments. Preserve a confirmed checkpoint when the check budget runs out.
- Include two synthetic import examples, Chinese offline quickstart, standard-library test suite and reproducible Python zipapp.
