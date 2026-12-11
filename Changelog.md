# Changelog

Dates from git history. No tagged releases.

## Unreleased (branch `docs/ci-and-standard-docs`)
- CI: add `.github/workflows/ci.yml` (installs deps, byte-compiles `app.py` and `transfer_dashboard.py`, runs pytest).
- Tests: add `tests/test_dashboard.py` (scoring, traffic-light thresholds, config weights, status overrides, CLI workbook smoke test with `--no-pdf`).
- Docs: add CI/Python/license badges to `README.md`; add `CLAUDE.md`, `Changelog.md`, `overview_architecture.md`.

## 2026-09-06
- Add MIT license.

## 2026-05-17
- Add YAML config, CLI status overrides, PDF export, Gantt timeline, change log, Streamlit UI.
- Anonymise sending/receiving site references.
