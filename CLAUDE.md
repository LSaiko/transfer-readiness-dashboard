# CLAUDE.md

Manufacturing transfer readiness dashboard (portfolio project). A YAML config of deliverables per quality domain is scored with weighted statuses and rendered as an Excel workbook, an optional PDF, and a Streamlit UI.

## Commands
- Generate workbook: `python transfer_dashboard.py [--config config.yaml] [--statuses statuses_example.json] [--output out.xlsx] [--no-pdf]`
- Web UI: `streamlit run app.py`
- Install: `pip install -r requirements.txt` (add `pytest` for tests)
- Tests: `python -m pytest tests -q` (CI runs this on push to `main` and on PRs)

## Layout
- `transfer_dashboard.py` - CLI generator: config load, status overrides, sheet builders (openpyxl), PDF export (reportlab, optional), JSON change log.
- `app.py` - Streamlit UI; re-implements `load_config`, `calc_domain_pct`, `traffic_light` (comment says it mirrors the CLI; keep the two in sync).
- `config.yaml` - status weights, domain weights, sheet-to-domain map, deliverables, open actions, milestones.
- `statuses_example.json` - example override file (`{"Sheet": {"Deliverable": "New Status"}}`).
- `tests/` - pytest unit and CLI smoke tests.

## Conventions
- Domain weights in `config.yaml` must sum to 1.0 (checked by a test).
- Running the CLI writes `change_log.json`, `transfer_dashboard.xlsx/.pdf` to the CWD; these are git-ignored.
- Scope: do not reposition the project; the owner will scope the use case separately.
