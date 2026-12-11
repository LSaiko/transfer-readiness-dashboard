# Architecture overview

## High level
A single YAML file (`config.yaml`) is the source of truth for a transfer-readiness assessment. Two front ends read it: a CLI that produces an Excel workbook (and PDF), and a Streamlit app for interactive viewing and status overrides.

## Medium level
```
config.yaml ──► load_config ──► (optional) apply_status_overrides(JSON)
                                   │
                                   ▼
              calc_domain_pct per domain (status -> weight)
                                   │  × domain_weights
                                   ▼
                 overall % ─► traffic_light (>=80 ON TRACK, >=50 AT RISK, else BEHIND)
                                   │
        ┌──────────────────────────┼───────────────────────────┐
        ▼                          ▼                           ▼
  Excel workbook (openpyxl)   PDF summary (reportlab)   change_log.json (run history)
```
`app.py` performs the same scoring and displays it with Plotly charts, an override sidebar, and the change log.

## Low level
- `transfer_dashboard.py`: `load_config`, `apply_status_overrides`, `calc_domain_pct`, `traffic_light`, `build_domain_sheet`, `build_executive_summary`, `build_open_actions`, `build_gantt_sheet`, `build_legend`, `build_change_log_sheet`, `export_pdf`, `main`. reportlab is imported in a try/except; if missing, PDF export is unavailable.
- Status weights: Approved 1.0, In Review 0.7, In Progress 0.4, Not Started 0.0, Blocked 0.0.
- Domain weights: Validation 0.30, Documentation 0.25, Gage 0.15, Supplier 0.10, Training 0.10, Regulatory 0.10.
- Persistence: only `change_log.json` in the CWD; no database.

## Known trade-offs
- Scoring logic is duplicated between `app.py` and `transfer_dashboard.py` rather than shared in a module.
