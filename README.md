# Manufacturing Transfer Readiness Dashboard

[![CI](https://github.com/LSaiko/transfer-readiness-dashboard/actions/workflows/ci.yml/badge.svg)](https://github.com/LSaiko/transfer-readiness-dashboard/actions/workflows/ci.yml)
[![Python 3.11](https://img.shields.io/badge/python-3.11-22d3ee)](.github/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

> **Portfolio Project — Manufacturing Transfer Project Engineer**
> Sending Site → Receiving Site | 77 SKUs | Instruments / Packaging / Medcore

---

## About

This project was developed as part of a manufacturing transfer readiness initiative supporting a medical device product line transfer involving 77 SKUs across three product categories (Instruments, Packaging, and Medcore) from a sending site to a receiving site.

The dashboard tracks transfer readiness across **6 weighted quality domains** and generates a professional, GMP-formatted Excel workbook with embedded bar charts, a one-page PDF summary, and an interactive Streamlit web UI — all driven by a single YAML configuration file.

**Skills demonstrated:**
- Python automation with `openpyxl` for GMP document generation
- Multi-domain readiness scoring with configurable weighted calculations
- Data visualization: embedded Excel charts, Plotly interactive charts, Gantt timeline
- Status-driven conditional formatting (traffic light system)
- YAML-driven configuration for runtime data injection
- CLI tooling with `argparse` for JSON status overrides
- PDF report generation with `reportlab`
- Streamlit web application with real-time score updates and override panel
- Audit trail via timestamped Change Log (JSON + Excel sheet)
- Manufacturing transfer lifecycle understanding (IQ/OQ/PQ, DMR, supplier qual, regulatory)
- Open actions register with due-date tracking and days-remaining logic

---

## Dashboard Structure

| Sheet | Domain | Weight |
|---|---|---|
| Executive Summary | Overall Readiness + Bar Chart | — |
| DMR Documentation | Document Control | 25% |
| Validation IQ/OQ/PQ | Equipment & Process Validation | 30% |
| Gage & Fixture Enrollment | Measurement System Readiness | 15% |
| Supplier Qualification | Supply Chain Readiness | 10% |
| Operator Training | Workforce Readiness | 10% |
| Regulatory & Quality | Compliance Readiness | 10% |
| Open Actions | Action Item Register | — |
| Timeline (Gantt) | Planned vs Actual Milestones | — |
| Change Log | Run history with readiness score | — |
| Legend & Guide | Scoring Reference | — |

### Scoring Logic

```
weight_per_status = {
    Approved:    1.0,   # 100% — complete and accepted
    In Review:   0.7,   # 70%  — submitted, pending approval
    In Progress: 0.4,   # 40%  — actively being worked
    Not Started: 0.0,   # 0%   — not yet initiated
    Blocked:     0.0,   # 0%   — halted, requires escalation
}

domain_pct = sum(item_weights) / total_items * 100
overall    = sum(domain_pct × domain_weight) for each domain
```

### Traffic Light Thresholds

| Status | Threshold | Color |
|---|---|---|
| ON TRACK | ≥ 80% | Green |
| AT RISK | 50–79% | Amber |
| BEHIND | < 50% | Red |

---

## Quick Start

```bash
# 1. Clone the repo
git clone https://github.com/LSaiko/transfer-readiness-dashboard.git
cd transfer-readiness-dashboard

# 2. Install dependencies
pip install -r requirements.txt

# 3. Generate Excel + PDF dashboard
python transfer_dashboard.py
# → transfer_dashboard.xlsx  (Excel workbook)
# → transfer_dashboard.pdf   (one-page PDF summary)
# → change_log.json          (run history)

# 4. Open the Streamlit web UI
streamlit run app.py
```

**Requirements:** Python 3.10+ · `openpyxl` · `pyyaml` · `reportlab` · `streamlit` · `pandas` · `plotly`

---

## CLI Reference

```
python transfer_dashboard.py [OPTIONS]

Options:
  --config   PATH   YAML config file           (default: config.yaml)
  --statuses FILE   JSON file of status overrides to apply before scoring
  --output   FILE   Output Excel filename      (default: transfer_dashboard.xlsx)
  --no-pdf          Skip PDF export

Examples:
  # Standard run
  python transfer_dashboard.py

  # Apply updated statuses from a JSON file
  python transfer_dashboard.py --statuses statuses_example.json

  # Custom config + custom output, no PDF
  python transfer_dashboard.py --config sprint2.yaml --output sprint2_dashboard.xlsx --no-pdf
```

### Status Override JSON Format

```json
{
  "Validation IQ-OQ-PQ": {
    "IQ labeling system": "Approved",
    "OQ label application": "In Progress"
  },
  "DMR Documentation": {
    "UDI GUDID update": "In Progress"
  }
}
```

Pass with: `python transfer_dashboard.py --statuses my_overrides.json`

---

## Configuration (config.yaml)

All domain data, weights, actions, and milestones live in `config.yaml`.
Edit this file and re-run the script — no Python knowledge required.

| Section | What it controls |
|---|---|
| `status_weight` | Points awarded per status value |
| `domain_weights` | Scoring weight per domain (must sum to 1.0) |
| `domain_key_map` | Maps sheet names to domain weight keys |
| `domains` | All deliverables and their current status per domain |
| `open_actions` | Action items with owner, due date, and status |
| `milestones` | Gantt milestone entries with planned/actual dates |

---

## Features

### 1 · YAML Config (`config.yaml`)
All data is externalized to `config.yaml`. No Python editing needed to update statuses, weights, or milestones. The script falls back to embedded defaults if the file is absent.

### 2 · CLI Status Overrides (`--statuses`)
Pass a JSON file of status changes at runtime — ideal for CI pipelines or weekly status update scripts without touching config.yaml directly.

### 3 · Change Log Sheet + `change_log.json`
Every run appends a timestamped record (timestamp, overall %, status label, config file) to `change_log.json` and builds a **Change Log** sheet in the workbook so stakeholders can see progress over time.

### 4 · One-Page PDF Summary (`reportlab`)
Generates `transfer_dashboard.pdf` alongside the Excel file — a print-ready one-pager with the overall score, domain table, and summary counts, colour-coded with the same traffic light system.

### 5 · Gantt Timeline Sheet
A visual weekly Gantt chart inside Excel showing **planned** (blue) vs **actual** (green) bars for all project milestones, with overdue indicators (red) and a "Today" column marker.

### 6 · Streamlit Web UI (`app.py`)
Interactive browser dashboard with:
- KPI metric cards (overall %, status, approved/in-progress/not-started counts)
- Domain completion bar chart and item-status donut chart (Plotly)
- Domain drill-down with per-deliverable status table
- Open actions register with urgency colour coding
- Interactive Gantt timeline (Plotly)
- Change history line chart tracking readiness over time
- Live status override panel in the sidebar — change any deliverable status and scores update instantly

---

## Project Context

This dashboard reflects a realistic manufacturing transfer scenario modelled on industry-standard GMP transfer practices:

- **DMR Documentation** — drawings, SOPs, work instructions, BOM, UDI/GUDID
- **Validation** — full IQ/OQ/PQ lifecycle for cleaning, packaging, and labeling
- **Gage & Fixture Enrollment** — CMM, calipers, torque wrenches, profilometers
- **Supplier Qualification** — packaging, labels, sterilization, calibration services
- **Operator Training** — GMP, cleanroom gowning, SOP sign-offs, SAP transactions
- **Regulatory & Quality** — DHF, pFMEA, ECO, FDA listings, PMA/510k assessments

---

## File Structure

```
transfer-readiness-dashboard/
├── transfer_dashboard.py   # Main generator (Excel + PDF + Change Log)
├── app.py                  # Streamlit web UI
├── config.yaml             # Runtime configuration (domains, milestones, actions)
├── requirements.txt        # Python dependencies
├── statuses_example.json   # Example JSON for --statuses CLI flag
├── .gitignore
└── README.md

Generated outputs (git-ignored):
├── transfer_dashboard.xlsx # Excel workbook (9 sheets)
├── transfer_dashboard.pdf  # One-page PDF summary
└── change_log.json         # Timestamped run history
```

---

## License

MIT License — free to use, adapt, and showcase in your portfolio.

---

## Claude Code Prompt

Use this prompt with **Claude Code** (`claude` CLI) to extend, refactor, or deploy this project:

```
You are a senior Python developer working on a GMP-compliant manufacturing transfer 
readiness dashboard for a medical device product transfer (77 SKUs,
sending site to receiving site). The project is in transfer_dashboard.py and uses openpyxl to generate 
a professional Excel workbook.

Current structure:
- 6 weighted quality domains (Validation 30%, Documentation 25%, Gage 15%, 
  Supplier 10%, Training 10%, Regulatory 10%)
- Status scoring: Approved=1.0, In Review=0.7, In Progress=0.4, Not Started=0.0
- Traffic light: ≥80% ON TRACK (green), 50-79% AT RISK (amber), <50% BEHIND (red)
- Executive Summary with bar chart, 6 domain sheets, Open Actions register,
  Timeline (Gantt), Change Log, Legend
- YAML config (config.yaml), CLI args, PDF export, Streamlit web UI (app.py)

[DESCRIBE YOUR TASK HERE]
```

---

*Built with Python · openpyxl · reportlab · PyYAML · Streamlit · Plotly*
*GMP Document Formatting | Medical Device Manufacturing Transfer*
