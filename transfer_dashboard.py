"""
Manufacturing Transfer Readiness Dashboard
Sending Site → Receiving Site | 77 SKUs | Instruments / Packaging / Medcore

Generates a GMP-formatted Excel workbook + one-page PDF summary for tracking
medical device product transfer readiness across 6 weighted quality domains.

Usage:
    python transfer_dashboard.py
    python transfer_dashboard.py --config config.yaml
    python transfer_dashboard.py --statuses overrides.json
    python transfer_dashboard.py --output my_dashboard.xlsx
    python transfer_dashboard.py --no-pdf

Author: LSaiko
Portfolio: Manufacturing Transfer Project Engineer
"""

import argparse
import json
import os
import sys
from datetime import datetime, timedelta
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

try:
    from reportlab.lib.pagesizes import letter
    from reportlab.lib import colors as rl_colors
    from reportlab.lib.units import inch
    from reportlab.platypus import (
        SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, HRFlowable,
    )
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False

CHANGE_LOG_FILE = "change_log.json"

# ── Color Palette ─────────────────────────────────────────────────────────────
C = {
    "approved_bg":    "C6EFCE", "approved_fg":    "276221",
    "in_review_bg":   "FFEB9C", "in_review_fg":   "9C5700",
    "in_progress_bg": "BDD7EE", "in_progress_fg": "1F497D",
    "not_started_bg": "F2F2F2", "not_started_fg": "595959",
    "blocked_bg":     "FFC7CE", "blocked_fg":     "9C0006",
    "header_dark":    "1F3864",
    "header_mid":     "2E75B6",
    "header_light":   "D6E4F0",
    "white":          "FFFFFF",
    "light_gray":     "F5F5F5",
    "border":         "BFBFBF",
    "on_track_bg":    "C6EFCE", "on_track_fg":    "276221",
    "at_risk_bg":     "FFEB9C", "at_risk_fg":     "9C5700",
    "behind_bg":      "FFC7CE", "behind_fg":      "9C0006",
    "gantt_planned":  "2E75B6",
    "gantt_actual":   "70AD47",
    "gantt_late":     "FF0000",
    "gantt_today":    "FF6600",
}


# ── Config Loading ────────────────────────────────────────────────────────────
def load_config(path: str) -> dict:
    """Load YAML config; fall back to embedded defaults if file not found."""
    config_path = Path(path)
    if not config_path.exists():
        print(f"[WARN] Config '{path}' not found — using embedded defaults.", file=sys.stderr)
        return _embedded_defaults()
    with open(config_path, encoding="utf-8") as fh:
        cfg = yaml.safe_load(fh)
    # Convert domain items from dicts to (deliverable, status) tuples
    for sheet_name, items in cfg.get("domains", {}).items():
        cfg["domains"][sheet_name] = [
            (d["deliverable"], d["status"]) for d in items
        ]
    return cfg


def apply_status_overrides(domains: dict, overrides_path: str) -> dict:
    """
    Apply status overrides from a JSON file.
    JSON format: {"Sheet Name": {"Deliverable text": "New Status"}}
    """
    with open(overrides_path, encoding="utf-8") as fh:
        overrides = json.load(fh)

    updated = 0
    for sheet_name, deliverable_map in overrides.items():
        if sheet_name.startswith("_"):  # skip comment keys
            continue
        if sheet_name not in domains:
            print(f"[WARN] Override sheet '{sheet_name}' not found in config.", file=sys.stderr)
            continue
        new_items = []
        for deliverable, status in domains[sheet_name]:
            if deliverable in deliverable_map:
                new_status = deliverable_map[deliverable]
                print(f"  Override: [{sheet_name}] '{deliverable}' {status} -> {new_status}")
                status = new_status
                updated += 1
            new_items.append((deliverable, status))
        domains[sheet_name] = new_items

    print(f"[INFO] Applied {updated} status override(s) from '{overrides_path}'.")
    return domains


def _embedded_defaults() -> dict:
    """Fallback config when config.yaml is absent."""
    return {
        "status_weight": {
            "Approved": 1.0, "In Review": 0.7, "In Progress": 0.4,
            "Not Started": 0.0, "Blocked": 0.0,
        },
        "domain_weights": {
            "Validation": 0.30, "Documentation": 0.25, "Gage": 0.15,
            "Supplier": 0.10, "Training": 0.10, "Regulatory": 0.10,
        },
        "domain_key_map": {
            "DMR Documentation": "Documentation",
            "Validation IQ-OQ-PQ": "Validation",
            "Gage & Fixture Enrollment": "Gage",
            "Supplier Qualification": "Supplier",
            "Operator Training": "Training",
            "Regulatory & Quality": "Regulatory",
        },
        "domains": {
            "DMR Documentation": [
                ("Device drawings (all revisions)", "Approved"),
                ("Process SOPs clean/pack/label", "In Review"),
                ("Work instructions operator level", "In Progress"),
                ("Control plan receiving site", "In Progress"),
                ("SAP router creation", "In Progress"),
                ("BOM manufacturing", "Approved"),
                ("Packaging labeling specs", "In Review"),
                ("UDI GUDID update", "Not Started"),
                ("Approved supplier list update", "In Progress"),
                ("IFU review US market", "Not Started"),
            ],
            "Validation IQ-OQ-PQ": [
                ("IQ cleaning equipment", "Approved"),
                ("IQ packaging line", "Approved"),
                ("IQ labeling system", "In Progress"),
                ("OQ cleaning process", "In Review"),
                ("OQ packaging process", "In Progress"),
                ("OQ label application", "Not Started"),
                ("PQ cleaning 3 runs", "Not Started"),
                ("PQ packaging 3 runs", "Not Started"),
                ("PQ label 3 runs", "Not Started"),
                ("Process validation report", "Not Started"),
            ],
            "Gage & Fixture Enrollment": [
                ("CMM femoral stem OD", "Approved"),
                ("CMM acetabular shell ID", "Approved"),
                ("Caliper set general dimensional", "Approved"),
                ("Torque wrench packaging seal", "In Review"),
                ("Profilometer bearing surfaces", "In Progress"),
                ("Force gauge label pull test", "Not Started"),
                ("Cleanroom particle counter", "In Progress"),
                ("Temperature logger cold storage", "Approved"),
            ],
            "Supplier Qualification": [
                ("Packaging material supplier", "Approved"),
                ("Label stock supplier", "Approved"),
                ("Sterilization service provider", "In Review"),
                ("Contract cleaning vendor", "In Progress"),
                ("Calibration service metrology", "Approved"),
                ("Shipping container supplier", "Not Started"),
            ],
            "Operator Training": [
                ("GMP fundamentals all operators", "Approved"),
                ("Cleanroom gowning procedure", "Approved"),
                ("Cleaning SOP sign-off", "In Progress"),
                ("Packaging SOP sign-off", "In Progress"),
                ("Label application SOP sign-off", "Not Started"),
                ("In-process inspection procedure", "Not Started"),
                ("Non-conformance reporting", "In Review"),
                ("SAP transaction training", "Not Started"),
            ],
            "Regulatory & Quality": [
                ("DHF design transfer record", "In Progress"),
                ("pFMEA receiving site", "In Progress"),
                ("ECO package all DMR changes", "In Review"),
                ("FDA establishment listing update", "Not Started"),
                ("Internal audit receiving site", "Not Started"),
                ("PMA supplement evaluation", "In Review"),
                ("510k impact assessment", "Approved"),
            ],
        },
        "open_actions": [
            {"action": "Complete IQ labeling system protocol",    "owner": "C. Yang",     "due": "2026-05-23", "status": "In Progress"},
            {"action": "Finalize OQ cleaning process report",     "owner": "T. Eatman",   "due": "2026-05-30", "status": "In Progress"},
            {"action": "Submit FDA establishment listing update", "owner": "Reg Affairs",  "due": "2026-06-06", "status": "Not Started"},
            {"action": "Qualify sterilization service provider",  "owner": "Supplier QE", "due": "2026-06-13", "status": "In Review"},
            {"action": "Execute PQ packaging 3 runs",             "owner": "Mfg Engr",    "due": "2026-06-20", "status": "Not Started"},
            {"action": "Complete SAP transaction training",       "owner": "T. Eatman",   "due": "2026-06-13", "status": "Not Started"},
            {"action": "Update UDI GUDID system record",          "owner": "Reg Affairs", "due": "2026-06-06", "status": "Not Started"},
            {"action": "Finalize force gauge pull test enrollment", "owner": "C. Yang",   "due": "2026-05-30", "status": "In Progress"},
        ],
        "milestones": [],
    }


# ── Change Log ────────────────────────────────────────────────────────────────
def read_change_log() -> list:
    if not Path(CHANGE_LOG_FILE).exists():
        return []
    with open(CHANGE_LOG_FILE, encoding="utf-8") as fh:
        return json.load(fh)


def append_change_log(log: list, overall_pct: float, status_label: str, config_path: str) -> list:
    log.append({
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "overall_pct": overall_pct,
        "status": status_label,
        "config": config_path,
    })
    with open(CHANGE_LOG_FILE, "w", encoding="utf-8") as fh:
        json.dump(log, fh, indent=2)
    return log


def build_change_log_sheet(wb: Workbook, log: list):
    ws = wb.create_sheet("Change Log")
    ws.sheet_view.showGridLines = False
    title_block(ws, "Change Log", "Run history — overall readiness score per execution", merge_cols=5)

    header_row(ws, 5, ["#", "Timestamp", "Overall Readiness %", "Status", "Config Used"],
               bg=C["header_dark"])
    ws.row_dimensions[5].height = 22
    set_col_widths(ws, {"A": 5, "B": 26, "C": 22, "D": 14, "E": 24})

    if not log:
        ws.cell(row=6, column=1, value="No history yet — re-run script to populate.")
        return

    for i, entry in enumerate(reversed(log), 1):
        r = i + 5
        ws.row_dimensions[r].height = 18
        bg = C["light_gray"] if i % 2 == 0 else C["white"]
        pct = entry.get("overall_pct", 0)
        st = entry.get("status", "")
        _, tl_bg, tl_fg = traffic_light(pct)

        data = [i, entry.get("timestamp", ""), f"{pct}%", st, entry.get("config", "")]
        for c, val in enumerate(data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = thin_border()
            cell.font = font(size=10)
            cell.fill = fill(bg)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if c == 2:
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            if c == 4:
                cell.fill = fill(tl_bg)
                cell.font = font(bold=True, size=10, color=tl_fg)


# ── Helpers ──────────────────────────────────────────────────────────────────
def thin_border(color=C["border"]):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def fill(hex_color):
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)

def font(bold=False, size=11, color="000000", name="Arial"):
    return Font(name=name, size=size, bold=bold, color=color)

def calc_domain_pct(items: list, status_weight: dict) -> float:
    if not items:
        return 0.0
    total = sum(status_weight.get(s, 0) for _, s in items)
    return round(total / len(items) * 100, 1)

def traffic_light(pct: float):
    if pct >= 80:
        return "ON TRACK", C["on_track_bg"], C["on_track_fg"]
    elif pct >= 50:
        return "AT RISK", C["at_risk_bg"], C["at_risk_fg"]
    return "BEHIND", C["behind_bg"], C["behind_fg"]

def status_style(ws, cell, status: str):
    key = status.lower().replace(" ", "_")
    bg = C.get(f"{key}_bg", C["not_started_bg"])
    fg = C.get(f"{key}_fg", C["not_started_fg"])
    cell.fill = fill(bg)
    cell.font = font(bold=True, size=10, color=fg)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = thin_border()

def set_col_widths(ws, widths: dict):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

def header_row(ws, row: int, labels: list, bg=C["header_dark"], fg=C["white"], size=10):
    for c, label in enumerate(labels, 1):
        cell = ws.cell(row=row, column=c, value=label)
        cell.fill = fill(bg)
        cell.font = font(bold=True, size=size, color=fg)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border()

def title_block(ws, title: str, subtitle: str, merge_cols: int = 8):
    ws.row_dimensions[1].height = 36
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 18

    t = ws.cell(row=1, column=1, value=title)
    t.font = Font(name="Arial", size=18, bold=True, color=C["white"])
    t.fill = fill(C["header_dark"])
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f"A1:{get_column_letter(merge_cols)}1")

    s = ws.cell(row=2, column=1, value=subtitle)
    s.font = Font(name="Arial", size=11, italic=True, color=C["white"])
    s.fill = fill(C["header_mid"])
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f"A2:{get_column_letter(merge_cols)}2")

    d = ws.cell(row=3, column=1, value=f"Generated: {datetime.today().strftime('%B %d, %Y  %H:%M')}")
    d.font = Font(name="Arial", size=9, italic=True, color="595959")
    d.fill = fill(C["light_gray"])
    d.alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells(f"A3:{get_column_letter(merge_cols)}3")


# ── Domain Sheet Builder ─────────────────────────────────────────────────────
def build_domain_sheet(wb: Workbook, sheet_name: str, items: list,
                       weight_label: str, weight_pct: float, status_weight: dict) -> float:
    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False

    title_block(ws, sheet_name, f"Domain Weight: {int(weight_pct*100)}% | {weight_label}", merge_cols=4)
    header_row(ws, 5, ["#", "Deliverable / Activity", "Status", "Completion Weight"])
    ws.row_dimensions[5].height = 22
    set_col_widths(ws, {"A": 5, "B": 48, "C": 18, "D": 20})

    counts = {"Approved": 0, "In Progress": 0, "In Review": 0, "Not Started": 0, "Blocked": 0}

    for i, (item, status) in enumerate(items, 1):
        r = i + 5
        ws.row_dimensions[r].height = 18
        bg = C["light_gray"] if i % 2 == 0 else C["white"]

        num = ws.cell(row=r, column=1, value=i)
        num.alignment = Alignment(horizontal="center", vertical="center")
        num.border = thin_border()
        num.font = font(size=10)
        num.fill = fill(bg)

        name = ws.cell(row=r, column=2, value=item)
        name.font = font(size=10)
        name.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        name.border = thin_border()
        name.fill = fill(bg)

        st = ws.cell(row=r, column=3, value=status)
        status_style(ws, st, status)

        w = status_weight.get(status, 0)
        wt = ws.cell(row=r, column=4, value=f"{int(w*100)}%")
        wt.font = font(bold=True, size=10)
        wt.alignment = Alignment(horizontal="center", vertical="center")
        wt.border = thin_border()
        wt.fill = fill(bg)

        counts[status] = counts.get(status, 0) + 1

    pct = calc_domain_pct(items, status_weight)
    label, bg_c, fg_c = traffic_light(pct)
    footer_row = len(items) + 6

    ws.row_dimensions[footer_row].height = 24
    ws.merge_cells(f"A{footer_row}:B{footer_row}")
    sm = ws.cell(row=footer_row, column=1,
                 value=f"Domain Completion: {pct}%  —  {label}")
    sm.font = Font(name="Arial", size=11, bold=True, color=fg_c)
    sm.fill = fill(bg_c)
    sm.alignment = Alignment(horizontal="center", vertical="center")
    sm.border = thin_border()

    ct = ws.cell(row=footer_row, column=3,
                 value=f"✔ {counts['Approved']} | ▶ {counts['In Progress']} | "
                       f"◑ {counts['In Review']} | ○ {counts['Not Started']}")
    ct.font = font(size=9, color="595959")
    ct.alignment = Alignment(horizontal="center", vertical="center")
    ct.border = thin_border()
    ct.fill = fill(C["light_gray"])

    return pct


# ── Executive Summary ─────────────────────────────────────────────────────────
def build_executive_summary(wb: Workbook, domain_pcts: dict, cfg: dict):
    ws = wb.active
    ws.title = "Executive Summary"
    ws.sheet_view.showGridLines = False

    title_block(ws,
                "Manufacturing Transfer Readiness Dashboard",
                "Sending Site → Receiving Site  |  77 SKUs  |  Instruments / Packaging / Medcore",
                merge_cols=8)

    domain_weights = cfg["domain_weights"]
    domain_key_map = cfg["domain_key_map"]
    domains = cfg["domains"]
    status_weight = cfg["status_weight"]

    overall = sum(
        domain_pcts[k] * domain_weights[v]
        for k, v in domain_key_map.items()
    )
    overall = round(overall, 1)
    label, bg_c, fg_c = traffic_light(overall)

    ws.row_dimensions[5].height = 40
    ws.merge_cells("A5:D5")
    ov = ws.cell(row=5, column=1, value=f"Overall Transfer Readiness:  {overall}%")
    ov.font = Font(name="Arial", size=20, bold=True, color=fg_c)
    ov.fill = fill(bg_c)
    ov.alignment = Alignment(horizontal="center", vertical="center")
    ov.border = thin_border()

    ws.merge_cells("E5:H5")
    sl = ws.cell(row=5, column=5, value=f"STATUS:  {label}")
    sl.font = Font(name="Arial", size=18, bold=True, color=fg_c)
    sl.fill = fill(bg_c)
    sl.alignment = Alignment(horizontal="center", vertical="center")
    sl.border = thin_border()

    header_row(ws, 7,
               ["Domain", "Sheet", "Weight", "Items", "Approved", "% Complete", "Traffic Light"],
               bg=C["header_mid"])
    ws.row_dimensions[7].height = 22

    all_approved = all_in_progress = all_not_started = all_blocked = 0

    for i, (sheet_name, key) in enumerate(domain_key_map.items()):
        r = 8 + i
        ws.row_dimensions[r].height = 20
        items = domains[sheet_name]
        pct = domain_pcts[sheet_name]
        approved  = sum(1 for _, s in items if s == "Approved")
        in_prog   = sum(1 for _, s in items if s == "In Progress")
        not_st    = sum(1 for _, s in items if s == "Not Started")
        blocked   = sum(1 for _, s in items if s == "Blocked")
        tl_label, tl_bg, tl_fg = traffic_light(pct)

        all_approved    += approved
        all_in_progress += in_prog
        all_not_started += not_st
        all_blocked     += blocked

        bg = C["light_gray"] if i % 2 == 0 else C["white"]
        row_data = [sheet_name, key, f"{int(domain_weights[key]*100)}%",
                    len(items), approved, f"{pct}%", tl_label]

        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = thin_border()
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = font(size=10)
            cell.fill = fill(bg)
            if c == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            if c == 7:
                cell.fill = fill(tl_bg)
                cell.font = font(bold=True, size=10, color=tl_fg)

    total_items = sum(len(v) for v in domains.values())
    ws.row_dimensions[15].height = 24
    ws.merge_cells("A15:H15")
    smr = ws.cell(row=15, column=1,
                  value=f"Total Items: {total_items}  |  Approved: {all_approved}  |  "
                        f"In Progress: {all_in_progress}  |  Not Started: {all_not_started}  |  "
                        f"Blocked: {all_blocked}")
    smr.font = font(bold=True, size=10, color=C["header_dark"])
    smr.fill = fill(C["header_light"])
    smr.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    smr.border = thin_border()

    # Chart data (hidden helper rows)
    ws["A17"] = "Domain"
    ws["B17"] = "% Complete"
    for i, (sn, key) in enumerate(domain_key_map.items()):
        ws.cell(row=18 + i, column=1, value=key)
        ws.cell(row=18 + i, column=2, value=domain_pcts[sn])

    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "Transfer Readiness by Domain (%)"
    chart.y_axis.title = "% Complete"
    chart.x_axis.title = "Domain"
    chart.style = 10
    chart.width = 22
    chart.height = 12

    n = len(domain_key_map)
    data = Reference(ws, min_col=2, min_row=17, max_row=17 + n)
    cats = Reference(ws, min_col=1, min_row=18, max_row=17 + n)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.solidFill = "2E75B6"
    ws.add_chart(chart, "A20")

    set_col_widths(ws, {
        "A": 30, "B": 16, "C": 10, "D": 8,
        "E": 10, "F": 13, "G": 14, "H": 14,
    })

    return overall, label


# ── Open Actions Sheet ────────────────────────────────────────────────────────
def build_open_actions(wb: Workbook, open_actions: list):
    ws = wb.create_sheet("Open Actions")
    ws.sheet_view.showGridLines = False
    title_block(ws, "Open Actions Register",
                "Active items requiring resolution to maintain transfer schedule", merge_cols=5)

    header_row(ws, 5, ["Action Item", "Owner", "Due Date", "Days Remaining", "Status"],
               bg=C["header_dark"])
    ws.row_dimensions[5].height = 22
    set_col_widths(ws, {"A": 45, "B": 18, "C": 16, "D": 16, "E": 16})

    today = datetime.today()
    for i, entry in enumerate(open_actions):
        r = i + 6
        ws.row_dimensions[r].height = 18
        action  = entry["action"]
        owner   = entry["owner"]
        due_str = str(entry["due"])
        status  = entry["status"]
        due_date = datetime.strptime(due_str, "%Y-%m-%d")
        days_rem = (due_date - today).days
        bg = C["light_gray"] if i % 2 == 0 else C["white"]

        for c, val in enumerate(
            [action, owner, due_date.strftime("%b %d, %Y"), days_rem, status], 1
        ):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = thin_border()
            cell.font = font(size=10)
            cell.fill = fill(bg)
            cell.alignment = Alignment(
                horizontal="left" if c == 1 else "center",
                vertical="center", indent=1 if c == 1 else 0,
            )
            if c == 4:
                cell.font = font(bold=True, size=10,
                                 color=C["behind_fg"] if days_rem < 14 else C["approved_fg"])
            if c == 5:
                status_style(ws, cell, status)


# ── Legend Sheet ──────────────────────────────────────────────────────────────
def build_legend(wb: Workbook, status_weight: dict):
    ws = wb.create_sheet("Legend & Guide")
    ws.sheet_view.showGridLines = False
    title_block(ws, "Status Legend & Scoring Guide",
                "Reference for interpreting dashboard status indicators", merge_cols=4)

    statuses = [
        ("Approved",    f"{int(status_weight.get('Approved',1)*100)}% weight — complete and accepted",       C["approved_bg"],    C["approved_fg"]),
        ("In Review",   f"{int(status_weight.get('In Review',0.7)*100)}% weight — submitted, pending approval", C["in_review_bg"],   C["in_review_fg"]),
        ("In Progress", f"{int(status_weight.get('In Progress',0.4)*100)}% weight — actively being worked",  C["in_progress_bg"], C["in_progress_fg"]),
        ("Not Started", f"{int(status_weight.get('Not Started',0)*100)}% weight — not yet initiated",        C["not_started_bg"], C["not_started_fg"]),
        ("Blocked",     f"{int(status_weight.get('Blocked',0)*100)}% weight — halted, requires escalation",  C["blocked_bg"],     C["blocked_fg"]),
    ]
    tl = [
        ("ON TRACK", "≥ 80% domain completion", C["on_track_bg"], C["on_track_fg"]),
        ("AT RISK",  "50–79% domain completion", C["at_risk_bg"],  C["at_risk_fg"]),
        ("BEHIND",   "< 50% domain completion",  C["behind_bg"],   C["behind_fg"]),
    ]

    ws.cell(row=5, column=1, value="Status Codes").font = font(bold=True, size=11, color=C["header_dark"])
    header_row(ws, 6, ["Status", "Meaning"], bg=C["header_mid"])
    for i, (s, m, bg_c, fg_c) in enumerate(statuses):
        r = 7 + i
        c1 = ws.cell(row=r, column=1, value=s)
        c1.fill = fill(bg_c); c1.font = font(bold=True, size=10, color=fg_c)
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c1.border = thin_border()
        c2 = ws.cell(row=r, column=2, value=m)
        c2.font = font(size=10); c2.border = thin_border()
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.cell(row=13, column=1, value="Traffic Light Scale").font = font(bold=True, size=11, color=C["header_dark"])
    header_row(ws, 14, ["Label", "Threshold"], bg=C["header_mid"])
    for i, (s, m, bg_c, fg_c) in enumerate(tl):
        r = 15 + i
        c1 = ws.cell(row=r, column=1, value=s)
        c1.fill = fill(bg_c); c1.font = font(bold=True, size=10, color=fg_c)
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c1.border = thin_border()
        c2 = ws.cell(row=r, column=2, value=m)
        c2.font = font(size=10); c2.border = thin_border()
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    set_col_widths(ws, {"A": 20, "B": 45})


# ── Gantt Timeline Sheet ──────────────────────────────────────────────────────
def build_gantt_sheet(wb: Workbook, milestones: list):
    if not milestones:
        return

    ws = wb.create_sheet("Timeline (Gantt)")
    ws.sheet_view.showGridLines = False

    # Compute week range from milestone dates
    all_dates = []
    for m in milestones:
        for key in ("planned_start", "planned_end", "actual_start", "actual_end"):
            val = m.get(key)
            if val:
                all_dates.append(datetime.strptime(str(val), "%Y-%m-%d"))

    if not all_dates:
        return

    range_start = min(all_dates) - timedelta(days=min(all_dates).weekday())  # align to Monday
    range_end   = max(all_dates) + timedelta(weeks=2)

    weeks = []
    d = range_start
    while d <= range_end:
        weeks.append(d)
        d += timedelta(weeks=1)

    FIXED = 6  # fixed columns before timeline
    total_cols = FIXED + len(weeks)

    title_block(ws, "Project Timeline — Gantt Chart",
                "Planned (blue) vs Actual (green) Milestones  |  Sending Site → Receiving Site Transfer",
                merge_cols=min(total_cols, 26))

    # Fixed column headers (row 5)
    fixed_labels = ["Milestone", "Domain", "Owner", "Status", "Planned Start", "Planned End"]
    for c, lbl in enumerate(fixed_labels, 1):
        cell = ws.cell(row=5, column=c, value=lbl)
        cell.fill = fill(C["header_dark"])
        cell.font = font(bold=True, size=9, color=C["white"])
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border()
        ws.row_dimensions[5].height = 22

    # Month header (row 4) — span weeks per month
    month_groups: dict = {}
    for wi, wk in enumerate(weeks):
        key = wk.strftime("%b %Y")
        month_groups.setdefault(key, []).append(FIXED + 1 + wi)

    for month_label, cols in month_groups.items():
        start_col, end_col = cols[0], cols[-1]
        cell = ws.cell(row=4, column=start_col, value=month_label)
        cell.fill = fill(C["header_mid"])
        cell.font = font(bold=True, size=8, color=C["white"])
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border()
        if end_col > start_col:
            ws.merge_cells(
                start_row=4, start_column=start_col,
                end_row=4, end_column=end_col,
            )

    # Week headers (row 5)
    today = datetime.today()
    for wi, wk in enumerate(weeks):
        col = FIXED + 1 + wi
        cell = ws.cell(row=5, column=col, value=wk.strftime("%d"))
        is_today_week = wk <= today < wk + timedelta(weeks=1)
        cell.fill = fill(C["gantt_today"] if is_today_week else C["header_light"])
        cell.font = font(bold=is_today_week, size=7,
                         color=C["white"] if is_today_week else C["header_dark"])
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border()
        ws.column_dimensions[get_column_letter(col)].width = 3.2

    # Fixed column widths
    for col_letter, w in zip(["A", "B", "C", "D", "E", "F"], [32, 14, 12, 12, 13, 13]):
        ws.column_dimensions[col_letter].width = w

    # Milestone rows
    for mi, m in enumerate(milestones):
        r = 6 + mi
        ws.row_dimensions[r].height = 16
        bg = C["light_gray"] if mi % 2 == 0 else C["white"]

        ps = datetime.strptime(str(m["planned_start"]), "%Y-%m-%d")
        pe = datetime.strptime(str(m["planned_end"]),   "%Y-%m-%d")
        a_start = datetime.strptime(str(m["actual_start"]), "%Y-%m-%d") if m.get("actual_start") else None
        a_end   = datetime.strptime(str(m["actual_end"]),   "%Y-%m-%d") if m.get("actual_end")   else None
        status  = m.get("status", "Not Started")

        fixed_vals = [
            m["name"], m.get("domain", ""), m.get("owner", ""),
            status,
            ps.strftime("%b %d, %Y"), pe.strftime("%b %d, %Y"),
        ]
        for c, val in enumerate(fixed_vals, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = thin_border()
            cell.font = font(size=9)
            cell.fill = fill(bg)
            cell.alignment = Alignment(
                horizontal="left" if c == 1 else "center", vertical="center",
                indent=1 if c == 1 else 0,
            )
            if c == 4:
                status_style(ws, cell, status)

        # Timeline bar cells
        for wi, wk in enumerate(weeks):
            col = FIXED + 1 + wi
            wk_end = wk + timedelta(days=6)
            cell = ws.cell(row=r, column=col, value="")
            cell.border = thin_border()

            in_planned  = wk <= pe and wk_end >= ps
            in_actual   = a_start and a_end   and wk <= a_end   and wk_end >= a_start
            in_actual_p = a_start and not a_end and wk <= today  and wk_end >= a_start

            if in_actual or in_actual_p:
                bar_color = C["gantt_actual"] if status == "Approved" else C["in_progress_bg"]
                cell.fill = fill(bar_color)
            elif in_planned:
                overdue = pe < today and status not in ("Approved",)
                cell.fill = fill(C["behind_bg"] if overdue else C["gantt_planned"])
            else:
                cell.fill = fill(bg)

    # Legend row at bottom
    leg_row = 6 + len(milestones) + 1
    ws.row_dimensions[leg_row].height = 14
    for label, hex_c, col in [
        ("Planned", C["gantt_planned"], 1),
        ("Actual (done)", C["gantt_actual"], 2),
        ("In Progress", C["in_progress_bg"], 3),
        ("Overdue", C["behind_bg"], 4),
        ("Today", C["gantt_today"], 5),
    ]:
        cell = ws.cell(row=leg_row, column=col, value=f"  {label}")
        cell.fill = fill(hex_c)
        cell.font = font(size=8, bold=True,
                         color=C["white"] if hex_c in (C["gantt_planned"], C["gantt_today"], C["behind_fg"]) else "000000")
        cell.border = thin_border()
        cell.alignment = Alignment(horizontal="left", vertical="center")


# ── PDF Export ────────────────────────────────────────────────────────────────
def export_pdf(domain_pcts: dict, overall: float, label: str,
               cfg: dict, output_path: str):
    if not REPORTLAB_AVAILABLE:
        print("[WARN] reportlab not installed — skipping PDF export. "
              "Run: pip install reportlab", file=sys.stderr)
        return

    doc = SimpleDocTemplate(
        output_path,
        pagesize=letter,
        rightMargin=0.6 * inch, leftMargin=0.6 * inch,
        topMargin=0.5 * inch,   bottomMargin=0.5 * inch,
    )
    styles = getSampleStyleSheet()
    story  = []

    # Colour helpers for reportlab
    def _rl_color(hex6: str):
        r = int(hex6[0:2], 16) / 255
        g = int(hex6[2:4], 16) / 255
        b = int(hex6[4:6], 16) / 255
        return rl_colors.Color(r, g, b)

    DARK  = _rl_color(C["header_dark"])
    MID   = _rl_color(C["header_mid"])
    WHITE = rl_colors.white

    # --- Header banner ---
    title_style = ParagraphStyle("title", parent=styles["Title"],
                                 fontSize=16, textColor=WHITE,
                                 backColor=DARK, spaceAfter=2,
                                 alignment=TA_CENTER, leading=20)
    sub_style = ParagraphStyle("sub", parent=styles["Normal"],
                               fontSize=9, textColor=WHITE,
                               backColor=MID, spaceBefore=0, spaceAfter=6,
                               alignment=TA_CENTER)
    story.append(Paragraph("Manufacturing Transfer Readiness Dashboard", title_style))
    story.append(Paragraph(
        "Sending Site → Receiving Site  |  77 SKUs  |  Instruments / Packaging / Medcore",
        sub_style,
    ))

    gen_style = ParagraphStyle("gen", parent=styles["Normal"],
                               fontSize=8, textColor=rl_colors.grey,
                               alignment=TA_CENTER, spaceAfter=8)
    story.append(Paragraph(f"Generated: {datetime.now().strftime('%B %d, %Y  %H:%M')}", gen_style))

    # --- Overall score banner ---
    tl_bg = _rl_color(C[f"{label.lower().replace(' ', '_')}_bg"]
                       if f"{label.lower().replace(' ', '_')}_bg" in C
                       else C["at_risk_bg"])
    tl_fg = _rl_color(C[f"{label.lower().replace(' ', '_')}_fg"]
                       if f"{label.lower().replace(' ', '_')}_fg" in C
                       else C["at_risk_fg"])

    score_data = [[f"Overall Transfer Readiness:  {overall}%", f"STATUS:  {label}"]]
    score_table = Table(score_data, colWidths=[4.5 * inch, 2.5 * inch])
    score_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), tl_bg),
        ("TEXTCOLOR",  (0, 0), (-1, -1), tl_fg),
        ("FONTNAME",   (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE",   (0, 0), (-1, -1), 14),
        ("ALIGN",      (0, 0), (-1, -1), "CENTER"),
        ("VALIGN",     (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUND", (0, 0), (-1, -1), tl_bg),
        ("GRID",       (0, 0), (-1, -1), 0.5, rl_colors.white),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    story.append(score_table)
    story.append(Spacer(1, 10))

    # --- Domain table ---
    domain_key_map  = cfg["domain_key_map"]
    domain_weights  = cfg["domain_weights"]
    status_weight   = cfg["status_weight"]
    domains         = cfg["domains"]

    hdr = ["Domain", "Key Area", "Weight", "Items", "Approved", "% Complete", "Status"]
    rows = [hdr]
    for sheet_name, key in domain_key_map.items():
        pct    = domain_pcts[sheet_name]
        items  = domains[sheet_name]
        approv = sum(1 for _, s in items if s == "Approved")
        tl, _, _ = traffic_light(pct)
        rows.append([sheet_name, key,
                     f"{int(domain_weights[key]*100)}%",
                     str(len(items)), str(approv),
                     f"{pct}%", tl])

    col_widths = [2.3*inch, 1.1*inch, 0.55*inch, 0.5*inch, 0.65*inch, 0.8*inch, 0.8*inch]
    domain_table = Table(rows, colWidths=col_widths, repeatRows=1)

    tbl_style = [
        ("BACKGROUND", (0, 0), (-1, 0), DARK),
        ("TEXTCOLOR",  (0, 0), (-1, 0), WHITE),
        ("FONTNAME",   (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE",   (0, 0), (-1, -1), 8),
        ("ALIGN",      (0, 0), (-1, -1), "CENTER"),
        ("ALIGN",      (0, 1), (0, -1), "LEFT"),
        ("VALIGN",     (0, 0), (-1, -1), "MIDDLE"),
        ("GRID",       (0, 0), (-1, -1), 0.4, rl_colors.lightgrey),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("ROWBACKGROUND", (0, 1), (-1, -1), rl_colors.white),
    ]
    for i, (sheet_name, _) in enumerate(domain_key_map.items(), 1):
        pct = domain_pcts[sheet_name]
        _, bg_hex, fg_hex = traffic_light(pct)
        tbl_style.append(("BACKGROUND", (6, i), (6, i), _rl_color(bg_hex)))
        tbl_style.append(("TEXTCOLOR",  (6, i), (6, i), _rl_color(fg_hex)))
        tbl_style.append(("FONTNAME",   (6, i), (6, i), "Helvetica-Bold"))
        if i % 2 == 0:
            tbl_style.append(("BACKGROUND", (0, i), (5, i), _rl_color(C["light_gray"])))

    domain_table.setStyle(TableStyle(tbl_style))
    story.append(domain_table)
    story.append(Spacer(1, 10))
    story.append(HRFlowable(width="100%", thickness=0.5, color=rl_colors.lightgrey))
    story.append(Spacer(1, 6))

    # --- Summary counts ---
    total  = sum(len(v) for v in domains.values())
    approv = sum(sum(1 for _, s in v if s == "Approved")    for v in domains.values())
    inprog = sum(sum(1 for _, s in v if s == "In Progress") for v in domains.values())
    inrev  = sum(sum(1 for _, s in v if s == "In Review")   for v in domains.values())
    notsrt = sum(sum(1 for _, s in v if s == "Not Started") for v in domains.values())

    summ_style = ParagraphStyle("summ", parent=styles["Normal"], fontSize=8,
                                textColor=_rl_color(C["header_dark"]),
                                backColor=_rl_color(C["header_light"]),
                                spaceAfter=4, spaceBefore=0,
                                leftIndent=6, leading=14)
    story.append(Paragraph(
        f"<b>Total Items:</b> {total}  |  <b>Approved:</b> {approv}  |  "
        f"<b>In Progress:</b> {inprog}  |  <b>In Review:</b> {inrev}  |  "
        f"<b>Not Started:</b> {notsrt}",
        summ_style,
    ))

    footer_style = ParagraphStyle("footer", parent=styles["Normal"],
                                  fontSize=7, textColor=rl_colors.grey,
                                  alignment=TA_CENTER, spaceBefore=8)
    story.append(Paragraph(
        "GMP-Formatted Manufacturing Transfer Dashboard  |  Sending Site → Receiving Site  |"
        "Confidential — For Internal Use Only",
        footer_style,
    ))

    doc.build(story)
    print(f"PDF summary saved  -> {output_path}")


# ── Main ──────────────────────────────────────────────────────────────────────
def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Manufacturing Transfer Readiness Dashboard generator.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python transfer_dashboard.py\n"
            "  python transfer_dashboard.py --statuses overrides.json\n"
            "  python transfer_dashboard.py --config config.yaml --no-pdf\n"
        ),
    )
    p.add_argument("--config",   default="config.yaml",
                   help="Path to YAML config file (default: config.yaml)")
    p.add_argument("--statuses", metavar="JSON_FILE",
                   help="JSON file of status overrides to apply before scoring")
    p.add_argument("--output",   default="transfer_dashboard.xlsx",
                   help="Output Excel filename (default: transfer_dashboard.xlsx)")
    p.add_argument("--no-pdf",   action="store_true",
                   help="Skip PDF export even if reportlab is available")
    return p.parse_args()


def main():
    args = parse_args()

    # 1. Load config
    cfg = load_config(args.config)

    # 2. Apply status overrides from JSON if provided
    if args.statuses:
        cfg["domains"] = apply_status_overrides(cfg["domains"], args.statuses)

    # 3. Build domain sheets
    wb = Workbook()
    domain_pcts: dict = {}

    sheet_weight_map = {
        sheet: (key, cfg["domain_weights"][key])
        for sheet, key in cfg["domain_key_map"].items()
    }

    for sheet_name, (key, weight) in sheet_weight_map.items():
        items = cfg["domains"][sheet_name]
        pct   = build_domain_sheet(wb, sheet_name, items, key, weight, cfg["status_weight"])
        domain_pcts[sheet_name] = pct

    # 4. Executive Summary (returns overall score)
    overall, status_label = build_executive_summary(wb, domain_pcts, cfg)

    # 5. Supporting sheets
    build_open_actions(wb, cfg.get("open_actions", []))
    build_gantt_sheet(wb, cfg.get("milestones", []))
    build_legend(wb, cfg["status_weight"])

    # 6. Change Log
    log = read_change_log()
    log = append_change_log(log, overall, status_label, args.config)
    build_change_log_sheet(wb, log)

    # 7. Sheet ordering
    sheet_order = (
        ["Executive Summary"]
        + list(sheet_weight_map.keys())
        + ["Open Actions", "Timeline (Gantt)", "Change Log", "Legend & Guide"]
    )
    ordered_sheets = [wb[n] for n in sheet_order if n in wb.sheetnames]
    remaining = [ws for ws in wb.worksheets if ws not in ordered_sheets]
    wb._sheets = ordered_sheets + remaining

    # 8. Save Excel
    wb.save(args.output)
    print(f"Dashboard saved    -> {args.output}")
    print(f"Overall readiness  -> {overall}%  ({status_label})")
    print(f"Sheets             -> {wb.sheetnames}")

    # 9. PDF export
    if not args.no_pdf:
        pdf_path = Path(args.output).with_suffix(".pdf")
        export_pdf(domain_pcts, overall, status_label, cfg, str(pdf_path))
    else:
        print("[INFO] PDF export skipped (--no-pdf).")


if __name__ == "__main__":
    main()
