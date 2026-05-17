"""
Manufacturing Transfer Readiness Dashboard — Streamlit Web UI
Sending Site → Receiving Site | 77 SKUs

Launch:
    streamlit run app.py
    streamlit run app.py -- --config custom_config.yaml
"""

import json
from datetime import datetime
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import yaml

# ── Shared logic (mirrors transfer_dashboard.py) ──────────────────────────────
STATUS_WEIGHT_DEFAULT = {
    "Approved": 1.0, "In Review": 0.7, "In Progress": 0.4,
    "Not Started": 0.0, "Blocked": 0.0,
}

STATUS_COLORS = {
    "Approved":    {"bg": "#C6EFCE", "fg": "#276221"},
    "In Review":   {"bg": "#FFEB9C", "fg": "#9C5700"},
    "In Progress": {"bg": "#BDD7EE", "fg": "#1F497D"},
    "Not Started": {"bg": "#F2F2F2", "fg": "#595959"},
    "Blocked":     {"bg": "#FFC7CE", "fg": "#9C0006"},
}

TL_COLORS = {
    "ON TRACK": {"bg": "#C6EFCE", "fg": "#276221"},
    "AT RISK":  {"bg": "#FFEB9C", "fg": "#9C5700"},
    "BEHIND":   {"bg": "#FFC7CE", "fg": "#9C0006"},
}

BRAND_DARK = "#1F3864"
BRAND_MID  = "#2E75B6"


def load_config(path: str) -> dict:
    cfg_path = Path(path)
    if not cfg_path.exists():
        st.error(f"Config file '{path}' not found.")
        st.stop()
    with open(cfg_path, encoding="utf-8") as fh:
        cfg = yaml.safe_load(fh)
    for sheet_name, items in cfg.get("domains", {}).items():
        cfg["domains"][sheet_name] = [(d["deliverable"], d["status"]) for d in items]
    return cfg


def calc_domain_pct(items: list, status_weight: dict) -> float:
    if not items:
        return 0.0
    return round(sum(status_weight.get(s, 0) for _, s in items) / len(items) * 100, 1)


def traffic_light(pct: float) -> tuple[str, str, str]:
    if pct >= 80:
        return "ON TRACK", TL_COLORS["ON TRACK"]["bg"], TL_COLORS["ON TRACK"]["fg"]
    elif pct >= 50:
        return "AT RISK",  TL_COLORS["AT RISK"]["bg"],  TL_COLORS["AT RISK"]["fg"]
    return "BEHIND", TL_COLORS["BEHIND"]["bg"], TL_COLORS["BEHIND"]["fg"]


def read_change_log(log_file: str = "change_log.json") -> list:
    p = Path(log_file)
    if not p.exists():
        return []
    with open(p, encoding="utf-8") as fh:
        return json.load(fh)


# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Transfer Readiness Dashboard",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown(f"""
    <div style='background:{BRAND_DARK};padding:14px 10px;border-radius:6px;margin-bottom:12px;'>
        <span style='color:white;font-size:15px;font-weight:700;'>🏭 Transfer Dashboard</span><br>
        <span style='color:#D6E4F0;font-size:11px;'>Sending Site → Receiving Site | 77 SKUs</span>
    </div>
    """, unsafe_allow_html=True)

    config_path = st.text_input("Config file", value="config.yaml")
    cfg = load_config(config_path)

    st.markdown("---")
    st.subheader("Status Overrides")
    st.caption("Override individual deliverable statuses without editing config.yaml.")

    domain_key_map = cfg["domain_key_map"]
    domains        = cfg["domains"]
    status_weight  = cfg.get("status_weight", STATUS_WEIGHT_DEFAULT)
    domain_weights = cfg["domain_weights"]

    with st.expander("Apply override"):
        sel_sheet = st.selectbox("Domain sheet", list(domains.keys()), key="ov_sheet")
        deliverables = [d for d, _ in domains[sel_sheet]]
        sel_deliv = st.selectbox("Deliverable", deliverables, key="ov_deliv")
        new_status = st.selectbox("New status", list(STATUS_WEIGHT_DEFAULT.keys()), key="ov_status")
        if st.button("Apply", key="apply_override"):
            updated = []
            for d, s in domains[sel_sheet]:
                updated.append((d, new_status if d == sel_deliv else s))
            cfg["domains"][sel_sheet] = updated
            st.success(f"'{sel_deliv}' → {new_status}")
            st.rerun()

    st.markdown("---")
    page = st.radio("View", ["Executive Summary", "Domain Details",
                              "Open Actions", "Gantt Timeline", "Change History"])

# ── Compute scores ────────────────────────────────────────────────────────────
domain_pcts = {
    sheet: calc_domain_pct(domains[sheet], status_weight)
    for sheet in domains
}

overall = round(sum(
    domain_pcts[k] * domain_weights[v]
    for k, v in domain_key_map.items()
), 1)
ov_label, ov_bg, ov_fg = traffic_light(overall)

# ── Header ────────────────────────────────────────────────────────────────────
st.markdown(f"""
<div style='background:{BRAND_DARK};padding:18px 24px;border-radius:8px;margin-bottom:4px;'>
    <h2 style='color:white;margin:0;font-size:22px;'>
        Manufacturing Transfer Readiness Dashboard
    </h2>
    <p style='color:#D6E4F0;margin:4px 0 0;font-size:13px;'>
        Sending Site → Receiving Site &nbsp;|&nbsp; 77 SKUs &nbsp;|&nbsp;
        Instruments / Packaging / Medcore &nbsp;|&nbsp;
        Generated: {datetime.now().strftime("%b %d, %Y  %H:%M")}
    </p>
</div>
""", unsafe_allow_html=True)

# ── KPI row ───────────────────────────────────────────────────────────────────
total_items = sum(len(v) for v in domains.values())
n_approved  = sum(sum(1 for _, s in v if s == "Approved")    for v in domains.values())
n_inprog    = sum(sum(1 for _, s in v if s == "In Progress") for v in domains.values())
n_notsrt    = sum(sum(1 for _, s in v if s == "Not Started") for v in domains.values())
n_blocked   = sum(sum(1 for _, s in v if s == "Blocked")     for v in domains.values())

k1, k2, k3, k4, k5 = st.columns(5)
for col, label, value, bg in [
    (k1, "Overall Readiness", f"{overall}%",   ov_bg),
    (k2, "Status",            ov_label,         ov_bg),
    (k3, "Approved",          f"{n_approved}/{total_items}", "#C6EFCE"),
    (k4, "In Progress",       str(n_inprog),    "#BDD7EE"),
    (k5, "Not Started",       str(n_notsrt),    "#F2F2F2"),
]:
    col.markdown(f"""
    <div style='background:{bg};border-radius:8px;padding:14px 10px;text-align:center;
                border:1px solid #ddd;'>
        <div style='font-size:11px;color:#595959;font-weight:600;
                    text-transform:uppercase;letter-spacing:0.5px;'>{label}</div>
        <div style='font-size:24px;font-weight:800;color:{BRAND_DARK};margin-top:4px;'>
            {value}
        </div>
    </div>
    """, unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)

# ═════════════════════════════════════════════════════════════════════════════
# PAGE: Executive Summary
# ═════════════════════════════════════════════════════════════════════════════
if page == "Executive Summary":
    st.subheader("Domain Completion Overview")

    # Build summary dataframe
    rows = []
    for sheet_name, key in domain_key_map.items():
        pct   = domain_pcts[sheet_name]
        items = domains[sheet_name]
        approv = sum(1 for _, s in items if s == "Approved")
        tl, bg, fg = traffic_light(pct)
        rows.append({
            "Domain Sheet":  sheet_name,
            "Key Area":      key,
            "Weight":        f"{int(domain_weights[key]*100)}%",
            "Items":         len(items),
            "Approved":      approv,
            "% Complete":    pct,
            "Status":        tl,
        })
    df = pd.DataFrame(rows)

    # Bar chart
    fig = px.bar(
        df, x="Key Area", y="% Complete",
        color="Status",
        color_discrete_map={
            "ON TRACK": "#70AD47",
            "AT RISK":  "#FFC000",
            "BEHIND":   "#FF0000",
        },
        text="% Complete",
        title="Transfer Readiness by Domain",
        height=360,
    )
    fig.update_traces(texttemplate="%{text}%", textposition="outside")
    fig.update_layout(
        plot_bgcolor="white", paper_bgcolor="white",
        font_family="Arial", title_font_size=14,
        xaxis_title="", yaxis_title="% Complete",
        yaxis_range=[0, 110],
        legend_title="Traffic Light",
        showlegend=True,
    )
    fig.add_hline(y=80, line_dash="dash", line_color="#276221",
                  annotation_text="ON TRACK threshold (80%)", annotation_position="top right")
    fig.add_hline(y=50, line_dash="dash", line_color="#9C5700",
                  annotation_text="AT RISK threshold (50%)", annotation_position="top right")
    st.plotly_chart(fig, use_container_width=True)

    # Domain table
    st.dataframe(
        df.style
          .apply(lambda col: [
              f"background-color:{TL_COLORS.get(v, {}).get('bg','')};color:{TL_COLORS.get(v,{}).get('fg','')};font-weight:bold"
              if col.name == "Status" else ""
              for v in col
          ], axis=0)
          .format({"% Complete": "{:.1f}%"}),
        use_container_width=True,
        hide_index=True,
    )

    # Donut — items by status
    status_counts = {"Approved": 0, "In Review": 0, "In Progress": 0,
                     "Not Started": 0, "Blocked": 0}
    for items in domains.values():
        for _, s in items:
            status_counts[s] = status_counts.get(s, 0) + 1

    donut_df = pd.DataFrame({
        "Status": list(status_counts.keys()),
        "Count":  list(status_counts.values()),
    })
    fig_d = px.pie(donut_df, names="Status", values="Count", hole=0.5,
                   color="Status",
                   color_discrete_map={
                       "Approved":    "#C6EFCE",
                       "In Review":   "#FFEB9C",
                       "In Progress": "#BDD7EE",
                       "Not Started": "#F2F2F2",
                       "Blocked":     "#FFC7CE",
                   },
                   title="Items by Status")
    fig_d.update_layout(height=320, font_family="Arial")
    st.plotly_chart(fig_d, use_container_width=True)

# ═════════════════════════════════════════════════════════════════════════════
# PAGE: Domain Details
# ═════════════════════════════════════════════════════════════════════════════
elif page == "Domain Details":
    st.subheader("Domain Drill-Down")
    selected = st.selectbox("Select domain", list(domains.keys()))
    items = domains[selected]
    key   = domain_key_map[selected]
    pct   = domain_pcts[selected]
    tl, tl_bg, tl_fg = traffic_light(pct)

    c1, c2, c3 = st.columns(3)
    c1.metric("Domain Weight",  f"{int(domain_weights[key]*100)}%")
    c2.metric("% Complete",     f"{pct}%")
    c3.metric("Traffic Light",  tl)

    df_d = pd.DataFrame(
        [{"#": i+1, "Deliverable": d, "Status": s,
          "Weight": f"{int(status_weight.get(s,0)*100)}%"}
         for i, (d, s) in enumerate(items)]
    )

    def _color_status(val):
        info = STATUS_COLORS.get(val, {})
        return f"background-color:{info.get('bg','')};color:{info.get('fg','')};font-weight:bold"

    st.dataframe(
        df_d.style.applymap(_color_status, subset=["Status"]),
        use_container_width=True,
        hide_index=True,
    )

    # Mini bar for this domain
    status_order = ["Approved", "In Review", "In Progress", "Not Started", "Blocked"]
    status_cnt = {s: sum(1 for _, st in items if st == s) for s in status_order}
    fig_m = px.bar(
        x=list(status_cnt.keys()), y=list(status_cnt.values()),
        color=list(status_cnt.keys()),
        color_discrete_map={s: STATUS_COLORS[s]["bg"] for s in STATUS_COLORS},
        title=f"{selected} — Items by Status",
        labels={"x": "Status", "y": "Count"},
        height=280,
    )
    fig_m.update_layout(showlegend=False, font_family="Arial",
                        plot_bgcolor="white", paper_bgcolor="white")
    st.plotly_chart(fig_m, use_container_width=True)

# ═════════════════════════════════════════════════════════════════════════════
# PAGE: Open Actions
# ═════════════════════════════════════════════════════════════════════════════
elif page == "Open Actions":
    st.subheader("Open Actions Register")
    actions = cfg.get("open_actions", [])
    if not actions:
        st.info("No open actions defined in config.yaml.")
    else:
        today = datetime.today()
        rows = []
        for a in actions:
            due = datetime.strptime(str(a["due"]), "%Y-%m-%d")
            days = (due - today).days
            rows.append({
                "Action Item":     a["action"],
                "Owner":           a["owner"],
                "Due Date":        due.strftime("%b %d, %Y"),
                "Days Remaining":  days,
                "Status":          a["status"],
                "Urgency":         "OVERDUE" if days < 0 else ("< 14 days" if days < 14 else "On Schedule"),
            })
        df_a = pd.DataFrame(rows)

        def _color_urgency(val):
            if val == "OVERDUE":
                return "background-color:#FFC7CE;color:#9C0006;font-weight:bold"
            if val == "< 14 days":
                return "background-color:#FFEB9C;color:#9C5700;font-weight:bold"
            return "background-color:#C6EFCE;color:#276221;"

        def _color_days(val):
            if val < 0:
                return "color:#9C0006;font-weight:bold"
            if val < 14:
                return "color:#9C5700;font-weight:bold"
            return "color:#276221;"

        styled = (
            df_a.style
                .applymap(_color_urgency, subset=["Urgency"])
                .applymap(lambda v: STATUS_COLORS.get(v, {}) and
                          f"background-color:{STATUS_COLORS.get(v,{}).get('bg','')};color:{STATUS_COLORS.get(v,{}).get('fg','')};font-weight:bold",
                          subset=["Status"])
                .applymap(_color_days, subset=["Days Remaining"])
        )
        st.dataframe(styled, use_container_width=True, hide_index=True)

        overdue = sum(1 for r in rows if r["Days Remaining"] < 0)
        urgent  = sum(1 for r in rows if 0 <= r["Days Remaining"] < 14)
        if overdue:
            st.error(f"{overdue} action(s) are overdue.")
        if urgent:
            st.warning(f"{urgent} action(s) due within 14 days.")

# ═════════════════════════════════════════════════════════════════════════════
# PAGE: Gantt Timeline
# ═════════════════════════════════════════════════════════════════════════════
elif page == "Gantt Timeline":
    st.subheader("Project Timeline — Planned vs Actual")
    milestones = cfg.get("milestones", [])
    if not milestones:
        st.info("No milestones defined in config.yaml.")
    else:
        gantt_rows = []
        for m in milestones:
            ps = str(m["planned_start"])
            pe = str(m["planned_end"])
            gantt_rows.append({
                "Task":   m["name"],
                "Start":  ps,
                "Finish": pe,
                "Type":   "Planned",
                "Domain": m.get("domain", ""),
                "Owner":  m.get("owner", ""),
                "Status": m.get("status", ""),
            })
            if m.get("actual_start"):
                a_end = str(m["actual_end"]) if m.get("actual_end") else datetime.today().strftime("%Y-%m-%d")
                gantt_rows.append({
                    "Task":   m["name"],
                    "Start":  str(m["actual_start"]),
                    "Finish": a_end,
                    "Type":   "Actual",
                    "Domain": m.get("domain", ""),
                    "Owner":  m.get("owner", ""),
                    "Status": m.get("status", ""),
                })

        df_g = pd.DataFrame(gantt_rows)
        df_g["Start"]  = pd.to_datetime(df_g["Start"])
        df_g["Finish"] = pd.to_datetime(df_g["Finish"])

        fig_g = px.timeline(
            df_g, x_start="Start", x_end="Finish", y="Task",
            color="Type",
            color_discrete_map={"Planned": BRAND_MID, "Actual": "#70AD47"},
            hover_data=["Domain", "Owner", "Status"],
            title="Transfer Project Milestones",
            height=520,
        )
        fig_g.add_vline(
            x=datetime.today().timestamp() * 1000,
            line_dash="dash", line_color="orange", line_width=2,
            annotation_text="Today", annotation_position="top",
        )
        fig_g.update_yaxes(autorange="reversed")
        fig_g.update_layout(
            font_family="Arial", plot_bgcolor="white", paper_bgcolor="white",
            legend_title="Bar Type", xaxis_title="",
        )
        st.plotly_chart(fig_g, use_container_width=True)

        # Milestone status table
        ms_rows = [{
            "Milestone":     m["name"],
            "Domain":        m.get("domain", ""),
            "Owner":         m.get("owner", ""),
            "Planned End":   m["planned_end"],
            "Actual End":    m.get("actual_end") or "—",
            "Status":        m.get("status", ""),
        } for m in milestones]
        df_ms = pd.DataFrame(ms_rows)
        st.dataframe(
            df_ms.style.applymap(
                lambda v: STATUS_COLORS.get(v, {}) and
                    f"background-color:{STATUS_COLORS.get(v,{}).get('bg','')};color:{STATUS_COLORS.get(v,{}).get('fg','')};font-weight:bold",
                subset=["Status"]
            ),
            use_container_width=True, hide_index=True,
        )

# ═════════════════════════════════════════════════════════════════════════════
# PAGE: Change History
# ═════════════════════════════════════════════════════════════════════════════
elif page == "Change History":
    st.subheader("Change Log — Run History")
    log = read_change_log()
    if not log:
        st.info("No run history yet. Generate the Excel dashboard first:\n\n"
                "```\npython transfer_dashboard.py\n```")
    else:
        df_log = pd.DataFrame(log)
        df_log["timestamp"] = pd.to_datetime(df_log["timestamp"])
        df_log = df_log.sort_values("timestamp")

        # Line chart of readiness over time
        fig_l = px.line(
            df_log, x="timestamp", y="overall_pct",
            markers=True,
            title="Overall Readiness Score Over Time",
            labels={"timestamp": "Run Date", "overall_pct": "Overall %"},
            height=320,
            color_discrete_sequence=[BRAND_MID],
        )
        fig_l.add_hline(y=80, line_dash="dash", line_color="#276221",
                        annotation_text="ON TRACK (80%)")
        fig_l.add_hline(y=50, line_dash="dash", line_color="#9C5700",
                        annotation_text="AT RISK (50%)")
        fig_l.update_layout(font_family="Arial", plot_bgcolor="white", paper_bgcolor="white")
        st.plotly_chart(fig_l, use_container_width=True)

        # Table (most recent first)
        df_display = df_log[::-1].copy()
        df_display["timestamp"] = df_display["timestamp"].dt.strftime("%Y-%m-%d  %H:%M:%S")
        df_display.columns = ["Timestamp", "Overall %", "Status", "Config"]

        def _color_status_log(val):
            info = TL_COLORS.get(val, {})
            if info:
                return f"background-color:{info['bg']};color:{info['fg']};font-weight:bold"
            return ""

        st.dataframe(
            df_display.style.applymap(_color_status_log, subset=["Status"]),
            use_container_width=True, hide_index=True,
        )

# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown(
    f"<p style='text-align:center;font-size:11px;color:#999;'>"
    f"GMP Manufacturing Transfer Dashboard &nbsp;|&nbsp; "
    f"Sending Site → Receiving Site &nbsp;|&nbsp;"
    f"Built with Python · openpyxl · reportlab · Streamlit &nbsp;|&nbsp; "
    f"<a href='https://github.com/LSaiko/transfer-readiness-dashboard' "
    f"style='color:{BRAND_MID};'>GitHub</a>"
    f"</p>",
    unsafe_allow_html=True,
)
