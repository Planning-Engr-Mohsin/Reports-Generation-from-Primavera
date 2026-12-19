"""P6 Progress Reporter - Streamlit app. XER (update + baseline) + client PPT template -> filled report."""
from __future__ import annotations

import hashlib
import os

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import ai_report as ai
import ppt_filler as pf
import xer_engine as xe

st.set_page_config(page_title="P6 Progress Reporter", page_icon="\U0001F4C8", layout="wide")

NAVY, STEEL, ORANGE = "#0F2A43", "#1F4E79", "#E8590C"
GOOD, WARN, BAD = "#0E7C4A", "#B45309", "#B42318"

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600&display=swap');
html, body, [class*="css"] {{ font-family: 'IBM Plex Sans', 'Segoe UI', sans-serif; }}
.block-container {{ padding-top: 1.2rem; max-width: 1300px; }}
.hdr {{ background:{NAVY}; color:#fff; padding:20px 26px; border-radius:6px; margin-bottom:18px;
        display:flex; justify-content:space-between; align-items:flex-end; flex-wrap:wrap; gap:12px; }}
.hdr h1 {{ color:#fff; font-size:1.7rem; margin:0; padding:0; font-weight:600; }}
.hdr p {{ color:#C9D6E3; margin:4px 0 0 0; font-size:.95rem; }}
.hdr .dd {{ text-align:right; color:#C9D6E3; font-size:.85rem; }}
.hdr .dd b {{ display:block; color:#FFB27A; font-size:1.5rem; font-weight:600; }}
.kpi {{ background:#fff; border:1px solid #D5DDE6; border-left:6px solid var(--c); border-radius:4px; padding:12px 16px; }}
.kpi .l {{ color:#475569; font-size:.82rem; }}
.kpi .v {{ color:#142033; font-size:1.8rem; font-weight:600; line-height:1.2; }}
.kpi .s {{ color:var(--c); font-size:.82rem; font-weight:500; }}
.step {{ font-weight:600; color:{NAVY}; font-size:1.05rem; margin-bottom:2px; }}
</style>""", unsafe_allow_html=True)

ss = st.session_state
ss.setdefault("ctx", {"title": "", "background": "", "issues": "", "focus": ""})
ss.setdefault("filled", None)
for k in ("narr_summary", "narr_delays", "narr_recs"):
    ss.setdefault(k, "")


def kpi(label, value, sub="", color=STEEL):
    st.markdown(f'<div class="kpi" style="--c:{color}"><div class="l">{label}</div>'
                f'<div class="v">{value}</div><div class="s">{sub}</div></div>', unsafe_allow_html=True)


def tone(v):
    if pd.isna(v):
        return STEEL, "no data"
    return (GOOD, "on / ahead of plan") if v >= 1 else (WARN, "slightly behind") if v >= 0.9 else (BAD, "behind plan")


def secret_key() -> str:
    try:
        return st.secrets["GROQ_API_KEY"]
    except Exception:
        return os.environ.get("GROQ_API_KEY", "")


@st.cache_data(show_spinner="Reading XER file...")
def load_tables(raw: bytes):
    return xe.parse_xer(raw)


@st.dialog("Project context for the report", width="large")
def context_dialog():
    c = ss.ctx
    st.caption("This text is given to the AI as context. It is never used to create numbers - those always come from the XER.")
    title = st.text_input("Report / project title", c["title"])
    bg = st.text_area("Project background", c["background"], height=110,
                      placeholder="Scope, client, contract, location, key milestones...")
    iss = st.text_area("Known issues and reasons for delay", c["issues"], height=110,
                       placeholder="e.g. Late IFC drawings for Package 2, access restrictions, material delivery...")
    foc = st.text_area("Specific data or points the report must cover", c["focus"], height=90,
                       placeholder="e.g. Highlight critical activities, explain SPI drop vs last week...")
    if st.button("Save context", type="primary"):
        ss.ctx = dict(title=title, background=bg, issues=iss, focus=foc)
        st.rerun()


def ctx_text() -> str:
    c = ss.ctx
    parts = [("Title", c["title"]), ("Background", c["background"]),
             ("Known issues / reasons for delay", c["issues"]), ("Points to cover", c["focus"])]
    return "\n".join(f"{a}: {b}" for a, b in parts if b.strip())


# ------------------------------------------------------------------ sidebar
with st.sidebar:
    st.header("Settings")
    api_key = secret_key() or st.text_input("Groq API key", type="password", help="Free key from console.groq.com. "
                                            "On Streamlit Cloud, store it as GROQ_API_KEY in Secrets.")
    model_label = st.selectbox("Groq model (free tier)", list(ai.MODELS))
    st.divider()
    sign_label = st.radio("Variance sign", ["Positive = delay", "P6 style (negative = delay)"])
    sign = 1 if sign_label.startswith("Positive") else -1
    date_fmt = st.selectbox("Date format in report", ["%d-%b-%y", "%d-%b-%Y", "%d/%m/%Y", "%Y-%m-%d"])
    overwrite = st.checkbox("Overwrite cells that already hold values", False)
    dd_on = st.checkbox("Override data date", False)
    dd_val = st.date_input("Data date", pd.Timestamp.today()) if dd_on else None
    with st.expander("Custom column names"):
        extra_alias = st.text_area("One per line: header text = metric", height=100,
                                   placeholder="Rev. Finish = finish\nBL Var = finish_var",
                                   help="Metrics: " + ", ".join(xe.METRICS))
xe.set_date_format(date_fmt)

# ------------------------------------------------------------------ header + uploads
an = ss.get("an")
dd_html = (f'<div class="dd">Data date<b>{an.data_date:%d %b %Y}</b></div>' if an is not None else "")
st.markdown(f'<div class="hdr"><div><h1>P6 Progress Reporter</h1><p>Weekly XER update to client PowerPoint, '
            f'without retyping.</p></div>{dd_html}</div>', unsafe_allow_html=True)

c1, c2 = st.columns(2, gap="large")
with c1:
    st.markdown('<div class="step">1. Upload schedule files (XER)</div>', unsafe_allow_html=True)
    upd_file = st.file_uploader("Updated schedule (.xer)", type=["xer"], key="upd")
    bl_file = st.file_uploader("Baseline schedule (.xer)", type=["xer"], key="bl")
with c2:
    st.markdown('<div class="step">2. Upload report template (PPTX)</div>', unsafe_allow_html=True)
    ppt_file = st.file_uploader("Client PowerPoint template (.pptx)", type=["pptx"], key="ppt")
    st.markdown('<div class="step" style="margin-top:14px">3. Project context</div>', unsafe_allow_html=True)
    saved = any(v.strip() for v in ss.ctx.values())
    if st.button("Edit project context" + (" (saved)" if saved else ""), use_container_width=True):
        context_dialog()

if not upd_file:
    st.info("Upload the updated XER to begin. Add the baseline XER for planned values, SPI and variances, "
            "and the PPT template when you are ready to generate the report.")
    st.stop()

# ------------------------------------------------------------------ analysis
try:
    upd_raw = upd_file.getvalue()
    upd_t = load_tables(upd_raw)
    pr = xe.list_projects(upd_t)
    upd_pid = pr["proj_id"].iloc[0]
    if len(pr) > 1:
        upd_pid = pr.set_index("label").loc[st.selectbox("Project in the updated XER", pr["label"]), "proj_id"]
    bl_t, bl_pid, bl_raw = None, None, b""
    if bl_file:
        bl_raw = bl_file.getvalue()
        bl_t = load_tables(bl_raw)
        bp = xe.list_projects(bl_t)
        bl_pid = bp["proj_id"].iloc[0]
        if len(bp) > 1:
            bl_pid = bp.set_index("label").loc[st.selectbox("Project in the baseline XER", bp["label"]), "proj_id"]
    sig = (hashlib.md5(upd_raw).hexdigest(), upd_pid, hashlib.md5(bl_raw).hexdigest(), bl_pid, str(dd_val), sign)
    if ss.get("sig") != sig:
        with st.spinner("Analysing schedule..."):
            ss.an = xe.analyse(upd_t, upd_pid, bl_t, bl_pid, dd_val, sign)
        ss.sig, ss.filled = sig, None
        st.rerun()
    an = ss.an
except Exception as e:
    st.error(f"Could not analyse the files: {e}")
    st.stop()

K = an.kpis
for w in an.warnings:
    st.warning(w)

tab_dash, tab_wbs, tab_act, tab_ppt, tab_ai = st.tabs(["Dashboard", "WBS explorer", "Activities", "PPT report", "AI narrative"])

# ------------------------------------------------------------------ dashboard
with tab_dash:
    st.subheader(f"{ss.ctx['title'] or an.project_name} - status at {an.data_date:%d %b %Y}")
    a, b, c, d, e = st.columns(5)
    with a:
        col, sub = tone(K["spi"]); kpi("SPI (schedule)", xe.fmt_metric("spi", K["spi"]), sub, col)
    with b:
        col, sub = tone(K["cpi"]); kpi("CPI (cost)", xe.fmt_metric("cpi", K["cpi"]), sub, col)
    with c:
        kpi("Planned progress", xe.fmt_metric("planned_pct", K["planned_pct"]), "baseline, cost-weighted", STEEL)
    with d:
        gap = K["actual_pct"] - K["planned_pct"] if pd.notna(K["actual_pct"]) and pd.notna(K["planned_pct"]) else np.nan
        kpi("Actual progress", xe.fmt_metric("progress_pct", K["actual_pct"]),
            "" if pd.isna(gap) else f"{gap:+.1f} pts vs plan", GOOD if gap >= 0 else BAD if pd.notna(gap) else STEEL)
    with e:
        dl = K["delay_days"]
        kpi("Forecast finish", xe.fmt_metric("finish", K["finish"]),
            "N/A" if pd.isna(dl) else f"{int(dl)} days {'late' if dl > 0 else 'early / on time'} vs baseline",
            BAD if pd.notna(dl) and dl > 0 else GOOD)

    cv = an.curves
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=cv["week_ending"], y=cv["planned_pct"], name="Baseline S-curve",
                             line=dict(color=STEEL, width=3)))
    fig.add_trace(go.Scatter(x=cv["week_ending"], y=cv["earned_pct"], name="Actual S-curve (earned)", mode="lines+markers",
                             line=dict(color=ORANGE, width=3), marker=dict(size=5)))
    fig.add_trace(go.Scatter(x=cv["week_ending"], y=cv["cost_pct"], name="Actual cost",
                             line=dict(color="#64748B", width=2, dash="dot")))
    ddx = an.data_date.normalize().to_pydatetime()
    fig.add_shape(type="line", x0=ddx, x1=ddx, y0=0, y1=1, xref="x", yref="paper", line=dict(color=NAVY, width=1.5, dash="dash"))
    fig.add_annotation(x=ddx, y=1, yref="paper", text="Data date", showarrow=False, yanchor="bottom", font=dict(color=NAVY))
    fig.update_layout(template="plotly_white", height=470, hovermode="x unified", margin=dict(t=30, b=10),
                      yaxis=dict(title="Cumulative % of baseline budget", range=[0, 105], ticksuffix="%"),
                      legend=dict(orientation="h", y=-0.12))
    st.plotly_chart(fig, use_container_width=True)
    st.caption("Weekly, cost-based. Baseline = baseline cost spread over each activity's planned dates. Actual = earned value "
               "(budget x physical/performance %) spread from each activity's actual start to the data date.")

    m1, m2 = st.columns([1, 1], gap="large")
    with m1:
        st.markdown("**Earned value summary**")
        st.dataframe(pd.DataFrame({"Measure": ["Budget at completion (current)", "Planned value (PV)", "Earned value (EV)",
                                               "Actual cost (AC)", "Schedule variance (EV - PV)", "Cost variance (EV - AC)",
                                               "Estimate at completion (BAC / CPI)"],
                                   "Value": [xe.fmt_metric("bac", K[x]) for x in ("bac_cur", "pv", "ev", "ac", "sv", "cv", "eac")]}),
                     hide_index=True, use_container_width=True)
    with m2:
        st.markdown("**Most delayed WBS (levels 1-3)**")
        w = an.wbs[(an.wbs["level"] <= 3) & (an.wbs["delay_days"] > 0)].sort_values("delay_days", ascending=False).head(8)
        if w.empty:
            st.success("No WBS element is forecast to finish after its baseline.")
        else:
            bar = go.Figure(go.Bar(x=w["delay_days"][::-1], y=(w["code"] + "  " + w["name"].str[:28])[::-1], orientation="h",
                                   marker_color=BAD))
            bar.update_layout(template="plotly_white", height=300, margin=dict(t=5, b=5, l=5), xaxis_title="Days late")
            st.plotly_chart(bar, use_container_width=True)

# ------------------------------------------------------------------ WBS explorer
with tab_wbs:
    wv = an.wbs.reset_index()
    f1, f2 = st.columns([1, 2])
    lvl = f1.slider("Show WBS levels up to", 1, int(max(1, wv["level"].max())), min(3, int(max(1, wv["level"].max()))))
    q = f2.text_input("Search WBS code or name")
    wv = wv[wv["level"] <= lvl]
    if q:
        wv = wv[wv["code"].str.contains(q, case=False) | wv["name"].str.contains(q, case=False)]
    dcols = ["code", "name", "start", "finish", "bl_start", "bl_finish", "finish_var", "late_finish_var",
             "planned_pct", "progress_pct", "spi", "cpi", "n_acts", "n_delayed"]
    st.dataframe(wv[dcols], hide_index=True, use_container_width=True, height=520, column_config={
        "code": "WBS code", "name": "Name", "start": st.column_config.DateColumn("Start", format="DD-MMM-YY"),
        "finish": st.column_config.DateColumn("Finish", format="DD-MMM-YY"),
        "bl_start": st.column_config.DateColumn("BL start", format="DD-MMM-YY"),
        "bl_finish": st.column_config.DateColumn("BL finish", format="DD-MMM-YY"),
        "finish_var": st.column_config.NumberColumn("Finish var (d)", format="%d"),
        "late_finish_var": st.column_config.NumberColumn("Late finish var (d)", format="%d"),
        "planned_pct": st.column_config.ProgressColumn("Planned %", min_value=0, max_value=100, format="%.1f%%"),
        "progress_pct": st.column_config.ProgressColumn("Physical %", min_value=0, max_value=100, format="%.1f%%"),
        "spi": st.column_config.NumberColumn("SPI", format="%.2f"), "cpi": st.column_config.NumberColumn("CPI", format="%.2f"),
        "n_acts": "Activities", "n_delayed": "Late"})
    st.caption(f"Variance sign: {'positive = delay' if sign == 1 else 'negative = delay'}. "
               "WBS planned/physical % are cost-weighted roll-ups of their activities.")

# ------------------------------------------------------------------ activities
with tab_act:
    tv = an.tasks
    g1, g2, g3 = st.columns([1, 1, 2])
    stt = g1.multiselect("Status", ["Not Started", "In Progress", "Completed"], default=["In Progress", "Not Started"])
    late = g2.checkbox("Only late activities", False)
    q2 = g3.text_input("Search activity ID, name or WBS")
    tv = tv[tv["status"].isin(stt)] if stt else tv
    if late:
        tv = tv[tv["delay_days"] > 0]
    if q2:
        tv = tv[tv["code"].str.contains(q2, case=False) | tv["name"].str.contains(q2, case=False)
                | tv["wbs_code"].fillna("").str.contains(q2, case=False)]
    st.dataframe(tv[["code", "name", "wbs_code", "status", "start", "finish", "bl_start", "bl_finish", "finish_var",
                     "late_finish_var", "float_days", "planned_pct", "progress_pct"]],
                 hide_index=True, use_container_width=True, height=520, column_config={
        "code": "Activity ID", "name": "Activity name", "wbs_code": "WBS", "status": "Status",
        "start": st.column_config.DateColumn("Start", format="DD-MMM-YY"),
        "finish": st.column_config.DateColumn("Finish", format="DD-MMM-YY"),
        "bl_start": st.column_config.DateColumn("BL start", format="DD-MMM-YY"),
        "bl_finish": st.column_config.DateColumn("BL finish", format="DD-MMM-YY"),
        "finish_var": st.column_config.NumberColumn("Finish var (d)", format="%d"),
        "late_finish_var": st.column_config.NumberColumn("Late finish var (d)", format="%d"),
        "float_days": st.column_config.NumberColumn("Float (d)", format="%d"),
        "planned_pct": st.column_config.ProgressColumn("Planned %", min_value=0, max_value=100, format="%.1f%%"),
        "progress_pct": st.column_config.ProgressColumn("Physical %", min_value=0, max_value=100, format="%.1f%%")})


def template_codes(pptx_bytes) -> list[str]:
    _, lg = pf.fill_presentation(pptx_bytes, an, None, False, extra_alias)
    return [e["code"] for e in lg if e.get("code")]


# ------------------------------------------------------------------ AI narrative
with tab_ai:
    st.markdown("The AI writes commentary **only from the computed figures and your project context**. "
                "Every figure it writes is re-checked against the XER data, and you can edit the text before it goes in the PPT.")
    if st.button("Generate narrative with Groq", type="primary"):
        if not api_key:
            st.error("Add your free Groq API key in the sidebar (or as GROQ_API_KEY in Streamlit secrets).")
        else:
            try:
                with st.spinner("Writing commentary..."):
                    codes = template_codes(ppt_file.getvalue()) if ppt_file else []
                    facts = ai.build_facts(an, codes)
                    out = ai.generate(api_key, ai.MODELS[model_label], facts, ctx_text())
                    ss.narr_summary, ss.narr_delays, ss.narr_recs = out["summary"], out["delays"], out["recommendations"]
                    ss.unverified = ai.check_figures(out, facts, ctx_text())
            except Exception as e:
                st.error(f"Groq request failed: {e}")
    if ss.get("unverified"):
        st.warning("These figures in the text were not found in the computed data - check or delete them: "
                   + ", ".join(ss.unverified))
    elif ss.narr_summary:
        st.success("All figures in the narrative match the computed data.")
    st.text_area("Executive summary  ->  {{AI_SUMMARY}}", key="narr_summary", height=150)
    st.text_area("Delay analysis  ->  {{AI_DELAYS}}", key="narr_delays", height=170)
    st.text_area("Recommendations  ->  {{AI_RECOMMENDATIONS}}", key="narr_recs", height=150)

# ------------------------------------------------------------------ PPT report
with tab_ppt:
    if not ppt_file:
        st.info("Upload the client's PPT template in step 2.")
    else:
        with st.expander("How the template is filled"):
            st.markdown(
                "**Tables** - put the WBS code or activity ID in the first columns and name the other columns "
                "(Start, Finish, Planned %, Physical %, Variance (Late Finish), SPI, CPI ...). Matching rows are filled automatically.\n\n"
                "**Placeholders** - `{{1.2.3|finish}}`, `{{A1010|progress_pct}}`, `{{CPI}}`, `{{SPI}}`, `{{DATA_DATE}}`, "
                "`{{PLANNED_PCT}}`, `{{ACTUAL_PCT}}`, `{{FORECAST_FINISH}}`, `{{SCURVE}}` (chart), "
                "`{{AI_SUMMARY}}`, `{{AI_DELAYS}}`, `{{AI_RECOMMENDATIONS}}`.\n\n"
                "Codes must match the XER exactly. Anything that does not match is **left unchanged** and listed below.")
        if st.button("Fill template with P6 data", type="primary"):
            narr = {"summary": ss.narr_summary, "delays": ss.narr_delays, "recommendations": ss.narr_recs}
            with st.spinner("Filling template..."):
                png = pf.scurve_png(an.curves, an.data_date, f"{ss.ctx['title'] or an.project_name} - S-curve")
                data, log = pf.fill_presentation(ppt_file.getvalue(), an, narr, overwrite, extra_alias, png)
            ss.filled = dict(data=data, log=log, name=os.path.splitext(ppt_file.name)[0])
        if ss.filled:
            lg = pd.DataFrame(ss.filled["log"])
            if lg.empty:
                st.warning("Nothing in the template matched. Check that codes and column headers follow the guide above.")
            else:
                ok, warn = int((lg["status"] == "ok").sum()), int((lg["status"] == "warn").sum())
                m1, m2, m3 = st.columns(3)
                m1.metric("Items filled", ok)
                m2.metric("Left unchanged (need a look)", warn)
                m3.metric("Data date used", f"{an.data_date:%d-%b-%y}")
            st.download_button("Download filled PPT", ss.filled["data"],
                               file_name=f"{ss.filled['name']}_DD-{an.data_date:%Y%m%d}.pptx",
                               mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                               type="primary")
            if not lg.empty:
                st.markdown("**Fill log - review before sending**")
                lg["status"] = lg["status"].map({"ok": "Filled", "warn": "Not filled", "skip": "Skipped"})
                st.dataframe(lg.rename(columns=str.title), hide_index=True, use_container_width=True)
