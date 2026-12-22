"""
Laminated Beech Chair — 7-Layer Unified q-ROF Decision Support System (Streamlit Web App).
"""

from __future__ import annotations

from datetime import datetime
import io
import os
from pathlib import Path
import sys
import tempfile
import zipfile

ROOT = Path(__file__).resolve().parent
os.environ.setdefault("MPLCONFIGDIR", str(Path(tempfile.gettempdir()) / "lbc_dss_mplcache"))
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import openpyxl
import pandas as pd
import streamlit as st

from src.dss_engine import ALTERNATIVE_LABELS, run_dss
from src.expert_survey_module import convert_expert_google_forms, write_expert_results_to_dss
from src.factory_forms import create_factory_mini_forms, merge_department_forms
from src.reporting import generate_excel_report, generate_markdown_summary
from src.survey_module import (
    SURVEY_COLUMNS,
    append_survey_response,
    compute_survey_summary,
    generate_sample_customer_survey,
    read_survey_file,
    save_survey_excel,
    write_survey_to_dss_excel,
)
from src.template_generator import create_excel_template
from src.visualizations import generate_all_figures


st.set_page_config(
    page_title="Laminated Beech Chair DSS",
    page_icon="🪑",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container { padding-top: 1.4rem; padding-bottom: 2rem; }
    .kpi-card {
        background: #F8FAFC; border: 1px solid #E2E8F0; border-left: 5px solid #1B365D;
        border-radius: 8px; padding: 14px 16px; margin-bottom: 8px;
    }
    .kpi-card.win { border-left-color: #0F766E; background: #F0FDF4; }
    .kpi-label { font-size: 0.80rem; color: #475569; font-weight: 600; margin-bottom: 4px; }
    .kpi-value { font-size: 1.22rem; color: #0F172A; font-weight: 700; }
    .kpi-sub { font-size: 0.78rem; color: #64748B; margin-top: 3px; }
    </style>
    """,
    unsafe_allow_html=True,
)


def _init_data() -> tuple[Path, Path]:
    data_dir = ROOT / "data"
    data_dir.mkdir(parents=True, exist_ok=True)
    if not (data_dir / "01_standard_domestic_scenario.xlsx").exists():
        create_excel_template(data_dir / "01_standard_domestic_scenario.xlsx", "standard")
    if not (data_dir / "02_export_high_humidity_scenario.xlsx").exists():
        create_excel_template(data_dir / "02_export_high_humidity_scenario.xlsx", "export_humid")
    if not (data_dir / "BLANK_NEW_ORDER_TEMPLATE.xlsx").exists():
        create_excel_template(data_dir / "BLANK_NEW_ORDER_TEMPLATE.xlsx", "standard")
    survey_file = data_dir / "customer_survey_responses.xlsx"
    if not survey_file.exists():
        generate_sample_customer_survey(survey_file)
    return data_dir, survey_file


def _apply_overrides(src: Path, dst: Path, overrides: dict) -> Path:
    wb = openpyxl.load_workbook(src)
    ws = wb["1_Order_and_Constraints"]
    found = set()
    for r in range(3, ws.max_row + 1):
        k = str(ws.cell(r, 1).value or "").strip()
        if k in overrides:
            ws.cell(r, 2).value = overrides[k]
            found.add(k)
    nr = ws.max_row + 1
    for k, v in overrides.items():
        if k not in found:
            ws.cell(nr, 1, k); ws.cell(nr, 2, v); nr += 1
    wb.save(dst)
    return dst


def _build_zip(paths: list[Path]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in paths:
            if p.exists():
                zf.write(p, arcname=p.name)
    return buf.getvalue()


data_dir, survey_file = _init_data()
dss_forms = sorted(
    p for p in data_dir.glob("*.xlsx")
    if not p.name.startswith("~$") and not p.name.upper().startswith("BLANK_") and p.name != "customer_survey_responses.xlsx"
)

st.sidebar.title("🪑 Laminated Beech DSS")
st.sidebar.caption("7-Layer Unified q-ROF Decision Support System")

page = st.sidebar.radio(
    "Navigation",
    [
        "📊 DSS Decision & Analytics",
        "🏭 Factory Forms (Download / Merge)",
        "🎓 Expert Panel (Google Forms)",
        "📝 Customer Survey (Collect / Import)",
    ],
)
st.sidebar.divider()


# ==================================================================
# PAGE 2: FACTORY 4-DEPARTMENT FORMS
# ==================================================================
if page == "🏭 Factory Forms (Download / Merge)":
    st.title("🏭 Department-Specific Factory Data Forms")
    st.caption("Distribute dedicated mini Excel templates to each factory department and merge returned files into a single master DSS workbook.")
    fab_dir = Path(tempfile.mkdtemp(prefix="factory_forms_"))
    fab_paths = create_factory_mini_forms(fab_dir, "standard")

    t1, t2 = st.tabs(["📥 1. Download Department Forms", "🔗 2. Merge Returned Forms -> Master DSS"])
    with t1:
        st.download_button(
            "📦 Download All 4 Department Forms + Checklist (ZIP)",
            data=_build_zip([fab_paths["sales"], fab_paths["logistics"], fab_paths["quality"], fab_paths["expert"], fab_paths["checklist"]]),
            file_name="Factory_4_Department_Forms.zip", mime="application/zip", type="primary", use_container_width=True,
        )
        st.divider()
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("#### 1️⃣ Sales / Planning / R&D")
            st.download_button("📥 01_Sales_Planning_RnD_Form.xlsx", fab_paths["sales"].read_bytes(), "01_Sales_Planning_RnD_Form.xlsx", use_container_width=True)
            st.markdown("#### 3️⃣ Quality / After-Sales Service")
            st.download_button("📥 03_Quality_Service_Damage_Form.xlsx", fab_paths["quality"].read_bytes(), "03_Quality_Service_Damage_Form.xlsx", use_container_width=True)
        with c2:
            st.markdown("#### 2️⃣ Costing / Production / Logistics")
            st.download_button("📥 02_Costing_Production_Logistics_Form.xlsx", fab_paths["logistics"].read_bytes(), "02_Costing_Production_Logistics_Form.xlsx", use_container_width=True)
            st.markdown("#### 4️⃣ Expert Panel (PLTS + BWM)")
            st.download_button("📥 04_Expert_Panel_PLTS_BWM_Form.xlsx", fab_paths["expert"].read_bytes(), "04_Expert_Panel_PLTS_BWM_Form.xlsx", use_container_width=True)
        with st.expander("📋 View Data Collection Checklist"):
            st.markdown(fab_paths["checklist"].read_text(encoding="utf-8"))

    with t2:
        base_sel = st.selectbox("Base Template (used for any unuploaded department)", [p.name for p in dss_forms])
        new_name = st.text_input("Output Master DSS Filename", value="03_new_factory_order.xlsx")
        u1, u2 = st.columns(2)
        with u1:
            up1 = st.file_uploader("1️⃣ Sales / Planning / R&D (.xlsx)", type=["xlsx"], key="m1")
            up3 = st.file_uploader("3️⃣ Quality / Service Damage (.xlsx)", type=["xlsx"], key="m3")
        with u2:
            up2 = st.file_uploader("2️⃣ Costing / Production / Logistics (.xlsx)", type=["xlsx"], key="m2")
            up4 = st.file_uploader("4️⃣ Expert Panel PLTS+BWM (.xlsx)", type=["xlsx"], key="m4")

        if st.button("🚀 Merge Forms & Create Master DSS Workbook", type="primary", use_container_width=True):
            td = Path(tempfile.mkdtemp())
            def _sv(u, fn):
                if u is None: return None
                p = td / fn; p.write_bytes(u.getvalue()); return p
            fn = new_name.strip() if new_name.strip().endswith(".xlsx") else new_name.strip() + ".xlsx"
            out_p, merged = merge_department_forms(data_dir / fn, data_dir / base_sel, _sv(up1, "1.xlsx"), _sv(up2, "2.xlsx"), _sv(up3, "3.xlsx"), _sv(up4, "4.xlsx"))
            st.success(f"Created **{out_p.name}** (Merged: {', '.join(merged) or 'Base template copy'}). Switch to **📊 DSS Decision & Analytics** to run it.")
    st.stop()


# ==================================================================
# PAGE 3: EXPERT PANEL GOOGLE FORMS -> PLTS & BWM
# ==================================================================
if page == "🎓 Expert Panel (Google Forms)":
    st.title("🎓 Expert Panel Evaluation (Google Forms → PLTS & BWM)")
    st.caption("Academic and industry experts fill out a plain-language Google Form; this module automatically builds PLTS ratings and consistent Hierarchical BWM tables.")
    t1, t2 = st.tabs(["🛠️ 1. Create Expert Google Form", "📤 2. Import Responses & Apply to DSS"])

    gs_exp = ROOT / "google_forms" / "expert_survey_builder.gs"
    gs_cus = ROOT / "google_forms" / "customer_survey_builder.gs"
    with t1:
        st.markdown("1. Download or copy the script below.\n2. Open **https://script.google.com** → **New project** → paste → **Save & Run**.\n3. Share the published survey URL printed in the Execution Log.")
        c1, c2 = st.columns(2)
        with c1:
            st.download_button("📥 Download Expert Form Script (.gs)", gs_exp.read_bytes(), "expert_survey_builder.gs", type="primary", use_container_width=True)
        with c2:
            st.download_button("📥 Download Customer Form Script (.gs)", gs_cus.read_bytes(), "customer_survey_builder.gs", use_container_width=True)
        with st.expander("📋 Preview Expert Google Apps Script Code"):
            st.code(gs_exp.read_text(encoding="utf-8"), language="javascript")

    with t2:
        up_e = st.file_uploader("Upload Expert Google Forms export (.xlsx or .csv)", type=["xlsx", "csv"])
        eq_auth = st.checkbox("Assign equal authority weights to all experts (unchecked = weighted by years of experience)", value=False)
        if up_e is not None:
            tp = Path(tempfile.mkdtemp()) / up_e.name; tp.write_bytes(up_e.getvalue())
            try:
                prof_df, plts_df, bwm_df = convert_expert_google_forms(tp, equal_authority=eq_auth)
                st.success(f"Converted {len(prof_df)} expert responses into PLTS and Hierarchical BWM tables!")
                st.markdown("#### Expert Panel & Authority Weights"); st.dataframe(prof_df, use_container_width=True, hide_index=True)
                st.markdown("#### Generated PLTS Table (`5_Expert_PLTS_Evaluation`)"); st.dataframe(plts_df, use_container_width=True, hide_index=True)
                st.markdown("#### Generated Hierarchical BWM Table (`6_Expert_BWM_Weights`)"); st.dataframe(bwm_df, use_container_width=True, hide_index=True)
                tgt = st.selectbox("Target DSS Workbook", [p.name for p in dss_forms])
                if st.button("🚀 Write Expert PLTS & BWM to DSS Workbook", type="primary", use_container_width=True):
                    write_expert_results_to_dss(data_dir / tgt, plts_df, bwm_df)
                    st.success(f"Updated **{tgt}**! Switch to **📊 DSS Decision & Analytics** to view refreshed results.")
            except Exception as exc:
                st.error(f"Error parsing expert responses: {exc}")
    st.stop()


# ==================================================================
# PAGE 4: CUSTOMER SURVEY
# ==================================================================
if page == "📝 Customer Survey (Collect / Import)":
    st.title("📝 Customer Delivery & Assembly Survey")
    st.caption("Collect responses directly or import Google Forms `.xlsx`/`.csv` exports to auto-compute `E`, `P_suc`, `C_comp`, `C3.2`, `C3.4`, `C4.3`, and NNLS-calibrated `(γ, δ)`.")
    sdf = read_survey_file(survey_file)
    sum_df, g_est, d_est, cal_note = compute_survey_summary(sdf)
    t1, t2, t3 = st.tabs(["✍️ Live Survey Form", "📤 Import Google Forms / Excel", "🔄 Auto-Summary & Push to DSS"])

    with t1:
        with st.form("cust_form", clear_on_submit=True):
            alt_c = st.selectbox("1. Shipping Configuration Received", list(ALTERNATIVE_LABELS.values()), index=1)
            c1, c2 = st.columns(2)
            with c1:
                ef = st.slider("2. Assembly Effort (1 = None, 5 = Very High)", 1, 5, 2)
                ok = st.radio("3. Assembled successfully on first try?", ["YES", "NO"], horizontal=True)
                cp = st.slider("4. Competence / Accomplishment Felt", 1, 5, 4)
            with c2:
                dv = st.slider("5. Delivery & Packaging Satisfaction", 1, 5, 4)
                wtp = st.number_input("6. Fair Maximum Total Price Including Shipping (USD)", 30, 5000, 190, 5)
                ms = st.radio("7a. Missing or defective part?", ["NO", "YES"], horizontal=True)
                ov = st.slider("7b. Overall Satisfaction", 1, 5, 4)
            cm = st.text_input("Optional Comment")
            if st.form_submit_button("✅ Submit Response", use_container_width=True):
                ak = alt_c.split(":")[0].strip()
                append_survey_response(survey_file, {"Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"), "Alternative": ak, "Effort_1_5": 1 if ak == "A1" else ef, "First_Try_Success": ok, "Competence_1_5": cp, "Delivery_Satisfaction_1_5": dv, "WTP_USD": float(wtp), "Missing_Part": ms, "Overall_Satisfaction_1_5": ov, "Comment": cm})
                st.success(f"Saved response for {ak}!"); st.rerun()

    with t2:
        c1, c2 = st.columns([1.4, 1.0])
        with c1:
            up_s = st.file_uploader("Upload Google Forms / Excel customer survey (.xlsx or .csv)", type=["xlsx", "csv"])
            mode = st.radio("Import Mode", ["Append to existing pool", "Replace pool with uploaded file"], horizontal=True)
            if up_s is not None and st.button("📥 Import Customer Responses", use_container_width=True):
                tp = Path(tempfile.mkdtemp()) / up_s.name; tp.write_bytes(up_s.getvalue())
                ndf = read_survey_file(tp)
                save_survey_excel(pd.concat([sdf, ndf], ignore_index=True) if mode.startswith("Append") else ndf, survey_file)
                st.success(f"Imported {len(ndf)} responses!"); st.rerun()
        with c2:
            buf = io.BytesIO(); pd.DataFrame(columns=SURVEY_COLUMNS).to_excel(buf, index=False)
            st.download_button("📄 Download Blank Survey Template (.xlsx)", buf.getvalue(), "Customer_Survey_Blank_Template.xlsx", use_container_width=True)
            st.download_button("💾 Download Current Response Pool (.xlsx)", survey_file.read_bytes(), "customer_survey_responses.xlsx", use_container_width=True)
            b1, b2 = st.columns(2)
            with b1:
                if st.button("🧪 Load 40 Sample Rows", use_container_width=True):
                    generate_sample_customer_survey(survey_file); st.rerun()
            with b2:
                if st.button("🗑️ Clear Pool", use_container_width=True):
                    save_survey_excel(pd.DataFrame(columns=SURVEY_COLUMNS), survey_file); st.rerun()
        st.subheader(f"Stored Responses (Total: {len(sdf)})")
        st.dataframe(sdf, use_container_width=True, hide_index=True)

    with t3:
        if sum_df.empty:
            st.warning("No customer responses available yet.")
        else:
            st.dataframe(sum_df, use_container_width=True, hide_index=True)
            st.info(f"**Conditional IKEA Calibration (NNLS):** {cal_note}")
            tgt = st.selectbox("Target DSS Workbook", [p.name for p in dss_forms])
            upd_c43 = st.checkbox("Also update Missing Fastener Rate (C4.3) in ERP sheet", value=True)
            if st.button("🚀 Push Survey Summary to DSS Workbook", type="primary", use_container_width=True):
                write_survey_to_dss_excel(data_dir / tgt, sum_df, g_est, d_est, update_c43=upd_c43)
                st.success(f"Updated **{tgt}**! Switch to **📊 DSS Decision & Analytics** to view refreshed charts.")
    st.stop()


# ==================================================================
# PAGE 1: DSS DECISION & ANALYTICS
# ==================================================================
st.sidebar.subheader("1. Select Input Scenario")
src_mode = st.sidebar.radio("Source", ["Built-in / Saved Scenario", "Upload New Excel Form (.xlsx)"], label_visibility="collapsed")
tmp_dir = Path(tempfile.mkdtemp(prefix="dss_run_"))
selected_excel: Path | None = None

if src_mode == "Built-in / Saved Scenario":
    pick = st.sidebar.selectbox("Scenario Workbook", [p.name for p in dss_forms])
    selected_excel = data_dir / pick
else:
    up = st.sidebar.file_uploader("Drag & drop your DSS Excel workbook (.xlsx)", type=["xlsx"])
    if up is not None:
        save_perm = st.sidebar.checkbox("Save workbook to session data/ folder", value=True)
        dest = (data_dir / up.name) if save_perm else (tmp_dir / up.name)
        dest.write_bytes(up.getvalue())
        selected_excel = dest
        st.sidebar.success(f"Loaded: {up.name}")

st.sidebar.divider()
st.sidebar.download_button(
    "📥 Download Blank DSS Excel Template",
    data=(data_dir / "BLANK_NEW_ORDER_TEMPLATE.xlsx").read_bytes(),
    file_name="Laminated_Beech_Chair_DSS_Template.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)

st.title("Laminated Beech Chair — 7-Layer Unified q-ROF DSS")
if selected_excel is None or not selected_excel.exists():
    st.info("Select a built-in scenario or upload an Excel template from the left sidebar.")
    st.stop()

wb_p = openpyxl.load_workbook(selected_excel, data_only=True)
ws1_p = wb_p["1_Order_and_Constraints"]
cur_p = {str(ws1_p.cell(r, 1).value).strip(): ws1_p.cell(r, 2).value for r in range(3, ws1_p.max_row + 1) if ws1_p.cell(r, 1).value}

st.sidebar.divider()
st.sidebar.subheader("2. Live What-If Simulation")
live_on = st.sidebar.checkbox("Override parameters interactively", value=False)

run_excel = selected_excel
if live_on:
    m_cur = str(cur_p.get("Decision Mode", "STANDARD")).strip().upper()
    c_opts = ["DRY_DOMESTIC", "TEMPERATE_MIXED", "HUMID_COASTAL", "MARITIME_CONTAINER"]
    ch_opts = ["B2C_ECOMMERCE", "B2B_CORPORATE", "EXPORT_DEALER"]
    c_cur = str(cur_p.get("Climate / Route Profile", "TEMPERATE_MIXED")).strip().upper()
    ch_cur = str(cur_p.get("Sales Channel Type", "B2C_ECOMMERCE")).strip().upper()

    overrides = {
        "Decision Mode": st.sidebar.selectbox("Decision Mode", ["STANDARD", "LOSS_AVERSE"], index=0 if m_cur == "STANDARD" else 1),
        "Order Quantity (units)": int(st.sidebar.number_input("Order Quantity (units)", 1, 10000, int(cur_p.get("Order Quantity (units)", 120)))),
        "Subjective-Objective Balance (lambda)": float(st.sidebar.slider("Subjective-Objective Balance (λ)", 0.50, 1.00, float(cur_p.get("Subjective-Objective Balance (lambda)", 0.60)), 0.05)),
        "Loss Aversion (theta)": float(st.sidebar.slider("Loss Aversion (θ — TODIM)", 1.00, 5.00, float(cur_p.get("Loss Aversion (theta)", 2.25)), 0.25)),
        "Base Unit Selling Price (USD)": float(st.sidebar.number_input("Base Selling Price (USD)", 20, 5000, int(cur_p.get("Base Unit Selling Price (USD)", 160)), 5)),
        "Freight Cost Pass-Through (alpha, 0-1)": float(st.sidebar.slider("Freight Pass-Through (α)", 0.00, 1.00, float(cur_p.get("Freight Cost Pass-Through (alpha, 0-1)", 0.50)), 0.05)),
        "Regional Installation Service Fee (A4, USD)": float(st.sidebar.number_input("Regional Installation Fee (A4, USD)", 0, 500, int(cur_p.get("Regional Installation Service Fee (A4, USD)", 9)), 1)),
        "Technical Service / Installation Pass-Through (beta, 0-1)": float(st.sidebar.slider("Service/Install Pass-Through (β)", 0.00, 1.00, float(cur_p.get("Technical Service / Installation Pass-Through (beta, 0-1)", 0.30)), 0.05)),
        "Units per Customer Set": int(st.sidebar.slider("Units per Customer Set (Fatigue + Nested)", 1, 12, int(cur_p.get("Units per Customer Set", 4)), 1)),
        "Post-Assembly Return Rate (%)": float(st.sidebar.slider("Post-Assembly Return Rate (%)", 0.0, 20.0, float(cur_p.get("Post-Assembly Return Rate (%)", 4.5)), 0.5)),
        "Climate / Route Profile": st.sidebar.selectbox("Climate / Route Profile", c_opts, index=c_opts.index(c_cur) if c_cur in c_opts else 1),
        "Warehouse + Transit Exposure (days)": int(st.sidebar.slider("Warehouse + Transit Exposure (days)", 3, 90, int(cur_p.get("Warehouse + Transit Exposure (days)", 14)), 1)),
        "Sales Channel Type": st.sidebar.selectbox("Sales Channel Type", ch_opts, index=ch_opts.index(ch_cur) if ch_cur in ch_opts else 0),
        "Reference Transport Distance (km)": float(st.sidebar.slider("Reference Distance (km)", 100, 3000, int(cur_p.get("Reference Transport Distance (km)", 650)), 50)),
        "Joints Suitable for RTA Disassembly?": st.sidebar.selectbox("Joints Suitable for RTA?", ["YES", "NO"], index=0 if str(cur_p.get("Joints Suitable for RTA Disassembly?", "YES")).upper() == "YES" else 1),
        "Regional Assembly Network Available?": st.sidebar.selectbox("Regional Assembly Network?", ["YES", "NO"], index=0 if str(cur_p.get("Regional Assembly Network Available?", "YES")).upper() == "YES" else 1),
        "Contract Requires Assembled Delivery?": st.sidebar.selectbox("Mandatory Assembled Delivery?", ["NO", "YES"], index=1 if str(cur_p.get("Contract Requires Assembled Delivery?", "NO")).upper() == "YES" else 0),
    }
    run_excel = _apply_overrides(selected_excel, tmp_dir / f"live_{selected_excel.name}", overrides)

with st.spinner("Running 7-layer q-ROF DSS engine and rendering 300 DPI figures..."):
    res = run_dss(run_excel)
    out_dir = tmp_dir / "outputs"
    figs = generate_all_figures(res, out_dir)
    xlsx_rep = generate_excel_report(res, out_dir / "dss_full_report.xlsx")
    md_rep = generate_markdown_summary(res, out_dir / "executive_summary.md")

k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(f'<div class="kpi-card win"><div class="kpi-label">FINAL RECOMMENDATION</div><div class="kpi-value">{ALTERNATIVE_LABELS[res.final_recommendation]}</div><div class="kpi-sub">{"Fallback applied" if res.fallback_applied else "Direct primary leader"}</div></div>', unsafe_allow_html=True)
with k2:
    st.markdown(f'<div class="kpi-card"><div class="kpi-label">DECISION STABILITY INDEX (DSI)</div><div class="kpi-value">{res.dsi_score:.1f}%</div><div class="kpi-sub">{res.confidence_level}</div></div>', unsafe_allow_html=True)
with k3:
    st.markdown(f'<div class="kpi-card"><div class="kpi-label">ACTIVE ENGINE & PARAMS</div><div class="kpi-value">{res.primary_engine_name}</div><div class="kpi-sub">q={res.q_min} | λ={res.lam:.2f} | α={res.alpha_freight:.2f} | β={res.beta_service:.2f}</div></div>', unsafe_allow_html=True)
with k4:
    st.markdown(f'<div class="kpi-card"><div class="kpi-label">FEASIBLE SET & BAYESIAN</div><div class="kpi-value">{", ".join(res.feasible_alts)}</div><div class="kpi-sub">Layer 7: {"Active (Updated)" if res.bayesian_active else "Standby (New N=0)"}</div></div>', unsafe_allow_html=True)

(st.success if res.dsi_score >= 80 else (st.warning if res.dsi_score >= 60 else st.error))(f"**Decision Rationale:** {res.rationale}")
if res.eliminated_gate1:
    st.info("**Layer 1 Feasibility Gate Eliminations:** " + " | ".join(f"**{k}**: {v}" for k, v in res.eliminated_gate1.items()))

tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
    "📐 Architecture Diagram",
    "🏆 Ranking & Radar",
    "⚖️ Criteria Weights",
    "🛡️ Sensitivity & DSI",
    "🪵 Damage, IKEA & Cost Sharing",
    "🗺️ Policy Map & Mechanics",
    "📥 Download All Outputs",
])

with tab1:
    st.image(str(out_dir / "01_dss_architecture_diagram.png"), use_container_width=True)
with tab2:
    ca, cb = st.columns([1.25, 1.0])
    with ca: st.image(str(out_dir / "02_alternative_ranking_comparison.png"), use_container_width=True)
    with cb: st.image(str(out_dir / "04_main_criteria_radar_profile.png"), use_container_width=True)
    st.dataframe(res.ranking_df, use_container_width=True, hide_index=True)
with tab3:
    st.image(str(out_dir / "03_criteria_weights_hierarchy.png"), use_container_width=True)
    w1, w2 = st.columns(2)
    with w1:
        st.subheader("Main Criteria Weights")
        st.dataframe(res.main_weights_df.style.format({"Subjective (BWM)": "{:.4f}", "Objective (MEREC)": "{:.4f}", "Combined Weight": "{:.4f}"}), use_container_width=True)
    with w2:
        st.subheader("Hierarchical BWM Consistency (CR)")
        st.dataframe(res.bwm_consistency_df, use_container_width=True, hide_index=True)
    with st.expander("View All 20 Sub-Criteria Global Weights"):
        st.dataframe(res.weights_df, use_container_width=True, hide_index=True)
with tab4:
    st.image(str(out_dir / "05_sensitivity_and_robustness.png"), use_container_width=True)
    st.markdown(f"- **Rank Reversal Test:** {res.rank_reversal_detail}\n- **±20% Weight & λ Retention:** `{res.perturbation_retention * 100:.1f}%`\n- **MEREC Status:** {res.merec_note}")
    with st.expander("View Expert Consensus (CRP) Report"):
        st.dataframe(res.crp_report_df, use_container_width=True, hide_index=True)
with tab5:
    st.image(str(out_dir / "06_damage_and_ikea_submodels.png"), use_container_width=True)
    st.divider()
    st.subheader(f"Freight (α = {res.alpha_freight:.2f}) & Technical Service/Installation (β = {res.beta_service:.2f}) Pass-Through")
    st.image(str(out_dir / "07_cost_pass_through_alpha_beta.png"), use_container_width=True)
    st.dataframe(res.pass_through_df, use_container_width=True)
    m1, m2 = st.columns(2)
    with m1: st.subheader("Sub-Model 2A: Wood Damage"); st.dataframe(res.damage_summary_df, use_container_width=True)
    with m2: st.subheader("Sub-Model 2B: Conditional IKEA"); st.dataframe(res.ikea_summary_df, use_container_width=True)
with tab6:
    st.image(str(out_dir / "08_managerial_policy_map.png"), use_container_width=True)
    p1, p2 = st.columns([1.15, 1.0])
    with p1: st.markdown("#### 5 Domain Mechanics Summary"); st.dataframe(res.domain_mechanics_df, use_container_width=True)
    with p2: st.markdown("#### 2D Policy Map Table (Distance × Quantity)"); st.dataframe(res.policy_map_df, use_container_width=True)
with tab7:
    zbytes = _build_zip(list(figs) + [xlsx_rep, md_rep])
    d1, d2, d3 = st.columns(3)
    with d1: st.download_button("📦 All 8 Figures (300 DPI) + Reports (ZIP)", zbytes, f"{selected_excel.stem}_DSS_Package.zip", "application/zip", type="primary", use_container_width=True)
    with d2: st.download_button("📊 9-Sheet Full Excel Report (.xlsx)", xlsx_rep.read_bytes(), f"{selected_excel.stem}_full_report.xlsx", use_container_width=True)
    with d3: st.download_button("📝 Executive Summary (.md)", md_rep.read_bytes(), f"{selected_excel.stem}_summary.md", use_container_width=True)
