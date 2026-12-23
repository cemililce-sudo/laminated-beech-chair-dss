"""
Laminated Beech Chair DSS — 9-Sheet Excel Report & Markdown Executive Summary Builder (English).
"""

from __future__ import annotations

from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from src.dss_engine import ALTERNATIVE_LABELS, DSSResult


FILL_HDR = PatternFill("solid", fgColor="1B365D")
FILL_WIN = PatternFill("solid", fgColor="DCFCE7")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_NORM = Font(name="Calibri", size=10, color="111111")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="111111")
THIN = Side(border_style="thin", color="CBD5E0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _write_df(ws, df: pd.DataFrame, start_row: int = 1, title: str | None = None, write_index: bool = True) -> int:
    r = start_row
    if title:
        ws.cell(r, 1, title).font = Font(name="Calibri", size=11, bold=True, color="1B365D")
        r += 1
    out = df.reset_index() if write_index and df.index.name is not None else df.copy()
    if write_index and df.index.name is None and not isinstance(df.index, pd.RangeIndex):
        out = df.reset_index().rename(columns={"index": "Row"})
    for ci, col in enumerate(out.columns, start=1):
        c = ws.cell(r, ci, str(col))
        c.fill = FILL_HDR; c.font = FONT_HDR; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); c.border = BORDER
    ws.row_dimensions[r].height = 24; r += 1
    for _, row in out.iterrows():
        for ci, val in enumerate(row.tolist(), start=1):
            c = ws.cell(r, ci, val); c.font = FONT_NORM; c.border = BORDER
            if isinstance(val, float):
                c.number_format = "0.0000" if abs(val) < 10 else "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
        r += 1
    for ci in range(1, len(out.columns) + 1):
        ml = max(len(str(ws.cell(ri, ci).value or "")) for ri in range(start_row, r))
        ws.column_dimensions[get_column_letter(ci)].width = min(max(ml + 4, 12), 42)
    return r + 1


def generate_excel_report(res: DSSResult, target: Path) -> Path:
    wb = openpyxl.Workbook()
    ws1 = wb.active; ws1.title = "1_Executive_Summary"
    summary_df = pd.DataFrame([
        ("Order / Product Name", res.order_name),
        ("Product Code", res.product_code),
        ("Order Quantity", f"{res.order_qty} units"),
        ("Active Decision Mode / Engine", f"{res.decision_mode} ({res.primary_engine_name})"),
        ("Auto-Calibrated q_min", res.q_min),
        ("Effective Lambda (Subjective Share)", round(res.lam, 3)),
        ("TODIM Loss Aversion (theta)", round(res.theta, 2)),
        ("Cost Pass-Through (alpha Freight / beta Service)", f"alpha={res.alpha_freight:.2f}, beta={res.beta_service:.2f}"),
        ("Layer 1 — Feasible Set", ", ".join(res.feasible_alts)),
        ("Layer 1 — Eliminated", "; ".join(f"{k}: {v}" for k, v in res.eliminated_gate1.items()) or "None"),
        ("Layer 4 — MEREC Status", res.merec_note),
        ("Layer 5 — Raw Leader", ALTERNATIVE_LABELS[res.raw_winner]),
        ("Layer 5 — MARCOS Validation", f"{'AGREED' if res.marcos_agree else 'DIVERGED'} (Spearman rho = {res.marcos_spearman:.3f})"),
        ("Layer 5 — Decision Stability Index (DSI)", f"{res.dsi_score:.1f}% — {res.confidence_level}"),
        ("Layer 5 — Rank Reversal Test", res.rank_reversal_detail),
        ("Layer 6 — FINAL RECOMMENDATION", ALTERNATIVE_LABELS[res.final_recommendation]),
        ("Layer 6 — Fallback Applied?", "YES" if res.fallback_applied else "NO"),
        ("Layer 7 — Bayesian Update", "ACTIVE" if res.bayesian_active else "Standby (New N=0)"),
        ("Explainable Rationale", res.rationale),
    ], columns=["Field", "Value"])
    _write_df(ws1, summary_df, 1, "Laminated Beech Chair DSS — Executive Decision Summary", write_index=False)
    ws1.cell(18, 2).fill = FILL_WIN; ws1.cell(18, 2).font = FONT_BOLD
    ws1.column_dimensions["A"].width = 44; ws1.column_dimensions["B"].width = 88

    ws2 = wb.create_sheet("2_Ranking_and_Validation")
    r = _write_df(ws2, res.ranking_df, 1, "Alternative Ranking (CoCoSo, TODIM, MARCOS)", write_index=False)
    _write_df(ws2, res.main_profile_df, r, "Performance Profile Across 5 Main Criteria")

    ws3 = wb.create_sheet("3_Weights_BWM_MEREC")
    r = _write_df(ws3, res.main_weights_df, 1, "Main Criteria Weights")
    _write_df(ws3, res.weights_df, r, "Global Weights of 20 Sub-Criteria", write_index=False)

    ws4 = wb.create_sheet("4_Decision_Matrix_qROF")
    r = _write_df(ws4, res.raw_matrix_df, 1, "Raw Decision Matrix (Feasible Alternatives)")
    _write_df(ws4, res.qrof_score_df, r, f"Unified q-ROF Score Matrix (q = {res.q_min})")

    ws5 = wb.create_sheet("5_Damage_and_Bayesian")
    r = _write_df(ws5, res.damage_summary_df, 1, "Sub-Model 2A: Wood Damage Probabilities & Expected Cost")
    r = _write_df(ws5, res.damage_breakdown_df, r, "Mechanism-Level Cost Breakdown (USD)")
    _write_df(ws5, res.bayesian_diff_df, r, "Layer 7: Beta-Binomial Bayesian Update Table", write_index=False)

    ws6 = wb.create_sheet("6_IKEA_and_PassThrough")
    r = _write_df(ws6, res.ikea_summary_df, 1, f"Sub-Model 2B: Conditional IKEA Effect (gamma={res.ikea_gamma}, delta={res.ikea_delta})")
    _write_df(ws6, res.pass_through_df, r, f"Freight (alpha={res.alpha_freight:.2f}) & Technical Service (beta={res.beta_service:.2f}) Cost Sharing")

    ws7 = wb.create_sheet("7_Sensitivity_and_DSI")
    r = _write_df(ws7, res.sens_q_df, 1, "q-Parameter Sensitivity", write_index=False)
    r = _write_df(ws7, res.sens_lambda_df, r, "lambda Sensitivity", write_index=False)
    r = _write_df(ws7, res.sens_theta_df, r, "TODIM theta Sensitivity", write_index=False)
    r = _write_df(ws7, res.sens_alpha_df, r, "Freight Pass-Through (alpha) Sensitivity", write_index=False)
    _write_df(ws7, res.sens_beta_df, r, "Service/Install Pass-Through (beta) Sensitivity", write_index=False)

    ws8 = wb.create_sheet("8_CRP_and_BWM_Consistency")
    r = _write_df(ws8, res.bwm_consistency_df, 1, "Hierarchical q-ROF-BWM Consistency Report", write_index=False)
    _write_df(ws8, res.crp_report_df, r, "PLTS Consensus Reaching Process (CRP) Report", write_index=False)

    ws9 = wb.create_sheet("9_Mechanics_and_PolicyMap")
    r = _write_df(ws9, res.domain_mechanics_df, 1, "5 Domain Mechanics Summary")
    _write_df(ws9, res.policy_map_df, r, "2D Managerial Policy Map (Distance km x Order Quantity)")

    target.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target)
    return target


def generate_markdown_summary(res: DSSResult, target: Path) -> Path:
    lines = [
        f"# DSS Decision Report — {res.order_name}",
        "",
        f"- **SKU:** `{res.product_code}` | **Order Quantity:** `{res.order_qty} units`",
        f"- **Active Mode / Engine:** `{res.decision_mode}` (`{res.primary_engine_name}`, `q={res.q_min}`, `λ={res.lam:.2f}`, `θ={res.theta:.2f}`, `α={res.alpha_freight:.2f}`, `β={res.beta_service:.2f}`)",
        f"- **Feasible Set (Layer 1):** `{', '.join(res.feasible_alts)}`",
        f"- **FINAL RECOMMENDATION:** **{ALTERNATIVE_LABELS[res.final_recommendation]}**",
        f"- **Decision Stability Index (DSI):** **{res.dsi_score:.1f}%** — *{res.confidence_level}*",
        "",
        "## Rationale",
        res.rationale,
        "",
        "## Alternative Ranking Table",
        "",
        "| Alternative | CoCoSo | Rank | TODIM | Rank | MARCOS | Rank | Primary Rank |",
        "|---|---:|---:|---:|---:|---:|---:|---:|",
    ]
    for _, r in res.ranking_df.iterrows():
        lines.append(f"| {r['Label']} | {r['CoCoSo Score']:.4f} | {int(r['CoCoSo Rank'])} | {r['TODIM Score']:.4f} | {int(r['TODIM Rank'])} | {r['MARCOS Score']:.4f} | {int(r['MARCOS Rank'])} | **{int(r['Primary Rank'])}** |")
    lines += ["", "## Top 3 Decision Drivers"]
    for code, name, val in res.top_drivers:
        lines.append(f"1. **{code} — {name}** (weighted q-ROF contribution: `{val:.4f}`)")
    lines += [
        "",
        "## Robustness Summary",
        f"- **MARCOS Cross-Validation:** {'Agreed' if res.marcos_agree else 'Diverged'} (`Spearman ρ = {res.marcos_spearman:.3f}`)",
        f"- **±20% Weight & λ Perturbation Retention:** `{res.perturbation_retention * 100:.1f}%`",
        f"- **Rank Reversal Test:** {res.rank_reversal_detail}",
        f"- **MEREC Status:** {res.merec_note}",
        f"- **Bayesian Update (Layer 7):** {'Active' if res.bayesian_active else 'Standby'}",
    ]
    target.write_text("\n".join(lines), encoding="utf-8")
    return target
