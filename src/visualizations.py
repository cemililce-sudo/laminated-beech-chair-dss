"""
Laminated Beech Chair DSS — Publication-Grade (300 DPI) English Figures & Dynamic Architecture Diagram.
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict, List

import matplotlib
matplotlib.use("Agg")
from matplotlib.colors import ListedColormap
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
import numpy as np

from src.dss_engine import ALTERNATIVE_LABELS, DSSResult, MAIN_CRITERIA_NAMES


plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.edgecolor"] = "#CBD5E0"
plt.rcParams["axes.linewidth"] = 0.8

ALT_COLORS: Dict[str, str] = {
    "A1": "#1B365D",
    "A2": "#0F766E",
    "A3": "#D97706",
    "A4": "#7C3AED",
}


def _draw_box(ax, x, y, w, h, title, body, face, edge, title_color="#FFFFFF"):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.012,rounding_size=0.015", facecolor=face, edgecolor=edge, linewidth=1.6, zorder=3))
    sh = h * 0.34
    ax.add_patch(FancyBboxPatch((x, y + h - sh), w, sh, boxstyle="round,pad=0.012,rounding_size=0.015", facecolor=edge, edgecolor=edge, linewidth=1.0, zorder=4))
    ax.text(x + w / 2, y + h - sh / 2, title, ha="center", va="center", fontsize=9.2, fontweight="bold", color=title_color, zorder=5)
    ax.text(x + w / 2, y + (h - sh) / 2, body, ha="center", va="center", fontsize=8.3, color="#1E293B", linespacing=1.35, zorder=5)


def _draw_arrow(ax, p1, p2, color="#475569", rad=0.0, ls="-"):
    ax.add_patch(FancyArrowPatch(p1, p2, arrowstyle="-|>,head_length=6,head_width=3.5", connectionstyle=f"arc3,rad={rad}", color=color, linewidth=1.6, linestyle=ls, zorder=2))


def plot_architecture_diagram(res: DSSResult, target: Path) -> Path:
    fig, ax = plt.subplots(figsize=(13.5, 9.2), dpi=300)
    ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis("off")
    fig.patch.set_facecolor("#FFFFFF")

    ax.text(0.5, 0.968, "Laminated Beech Chair — 7-Layer Unified q-ROF DSS Architecture", ha="center", va="center", fontsize=14, fontweight="bold", color="#1B365D")
    ax.text(0.5, 0.938, f"Order: {res.order_name}  |  Qty: {res.order_qty} units  |  SKU: {res.product_code}", ha="center", va="center", fontsize=9.5, color="#475569")

    _draw_box(ax, 0.04, 0.79, 0.27, 0.11, "Layer 0A: ERP & Route Data", "Costs, labor, volume, CO2\nHumidity & transit profile", "#F8FAFC", "#334155")
    _draw_box(ax, 0.365, 0.79, 0.27, 0.11, "Layer 0B: Expert Panel (PLTS)", "Multi-functional expert panel\nHierarchical BWM (32 pairs)", "#F8FAFC", "#334155")
    _draw_box(ax, 0.69, 0.79, 0.27, 0.11, "Layer 0C: Customer & Field", "Assembly survey & WTP\n12-24 month damage logs", "#F8FAFC", "#334155")

    f_str = ", ".join(res.feasible_alts)
    e_str = ", ".join(res.eliminated_gate1.keys()) if res.eliminated_gate1 else "None"
    _draw_box(ax, 0.04, 0.62, 0.41, 0.115, "Layer 1: Feasibility & Hard Constraint Gate", f"Feasible Set: [{f_str}]  |  Eliminated: {e_str}\nStatus: {'Single option (MCDM bypassed)' if res.mcdm_bypassed else 'Multi-option -> MCDM active'}", "#EFF6FF", "#1D4ED8")

    low_dmg_a = res.damage_summary_df.loc[res.feasible_alts, "Firma Net C1.4 (USD)" if "Firma Net C1.4 (USD)" in res.damage_summary_df.columns else "Firm Net C1.4 (USD)"].idxmin()
    low_dmg_v = res.damage_summary_df.loc[low_dmg_a, "Firm Net C1.4 (USD)"]
    top_ik_a = res.ikea_summary_df.loc[res.feasible_alts, "Net Assembly Utility"].idxmax()
    top_ik_v = res.ikea_summary_df.loc[top_ik_a, "Net Assembly Utility"]
    _draw_box(ax, 0.51, 0.62, 0.45, 0.115, "Layer 2: Domain Sub-Models (Zero Double-Counting)", f"2A Wood Damage + Return-Box: Lowest C1.4 = {low_dmg_a} (${low_dmg_v:.1f})\n2B Conditional IKEA + Channel: Highest ΔU = {top_ik_a} ({top_ik_v:+.3f})", "#F0FDF4", "#0F766E")

    avg_ci = float(res.crp_report_df["Final CI"].mean()) if not res.crp_report_df.empty else 1.0
    _draw_box(ax, 0.04, 0.45, 0.41, 0.115, "Layer 3: Unified q-ROF Mapping & CRP", f"Single Fuzzy Space: q-ROFS (Auto q_min = {res.q_min})\nCRP Mean Consensus (CI): {avg_ci:.3f} (Target: {res.epsilon_crp:.2f})", "#F5F3FF", "#6D28D9")

    max_cr = float(res.bwm_consistency_df["CR"].max()) if not res.bwm_consistency_df.empty else 0.0
    _draw_box(ax, 0.51, 0.45, 0.45, 0.115, "Layer 4: Hierarchical q-ROF-BWM + Guarded MEREC", f"BWM Max CR = {max_cr:.3f}  |  MEREC: {'Active' if res.merec_active else 'Bypassed'}\nAdaptive Combined Weight: λ = {res.lam:.2f} (5 Main × 4 Sub = 20)", "#FEF3C7", "#B45309")

    m_txt = f"MARCOS Match: {'YES' if res.marcos_agree else 'DIFF'} (ρ={res.marcos_spearman:.2f})"
    _draw_box(ax, 0.04, 0.265, 0.92, 0.125, f"Layer 5: Unified q-ROF Ranking & Diagnostic Engine ({res.primary_engine_name})", f"Mode: {res.decision_mode}  |  Leader: {ALTERNATIVE_LABELS[res.raw_winner]}  |  {m_txt}  |  α={res.alpha_freight:.2f}, β={res.beta_service:.2f}\nDecision Stability Index (DSI): {res.dsi_score:.1f}%  —  {res.confidence_level}", "#ECFDF5", "#047857")

    fb_txt = "Fallback triggered!" if res.fallback_applied else "No operational violation"
    _draw_box(ax, 0.04, 0.065, 0.53, 0.135, "Layer 6: Operational Policy Gate & Final Decision", f"RECOMMENDATION: {ALTERNATIVE_LABELS[res.final_recommendation]}\nStatus: {fb_txt}  |  Top Drivers: {res.top_drivers[0][0]}, {res.top_drivers[1][0]}, {res.top_drivers[2][0]}", "#FEF2F2" if res.fallback_applied else "#E0F2FE", "#B91C1C" if res.fallback_applied else "#0369A1")

    b_txt = "ACTIVE (Updated from new shipment logs)" if res.bayesian_active else "READY (New N=0, prior retained)"
    _draw_box(ax, 0.62, 0.065, 0.34, 0.135, "Layer 7: Bayesian Feedback Loop", f"Beta-Binomial Closed-Loop Learning\n{b_txt}", "#FFF7ED", "#C2410C")

    _draw_arrow(ax, (0.175, 0.778), (0.175, 0.747))
    _draw_arrow(ax, (0.500, 0.778), (0.370, 0.577))
    _draw_arrow(ax, (0.825, 0.778), (0.735, 0.747))
    _draw_arrow(ax, (0.462, 0.677), (0.498, 0.677))
    _draw_arrow(ax, (0.245, 0.608), (0.245, 0.577))
    _draw_arrow(ax, (0.610, 0.608), (0.462, 0.535))
    _draw_arrow(ax, (0.462, 0.507), (0.498, 0.507))
    _draw_arrow(ax, (0.245, 0.438), (0.320, 0.402))
    _draw_arrow(ax, (0.735, 0.438), (0.680, 0.402))
    _draw_arrow(ax, (0.305, 0.253), (0.305, 0.212))
    _draw_arrow(ax, (0.582, 0.132), (0.608, 0.132))
    _draw_arrow(ax, (0.972, 0.132), (0.972, 0.677), color="#C2410C", rad=0.06, ls="--")

    plt.tight_layout(); fig.savefig(target, dpi=300, bbox_inches="tight"); plt.close(fig)
    return target


def plot_ranking_comparison(res: DSSResult, target: Path) -> Path:
    df = res.ranking_df.copy()
    alts = df["Alternative"].tolist()
    def _n(s): a = np.array(s, dtype=float); return a / np.max(a) if np.max(a) > 1e-12 else a

    x, w = np.arange(len(alts)), 0.25
    fig, ax = plt.subplots(figsize=(10.5, 5.6), dpi=300)
    b1 = ax.bar(x - w, _n(df["CoCoSo Score"]), width=w, label="q-ROF-CoCoSo (Standard)", color="#1B365D", edgecolor="white")
    b2 = ax.bar(x, _n(df["TODIM Score"]), width=w, label=f"q-ROF-TODIM (θ={res.theta:.2f})", color="#D97706", edgecolor="white")
    b3 = ax.bar(x + w, _n(df["MARCOS Score"]), width=w, label="q-ROF-MARCOS (Validation)", color="#0F766E", edgecolor="white")

    for bars in (b1, b2, b3):
        for b in bars:
            h = b.get_height()
            ax.text(b.get_x() + b.get_width() / 2, h + 0.018, f"{h:.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")

    for idx, a in enumerate(alts):
        if a == res.final_recommendation:
            ax.axvspan(idx - 0.42, idx + 0.42, color="#DCFCE7", alpha=0.45, zorder=0)
            ax.text(idx, 1.13, "★ RECOMMENDED", ha="center", va="center", fontsize=9.5, fontweight="bold", color="#047857")

    ax.set_xticks(x); ax.set_xticklabels([ALTERNATIVE_LABELS[a] for a in alts], fontsize=9.2, fontweight="bold")
    ax.set_ylim(0, 1.24); ax.set_ylabel("Relative Performance Score (Max = 1.00)", fontsize=10, fontweight="bold")
    ax.set_title(f"Alternative Ranking Comparison ({res.primary_engine_name} Active | DSI: {res.dsi_score:.1f}%)", fontsize=12, fontweight="bold", color="#1B365D", pad=14)
    ax.grid(axis="y", linestyle="--", alpha=0.4); ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    fig.text(0.5, 0.01, f"Order: {res.order_name} | MARCOS Cross-Check: {'AGREED' if res.marcos_agree else 'DIVERGED'} (Spearman ρ = {res.marcos_spearman:.2f}) | {res.confidence_level}", ha="center", fontsize=8.5, color="#475569")
    plt.tight_layout(rect=[0, 0.05, 1, 1]); fig.savefig(target, dpi=300, bbox_inches="tight"); plt.close(fig)
    return target


def plot_criteria_weights(res: DSSResult, target: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(15.0, 5.8), dpi=300)
    mdf = res.main_weights_df
    x, w = np.arange(len(mdf)), 0.26
    ax1.bar(x - w, mdf["Subjective (BWM)"] * 100, w, label="Subjective (q-ROF-BWM)", color="#1B365D")
    ax1.bar(x, mdf["Objective (MEREC)"] * 100, w, label="Objective (MEREC)", color="#D97706")
    ax1.bar(x + w, mdf["Combined Weight"] * 100, w, label=f"Combined (λ={res.lam:.2f})", color="#0F766E")
    for i, v in enumerate(mdf["Combined Weight"] * 100):
        ax1.text(i + w, v + 0.6, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color="#0F766E")

    short_lbl = {"C1": "C1\nEconomy", "C2": "C2\nDamage\nRisk", "C3": "C3\nCustomer\nSatisfaction", "C4": "C4\nOperations", "C5": "C5\nSustain-\nability"}
    ax1.set_xticks(x); ax1.set_xticklabels([short_lbl[c] for c in mdf.index], fontsize=8.5)
    ax1.set_ylabel("Weight (%)", fontsize=10, fontweight="bold"); ax1.set_title("Main Criteria Weights (Subjective vs. Objective vs. Combined)", fontsize=10.8, fontweight="bold", color="#1B365D")
    ax1.grid(axis="y", linestyle="--", alpha=0.4); ax1.legend(fontsize=8.5, frameon=True)

    top10 = res.weights_df.sort_values("Combined Weight", ascending=False).head(10).iloc[::-1]
    lbls = [f"{r['Code']}: {r['Sub-Criterion']}" for _, r in top10.iterrows()]
    vals = top10["Combined Weight"].to_numpy() * 100
    cols = ["#0F766E" if t != "QUAL" else "#7C3AED" for t in top10["Type"]]
    bars = ax2.barh(lbls, vals, color=cols, edgecolor="white")
    for b, v in zip(bars, vals):
        ax2.text(v + 0.25, b.get_y() + b.get_height() / 2, f"{v:.2f}%", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_xlabel("Global Combined Weight (%)", fontsize=10, fontweight="bold"); ax2.set_title("Top 10 Most Influential Sub-Criteria", fontsize=10.8, fontweight="bold", color="#1B365D")
    ax2.set_xlim(0, max(vals) * 1.22); ax2.grid(axis="x", linestyle="--", alpha=0.4)
    plt.tight_layout(); fig.savefig(target, dpi=300, bbox_inches="tight"); plt.close(fig)
    return target


def plot_radar_profile(res: DSSResult, target: Path) -> Path:
    prof = res.main_profile_df
    cats = [f"{c}\n{MAIN_CRITERIA_NAMES[c]}" for c in prof.columns]
    angles = np.linspace(0, 2 * np.pi, len(cats), endpoint=False).tolist(); angles += angles[:1]
    fig, ax = plt.subplots(figsize=(7.8, 7.2), subplot_kw={"polar": True}, dpi=300)
    for a in prof.index:
        vals = prof.loc[a].to_numpy(dtype=float).tolist(); vals += vals[:1]
        lw = 3.0 if a == res.final_recommendation else 1.8
        al = 0.22 if a == res.final_recommendation else 0.08
        ax.plot(angles, vals, linewidth=lw, label=f"{ALTERNATIVE_LABELS[a]} {'★' if a == res.final_recommendation else ''}", color=ALT_COLORS.get(a))
        ax.fill(angles, vals, alpha=al, color=ALT_COLORS.get(a))
    ax.set_xticks(angles[:-1]); ax.set_xticklabels(cats, fontsize=9.5, fontweight="bold", color="#1E293B")
    ax.set_ylim(0, 1.0); ax.set_yticks([0.2, 0.4, 0.6, 0.8, 1.0]); ax.set_yticklabels(["0.2", "0.4", "0.6", "0.8", "1.0"], fontsize=8, color="#64748B")
    ax.set_title(f"Alternative Performance Profile Across 5 Dimensions (q={res.q_min})", fontsize=11.8, fontweight="bold", color="#1B365D", pad=22)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=2, frameon=True, fontsize=9)
    plt.tight_layout(); fig.savefig(target, dpi=300, bbox_inches="tight"); plt.close(fig)
    return target


def plot_sensitivity_and_robustness(res: DSSResult, target: Path) -> Path:
    fig, axes = plt.subplots(2, 2, figsize=(13.0, 9.0), dpi=300)
    alts = res.feasible_alts

    ax = axes[0, 0]
    for a in alts:
        if a in res.sens_lambda_df.columns:
            ax.plot(res.sens_lambda_df["lambda"], res.sens_lambda_df[a], marker="o", linewidth=2.2, label=a, color=ALT_COLORS[a])
    ax.axvline(res.lam, color="#DC2626", linestyle="--", linewidth=1.2, label=f"Active λ={res.lam:.2f}")
    ax.set_title(f"(a) Subjective-Objective Balance (λ) Sensitivity ({res.primary_engine_name})", fontsize=10.3, fontweight="bold", color="#1B365D")
    ax.set_xlabel("λ (Subjective Share)"); ax.set_ylabel("Primary Engine Score"); ax.grid(True, linestyle="--", alpha=0.4); ax.legend(fontsize=8)

    ax = axes[0, 1]
    for a in alts:
        if a in res.sens_q_df.columns:
            ax.plot(res.sens_q_df["q"], res.sens_q_df[a], marker="s", linewidth=2.2, label=a, color=ALT_COLORS[a])
    ax.set_xticks(res.sens_q_df["q"].tolist())
    ax.set_title("(b) q-ROF Parameter (q) Sensitivity", fontsize=10.3, fontweight="bold", color="#1B365D")
    ax.set_xlabel("q Parameter (q_min, q_min+1, q_min+2)"); ax.set_ylabel("Primary Engine Score"); ax.grid(True, linestyle="--", alpha=0.4); ax.legend(fontsize=8)

    ax = axes[1, 0]
    for a in alts:
        if a in res.sens_theta_df.columns:
            ax.plot(res.sens_theta_df["theta"], res.sens_theta_df[a], marker="^", linewidth=2.2, label=a, color=ALT_COLORS[a])
    ax.axvline(res.theta, color="#DC2626", linestyle="--", linewidth=1.2, label=f"Active θ={res.theta:.2f}")
    ax.set_title("(c) Behavioral Loss Aversion (θ — TODIM) Sensitivity", fontsize=10.3, fontweight="bold", color="#1B365D")
    ax.set_xlabel("θ (Lower θ = Higher Loss Aversion)"); ax.set_ylabel("TODIM Prestige Score"); ax.grid(True, linestyle="--", alpha=0.4); ax.legend(fontsize=8)

    ax = axes[1, 1]
    q_ret = float((res.sens_q_df["Winner"] == res.raw_winner).mean() * 100.0) if not res.sens_q_df.empty else 100.0
    m_pct = (0.6 * int(res.marcos_agree) + 0.4 * max(0.0, (res.marcos_spearman + 1.0) / 2.0)) * 100.0
    metrics = ["TOTAL DSI (%)", "Rank Reversal Test", "MARCOS Validation", "±20% Weight & λ Test", "q Parameter Stability"]
    scores = [res.dsi_score, res.rank_reversal_rate * 100.0, m_pct, res.perturbation_retention * 100.0, q_ret]
    cols = ["#047857" if p >= 80 else ("#D97706" if p >= 60 else "#DC2626") for p in scores]
    bars = ax.barh(metrics, scores, color=cols, edgecolor="white")
    for b, p in zip(bars, scores):
        ax.text(min(p + 1.8, 102), b.get_y() + b.get_height() / 2, f"{p:.1f}%", va="center", fontsize=9, fontweight="bold")
    ax.axvline(80, color="#047857", linestyle=":", linewidth=1.2); ax.set_xlim(0, 114); ax.set_xlabel("Stability / Agreement (%)")
    ax.set_title(f"(d) Decision Stability Index — {res.confidence_level}", fontsize=10.3, fontweight="bold", color="#1B365D"); ax.grid(axis="x", linestyle="--", alpha=0.4)

    fig.suptitle(f"Sensitivity & Robustness Report — {res.order_name}", fontsize=13, fontweight="bold", color="#1B365D", y=0.99)
    plt.tight_layout(rect=[0, 0, 1, 0.96]); fig.savefig(target, dpi=300, bbox_inches="tight"); plt.close(fig)
    return target


def plot_damage_and_ikea(res: DSSResult, target: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.8, 5.6), dpi=300)
    dh = res.damage_breakdown_df; alts = dh.index.tolist(); x = np.arange(len(alts))
    mechs = [("del", "Delamination", "#B91C1C"), ("nem", "Moisture / Swelling", "#0284C7"), ("yuz", "Surface Damage", "#D97706"), ("bag", "Fastener Loosening", "#7C3AED"), ("return_box", "Return-Box Scrap Loss", "#475569")]
    bot = np.zeros(len(alts))
    for k, lbl, col in mechs:
        if k in dh.columns:
            vals = dh[k].to_numpy(dtype=float)
            ax1.bar(x, vals, bottom=bot, label=lbl, color=col, edgecolor="white", width=0.55)
            bot += vals
    for i, top in enumerate(bot):
        tag = " (Elim.)" if alts[i] not in res.feasible_alts else ""
        ax1.text(i, top + max(bot) * 0.025, f"${top:.1f}{tag}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels([ALTERNATIVE_LABELS[a] for a in alts], fontsize=8.3, rotation=10)
    ax1.set_ylabel("Expected Damage & Return-Box Cost (USD/unit)", fontsize=9.3, fontweight="bold"); ax1.set_ylim(0, max(bot) * 1.38)
    ax1.set_title(f"Sub-Model 2A: Four-Mechanism Wood Damage + Return-Box{' [Bayesian]' if res.bayesian_active else ''}", fontsize=10.1, fontweight="bold", color="#1B365D")
    ax1.grid(axis="y", linestyle="--", alpha=0.4); ax1.legend(loc="upper right", fontsize=7.8, frameon=True, ncol=2)

    di = res.ikea_summary_df; pc_g = np.linspace(0.0, 1.0, 100)
    for er, ls, col in [(0.35, "--", "#94A3B8"), (0.85, ":", "#CBD5E1")]:
        ax2.plot(pc_g, res.ikea_gamma * er * pc_g - res.ikea_delta * er * (1.0 - pc_g), linestyle=ls, color=col, linewidth=1.3, label=f"Ref Effort E={er:.2f}")
    thr = res.ikea_delta / (res.ikea_gamma + res.ikea_delta)
    ax2.axhline(0.0, color="#334155", linewidth=1.0); ax2.axvline(thr, color="#DC2626", linestyle="--", linewidth=1.2, label=f"Threshold P_suc·C_comp={thr:.2f}")
    ax2.axvspan(thr, 1.0, color="#DCFCE7", alpha=0.35); ax2.axvspan(0.0, thr, color="#FEE2E2", alpha=0.30)

    offsets = {"A1": (-84, -32), "A2": (-58, 18), "A3": (-18, -22), "A4": (-155, -24)}
    for a in di.index:
        pcv, uv, ev = float(di.loc[a, "P_suc * C_comp"]), float(di.loc[a, "Net Assembly Utility"]), float(di.loc[a, "Effort (E)"])
        ax2.scatter(pcv, uv, s=130, color=ALT_COLORS[a], edgecolor="black", linewidth=1.0, zorder=5)
        ax2.annotate(f"{a} (E={ev:.2f}, ΔU={uv:+.2f})", (pcv, uv), textcoords="offset points", xytext=offsets.get(a, (-30, 12)), fontsize=8.3, fontweight="bold", color=ALT_COLORS[a], arrowprops={"arrowstyle": "-", "color": "#94A3B8", "lw": 0.8})
    ax2.set_xlim(0.25, 1.05); ax2.set_xlabel("Success × Competence Product (P_suc · C_comp)", fontsize=9.3, fontweight="bold"); ax2.set_ylabel("Net Assembly Utility (ΔU)", fontsize=9.3, fontweight="bold")
    ax2.set_title("Sub-Model 2B: Conditional IKEA Effect (Value vs. Penalty Zones)", fontsize=10.3, fontweight="bold", color="#1B365D")
    ax2.grid(True, linestyle="--", alpha=0.4); ax2.legend(loc="lower right", fontsize=8, frameon=True)
    plt.tight_layout(); fig.savefig(target, dpi=300, bbox_inches="tight"); plt.close(fig)
    return target


def plot_cost_pass_through(res: DSSResult, target: Path) -> Path:
    fig, axes = plt.subplots(2, 2, figsize=(13.8, 8.8), dpi=300)
    df_f = res.pass_through_df; grid = np.linspace(0.0, 1.0, 21)

    ax = axes[0, 0]
    for a in res.feasible_alts:
        en, sb, wtp = float(df_f.loc[a, "Extra Freight Delta (USD)"]), float(df_f.loc[a, "Service/Install Base (USD)"]), float(df_f.loc[a, "Customer WTP (USD)"])
        ax.plot(grid, wtp - (res.base_price_usd + grid * en + res.beta_service * sb), linewidth=2.3, label=ALTERNATIVE_LABELS[a], color=ALT_COLORS[a])
    ax.axhline(0.0, color="#DC2626", linestyle=":", linewidth=1.1); ax.axvline(res.alpha_freight, color="#334155", linestyle="--", linewidth=1.2, label=f"Active α={res.alpha_freight:.2f}")
    ax.set_xlabel("Freight Pass-Through α (0=Firm, 1=Customer)", fontsize=9.2, fontweight="bold"); ax.set_ylabel("Net Consumer Surplus C3.4 (USD)", fontsize=9.2, fontweight="bold")
    ax.set_title(f"(a) Impact of Freight Pass-Through (α) on Consumer Surplus (β={res.beta_service:.2f})", fontsize=10.1, fontweight="bold", color="#1B365D"); ax.grid(True, linestyle="--", alpha=0.4); ax.legend(fontsize=7.8)

    ax = axes[0, 1]
    for a in res.feasible_alts:
        en, sb, wtp = float(df_f.loc[a, "Extra Freight Delta (USD)"]), float(df_f.loc[a, "Service/Install Base (USD)"]), float(df_f.loc[a, "Customer WTP (USD)"])
        ax.plot(grid, wtp - (res.base_price_usd + res.alpha_freight * en + grid * sb), linewidth=2.3, label=ALTERNATIVE_LABELS[a], color=ALT_COLORS[a])
    ax.axhline(0.0, color="#DC2626", linestyle=":", linewidth=1.1); ax.axvline(res.beta_service, color="#334155", linestyle="--", linewidth=1.2, label=f"Active β={res.beta_service:.2f}")
    ax.set_xlabel("Service & Installation Pass-Through β (0=Free, 1=Customer)", fontsize=9.2, fontweight="bold"); ax.set_ylabel("Net Consumer Surplus C3.4 (USD)", fontsize=9.2, fontweight="bold")
    ax.set_title(f"(b) Impact of Service/Install Pass-Through (β) on Consumer Surplus (α={res.alpha_freight:.2f})", fontsize=10.1, fontweight="bold", color="#1B365D"); ax.grid(True, linestyle="--", alpha=0.4); ax.legend(fontsize=7.8)

    ax = axes[1, 0]
    for a in res.feasible_alts:
        if a in res.sens_alpha_df.columns:
            ax.plot(res.sens_alpha_df["alpha"], res.sens_alpha_df[a], marker="o", linewidth=2.3, label=a, color=ALT_COLORS[a])
    ax.axvline(res.alpha_freight, color="#DC2626", linestyle="--", linewidth=1.2, label=f"Active α={res.alpha_freight:.2f}")
    ax.set_xlabel("Freight Pass-Through α", fontsize=9.2, fontweight="bold"); ax.set_ylabel(f"Primary Score ({res.primary_engine_name})", fontsize=9.2, fontweight="bold")
    ax.set_title("(c) DSS Decision Sensitivity to Freight Pass-Through (α)", fontsize=10.1, fontweight="bold", color="#1B365D"); ax.grid(True, linestyle="--", alpha=0.4); ax.legend(fontsize=8)

    ax = axes[1, 1]
    for a in res.feasible_alts:
        if a in res.sens_beta_df.columns:
            ax.plot(res.sens_beta_df["beta"], res.sens_beta_df[a], marker="s", linewidth=2.3, label=a, color=ALT_COLORS[a])
    ax.axvline(res.beta_service, color="#DC2626", linestyle="--", linewidth=1.2, label=f"Active β={res.beta_service:.2f}")
    ax.set_xlabel("Service & Installation Pass-Through β", fontsize=9.2, fontweight="bold"); ax.set_ylabel(f"Primary Score ({res.primary_engine_name})", fontsize=9.2, fontweight="bold")
    ax.set_title("(d) DSS Decision Sensitivity to Service Pass-Through (β)", fontsize=10.1, fontweight="bold", color="#1B365D"); ax.grid(True, linestyle="--", alpha=0.4); ax.legend(fontsize=8)

    fig.suptitle(f"Freight (α) & Technical Service/Installation (β) Cost Pass-Through Analysis (Base: ${res.base_price_usd:,.0f} | A4 Install: ${res.install_fee_a4_usd:,.0f})", fontsize=12.0, fontweight="bold", color="#1B365D", y=0.99)
    plt.tight_layout(rect=[0, 0, 1, 0.96]); fig.savefig(target, dpi=300, bbox_inches="tight"); plt.close(fig)
    return target


def plot_policy_map(res: DSSResult, target: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14.5, 5.8), gridspec_kw={"width_ratios": [1.35, 1.0]}, dpi=300)
    hdf = res.policy_map_df
    k2n = {"A1": 0, "A2": 1, "A3": 2, "A4": 3}
    mat = np.array([[k2n.get(str(hdf.iloc[r, c]), 1) for c in range(hdf.shape[1])] for r in range(hdf.shape[0])])
    ax1.imshow(mat, cmap=ListedColormap([ALT_COLORS["A1"], ALT_COLORS["A2"], ALT_COLORS["A3"], ALT_COLORS["A4"]]), vmin=-0.5, vmax=3.5, aspect="auto", alpha=0.88)
    for r in range(hdf.shape[0]):
        for c in range(hdf.shape[1]):
            ax1.text(c, r, str(hdf.iloc[r, c]), ha="center", va="center", color="white", fontsize=9.5, fontweight="bold")

    dists = [int(c.replace(" km", "")) for c in hdf.columns]
    qtys = [int(q) for q in hdf.index]
    ax1.scatter(int(np.argmin([abs(d - res.ref_distance_km) for d in dists])), int(np.argmin([abs(q - res.order_qty) for q in qtys])), s=380, facecolors="none", edgecolors="#FEF08A", linewidths=2.8, zorder=6)
    ax1.set_xticks(np.arange(len(hdf.columns))); ax1.set_xticklabels(hdf.columns, fontsize=8.8, fontweight="bold")
    ax1.set_yticks(np.arange(len(hdf.index))); ax1.set_yticklabels([f"{q} units" for q in hdf.index], fontsize=8.8, fontweight="bold")
    ax1.set_xlabel("Transport Distance (km)", fontsize=10, fontweight="bold"); ax1.set_ylabel("Order / Batch Size", fontsize=10, fontweight="bold")
    ax1.set_title(f"2D Managerial Policy Map (Yellow Ring: Current Order ≈ {res.ref_distance_km:.0f} km, {res.order_qty} units)", fontsize=10.1, fontweight="bold", color="#1B365D")
    ax1.set_xticks(np.arange(-0.5, len(hdf.columns), 1), minor=True); ax1.set_yticks(np.arange(-0.5, len(hdf.index), 1), minor=True)
    ax1.grid(which="minor", color="white", linestyle="-", linewidth=1.6); ax1.tick_params(which="minor", bottom=False, left=False)

    tdf = res.domain_mechanics_df; alts = tdf.index.tolist(); yp = np.arange(len(alts))
    rvals = tdf["Return-Box Scrap Loss (USD)"].to_numpy(dtype=float)
    bars = ax2.barh(yp, rvals, color=[ALT_COLORS[a] for a in alts], edgecolor="white", height=0.52)
    for b, v in zip(bars, rvals):
        ax2.text(v + max(max(rvals), 0.5) * 0.03, b.get_y() + b.get_height() / 2, f"${v:.2f}", va="center", fontsize=9, fontweight="bold")
    ax2.set_yticks(yp); ax2.set_yticklabels([ALTERNATIVE_LABELS[a] for a in alts], fontsize=8.6, fontweight="bold")
    ax2.set_xlim(0, max(max(rvals), 1.0) * 1.28); ax2.set_xlabel("Post-Assembly Return Scrap Loss (USD/unit)", fontsize=9.2, fontweight="bold")
    ax2.set_title(f"Return-Box Disassembly Scrap Loss (Return Rate: {res.return_rate_pct:.1f}%)", fontsize=10.3, fontweight="bold", color="#1B365D"); ax2.grid(axis="x", linestyle="--", alpha=0.4)
    info = f"Active Field Profiles:\n• Set Size: {res.units_per_set} chairs (Fatigue + Nested)\n• Climate: {res.climate_profile} ({res.exposure_days} d)\n• Channel: {res.channel_type}\n• Pass-Through: α={res.alpha_freight:.2f}, β={res.beta_service:.2f}"
    ax2.text(0.97, 0.05, info, transform=ax2.transAxes, ha="right", va="bottom", fontsize=8.1, bbox={"boxstyle": "round,pad=0.45", "facecolor": "#F8FAFC", "edgecolor": "#CBD5E0"})

    fig.suptitle(f"Managerial Policy Map & 5 Domain Mechanics — {res.order_name}", fontsize=12.5, fontweight="bold", color="#1B365D", y=0.99)
    plt.tight_layout(rect=[0, 0, 1, 0.95]); fig.savefig(target, dpi=300, bbox_inches="tight"); plt.close(fig)
    return target


def generate_all_figures(res: DSSResult, out_dir: Path) -> List[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    return [
        plot_architecture_diagram(res, out_dir / "01_dss_architecture_diagram.png"),
        plot_ranking_comparison(res, out_dir / "02_alternative_ranking_comparison.png"),
        plot_criteria_weights(res, out_dir / "03_criteria_weights_hierarchy.png"),
        plot_radar_profile(res, out_dir / "04_main_criteria_radar_profile.png"),
        plot_sensitivity_and_robustness(res, out_dir / "05_sensitivity_and_robustness.png"),
        plot_damage_and_ikea(res, out_dir / "06_damage_and_ikea_submodels.png"),
        plot_cost_pass_through(res, out_dir / "07_cost_pass_through_alpha_beta.png"),
        plot_policy_map(res, out_dir / "08_managerial_policy_map.png"),
    ]
