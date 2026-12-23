"""
Laminated Beech Chair — 7-Layer Unified q-ROF Decision Support System (DSS) Engine (English).
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
from typing import Any, Dict, List, Tuple

import numpy as np
import openpyxl
import pandas as pd
from scipy.optimize import linprog
from scipy.stats import spearmanr


ALTERNATIVE_LABELS: Dict[str, str] = {
    "A1": "A1: Fully Assembled",
    "A2": "A2: Semi-Assembled (SKD)",
    "A3": "A3: Ready-to-Assemble (RTA)",
    "A4": "A4: Flat-Pack + Regional Assembly",
}

# Supports both English (VL, L, M, H, VH) and Turkish (CL, D, O, Y, CY) codes
PLTS_SCALE: Dict[str, Tuple[float, float]] = {
    "VL": (0.15, 0.85),
    "L": (0.35, 0.65),
    "M": (0.55, 0.45),
    "H": (0.75, 0.25),
    "VH": (0.90, 0.10),
    "CL": (0.15, 0.85),
    "D": (0.35, 0.65),
    "O": (0.55, 0.45),
    "Y": (0.75, 0.25),
    "CY": (0.90, 0.10),
}

BWM_CI_TABLE: Dict[int, float] = {
    1: 0.00, 2: 0.44, 3: 1.00, 4: 1.63, 5: 2.30, 6: 3.00, 7: 3.73, 8: 4.47, 9: 5.23,
}

CRITERIA_DEFS: List[Tuple[str, str, str, str, str, str]] = [
    ("C1.1", "C1", "Packaging material cost", "MIN", "USD/unit", "QUANT"),
    ("C1.2", "C1", "Freight and logistics cost (net)", "MIN", "USD/unit", "QUANT"),
    ("C1.3", "C1", "Factory assembly & packing labor", "MIN", "USD/unit", "QUANT"),
    ("C1.4", "C1", "Expected net damage & service cost", "MIN", "USD/unit", "SUBMODEL"),
    ("C2.1", "C2", "Delamination probability", "MIN", "Prob", "SUBMODEL"),
    ("C2.2", "C2", "Moisture swelling-deformation risk", "MIN", "Prob", "SUBMODEL"),
    ("C2.3", "C2", "Surface & fastener damage risk", "MIN", "Prob", "SUBMODEL"),
    ("C2.4", "C2", "Technical repairability index", "MAX", "PLTS", "QUAL"),
    ("C3.1", "C3", "Net assembly utility (IKEA & Reputation)", "MAX", "Utility", "SUBMODEL"),
    ("C3.2", "C3", "Delivery & packaging satisfaction", "MAX", "1-5 Survey", "QUANT"),
    ("C3.3", "C3", "After-sales support perception", "MAX", "PLTS", "QUAL"),
    ("C3.4", "C3", "Net Consumer Surplus (Price-Value)", "MAX", "USD", "QUANT"),
    ("C4.1", "C4", "Order fulfillment lead time", "MIN", "days", "QUANT"),
    ("C4.2", "C4", "Warehouse & vehicle volume usage", "MIN", "m3/unit", "QUANT"),
    ("C4.3", "C4", "Missing / defective fastener rate", "MIN", "%", "QUANT"),
    ("C4.4", "C4", "Reshipment & reverse logistics rate", "MIN", "%", "QUANT"),
    ("C5.1", "C5", "Packaging material consumption", "MIN", "kg/unit", "QUANT"),
    ("C5.2", "C5", "Transport carbon emissions", "MIN", "kg CO2e/unit", "QUANT"),
    ("C5.3", "C5", "Non-repairable wood component scrap", "MIN", "%", "QUANT"),
    ("C5.4", "C5", "Packaging recyclability ratio", "MAX", "%", "QUANT"),
]

MAIN_CRITERIA_NAMES: Dict[str, str] = {
    "C1": "Economy",
    "C2": "Damage Risk",
    "C3": "Customer Satisfaction",
    "C4": "Operations",
    "C5": "Sustainability",
}

CLIMATE_FACTOR: Dict[str, float] = {
    "DRY_DOMESTIC": 0.85,
    "TEMPERATE_MIXED": 1.00,
    "HUMID_COASTAL": 1.45,
    "MARITIME_CONTAINER": 1.85,
}
HYGRO_ALT_SENS: Dict[str, float] = {"A1": 1.12, "A2": 1.00, "A3": 0.90, "A4": 0.92}
NESTED_VOL_SAVING: Dict[str, float] = {"A1": 0.05, "A2": 0.22, "A3": 0.15, "A4": 0.15}
RETURN_SCRAP_RATE: Dict[str, float] = {"A1": 0.10, "A2": 0.35, "A3": 0.78, "A4": 0.25}
CHANNEL_REP_PENALTY: Dict[str, float] = {"B2C_ECOMMERCE": 0.35, "EXPORT_DEALER": 0.15, "B2B_CORPORATE": 0.05}


@dataclass
class DSSResult:
    input_file: Path
    order_name: str
    product_code: str
    order_qty: int
    decision_mode: str
    theta: float
    lam: float
    epsilon_crp: float
    q_min: int
    base_price_usd: float
    alpha_freight: float
    install_fee_a4_usd: float
    beta_service: float
    units_per_set: int
    return_rate_pct: float
    climate_profile: str
    exposure_days: int
    channel_type: str
    ref_distance_km: float

    feasible_alts: List[str]
    eliminated_gate1: Dict[str, str]
    mcdm_bypassed: bool

    damage_summary_df: pd.DataFrame
    damage_breakdown_df: pd.DataFrame
    bayesian_active: bool
    bayesian_diff_df: pd.DataFrame
    ikea_summary_df: pd.DataFrame
    ikea_gamma: float
    ikea_delta: float

    crp_report_df: pd.DataFrame
    raw_matrix_df: pd.DataFrame
    qrof_mu_df: pd.DataFrame
    qrof_nu_df: pd.DataFrame
    qrof_score_df: pd.DataFrame

    bwm_consistency_df: pd.DataFrame
    merec_active: bool
    merec_note: str
    weights_df: pd.DataFrame
    main_weights_df: pd.DataFrame

    ranking_df: pd.DataFrame
    primary_engine_name: str
    marcos_agree: bool
    marcos_spearman: float
    sens_q_df: pd.DataFrame
    sens_lambda_df: pd.DataFrame
    sens_theta_df: pd.DataFrame
    sens_alpha_df: pd.DataFrame
    sens_beta_df: pd.DataFrame
    pass_through_df: pd.DataFrame
    domain_mechanics_df: pd.DataFrame
    policy_map_df: pd.DataFrame
    perturbation_retention: float
    rank_reversal_rate: float
    rank_reversal_detail: str
    dsi_score: float
    confidence_level: str
    main_profile_df: pd.DataFrame

    policy_violations: Dict[str, List[str]]
    raw_winner: str
    final_recommendation: str
    fallback_applied: bool
    top_drivers: List[Tuple[str, str, float]]
    rationale: str


def _num(val: Any, default: float = 0.0) -> float:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return default
    if isinstance(val, (int, float, np.number)):
        return float(val)
    try:
        return float(str(val).strip().replace(",", "."))
    except ValueError:
        return default


def _is_yes(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    return str(val or "").strip().upper() in {"YES", "Y", "TRUE", "1", "EVET", "E"}


def _parse_plts(expr: Any) -> Tuple[float, float]:
    if expr is None:
        return (0.50, 0.50)
    if isinstance(expr, (int, float)):
        v = float(np.clip((float(expr) - 1.0) / 8.0, 0.05, 0.95))
        return (v, 1.0 - v)

    txt = str(expr).strip().upper()
    if not txt:
        return (0.50, 0.50)

    matches = re.findall(r"(VH|VL|CY|CL|H|M|L|Y|O|D)\s*\(\s*([0-9]+(?:[.,][0-9]+)?)\s*\)", txt)
    if matches:
        mu_s, nu_s, p_s = 0.0, 0.0, 0.0
        for term, p_str in matches:
            p = float(p_str.replace(",", "."))
            m, n = PLTS_SCALE[term]
            mu_s += p * m
            nu_s += p * n
            p_s += p
        if p_s > 1.0:
            mu_s /= p_s
            nu_s /= p_s
        return (float(np.clip(mu_s, 0.05, 0.95)), float(np.clip(nu_s, 0.05, 0.95)))

    if txt in PLTS_SCALE:
        return PLTS_SCALE[txt]

    try:
        v = float(np.clip((float(txt.replace(",", ".")) - 1.0) / 8.0, 0.05, 0.95))
        return (v, 1.0 - v)
    except ValueError:
        return (0.50, 0.50)


def _run_crp(expert_vals: List[Tuple[float, float]], weights: np.ndarray, epsilon: float = 0.85, max_rounds: int = 5):
    w = weights / np.sum(weights)
    x = np.array(expert_vals, dtype=float)

    def _ci(mat: np.ndarray) -> float:
        if len(mat) <= 1:
            return 1.0
        dists = [0.5 * (abs(mat[i, 0] - mat[j, 0]) + abs(mat[i, 1] - mat[j, 1])) for i in range(len(mat)) for j in range(i + 1, len(mat))]
        return float(1.0 - np.mean(dists))

    ci0 = _ci(x)
    ci_cur = ci0
    rounds = 0
    while ci_cur < epsilon and rounds < max_rounds and len(x) > 1:
        rounds += 1
        grp = np.sum(x * w[:, None], axis=0)
        idx = int(np.argmax(np.linalg.norm(x - grp, axis=1)))
        x[idx] = 0.65 * x[idx] + 0.35 * grp
        ci_cur = _ci(x)

    agg = np.sum(x * w[:, None], axis=0)
    return (float(np.clip(agg[0], 0.05, 0.95)), float(np.clip(agg[1], 0.05, 0.95))), ci0, ci_cur, rounds


def _solve_bwm(a_B: np.ndarray, a_W: np.ndarray, idx_B: int, idx_W: int) -> Tuple[np.ndarray, float, float]:
    n = len(a_B)
    c = np.zeros(n + 1)
    c[-1] = 1.0
    A_ub, b_ub = [], []
    for j in range(n):
        if j != idx_B:
            r1 = np.zeros(n + 1); r1[idx_B] = 1.0; r1[j] = -a_B[j]; r1[-1] = -1.0
            r2 = np.zeros(n + 1); r2[idx_B] = -1.0; r2[j] = a_B[j]; r2[-1] = -1.0
            A_ub.extend([r1, r2]); b_ub.extend([0.0, 0.0])
        if j != idx_W:
            r3 = np.zeros(n + 1); r3[j] = 1.0; r3[idx_W] = -a_W[j]; r3[-1] = -1.0
            r4 = np.zeros(n + 1); r4[j] = -1.0; r4[idx_W] = a_W[j]; r4[-1] = -1.0
            A_ub.extend([r3, r4]); b_ub.extend([0.0, 0.0])

    A_eq = np.ones((1, n + 1)); A_eq[0, -1] = 0.0
    res = linprog(c, A_ub=np.array(A_ub), b_ub=np.array(b_ub), A_eq=A_eq, b_eq=np.array([1.0]), bounds=[(1e-4, 1.0)] * n + [(0.0, None)], method="highs")
    if not res.success:
        return np.ones(n) / n, 0.0, 0.0
    w = res.x[:n] / np.sum(res.x[:n])
    xi = float(res.x[-1])
    ci = BWM_CI_TABLE.get(int(np.clip(round(float(a_B[idx_W])), 1, 9)), 5.23)
    return w, xi, float(xi / ci) if ci > 0 else 0.0


def _qrof_score(mu: np.ndarray, nu: np.ndarray, q: int) -> np.ndarray:
    return np.clip(0.5 * (1.0 + np.power(mu, q) - np.power(nu, q)), 1e-6, 1.0)


def _qrof_cocoso(mu: np.ndarray, nu: np.ndarray, w: np.ndarray, q: int, tau: float = 0.5):
    mu_s = np.clip(mu, 1e-6, 1.0 - 1e-6)
    nu_s = np.clip(nu, 1e-6, 1.0 - 1e-6)
    mu_wa = np.power(1.0 - np.prod(np.power(1.0 - np.power(mu_s, q), w[None, :]), axis=1), 1.0 / q)
    nu_wa = np.prod(np.power(nu_s, w[None, :]), axis=1)
    S = _qrof_score(mu_wa, nu_wa, q)

    mu_wg = np.prod(np.power(mu_s, w[None, :]), axis=1)
    nu_wg = np.power(1.0 - np.prod(np.power(1.0 - np.power(nu_s, q), w[None, :]), axis=1), 1.0 / q)
    P = _qrof_score(mu_wg, nu_wg, q)

    k_a = (S + P) / np.sum(S + P)
    k_b = (S / np.min(S)) + (P / np.min(P))
    k_c = (tau * S + (1.0 - tau) * P) / (tau * np.max(S) + (1.0 - tau) * np.max(P))
    return np.power(k_a * k_b * k_c, 1.0 / 3.0) + (k_a + k_b + k_c) / 3.0


def _qrof_todim(mu: np.ndarray, nu: np.ndarray, w: np.ndarray, q: int, theta: float = 2.25) -> np.ndarray:
    m, n = mu.shape
    sc = _qrof_score(mu, nu, q)
    pi_q = np.clip(1.0 - np.power(mu, q) - np.power(nu, q), 0.0, 1.0)
    w_r = w / np.max(w)
    sum_wr = np.sum(w_r)
    delta = np.zeros(m)
    for i in range(m):
        tot = 0.0
        for k in range(m):
            if i == k:
                continue
            for j in range(n):
                d = 0.5 * (abs(mu[i, j] ** q - mu[k, j] ** q) + abs(nu[i, j] ** q - nu[k, j] ** q) + abs(pi_q[i, j] - pi_q[k, j]))
                diff = sc[i, j] - sc[k, j]
                if diff > 1e-12:
                    tot += np.sqrt((w_r[j] / sum_wr) * d)
                elif diff < -1e-12:
                    tot += -(1.0 / theta) * np.sqrt((sum_wr / max(w_r[j], 1e-9)) * d)
        delta[i] = tot
    if np.max(delta) - np.min(delta) < 1e-12:
        return np.ones(m) * 0.5
    return (delta - np.min(delta)) / (np.max(delta) - np.min(delta))


def _qrof_marcos(mu: np.ndarray, nu: np.ndarray, w: np.ndarray, q: int) -> np.ndarray:
    sc = _qrof_score(mu, nu, q)
    s_i = np.sum(sc * w[None, :], axis=1)
    s_ai = float(np.sum(_qrof_score(np.max(mu, axis=0), np.min(nu, axis=0), q) * w))
    s_aai = float(np.sum(_qrof_score(np.min(mu, axis=0), np.max(nu, axis=0), q) * w))
    kp = s_i / max(s_ai, 1e-9)
    km = s_i / max(s_aai, 1e-9)
    fp = km / np.maximum(kp + km, 1e-9)
    fm = kp / np.maximum(kp + km, 1e-9)
    denom = 1.0 + (1.0 - fp) / np.maximum(fp, 1e-9) + (1.0 - fm) / np.maximum(fm, 1e-9)
    return (kp + km) / denom


def _guarded_merec(score_mat: np.ndarray, quant_mask: np.ndarray, w_sub: np.ndarray):
    m, n = score_mat.shape
    if m < 3:
        return w_sub.copy(), False, "Guarded MEREC bypassed (feasible alternatives < 3; lambda set to 1.0)."
    q_idx = [j for j in range(n) if quant_mask[j] and np.std(score_mat[:, j]) > 1e-4]
    if len(q_idx) < 2:
        return w_sub.copy(), False, "Insufficient discriminating quantitative criteria; subjective weights retained."
    sub = np.clip(score_mat[:, q_idx], 1e-6, 1.0)
    neg_ln = np.abs(np.log(sub))
    s_i = np.log(1.0 + np.mean(neg_ln, axis=1))
    e_vec = np.zeros(len(q_idx))
    for lj in range(len(q_idx)):
        mask = np.ones(len(q_idx), dtype=bool); mask[lj] = False
        s_p = np.log(1.0 + np.mean(neg_ln[:, mask], axis=1))
        e_vec[lj] = float(np.sum(np.abs(s_p - s_i)))
    if np.sum(e_vec) < 1e-12:
        return w_sub.copy(), False, "Zero MEREC removal effects; subjective weights retained."
    w_o_sub = e_vec / np.sum(e_vec)
    w_obj = w_sub.copy()
    sub_share = float(np.sum(w_sub[q_idx]))
    for lj, oj in enumerate(q_idx):
        w_obj[oj] = w_o_sub[lj] * sub_share
    return w_obj / np.sum(w_obj), True, f"Guarded MEREC active across {len(q_idx)} quantitative/sub-model criteria."


def _combine_weights(w_s: np.ndarray, w_o: np.ndarray, lam: float) -> np.ndarray:
    raw = np.power(np.clip(w_s, 1e-6, 1.0), lam) * np.power(np.clip(w_o, 1e-6, 1.0), 1.0 - lam)
    return raw / np.sum(raw)


def run_dss(excel_path: Path) -> DSSResult:
    excel_path = Path(excel_path)
    wb = openpyxl.load_workbook(excel_path, data_only=True)

    ws1 = wb["1_Order_and_Constraints"]
    omap = {str(ws1.cell(r, 1).value).strip(): ws1.cell(r, 2).value for r in range(3, ws1.max_row + 1) if ws1.cell(r, 1).value}

    order_name = str(omap.get("Order / Product Name", excel_path.stem))
    product_code = str(omap.get("Product Family Code", "LBC-001"))
    order_qty = int(_num(omap.get("Order Quantity (units)"), 100))
    decision_mode = str(omap.get("Decision Mode", "STANDARD")).strip().upper()
    if decision_mode not in {"STANDARD", "LOSS_AVERSE"}:
        decision_mode = "STANDARD"
    theta = float(np.clip(_num(omap.get("Loss Aversion (theta)"), 2.25), 0.5, 10.0))
    lam_in = float(np.clip(_num(omap.get("Subjective-Objective Balance (lambda)"), 0.60), 0.50, 1.00))
    epsilon_crp = float(np.clip(_num(omap.get("CRP Consensus Threshold (epsilon)"), 0.85), 0.50, 0.99))

    joints_ok = _is_yes(omap.get("Joints Suitable for RTA Disassembly?", "YES"))
    regional_ok = _is_yes(omap.get("Regional Assembly Network Available?", "YES"))
    assembled_mandatory = _is_yes(omap.get("Contract Requires Assembled Delivery?", "NO"))

    min_rta_batch = int(_num(omap.get("Min. RTA Batch Size (units)"), 30))
    seasonal_cap = int(_num(omap.get("Seasonal Installation Capacity (units)"), 150))
    max_vol_limit = float(_num(omap.get("Max Warehouse Volume Limit (m3)"), 100.0))

    base_price_usd = float(max(20.0, _num(omap.get("Base Unit Selling Price (USD)"), 160.0)))
    alpha_freight = float(np.clip(_num(omap.get("Freight Cost Pass-Through (alpha, 0-1)"), 0.50), 0.0, 1.0))
    install_fee_a4_usd = float(max(0.0, _num(omap.get("Regional Installation Service Fee (A4, USD)"), 9.0)))
    beta_service = float(np.clip(_num(omap.get("Technical Service / Installation Pass-Through (beta, 0-1)"), 0.30), 0.0, 1.0))

    units_per_set = max(1, int(_num(omap.get("Units per Customer Set"), 4)))
    return_rate_pct = float(np.clip(_num(omap.get("Post-Assembly Return Rate (%)"), 3.0), 0.0, 30.0))
    climate_profile = str(omap.get("Climate / Route Profile", "TEMPERATE_MIXED")).strip().upper()
    if climate_profile not in CLIMATE_FACTOR:
        climate_profile = "TEMPERATE_MIXED"
    exposure_days = max(3, int(_num(omap.get("Warehouse + Transit Exposure (days)"), 14)))
    channel_type = str(omap.get("Sales Channel Type", "B2C_ECOMMERCE")).strip().upper()
    if channel_type not in CHANNEL_REP_PENALTY:
        channel_type = "B2C_ECOMMERCE"
    ref_distance_km = float(max(50.0, _num(omap.get("Reference Transport Distance (km)"), 650.0)))

    # LAYER 1: FEASIBILITY GATE
    all_alts = ["A1", "A2", "A3", "A4"]
    elim_g1: Dict[str, str] = {}
    if assembled_mandatory:
        for a in ["A2", "A3", "A4"]:
            elim_g1[a] = "Contractual mandate requires fully assembled delivery"
    else:
        if not joints_ok:
            elim_g1["A3"] = "Chair joints are not designed for repeatable RTA disassembly"
            elim_g1["A4"] = "Chair joints are not designed for repeatable RTA disassembly"
        if not regional_ok and "A4" not in elim_g1:
            elim_g1["A4"] = "No authorized regional assembly network in destination region"

    feasible_alts = [a for a in all_alts if a not in elim_g1] or ["A1"]
    mcdm_bypassed = len(feasible_alts) == 1

    # READ ERP
    ws2 = wb["2_Quantitative_ERP_Data"]
    erp_raw: Dict[str, Dict[str, float]] = {}
    erp_cv: Dict[str, float] = {}
    for r in range(3, ws2.max_row + 1):
        code = ws2.cell(r, 1).value
        if not code:
            continue
        cs = str(code).strip()
        erp_raw[cs] = {a: _num(ws2.cell(r, 5 + i).value) for i, a in enumerate(all_alts)}
        erp_cv[cs] = float(np.clip(_num(ws2.cell(r, 9).value, 0.05), 0.0, 0.50))

    # LAYER 2A & 7: DAMAGE + BAYESIAN + HYGRO-FATIGUE + RETURN-BOX
    ws3 = wb["3_Damage_SubModel"]
    prior_p = {
        str(ws3.cell(r, 1).value).strip(): {
            "del": float(np.clip(_num(ws3.cell(r, 2).value), 1e-4, 0.99)),
            "nem": float(np.clip(_num(ws3.cell(r, 3).value), 1e-4, 0.99)),
            "yuz": float(np.clip(_num(ws3.cell(r, 4).value), 1e-4, 0.99)),
            "bag": float(np.clip(_num(ws3.cell(r, 5).value), 1e-4, 0.99)),
        }
        for r in range(3, 7)
    }
    mech_param = {
        str(ws3.cell(r, 1).value).strip().lower(): {
            "rho": float(np.clip(_num(ws3.cell(r, 3).value), 0.0, 1.0)),
            "c_rep": _num(ws3.cell(r, 4).value),
            "c_repl": _num(ws3.cell(r, 5).value),
            "prior_n": max(1.0, _num(ws3.cell(r, 6).value, 100.0)),
        }
        for r in range(10, 14)
    }

    ws7 = wb["7_New_Bayesian_Feedback"]
    fb = {}
    bayesian_active = False
    for r in range(3, 7):
        a = str(ws7.cell(r, 1).value).strip()
        n_new = max(0.0, _num(ws7.cell(r, 2).value, 0.0))
        if n_new > 0:
            bayesian_active = True
        fb[a] = {"N": n_new, "del": max(0.0, _num(ws7.cell(r, 3).value)), "nem": max(0.0, _num(ws7.cell(r, 4).value)), "yuz": max(0.0, _num(ws7.cell(r, 5).value)), "bag": max(0.0, _num(ws7.cell(r, 6).value))}

    hygro_base = CLIMATE_FACTOR[climate_profile] * ((exposure_days / 14.0) ** 0.35)
    p_ret = return_rate_pct / 100.0

    post_p: Dict[str, Dict[str, float]] = {}
    bayes_rows, dmg_rows, brk_rows = [], [], []
    ret_loss_map, ret_scrap_pct = {}, {}

    for a in all_alts:
        post_p[a] = {}
        n_new = fb[a]["N"]
        tot_dmg = 0.0
        brk = {"Alternative": a}
        hygro_a = hygro_base * HYGRO_ALT_SENS[a]
        for m in ["del", "nem", "yuz", "bag"]:
            p0 = prior_p[a][m]
            n0 = mech_param[m]["prior_n"]
            p1 = (p0 * n0 + min(fb[a][m], n_new)) / (n0 + n_new) if n_new > 0 else p0
            p_ef = float(np.clip(p1 * hygro_a, 1e-4, 0.45)) if m in {"del", "nem"} else p1
            post_p[a][m] = p_ef
            bayes_rows.append({"Alternative": a, "Mechanism": m, "Prior P": p0, "New N": n_new, "Observed k": fb[a][m], "Posterior P": p1, "Climate-Scaled P": p_ef, "Shift": p1 - p0})
            rho = mech_param[m]["rho"]
            m_cost = p_ef * (rho * mech_param[m]["c_rep"] + (1.0 - rho) * mech_param[m]["c_repl"])
            tot_dmg += m_cost
            brk[m] = m_cost

        ret_loss = p_ret * RETURN_SCRAP_RATE[a] * (0.55 * base_price_usd)
        ret_loss_map[a] = ret_loss
        ret_scrap_pct[a] = 100.0 * p_ret * RETURN_SCRAP_RATE[a]
        brk["return_box"] = ret_loss
        brk["Total E[C_dam] (USD)"] = tot_dmg + ret_loss
        brk_rows.append(brk)
        dmg_rows.append({
            "Alternative": a, "P_del": post_p[a]["del"], "P_nem": post_p[a]["nem"], "P_yuz": post_p[a]["yuz"], "P_bag": post_p[a]["bag"],
            "P_surf_fast_combined": 1.0 - (1.0 - post_p[a]["yuz"]) * (1.0 - post_p[a]["bag"]),
            "Direct Damage Cost (USD)": tot_dmg, "Return-Box Scrap Loss (USD)": ret_loss, "E[C_dam] Gross (USD)": tot_dmg + ret_loss,
        })

    damage_summary_df = pd.DataFrame(dmg_rows).set_index("Alternative")
    damage_breakdown_df = pd.DataFrame(brk_rows).set_index("Alternative")
    bayesian_diff_df = pd.DataFrame(bayes_rows)

    # LAYER 2B: CONDITIONAL IKEA + SET FATIGUE + CHANNEL REPUTATION
    ws4 = wb["4_Satisfaction_SubModel"]
    gamma = _num(ws4.cell(10, 2).value, 0.57)
    delta = _num(ws4.cell(11, 2).value, 1.25)
    ln_set = float(np.log(max(1, units_per_set)))
    kappa = CHANNEL_REP_PENALTY[channel_type]

    ikea_rows = []
    base_psuc_map = {}
    for r in range(3, 7):
        a = str(ws4.cell(r, 1).value).strip()
        e0 = float(np.clip(_num(ws4.cell(r, 2).value), 0.0, 1.0))
        ps0 = float(np.clip(_num(ws4.cell(r, 3).value), 0.0, 1.0))
        base_psuc_map[a] = ps0
        cc = float(np.clip(_num(ws4.cell(r, 4).value), 0.0, 1.0))
        deliv = _num(ws4.cell(r, 5).value, 4.0)
        wtp = _num(ws4.cell(r, 6).value, 180.0)
        e_ef = float(np.clip(e0 * (1.0 + 0.14 * ln_set), 0.0, 1.0)) if (e0 > 0.05 and units_per_set > 1) else e0
        ps_ef = float(np.clip(ps0 * (1.0 - 0.06 * ln_set), 0.15, 1.0)) if (e0 > 0.05 and units_per_set > 1) else ps0
        pc = ps_ef * cc
        du_pure = gamma * e_ef * pc - delta * e_ef * (1.0 - pc)
        p_miss = float(erp_raw.get("C4.3", {}).get(a, 1.0)) / 100.0
        rep_pen = kappa * ((1.0 - ps_ef) + p_miss)
        ikea_rows.append({
            "Alternative": a, "Base Effort": e0, "Effort (E)": e_ef, "Success (P_suc)": ps_ef, "Competence (C_comp)": cc,
            "P_suc * C_comp": pc, "Pure IKEA Delta_U": du_pure, "Channel Penalty": -rep_pen,
            "Net Assembly Utility": du_pure - rep_pen, "C3.2_Delivery": deliv, "WTP (USD)": wtp,
        })
    ikea_summary_df = pd.DataFrame(ikea_rows).set_index("Alternative")

    # NESTED PACKAGING SAVINGS & EFFECTIVE ERP
    nested_scale = min(1.0, ln_set / float(np.log(6.0))) if units_per_set > 1 else 0.0
    nested_fac = {a: 1.0 - NESTED_VOL_SAVING[a] * nested_scale for a in all_alts}
    erp_eff = {k: dict(v) for k, v in erp_raw.items()}
    for a in all_alts:
        erp_eff["C4.2"][a] = erp_raw["C4.2"][a] * nested_fac[a]
        erp_eff["C1.2"][a] = erp_raw["C1.2"][a] * (0.30 + 0.70 * nested_fac[a])
        erp_eff["C5.3"][a] = erp_raw["C5.3"][a] + ret_scrap_pct[a]

    domain_mechanics_df = pd.DataFrame([
        {
            "Alternative": a,
            "Nested Volume Factor": round(nested_fac[a], 3),
            "Effective Set Effort": round(float(ikea_summary_df.loc[a, "Effort (E)"]), 3),
            "Return-Box Scrap Loss (USD)": round(ret_loss_map[a], 2),
            "Hygro-Fatigue Factor": round(hygro_base * HYGRO_ALT_SENS[a], 2),
            "Channel Reputation Penalty": round(float(ikea_summary_df.loc[a, "Channel Penalty"]), 3),
        }
        for a in all_alts
    ]).set_index("Alternative")

    # COST PASS-THROUGH: FREIGHT (alpha) + TECHNICAL SERVICE / INSTALLATION (beta)
    c12_gross = erp_eff["C1.2"]
    c12_min = min(c12_gross[a] for a in all_alts)
    c_bag_rep = float(mech_param["bag"]["c_rep"])

    service_base_map, warranty_dmg_map = {}, {}
    for a in all_alts:
        ps_ef = float(ikea_summary_df.loc[a, "Success (P_suc)"])
        service_base_map[a] = float(damage_breakdown_df.loc[a, "bag"]) + (1.0 - ps_ef) * c_bag_rep + (install_fee_a4_usd if a == "A4" else 0.0)
        warranty_dmg_map[a] = float(damage_breakdown_df.loc[a, "del"]) + float(damage_breakdown_df.loc[a, "nem"]) + float(damage_breakdown_df.loc[a, "yuz"]) + float(damage_breakdown_df.loc[a, "return_box"])

    def _calc_pass_through(av: float, bv: float):
        c12_f, c14_f, cs_m, rows = {}, {}, {}, []
        for a in all_alts:
            ex_fr = max(0.0, c12_gross[a] - c12_min)
            f_fr = c12_min + (1.0 - av) * ex_fr
            m_fr = av * ex_fr
            s_b = service_base_map[a]
            m_sv = bv * s_b
            f_c14 = warranty_dmg_map[a] + (1.0 - bv) * s_b
            m_price = base_price_usd + m_fr + m_sv
            wtp = float(ikea_summary_df.loc[a, "WTP (USD)"])
            cs = wtp - m_price
            c12_f[a], c14_f[a], cs_m[a] = f_fr, f_c14, cs
            rows.append({
                "Alternative": a, "Gross Freight (USD)": c12_gross[a], "Extra Freight Delta (USD)": ex_fr,
                "Service/Install Base (USD)": s_b, "Customer Freight Share (alpha, USD)": m_fr,
                "Customer Service Share (beta, USD)": m_sv, "Effective Customer Price (USD)": m_price,
                "Customer WTP (USD)": wtp, "Net Consumer Surplus (C3.4, USD)": cs,
                "Firm Net Freight (C1.2, USD)": f_fr, "Firm Net Damage+Service (C1.4, USD)": f_c14,
            })
        return c12_f, c14_f, cs_m, pd.DataFrame(rows).set_index("Alternative")

    c12_act, c14_act, cs_act, pass_through_df = _calc_pass_through(alpha_freight, beta_service)
    damage_summary_df["Service/Install Base (USD)"] = [service_base_map[a] for a in damage_summary_df.index]
    damage_summary_df["Customer Service Share (USD)"] = [beta_service * service_base_map[a] for a in damage_summary_df.index]
    damage_summary_df["Firm Net C1.4 (USD)"] = [c14_act[a] for a in damage_summary_df.index]

    # LAYER 3: PLTS -> CRP -> UNIFIED q-ROF MATRIX
    ws5 = wb["5_Expert_PLTS_Evaluation"]
    plts_grp: Dict[str, List] = {}
    for r in range(3, ws5.max_row + 1):
        exp = ws5.cell(r, 1).value; crit = ws5.cell(r, 3).value
        if not exp or not crit:
            continue
        plts_grp.setdefault(str(crit).strip(), []).append((str(exp).strip(), max(0.01, _num(ws5.cell(r, 2).value, 0.2)), {a: _parse_plts(ws5.cell(r, 4 + i).value) for i, a in enumerate(all_alts)}))

    crp_rows, qual_qrof = [], {}
    for cs, items in plts_grp.items():
        ots = np.array([it[1] for it in items], dtype=float)
        qual_qrof[cs] = {}
        for a in feasible_alts:
            (mu_u, nu_u), ci0, cif, rnd = _run_crp([it[2][a] for it in items], ots, epsilon=epsilon_crp)
            qual_qrof[cs][a] = (mu_u, nu_u)
            crp_rows.append({"Criterion": cs, "Alternative": a, "Initial CI": ci0, "Final CI": cif, "CRP Rounds": rnd, "mu": mu_u, "nu": nu_u})
    crp_report_df = pd.DataFrame(crp_rows)

    crit_codes = [c[0] for c in CRITERIA_DEFS]
    raw_mat = pd.DataFrame(index=feasible_alts, columns=crit_codes, dtype=float)
    mu_mat = np.zeros((len(feasible_alts), len(CRITERIA_DEFS)))
    nu_mat = np.zeros((len(feasible_alts), len(CRITERIA_DEFS)))
    quant_mask = np.zeros(len(CRITERIA_DEFS), dtype=bool)

    for j, (code, main_c, name, direction, unit, ctype) in enumerate(CRITERIA_DEFS):
        if ctype == "QUAL":
            for i, a in enumerate(feasible_alts):
                mv, nv = qual_qrof.get(code, {}).get(a, (0.55, 0.45))
                mu_mat[i, j], nu_mat[i, j] = mv, nv
                raw_mat.loc[a, code] = 0.5 * (1.0 + mv - nv)
        else:
            quant_mask[j] = True
            vals = []
            for a in feasible_alts:
                if code == "C1.2": v = float(c12_act[a])
                elif code == "C1.4": v = float(c14_act[a])
                elif code in erp_eff: v = float(erp_eff[code][a])
                elif code == "C2.1": v = float(damage_summary_df.loc[a, "P_del"])
                elif code == "C2.2": v = float(damage_summary_df.loc[a, "P_nem"])
                elif code == "C2.3": v = float(damage_summary_df.loc[a, "P_surf_fast_combined"])
                elif code == "C3.1": v = float(ikea_summary_df.loc[a, "Net Assembly Utility"])
                elif code == "C3.2": v = float(ikea_summary_df.loc[a, "C3.2_Delivery"])
                elif code == "C3.4": v = float(cs_act[a])
                else: v = 0.5
                vals.append(v); raw_mat.loc[a, code] = v

            arr = np.array(vals, dtype=float)
            vmin, vmax = float(np.min(arr)), float(np.max(arr))
            tp = min(0.25, erp_cv.get(code, 0.08 if ctype == "SUBMODEL" else 0.05) * 0.5)
            for i in range(len(feasible_alts)):
                nm = 0.50 if vmax - vmin < 1e-12 else (0.05 + 0.90 * ((arr[i] - vmin) if direction == "MAX" else (vmax - arr[i])) / (vmax - vmin))
                mu_mat[i, j] = float(np.clip(nm * (1.0 - tp), 0.05, 0.95))
                nu_mat[i, j] = float(np.clip((1.0 - nm) * (1.0 - tp), 0.05, 0.95))

    q_min = 2
    for qa in range(2, 10):
        if float(np.max(np.power(mu_mat, qa) + np.power(nu_mat, qa))) <= 1.0 + 1e-9:
            q_min = qa
            break

    qrof_mu_df = pd.DataFrame(mu_mat, index=feasible_alts, columns=crit_codes)
    qrof_nu_df = pd.DataFrame(nu_mat, index=feasible_alts, columns=crit_codes)
    score_mat = _qrof_score(mu_mat, nu_mat, q_min)
    qrof_score_df = pd.DataFrame(score_mat, index=feasible_alts, columns=crit_codes)

    # LAYER 4: HIERARCHICAL q-ROF-BWM + GUARDED MEREC
    ws6 = wb["6_Expert_BWM_Weights"]
    bwm_grps: Dict[str, List[Dict]] = {}
    for r in range(3, ws6.max_row + 1):
        g = ws6.cell(r, 1).value; k = ws6.cell(r, 2).value
        if not g or not k:
            continue
        gs = "MAIN" if str(g).strip().upper() in {"MAIN", "ANA"} else str(g).strip()
        bwm_grps.setdefault(gs, []).append({
            "code": str(k).strip(), "best": _is_yes(ws6.cell(r, 4).value), "worst": _is_yes(ws6.cell(r, 5).value),
            "aB": max(1.0, _num(ws6.cell(r, 6).value, 1.0)), "aW": max(1.0, _num(ws6.cell(r, 7).value, 1.0)),
        })

    bwm_map, bwm_cons_rows = {}, []
    for gname, elems in bwm_grps.items():
        aB = np.array([e["aB"] for e in elems], dtype=float)
        aW = np.array([e["aW"] for e in elems], dtype=float)
        iB = next((i for i, e in enumerate(elems) if e["best"]), int(np.argmin(aB)))
        iW = next((i for i, e in enumerate(elems) if e["worst"]), int(np.argmin(aW)))
        wg, xi, cr = _solve_bwm(aB, aW, iB, iW)
        bwm_map[gname] = {elems[i]["code"]: float(wg[i]) for i in range(len(elems))}
        bwm_cons_rows.append({"Group": gname, "Best": elems[iB]["code"], "Worst": elems[iW]["code"], "a_BW": float(aB[iW]), "xi*": xi, "CR": cr, "Status": "Consistent (CR <= 0.10)" if cr <= 0.10 else "Review (CR > 0.10)"})
    bwm_consistency_df = pd.DataFrame(bwm_cons_rows)

    main_sub = bwm_map.get("MAIN", {c: 0.2 for c in MAIN_CRITERIA_NAMES})
    w_sub = np.array([main_sub.get(c[1], 0.2) * bwm_map.get(c[1], {}).get(c[0], 0.25) for c in CRITERIA_DEFS], dtype=float)
    w_sub /= np.sum(w_sub)

    w_obj, merec_active, merec_note = _guarded_merec(score_mat, quant_mask, w_sub)
    eff_lam = lam_in if merec_active else 1.0
    w_comb = _combine_weights(w_sub, w_obj, eff_lam)

    weights_df = pd.DataFrame({
        "Code": crit_codes, "Main Criterion": [c[1] for c in CRITERIA_DEFS], "Sub-Criterion": [c[2] for c in CRITERIA_DEFS],
        "Type": [c[5] for c in CRITERIA_DEFS], "Subjective (BWM)": w_sub, "Objective (MEREC)": w_obj, "Combined Weight": w_comb,
    })
    main_weights_df = weights_df.groupby("Main Criterion")[["Subjective (BWM)", "Objective (MEREC)", "Combined Weight"]].sum().reindex(["C1", "C2", "C3", "C4", "C5"])
    main_weights_df.insert(0, "Criterion Name", [MAIN_CRITERIA_NAMES[c] for c in main_weights_df.index])

    main_profile_df = pd.DataFrame(index=feasible_alts, columns=["C1", "C2", "C3", "C4", "C5"], dtype=float)
    for mc in ["C1", "C2", "C3", "C4", "C5"]:
        idxs = [j for j, c in enumerate(CRITERIA_DEFS) if c[1] == mc]
        ws_loc = w_comb[idxs] / np.sum(w_comb[idxs])
        main_profile_df[mc] = score_mat[:, idxs] @ ws_loc

    # LAYER 5: RANKING + MARCOS VALIDATION + ROBUSTNESS & DSI
    primary_engine_name = "q-ROF-TODIM" if decision_mode == "LOSS_AVERSE" else "q-ROF-CoCoSo"

    def _run_primary(mm, nm, wv, qv, tv=theta):
        return _qrof_todim(mm, nm, wv, qv, theta=tv) if decision_mode == "LOSS_AVERSE" else _qrof_cocoso(mm, nm, wv, qv)

    if mcdm_bypassed:
        single = feasible_alts[0]
        ranking_df = pd.DataFrame([{"Alternative": single, "Label": ALTERNATIVE_LABELS[single], "CoCoSo Score": 1.0, "CoCoSo Rank": 1, "TODIM Score": 1.0, "TODIM Rank": 1, "MARCOS Score": 1.0, "MARCOS Rank": 1, "Primary Score": 1.0, "Primary Rank": 1}])
        marcos_agree, marcos_spearman = True, 1.0
        sens_q_df = pd.DataFrame({"q": [q_min], single: [1.0], "Winner": [single]})
        sens_lam_df = pd.DataFrame({"lambda": [eff_lam], single: [1.0], "Winner": [single]})
        sens_th_df = pd.DataFrame({"theta": [theta], single: [1.0], "Winner": [single]})
        sens_al_df = pd.DataFrame({"alpha": [alpha_freight], single: [1.0], "Winner": [single]})
        sens_be_df = pd.DataFrame({"beta": [beta_service], single: [1.0], "Winner": [single]})
        pert_ret, rr_rate, rr_detail, dsi = 1.0, 1.0, "Single feasible alternative; MCDM bypassed.", 100.0
        conf_lvl, raw_winner = "HIGH CONFIDENCE (Mandatory Single Alternative)", single
    else:
        k_co = _qrof_cocoso(mu_mat, nu_mat, w_comb, q_min)
        k_to = _qrof_todim(mu_mat, nu_mat, w_comb, q_min, theta=theta)
        k_ma = _qrof_marcos(mu_mat, nu_mat, w_comb, q_min)
        k_pr = k_to if decision_mode == "LOSS_AVERSE" else k_co

        def _rnk(arr): return pd.Series(arr).rank(ascending=False, method="min").astype(int).to_numpy()
        ranking_df = pd.DataFrame({
            "Alternative": feasible_alts, "Label": [ALTERNATIVE_LABELS[a] for a in feasible_alts],
            "CoCoSo Score": k_co, "CoCoSo Rank": _rnk(k_co), "TODIM Score": k_to, "TODIM Rank": _rnk(k_to),
            "MARCOS Score": k_ma, "MARCOS Rank": _rnk(k_ma), "Primary Score": k_pr, "Primary Rank": _rnk(k_pr),
        }).sort_values("Primary Rank").reset_index(drop=True)

        raw_winner = str(ranking_df.iloc[0]["Alternative"])
        marcos_agree = (raw_winner == feasible_alts[int(np.argmax(k_ma))])
        marcos_spearman = float(spearmanr(k_pr, k_ma).statistic) if len(feasible_alts) >= 3 else (1.0 if marcos_agree else -1.0)
        if np.isnan(marcos_spearman):
            marcos_spearman = 0.0

        # Sensitivity: q, lambda, theta, alpha, beta
        q_rows, q_keep = [], 0
        for qv in [q_min, q_min + 1, q_min + 2]:
            sc = _run_primary(mu_mat, nu_mat, w_comb, qv)
            w_q = feasible_alts[int(np.argmax(sc))]
            q_keep += int(w_q == raw_winner)
            q_rows.append({"q": qv, "Winner": w_q, **{a: float(sc[i]) for i, a in enumerate(feasible_alts)}})
        sens_q_df = pd.DataFrame(q_rows)

        lam_rows, lam_keep = [], 0
        for lv in np.round(np.linspace(0.50, 1.00, 6), 2):
            sc = _run_primary(mu_mat, nu_mat, _combine_weights(w_sub, w_obj, float(lv)), q_min)
            w_l = feasible_alts[int(np.argmax(sc))]
            lam_keep += int(w_l == raw_winner)
            lam_rows.append({"lambda": float(lv), "Winner": w_l, **{a: float(sc[i]) for i, a in enumerate(feasible_alts)}})
        sens_lam_df = pd.DataFrame(lam_rows)

        th_rows = []
        for tv in [1.0, 1.5, 2.25, 3.5, 5.0]:
            sc = _qrof_todim(mu_mat, nu_mat, w_comb, q_min, theta=tv)
            th_rows.append({"theta": tv, "Winner": feasible_alts[int(np.argmax(sc))], **{a: float(sc[i]) for i, a in enumerate(feasible_alts)}})
        sens_th_df = pd.DataFrame(th_rows)

        idx_c12, idx_c14, idx_c34 = crit_codes.index("C1.2"), crit_codes.index("C1.4"), crit_codes.index("C3.4")

        def _ab_score(av: float, bv: float):
            c12a, c14a, csa, _ = _calc_pass_through(av, bv)
            ma, na = mu_mat.copy(), nu_mat.copy()
            for ci, dm, dr, cvc in [(idx_c12, c12a, "MIN", erp_cv.get("C1.2", 0.08)), (idx_c14, c14a, "MIN", 0.08), (idx_c34, csa, "MAX", 0.05)]:
                ac = np.array([dm[a] for a in feasible_alts], dtype=float)
                vn, vx = float(np.min(ac)), float(np.max(ac))
                tp = min(0.25, cvc * 0.5)
                for ii in range(len(feasible_alts)):
                    nm = 0.50 if vx - vn < 1e-12 else (0.05 + 0.90 * ((ac[ii] - vn) if dr == "MAX" else (vx - ac[ii])) / (vx - vn))
                    ma[ii, ci] = float(np.clip(nm * (1.0 - tp), 0.05, 0.95))
                    na[ii, ci] = float(np.clip((1.0 - nm) * (1.0 - tp), 0.05, 0.95))
            return _run_primary(ma, na, w_comb, q_min)

        sens_al_df = pd.DataFrame([{"alpha": av, "Winner": feasible_alts[int(np.argmax(sc))], **{a: float(sc[i]) for i, a in enumerate(feasible_alts)}} for av in [0.0, 0.25, 0.50, 0.75, 1.0] for sc in [_ab_score(av, beta_service)]])
        sens_be_df = pd.DataFrame([{"beta": bv, "Winner": feasible_alts[int(np.argmax(sc))], **{a: float(sc[i]) for i, a in enumerate(feasible_alts)}} for bv in [0.0, 0.25, 0.50, 0.75, 1.0] for sc in [_ab_score(alpha_freight, bv)]])

        # +-20% Weight perturbation
        pk, pt = 0, 0
        for j in range(len(w_comb)):
            for mult in (0.80, 1.20):
                wp = w_comb.copy(); wp[j] *= mult; wp /= np.sum(wp)
                pk += int(feasible_alts[int(np.argmax(_run_primary(mu_mat, nu_mat, wp, q_min)))] == raw_winner)
                pt += 1
        pert_ret = (pk + lam_keep) / (pt + len(lam_rows))

        # Rank Reversal
        if len(feasible_alts) >= 3:
            last_a = str(ranking_df.iloc[-1]["Alternative"])
            rem_i = [i for i, a in enumerate(feasible_alts) if a != last_a]
            rem_a = [feasible_alts[i] for i in rem_i]
            sc_rr = _run_primary(mu_mat[rem_i], nu_mat[rem_i], w_comb, q_min)
            new_ord = [rem_a[i] for i in np.argsort(-sc_rr)]
            old_ord = [a for a in ranking_df["Alternative"].tolist() if a != last_a]
            t1 = (new_ord == old_ord)

            li = feasible_alts.index(last_a)
            sc_dup = _run_primary(np.vstack([mu_mat, mu_mat[li : li + 1]]), np.vstack([nu_mat, nu_mat[li : li + 1]]), w_comb, q_min)
            t2 = ((feasible_alts + [f"{last_a}_dup"])[int(np.argmax(sc_dup))] == raw_winner)
            rr_rate = (int(t1) + int(t2)) / 2.0
            rr_detail = f"Removal of {last_a}: {'preserved' if t1 else 'shifted'} ({' > '.join(new_ord)}); Copy of {last_a}: {'leader preserved' if t2 else 'leader shifted'}"
        else:
            rr_rate, rr_detail = 1.0, "2 feasible alternatives; removal/addition RR test not applicable."

        marcos_comp = 0.6 * int(marcos_agree) + 0.4 * max(0.0, (marcos_spearman + 1.0) / 2.0)
        dsi = float(100.0 * (0.25 * (q_keep / 3.0) + 0.35 * pert_ret + 0.20 * marcos_comp + 0.20 * rr_rate))
        conf_lvl = "HIGH CONFIDENCE (Auto-Recommend)" if dsi >= 80 else ("MODERATE CONFIDENCE (Review Top Two)" if dsi >= 60 else "LOW CONFIDENCE (Manual Review Required)")

    # LAYER 6: POLICY GATE
    policy_violations: Dict[str, List[str]] = {}
    for a in ranking_df["Alternative"].tolist():
        vios = []
        if a in {"A3", "A4"} and order_qty < min_rta_batch:
            vios.append(f"Order qty ({order_qty}) < min RTA batch ({min_rta_batch})")
        if a == "A4" and order_qty > seasonal_cap:
            vios.append(f"Order qty ({order_qty}) > seasonal installation capacity ({seasonal_cap})")
        tot_v = order_qty * float(erp_eff["C4.2"][a])
        if tot_v > max_vol_limit:
            vios.append(f"Total volume ({tot_v:.1f} m3) > warehouse limit ({max_vol_limit:.1f} m3)")
        if vios:
            policy_violations[a] = vios

    final_rec = raw_winner
    fallback_applied = False
    for a in ranking_df["Alternative"].tolist():
        if a not in policy_violations:
            final_rec = a
            fallback_applied = (final_rec != raw_winner)
            break

    idx_fin = feasible_alts.index(final_rec)
    contrib = w_comb * score_mat[idx_fin]
    top_drivers = [(CRITERIA_DEFS[j][0], CRITERIA_DEFS[j][2], float(contrib[j])) for j in np.argsort(-contrib)[:3]]

    if fallback_applied:
        rationale = f"{primary_engine_name} ranked {ALTERNATIVE_LABELS[raw_winner]} first, but operational policy constraints triggered fallback ({'; '.join(policy_violations[raw_winner])}). Recommended feasible option: {ALTERNATIVE_LABELS[final_rec]} (DSI: {dsi:.1f}%)."
    elif mcdm_bypassed:
        rationale = f"Only {ALTERNATIVE_LABELS[final_rec]} passed Layer 1 Feasibility Gate; MCDM ranking bypassed."
    else:
        dr_txt = ", ".join(f"{d[0]} ({d[1]})" for d in top_drivers)
        rationale = f"Under {primary_engine_name} (q={q_min}, lambda={eff_lam:.2f}, alpha={alpha_freight:.2f}, beta={beta_service:.2f}), {ALTERNATIVE_LABELS[final_rec]} achieves the highest performance with DSI {dsi:.1f}% ({conf_lvl}). Top drivers: {dr_txt}."

    # 2D MANAGERIAL POLICY MAP (DISTANCE km x ORDER QTY)
    dist_grid = [150, 350, 650, 1000, 1500, 2200, 3000]
    qty_grid = [1, 4, 12, 30, 60, 120, 200]
    pm_rows = []
    if mcdm_bypassed:
        pm_rows = [{"Quantity": qg, **{f"{dg} km": feasible_alts[0] for dg in dist_grid}} for qg in qty_grid]
    else:
        imap = {k: i for i, k in enumerate(crit_codes)}
        for qg in qty_grid:
            row_m = {"Quantity": qg}
            ts = min(8, qg)
            lns = float(np.log(max(1, ts)))
            nst = min(1.0, lns / float(np.log(6.0))) if ts > 1 else 0.0
            for dg in dist_grid:
                drat = dg / max(ref_distance_km, 50.0)
                mg, ng = mu_mat.copy(), nu_mat.copy()
                c12g, c42g, c52g, c41g, c31g = {}, {}, {}, {}, {}
                for a in all_alts:
                    nc = 1.0 - NESTED_VOL_SAVING[a] * nst
                    fp = 0.55 if a == "A4" else 0.25
                    c12g[a] = erp_raw["C1.2"][a] * (fp + (1.0 - fp) * drat) * (0.30 + 0.70 * nc)
                    c42g[a] = erp_raw["C4.2"][a] * nc
                    c52g[a] = erp_raw["C5.2"][a] * (0.15 + 0.85 * drat) * nc
                    c41g[a] = erp_raw["C4.1"][a] * (0.55 + 0.45 * drat)
                    eb = float(ikea_summary_df.loc[a, "Base Effort"])
                    pb = base_psuc_map[a]
                    cc = float(ikea_summary_df.loc[a, "Competence (C_comp)"])
                    efg = float(np.clip(eb * (1.0 + 0.14 * lns), 0.0, 1.0)) if (eb > 0.05 and ts > 1) else eb
                    psg = float(np.clip(pb * (1.0 - 0.06 * lns), 0.15, 1.0)) if (eb > 0.05 and ts > 1) else pb
                    c31g[a] = gamma * efg * (psg * cc) - delta * efg * (1.0 - psg * cc) - kappa * ((1.0 - psg) + float(erp_raw["C4.3"][a]) / 100.0)
                c12gm = min(c12g[a] for a in all_alts)
                c12gf = {a: c12gm + (1.0 - alpha_freight) * (c12g[a] - c12gm) for a in all_alts}
                csg = {a: float(ikea_summary_df.loc[a, "WTP (USD)"]) - (base_price_usd + alpha_freight * (c12g[a] - c12gm) + beta_service * service_base_map[a]) for a in all_alts}
                for kk, dm, drn in [("C1.2", c12gf, "MIN"), ("C3.4", csg, "MAX"), ("C3.1", c31g, "MAX"), ("C4.1", c41g, "MIN"), ("C4.2", c42g, "MIN"), ("C5.2", c52g, "MIN")]:
                    ci = imap[kk]
                    am = np.array([dm[a] for a in feasible_alts], dtype=float)
                    vn, vx = float(np.min(am)), float(np.max(am))
                    tpm = min(0.25, erp_cv.get(kk, 0.06) * 0.5)
                    for ii in range(len(feasible_alts)):
                        nm = 0.50 if vx - vn < 1e-12 else (0.05 + 0.90 * ((am[ii] - vn) if drn == "MAX" else (vx - am[ii])) / (vx - vn))
                        mg[ii, ci] = float(np.clip(nm * (1.0 - tpm), 0.05, 0.95))
                        ng[ii, ci] = float(np.clip((1.0 - nm) * (1.0 - tpm), 0.05, 0.95))
                scg = _run_primary(mg, ng, w_comb, q_min)
                ord_g = [feasible_alts[ii] for ii in np.argsort(-scg)]
                pick = ord_g[0]
                for cand in ord_g:
                    if not ((cand in {"A3", "A4"} and qg < min_rta_batch) or (cand == "A4" and qg > seasonal_cap) or (qg * c42g[cand] > max_vol_limit)):
                        pick = cand; break
                row_m[f"{dg} km"] = pick
            pm_rows.append(row_m)
    policy_map_df = pd.DataFrame(pm_rows).set_index("Quantity")

    return DSSResult(
        input_file=excel_path, order_name=order_name, product_code=product_code, order_qty=order_qty, decision_mode=decision_mode,
        theta=theta, lam=eff_lam, epsilon_crp=epsilon_crp, q_min=q_min, base_price_usd=base_price_usd, alpha_freight=alpha_freight,
        install_fee_a4_usd=install_fee_a4_usd, beta_service=beta_service, units_per_set=units_per_set, return_rate_pct=return_rate_pct,
        climate_profile=climate_profile, exposure_days=exposure_days, channel_type=channel_type, ref_distance_km=ref_distance_km,
        feasible_alts=feasible_alts, eliminated_gate1=elim_g1, mcdm_bypassed=mcdm_bypassed,
        damage_summary_df=damage_summary_df, damage_breakdown_df=damage_breakdown_df, bayesian_active=bayesian_active, bayesian_diff_df=bayesian_diff_df,
        ikea_summary_df=ikea_summary_df, ikea_gamma=gamma, ikea_delta=delta, crp_report_df=crp_report_df, raw_matrix_df=raw_mat,
        qrof_mu_df=qrof_mu_df, qrof_nu_df=qrof_nu_df, qrof_score_df=qrof_score_df, bwm_consistency_df=bwm_consistency_df,
        merec_active=merec_active, merec_note=merec_note, weights_df=weights_df, main_weights_df=main_weights_df,
        ranking_df=ranking_df, primary_engine_name=primary_engine_name, marcos_agree=marcos_agree, marcos_spearman=marcos_spearman,
        sens_q_df=sens_q_df, sens_lambda_df=sens_lam_df, sens_theta_df=sens_th_df, sens_alpha_df=sens_al_df, sens_beta_df=sens_be_df,
        pass_through_df=pass_through_df, domain_mechanics_df=domain_mechanics_df, policy_map_df=policy_map_df,
        perturbation_retention=pert_ret, rank_reversal_rate=rr_rate, rank_reversal_detail=rr_detail, dsi_score=dsi,
        confidence_level=conf_lvl, main_profile_df=main_profile_df, policy_violations=policy_violations, raw_winner=raw_winner,
        final_recommendation=final_rec, fallback_applied=fallback_applied, top_drivers=top_drivers, rationale=rationale,
    )
