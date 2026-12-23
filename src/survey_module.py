"""
Laminated Beech Chair DSS — Customer Survey Importer & NNLS (gamma, delta) Calibration Module.
Supports both English and Turkish Google Forms exports.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Dict, Tuple

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
from scipy.optimize import nnls


SURVEY_COLUMNS = [
    "Timestamp",
    "Alternative",
    "Effort_1_5",
    "First_Try_Success",
    "Competence_1_5",
    "Delivery_Satisfaction_1_5",
    "WTP_USD",
    "Missing_Part",
    "Overall_Satisfaction_1_5",
    "Comment",
]


def _is_yes(v) -> bool:
    return str(v or "").strip().upper() in {"YES", "Y", "TRUE", "1", "EVET", "E"}


def generate_sample_customer_survey(target: Path, seed: int = 42) -> Path:
    rng = np.random.default_rng(seed)
    profiles = {
        "A1": {"ef": (1.0, 0.0), "suc": 1.00, "comp": (4.8, 0.4), "del": (4.4, 0.6), "wtp": (180, 10), "miss": 0.00, "ov": (4.2, 0.5)},
        "A2": {"ef": (2.4, 0.6), "suc": 0.95, "comp": (4.5, 0.5), "del": (4.6, 0.5), "wtp": (195, 11), "miss": 0.02, "ov": (4.6, 0.4)},
        "A3": {"ef": (4.4, 0.6), "suc": 0.70, "comp": (3.2, 0.9), "del": (3.8, 0.8), "wtp": (169, 13), "miss": 0.12, "ov": (3.2, 0.9)},
        "A4": {"ef": (1.4, 0.5), "suc": 0.92, "comp": (4.6, 0.5), "del": (4.1, 0.7), "wtp": (185, 11), "miss": 0.03, "ov": (4.3, 0.6)},
    }
    ts = datetime.now().strftime("%Y-%m-%d %H:%M")
    rows = []
    for alt, p in profiles.items():
        for _ in range(10):
            ef = int(np.clip(round(rng.normal(*p["ef"])), 1, 5))
            ok = rng.random() < p["suc"]
            comp = int(np.clip(round(rng.normal(*p["comp"]) - (0 if ok else 1.5)), 1, 5))
            delv = int(np.clip(round(rng.normal(*p["del"])), 1, 5))
            wtp = round(max(80.0, rng.normal(*p["wtp"])), 1)
            miss = rng.random() < p["miss"]
            ov = int(np.clip(round(rng.normal(*p["ov"]) - (0 if ok else 1.2)), 1, 5))
            rows.append({
                "Timestamp": ts, "Alternative": alt, "Effort_1_5": ef, "First_Try_Success": "YES" if ok else "NO",
                "Competence_1_5": comp, "Delivery_Satisfaction_1_5": delv, "WTP_USD": wtp,
                "Missing_Part": "YES" if miss else "NO", "Overall_Satisfaction_1_5": ov, "Comment": "Synthetic pilot response",
            })
    save_survey_excel(pd.DataFrame(rows, columns=SURVEY_COLUMNS), target)
    return target


def save_survey_excel(df: pd.DataFrame, target: Path) -> Path:
    target.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Customer_Survey_Responses"
    fill = PatternFill("solid", fgColor="1B365D")
    font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ci, col in enumerate(SURVEY_COLUMNS, start=1):
        c = ws.cell(1, ci, col); c.fill = fill; c.font = font; c.alignment = Alignment(horizontal="center", vertical="center"); c.border = border
    for ri, (_, row) in enumerate(df.iterrows(), start=2):
        for ci, col in enumerate(SURVEY_COLUMNS, start=1):
            c = ws.cell(ri, ci, row.get(col, "")); c.border = border
    for i, w in enumerate([18, 12, 12, 18, 15, 24, 14, 15, 23, 28], start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    wb.save(target)
    return target


def read_survey_file(path: Path) -> pd.DataFrame:
    if not path.exists():
        return pd.DataFrame(columns=SURVEY_COLUMNS)
    df = pd.read_csv(path) if path.suffix.lower() == ".csv" else pd.read_excel(path)
    mapping, used = {}, set()

    def _assign(col_name: str, target_col: str):
        if target_col not in used:
            mapping[col_name] = target_col; used.add(target_col)

    for col in df.columns:
        cl = str(col).strip().lower()
        if any(k in cl for k in ["timestamp", "date", "tarih", "zaman"]): _assign(col, "Timestamp")
        elif any(k in cl for k in ["comment", "feedback", "yorum", "eklemek istedi"]): _assign(col, "Comment")
        elif any(k in cl for k in ["wtp", "price", "amount", "usd", "pay", "tutar", "fiyat", "(tl)", "ödeme"]): _assign(col, "WTP_USD")
        elif any(k in cl for k in ["missing", "defective", "eksik", "parça", "parca"]): _assign(col, "Missing_Part")
        elif any(k in cl for k in ["overall", "genel"]): _assign(col, "Overall_Satisfaction_1_5")
        elif any(k in cl for k in ["alternative", "configuration", "shipping", "sevkiyat", "teslim ald"]): _assign(col, "Alternative")
        elif any(k in cl for k in ["effort", "efor", "çaba", "caba"]): _assign(col, "Effort_1_5")
        elif any(k in cl for k in ["competence", "capable", "yeterlik", "yeterli"]): _assign(col, "Competence_1_5")
        elif any(k in cl for k in ["first", "success", "assemble without", "ilk deneme", "kurabild", "başar"]): _assign(col, "First_Try_Success")
        elif any(k in cl for k in ["delivery", "packaging", "teslimat", "kargo", "ambalaj"]): _assign(col, "Delivery_Satisfaction_1_5")

    df = df.rename(columns=mapping)
    for col in SURVEY_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df["Alternative"] = df["Alternative"].astype(str).str.extract(r"(A[1-4])", expand=False).fillna("A2")

    def _clean_price(v):
        if isinstance(v, (int, float, np.number)) and not pd.isna(v):
            return float(v)
        s = str(v or "").upper().replace("USD", "").replace("$", "").replace("TL", "").replace("₺", "").strip().replace(",", ".")
        num = "".join(ch for ch in s if ch.isdigit() or ch == ".")
        try: return float(num)
        except ValueError: return 175.0

    df["WTP_USD"] = df["WTP_USD"].apply(_clean_price)
    return df[SURVEY_COLUMNS].copy()


def append_survey_response(path: Path, record: Dict) -> pd.DataFrame:
    df = read_survey_file(path)
    out = pd.concat([df, pd.DataFrame([record], columns=SURVEY_COLUMNS)], ignore_index=True)
    save_survey_excel(out, path)
    return out


def compute_survey_summary(df: pd.DataFrame) -> Tuple[pd.DataFrame, float, float, str]:
    if df.empty:
        return pd.DataFrame(), 0.57, 1.25, "No survey responses yet; default coefficients (γ=0.57, δ=1.25) retained."
    c = df.copy()
    c["E"] = np.clip((pd.to_numeric(c["Effort_1_5"], errors="coerce").fillna(1.0) - 1.0) / 4.0, 0.0, 1.0)
    c["P_suc"] = c["First_Try_Success"].apply(lambda v: 1.0 if _is_yes(v) else 0.0)
    c["C_comp"] = np.clip((pd.to_numeric(c["Competence_1_5"], errors="coerce").fillna(3.0) - 1.0) / 4.0, 0.0, 1.0)
    c["C3_2"] = np.clip(pd.to_numeric(c["Delivery_Satisfaction_1_5"], errors="coerce").fillna(4.0), 1.0, 5.0)
    c["WTP"] = np.clip(pd.to_numeric(c["WTP_USD"], errors="coerce").fillna(175.0), 20.0, 50000.0)
    c["Miss"] = c["Missing_Part"].apply(lambda v: 100.0 if _is_yes(v) else 0.0)
    c["Ov"] = np.clip(pd.to_numeric(c["Overall_Satisfaction_1_5"], errors="coerce").fillna(4.0), 1.0, 5.0)

    rows = []
    for a in ["A1", "A2", "A3", "A4"]:
        sub = c[c["Alternative"] == a]
        if sub.empty:
            continue
        rows.append({
            "Alternative": a, "Responses (n)": int(len(sub)),
            "Effort (E, 0-1)": 0.0 if a == "A1" else round(float(sub["E"].mean()), 4),
            "Success Prob (P_suc)": round(float(sub["P_suc"].mean()), 4),
            "Competence (C_comp)": round(float(sub["C_comp"].mean()), 4),
            "C3.2 Delivery (1-5)": round(float(sub["C3_2"].mean()), 3),
            "C3.4 WTP (USD)": round(float(sub["WTP"].mean()), 2),
            "Missing Part Rate (C4.3, %)": round(float(sub["Miss"].mean()), 2),
        })

    eff = c[c["E"] > 0.05]
    if len(eff) >= 12:
        a1_ref = float(c[c["Alternative"] == "A1"]["Ov"].mean()) if (c["Alternative"] == "A1").any() else 4.0
        y = (eff["Ov"].to_numpy(dtype=float) - a1_ref) / 2.0
        pc = eff["P_suc"].to_numpy(dtype=float) * eff["C_comp"].to_numpy(dtype=float)
        ev = eff["E"].to_numpy(dtype=float)
        coef, _ = nnls(np.column_stack([ev * pc, -ev * (1.0 - pc)]), y)
        g = float(np.clip(coef[0], 0.15, 2.00))
        d = float(np.clip(coef[1], max(g + 0.15, 0.30), 3.00))
        note = f"Calibrated via NNLS from {len(eff)} effortful customer responses (γ={g:.2f}, δ={d:.2f})."
    else:
        g, d, note = 0.57, 1.25, f"At least 12 effortful responses required for NNLS calibration (current: {len(eff)}); defaults retained."
    return pd.DataFrame(rows), round(g, 3), round(d, 3), note


def write_survey_to_dss_excel(dss_excel: Path, summary_df: pd.DataFrame, gamma: float, delta: float, update_c43: bool = True) -> Path:
    wb = openpyxl.load_workbook(dss_excel)
    ws4 = wb["4_Satisfaction_SubModel"]
    smap = summary_df.set_index("Alternative").to_dict(orient="index")
    for r in range(3, 7):
        a = str(ws4.cell(r, 1).value or "").strip()
        if a in smap:
            rd = smap[a]
            ws4.cell(r, 2).value = float(rd["Effort (E, 0-1)"])
            ws4.cell(r, 3).value = float(rd["Success Prob (P_suc)"])
            ws4.cell(r, 4).value = float(rd["Competence (C_comp)"])
            ws4.cell(r, 5).value = float(rd["C3.2 Delivery (1-5)"])
            ws4.cell(r, 6).value = float(rd["C3.4 WTP (USD)"])
    ws4.cell(10, 2).value = float(gamma); ws4.cell(11, 2).value = float(delta)

    if update_c43 and "2_Quantitative_ERP_Data" in wb.sheetnames:
        ws2 = wb["2_Quantitative_ERP_Data"]
        for r in range(3, ws2.max_row + 1):
            if str(ws2.cell(r, 1).value or "").strip() == "C4.3":
                for i, a in enumerate(["A1", "A2", "A3", "A4"]):
                    if a in smap:
                        ws2.cell(r, 5 + i).value = float(smap[a]["Missing Part Rate (C4.3, %)"])
                break
    wb.save(dss_excel)
    return dss_excel
