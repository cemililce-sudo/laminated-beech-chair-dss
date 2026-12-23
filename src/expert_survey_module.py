"""
Laminated Beech Chair DSS — Expert Google Forms to PLTS & Hierarchical BWM Converter.
Supports both English and Turkish Google Forms exports.
"""

from __future__ import annotations

from pathlib import Path
import re
from typing import Tuple

import numpy as np
import openpyxl
import pandas as pd

from src.dss_engine import CRITERIA_DEFS, MAIN_CRITERIA_NAMES


TERM_ORDER = ["VL", "L", "M", "H", "VH"]
TR_TO_EN = {"CL": "VL", "D": "L", "O": "M", "Y": "H", "CY": "VH"}


def _extract_term(text: str) -> str:
    m = re.search(r"\((VH|VL|CY|CL|H|M|L|Y|O|D)\)", str(text or "").upper())
    if m:
        code = m.group(1)
        return TR_TO_EN.get(code, code)
    s = str(text or "").upper()
    if "VERY LOW" in s or "ÇOK DÜŞÜK" in s: return "VL"
    if "LOW" in s or "DÜŞÜK" in s: return "L"
    if "VERY HIGH" in s or "ÇOK YÜKSEK" in s: return "VH"
    if "HIGH" in s or "YÜKSEK" in s: return "H"
    return "M"


def _build_plts(level_txt: str, conf_txt: str) -> str:
    code = _extract_term(level_txt)
    idx = TERM_ORDER.index(code)
    cf = str(conf_txt or "").lower()
    if "100" in cf or "single" in cf or "tek düzey" in cf: return f"{code}(1.0)"
    if "80" in cf or "hesitant" in cf or "kararsız" in cf: return f"{code}(0.8)"
    if "50" in cf or "between" in cf or "arada" in cf:
        hi = TERM_ORDER[min(idx + 1, 4)]
        return f"{code}(1.0)" if hi == code else f"{code}(0.5); {hi}(0.5)"
    if "higher" in cf or "upper" in cf or "üst" in cf or "ust" in cf:
        hi = TERM_ORDER[min(idx + 1, 4)]
        return f"{code}(1.0)" if hi == code else f"{code}(0.7); {hi}(0.3)"
    if "lower" in cf or "alt" in cf:
        lo = TERM_ORDER[max(idx - 1, 0)]
        return f"{code}(1.0)" if lo == code else f"{lo}(0.3); {code}(0.7)"
    return f"{code}(1.0)"


def _exp_weight(txt: str) -> float:
    s = str(txt or "").strip()
    if s.startswith("15"): return 2.5
    if s.startswith("8"): return 2.0
    if s.startswith("4") or s.startswith("3"): return 1.5
    return 1.0


def convert_expert_google_forms(path: Path, equal_authority: bool = False) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    raw = pd.read_csv(path) if path.suffix.lower() == ".csv" else pd.read_excel(path)
    if raw.empty:
        raise ValueError("Uploaded expert response file is empty.")
    cols = list(raw.columns)

    def _find(pattern: str) -> str | None:
        for c in cols:
            if re.search(pattern, str(c), re.IGNORECASE):
                return c
        return None

    col_name = _find(r"expert name|alias|uzman ad|rumuz")
    col_role = _find(r"expertise|role|uzmanlık alan|rolünüz")
    col_exp = _find(r"experience|years|deneyim")

    raw_w, prof_rows = [], []
    for i, row in raw.iterrows():
        nm = str(row[col_name]).strip() if col_name and pd.notna(row[col_name]) else f"Expert-{i + 1}"
        rl = str(row[col_role]).strip() if col_role and pd.notna(row[col_role]) else "Domain Expert"
        ex = str(row[col_exp]).strip() if col_exp and pd.notna(row[col_exp]) else "8 - 15 years"
        w = 1.0 if equal_authority else _exp_weight(ex)
        raw_w.append(w)
        prof_rows.append({"Expert": nm, "Role": rl, "Experience": ex})

    auth = np.array(raw_w, dtype=float)
    auth /= np.sum(auth)
    for i in range(len(prof_rows)):
        prof_rows[i]["Authority Weight"] = round(float(auth[i]), 4)
    profile_df = pd.DataFrame(prof_rows)

    plts_rows = []
    for crit in ["C2.4", "C3.3"]:
        for i, row in raw.iterrows():
            entry = {"Expert Role": f"{prof_rows[i]['Expert']} ({prof_rows[i]['Role'][:18]})", "Authority Weight": float(auth[i]), "Criterion": crit}
            for a in ["A1", "A2", "A3", "A4"]:
                c_lvl = _find(rf"\[{re.escape(crit)}\s*-\s*{a}\]")
                c_cnf = _find(rf"\[{re.escape(crit)}\s*-\s*{a}\s+(confidence|eminlik)\]")
                entry[a] = _build_plts(str(row[c_lvl]) if c_lvl else "M", str(row[c_cnf]) if c_cnf else "100%")
            plts_rows.append(entry)
    plts_df = pd.DataFrame(plts_rows)

    groups = [("MAIN", [(c, MAIN_CRITERIA_NAMES[c]) for c in ["C1", "C2", "C3", "C4", "C5"]])]
    for mc in ["C1", "C2", "C3", "C4", "C5"]:
        groups.append((mc, [(k[0], k[2]) for k in CRITERIA_DEFS if k[1] == mc]))

    bwm_rows = []
    for gcode, elems in groups:
        pts = []
        for code, name in elems:
            cm = _find(rf"\[{re.escape(code)}\s*:") or _find(rf"\[BWM-(MAIN|ANA|{re.escape(gcode)})\].*{re.escape(code)}\b")
            if cm is not None:
                vals = pd.to_numeric(raw[cm], errors="coerce").fillna(5.0).to_numpy(dtype=float)
                pts.append(max(1.0, float(np.sum(vals * auth))))
            else:
                pts.append(5.0)
        arr = np.array(pts, dtype=float)
        iB, iW = int(np.argmax(arr)), int(np.argmin(arr))
        if iB == iW and len(arr) > 1:
            iW = len(arr) - 1
        pB, pW = float(arr[iB]), float(arr[iW])

        for i, (code, name) in enumerate(elems):
            aB = 1 if i == iB else int(np.clip(round(1.0 + (pB / max(arr[i], 0.5) - 1.0) * 2.5), 1, 9))
            if i != iB and aB == 1 and pB - arr[i] > 0.35: aB = 2
            aW = 1 if i == iW else int(np.clip(round(1.0 + (arr[i] / max(pW, 0.5) - 1.0) * 2.5), 1, 9))
            if i != iW and aW == 1 and arr[i] - pW > 0.35: aW = 2
            bwm_rows.append({"Group": gcode, "Criterion Code": code, "Criterion Name": name, "Is Best?": "YES" if i == iB else "NO", "Is Worst?": "YES" if i == iW else "NO", "Best-to-Others (a_Bj)": aB, "Others-to-Worst (a_jW)": aW, "Avg Score (1-9)": round(float(arr[i]), 2)})

    return profile_df, plts_df, pd.DataFrame(bwm_rows)


def write_expert_results_to_dss(dss_excel: Path, plts_df: pd.DataFrame, bwm_df: pd.DataFrame) -> Path:
    wb = openpyxl.load_workbook(dss_excel)
    ws5 = wb["5_Expert_PLTS_Evaluation"]
    if ws5.max_row >= 3:
        ws5.delete_rows(3, ws5.max_row - 2)
    for ri, (_, r) in enumerate(plts_df.iterrows(), start=3):
        ws5.cell(ri, 1, r["Expert Role"]); ws5.cell(ri, 2, float(r["Authority Weight"])); ws5.cell(ri, 3, r["Criterion"])
        for i, a in enumerate(["A1", "A2", "A3", "A4"]):
            ws5.cell(ri, 4 + i, r[a])

    ws6 = wb["6_Expert_BWM_Weights"]
    if ws6.max_row >= 3:
        ws6.delete_rows(3, ws6.max_row - 2)
    for ri, (_, r) in enumerate(bwm_df.iterrows(), start=3):
        ws6.cell(ri, 1, r["Group"]); ws6.cell(ri, 2, r["Criterion Code"]); ws6.cell(ri, 3, r["Criterion Name"])
        ws6.cell(ri, 4, r["Is Best?"]); ws6.cell(ri, 5, r["Is Worst?"])
        ws6.cell(ri, 6, int(r["Best-to-Others (a_Bj)"])); ws6.cell(ri, 7, int(r["Others-to-Worst (a_jW)"]))
    wb.save(dss_excel)
    return dss_excel
