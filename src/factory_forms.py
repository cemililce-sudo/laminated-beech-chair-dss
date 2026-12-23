"""
Laminated Beech Chair DSS — 4 Department Mini Excel Forms & Auto-Merger (English).
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict, Optional

import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation

from src.template_generator import (
    FILL_SUBHEADER,
    _data_row,
    _header_row,
    _note_banner,
    _style_sheet,
    create_excel_template,
    get_scenario_data,
)


def create_factory_mini_forms(target_dir: Path, scenario: str = "standard") -> Dict[str, Path]:
    target_dir.mkdir(parents=True, exist_ok=True)
    data = get_scenario_data(scenario)
    paths: Dict[str, Path] = {}

    wb1 = openpyxl.Workbook(); ws = wb1.active; ws.title = "1_Order_and_Constraints"
    _note_banner(ws, 1, 3, "DEPT 1 — SALES / PLANNING / R&D: Edit only yellow cells. Sample values are provided as reference.")
    _header_row(ws, 2, ["Parameter", "Your Value", "Description"])
    for i, r in enumerate(data["order"], start=3): _data_row(ws, i, list(r), input_cols={2})
    _style_sheet(ws, {1: 42, 2: 44, 3: 60})
    for rng, f in [("B6", '"STANDARD,LOSS_AVERSE"'), ("B10:B12", '"YES,NO"'), ("B22", '"DRY_DOMESTIC,TEMPERATE_MIXED,HUMID_COASTAL,MARITIME_CONTAINER"'), ("B24", '"B2C_ECOMMERCE,B2B_CORPORATE,EXPORT_DEALER"')]:
        dv = DataValidation(type="list", formula1=f, allow_blank=False); ws.add_data_validation(dv); dv.add(rng)
    p1 = target_dir / "01_Sales_Planning_RnD_Form.xlsx"; wb1.save(p1); paths["sales"] = p1

    wb2 = openpyxl.Workbook(); ws = wb2.active; ws.title = "2_Quantitative_ERP_Data"
    _note_banner(ws, 1, 9, "DEPT 2 — COSTING / PRODUCTION / LOGISTICS: Fill yellow cells for A1 (Assembled), A2 (Semi-Assembled), A3 (RTA), A4 (Regional Assembly).")
    _header_row(ws, 2, ["Code", "Sub-Criterion", "Direction", "Unit", "A1", "A2", "A3", "A4", "Uncertainty_CV"])
    for i, r in enumerate(data["erp"], start=3): _data_row(ws, i, list(r), input_cols={5, 6, 7, 8, 9})
    _style_sheet(ws, {1: 9, 2: 38, 3: 10, 4: 14, 5: 11, 6: 11, 7: 11, 8: 11, 9: 15})
    p2 = target_dir / "02_Costing_Production_Logistics_Form.xlsx"; wb2.save(p2); paths["logistics"] = p2

    wb3 = openpyxl.Workbook(); ws3 = wb3.active; ws3.title = "3_Damage_SubModel"
    _note_banner(ws3, 1, 6, "DEPT 3 — QUALITY / AFTER-SALES SERVICE: Enter 12-24 month mechanism damage probabilities (0-1) and repair/replacement costs.")
    _header_row(ws3, 2, ["Alternative", "P_del (Delamination)", "P_nem (Moisture)", "P_yuz (Surface)", "P_bag (Fastener)"])
    for i, r in enumerate(data["damage"], start=3): _data_row(ws3, i, list(r), input_cols={2, 3, 4, 5})
    _header_row(ws3, 9, ["Mechanism", "Description", "Repairability (rho)", "Repair Cost (USD)", "Replacement Cost (USD)", "Prior N"], fill=FILL_SUBHEADER)
    for i, r in enumerate(data["damage_param"], start=10): _data_row(ws3, i, list(r), input_cols={3, 4, 5, 6})
    _style_sheet(ws3, {1: 14, 2: 38, 3: 20, 4: 20, 5: 22, 6: 14})

    ws7 = wb3.create_sheet("7_New_Bayesian_Feedback")
    _note_banner(ws7, 1, 6, "OPTIONAL PERIODIC FEEDBACK: Enter new completed shipments (N) and observed damage counts (k). Keep 0 if none.")
    _header_row(ws7, 2, ["Alternative", "New Shipments (N)", "k_del", "k_nem", "k_yuz", "k_bag"])
    for i, r in enumerate(data["feedback"], start=3): _data_row(ws7, i, list(r), input_cols={2, 3, 4, 5, 6})
    _style_sheet(ws7, {1: 14, 2: 20, 3: 14, 4: 14, 5: 14, 6: 14})
    p3 = target_dir / "03_Quality_Service_Damage_Form.xlsx"; wb3.save(p3); paths["quality"] = p3

    wb4 = openpyxl.Workbook(); ws5 = wb4.active; ws5.title = "5_Expert_PLTS_Evaluation"
    _note_banner(ws5, 1, 7, "DEPT 4 — EXPERT PANEL (Sheet 1): Scale VL, L, M, H, VH (e.g., 'M(0.4); H(0.6)' or single term 'H'). Or use the Expert Google Form.")
    _header_row(ws5, 2, ["Expert Role", "Authority Weight", "Criterion", "A1", "A2", "A3", "A4"])
    for i, r in enumerate(data["plts"], start=3): _data_row(ws5, i, list(r), input_cols={2, 4, 5, 6, 7})
    _style_sheet(ws5, {1: 24, 2: 18, 3: 11, 4: 20, 5: 20, 6: 20, 7: 20})

    ws6 = wb4.create_sheet("6_Expert_BWM_Weights")
    _note_banner(ws6, 1, 7, "DEPT 4 — EXPERT PANEL (Sheet 2): Hierarchical BWM (1-9 scale). Select 1 Best and 1 Worst criterion per group.")
    _header_row(ws6, 2, ["Group", "Criterion Code", "Criterion Name", "Is Best?", "Is Worst?", "Best-to-Others (a_Bj)", "Others-to-Worst (a_jW)"])
    for i, r in enumerate(data["bwm"], start=3): _data_row(ws6, i, list(r), input_cols={4, 5, 6, 7})
    _style_sheet(ws6, {1: 10, 2: 15, 3: 38, 4: 11, 5: 11, 6: 22, 7: 22})
    p4 = target_dir / "04_Expert_Panel_PLTS_BWM_Form.xlsx"; wb4.save(p4); paths["expert"] = p4

    chk = target_dir / "FACTORY_DATA_COLLECTION_CHECKLIST.md"
    chk.write_text(
        "# Factory Data Collection Checklist (Laminated Beech Chair DSS)\n\n"
        "1. **Sales / Planning / R&D:** `01_Sales_Planning_RnD_Form.xlsx` (Order size, RTA joint feasibility, regional assembly availability, climate & channel profiles).\n"
        "2. **Costing / Production / Logistics:** `02_Costing_Production_Logistics_Form.xlsx` (Unit packaging, freight, labor, lead time, volume, CO2, recyclability).\n"
        "3. **Quality / After-Sales Service:** `03_Quality_Service_Damage_Form.xlsx` (4-mechanism damage rates, repairability, repair/replacement costs, optional Bayesian logs).\n"
        "4. **Expert Panel (Industry &/or Academics):** Either `04_Expert_Panel_PLTS_BWM_Form.xlsx` or the 1-click **Expert Google Form**.\n"
        "5. **Customers:** Distribute the 1-click **Customer Google Form** and import the `.xlsx` export directly in the web app.\n",
        encoding="utf-8",
    )
    paths["checklist"] = chk
    return paths


def _copy_values(src_ws, dst_ws) -> None:
    for r in range(3, src_ws.max_row + 1):
        for c in range(1, src_ws.max_column + 1):
            v = src_ws.cell(r, c).value
            if v is not None:
                dst_ws.cell(r, c).value = v


def merge_department_forms(
    target_master_excel: Path,
    base_template: Optional[Path] = None,
    sales_form: Optional[Path] = None,
    logistics_form: Optional[Path] = None,
    quality_form: Optional[Path] = None,
    expert_form: Optional[Path] = None,
):
    wb_m = openpyxl.load_workbook(base_template) if (base_template and base_template.exists()) else openpyxl.load_workbook(create_excel_template(target_master_excel, "standard"))
    merged = []
    for path, sheets, label in [
        (sales_form, ["1_Order_and_Constraints"], "Sales / Planning / R&D"),
        (logistics_form, ["2_Quantitative_ERP_Data"], "Costing / Production / Logistics"),
        (quality_form, ["3_Damage_SubModel", "7_New_Bayesian_Feedback"], "Quality / Service"),
        (expert_form, ["5_Expert_PLTS_Evaluation", "6_Expert_BWM_Weights"], "Expert Panel (PLTS + BWM)"),
    ]:
        if path and Path(path).exists():
            wb_s = openpyxl.load_workbook(path, data_only=True)
            for sh in sheets:
                if sh in wb_s.sheetnames and sh in wb_m.sheetnames:
                    _copy_values(wb_s[sh], wb_m[sh])
            merged.append(label)
    target_master_excel.parent.mkdir(parents=True, exist_ok=True)
    wb_m.save(target_master_excel)
    return target_master_excel, merged
