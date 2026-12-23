"""
Laminated Beech Chair DSS — Editable Excel Input Template & Synthetic Scenario Builder (English).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


FILL_HEADER = PatternFill("solid", fgColor="1B365D")
FILL_SUBHEADER = PatternFill("solid", fgColor="2C5282")
FILL_INPUT = PatternFill("solid", fgColor="FFFDF0")
FILL_INFO = PatternFill("solid", fgColor="F4F6F9")

FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_SUBHEADER = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_NORMAL = Font(name="Calibri", size=10, color="111111")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="4A5568")

THIN_SIDE = Side(border_style="thin", color="CBD5E0")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def _style_sheet(ws, col_widths: Dict[int, float]) -> None:
    for idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.views.sheetView[0].showGridLines = True


def _header_row(ws, row_idx: int, headers: list[str], fill=FILL_HEADER, font=FONT_HEADER) -> None:
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=text)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_ALL
    ws.row_dimensions[row_idx].height = 26


def _data_row(ws, row_idx: int, values: list[Any], input_cols: set[int] | None = None) -> None:
    input_cols = input_cols or set()
    for col_idx, val in enumerate(values, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=val)
        cell.font = FONT_NORMAL
        cell.border = BORDER_ALL
        if col_idx in input_cols:
            cell.fill = FILL_INPUT
        if isinstance(val, (int, float)):
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[row_idx].height = 21


def _note_banner(ws, row_idx: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=max_col)
    cell = ws.cell(row=row_idx, column=1, value=text)
    cell.fill = FILL_INFO
    cell.font = FONT_NOTE
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[row_idx].height = 30


def get_scenario_data(scenario: str = "standard") -> Dict[str, Any]:
    """Returns realistic synthetic datasets for laminated beech chair shipping scenarios (USD)."""
    if scenario == "export_humid":
        return {
            "order": [
                ("Order / Product Name", "Laminated Beech Chair — Export (High-Humidity Corridor)", "Displayed on reports and figure titles"),
                ("Product Family Code", "LBC-EXP-2026", "Internal SKU / series tracking code"),
                ("Order Quantity (units)", 180, "Total chairs in this shipment"),
                ("Decision Mode", "LOSS_AVERSE", "STANDARD (q-ROF-CoCoSo) or LOSS_AVERSE (q-ROF-TODIM)"),
                ("Loss Aversion (theta)", 2.25, "TODIM attenuation factor (1.0 = highly loss-averse, 2.25 = standard, 5.0 = near-neutral)"),
                ("Subjective-Objective Balance (lambda)", 0.70, "Range 0.50-1.00; higher for new product lines with limited historical data"),
                ("CRP Consensus Threshold (epsilon)", 0.85, "Expert consensus target (recommended: 0.85)"),
                ("Joints Suitable for RTA Disassembly?", "YES", "If NO, A3 and A4 are eliminated at Layer 1 Feasibility Gate"),
                ("Regional Assembly Network Available?", "NO", "If NO, A4 (Flat-Pack + Regional Assembly) is eliminated at Layer 1"),
                ("Contract Requires Assembled Delivery?", "NO", "If YES, only A1 remains and MCDM is bypassed"),
                ("Min. RTA Batch Size (units)", 50, "Layer 6: Orders below this trigger operational constraint for A3/A4"),
                ("Seasonal Installation Capacity (units)", 0, "Layer 6: Orders exceeding capacity trigger fallback for A4"),
                ("Max Warehouse Volume Limit (m3)", 90.0, "Layer 6: Alternatives exceeding total volume ceiling are constrained"),
                ("Base Unit Selling Price (USD)", 175.0, "Reference selling price for lowest-freight configuration"),
                ("Freight Cost Pass-Through (alpha, 0-1)", 0.50, "0 = Firm absorbs extra freight, 1 = Fully passed to customer price"),
                ("Regional Installation Service Fee (A4, USD)", 0.0, "Separate local assembly fee for A4 (0 if unavailable)"),
                ("Technical Service / Installation Pass-Through (beta, 0-1)", 0.25, "0 = Free service/installation (firm pays), 1 = User-side service & A4 fee passed to customer"),
                ("Units per Customer Set", 4, "1 = Single chair, 4-8 = Dining set (multi-unit fatigue + nested volume savings)"),
                ("Post-Assembly Return Rate (%)", 2.0, "Return-Box Asymmetry: Disassembly scrap/value loss on returned chairs"),
                ("Climate / Route Profile", "MARITIME_CONTAINER", "DRY_DOMESTIC, TEMPERATE_MIXED, HUMID_COASTAL, or MARITIME_CONTAINER"),
                ("Warehouse + Transit Exposure (days)", 38, "Hygro-fatigue exposure duration scaling delamination & moisture swelling"),
                ("Sales Channel Type", "EXPORT_DEALER", "B2C_ECOMMERCE (high 1-star penalty), B2B_CORPORATE, or EXPORT_DEALER"),
                ("Reference Transport Distance (km)", 2200, "Order position highlighted on the 2D Managerial Policy Map"),
            ],
            "erp": [
                ("C1.1", "Packaging material cost", "MIN", "USD/unit", 9.5, 7.2, 5.6, 6.0, 0.08),
                ("C1.2", "Freight and logistics cost", "MIN", "USD/unit", 41.0, 22.0, 12.6, 13.5, 0.12),
                ("C1.3", "Factory assembly & packing labor", "MIN", "USD/unit", 14.8, 8.0, 3.1, 3.5, 0.06),
                ("C4.1", "Order fulfillment lead time", "MIN", "days", 24.0, 17.0, 14.0, 29.0, 0.10),
                ("C4.2", "Warehouse & vehicle volume usage", "MIN", "m3/unit", 0.44, 0.23, 0.11, 0.12, 0.05),
                ("C4.3", "Missing / defective fastener rate", "MIN", "%", 0.35, 1.40, 4.80, 1.90, 0.15),
                ("C4.4", "Reshipment & reverse logistics rate", "MIN", "%", 3.90, 2.20, 6.40, 2.60, 0.16),
                ("C5.1", "Packaging material consumption", "MIN", "kg/unit", 5.20, 3.70, 2.50, 2.60, 0.06),
                ("C5.2", "Transport carbon emissions", "MIN", "kg CO2e/unit", 31.5, 16.8, 9.4, 10.6, 0.10),
                ("C5.3", "Non-repairable wood component scrap", "MIN", "%", 3.40, 1.80, 4.90, 2.30, 0.14),
                ("C5.4", "Packaging recyclability ratio", "MAX", "%", 72.0, 81.0, 86.0, 84.0, 0.05),
            ],
            "damage": [
                ("A1", 0.032, 0.068, 0.055, 0.012),
                ("A2", 0.018, 0.034, 0.042, 0.020),
                ("A3", 0.014, 0.025, 0.048, 0.095),
                ("A4", 0.014, 0.028, 0.044, 0.038),
            ],
            "damage_param": [
                ("del", "Delamination / glue-line failure", 0.05, 30.0, 135.0, 120),
                ("nem", "Moisture-induced swelling / warping", 0.15, 35.0, 122.0, 120),
                ("yuz", "Surface scratch / impact dent", 0.78, 17.0, 78.0, 120),
                ("bag", "Fastener pull-out / joint loosening", 0.62, 22.0, 94.0, 120),
            ],
            "satisfaction": [
                ("A1", 0.00, 0.99, 0.95, 4.35, 200.0),
                ("A2", 0.35, 0.94, 0.86, 4.45, 215.0),
                ("A3", 0.85, 0.71, 0.56, 3.70, 187.0),
                ("A4", 0.12, 0.92, 0.88, 3.90, 196.0),
            ],
            "ikea_param": [
                ("gamma (Successful effort reward coefficient)", 0.55),
                ("delta (Failed effort penalty coefficient)", 1.35),
            ],
            "plts": [
                ("Sales & Operations", 0.22, "C2.4", "L(0.4); M(0.6)", "M(0.3); H(0.7)", "M(0.5); H(0.5)", "M(0.4); H(0.6)"),
                ("Logistics", 0.22, "C2.4", "L(0.5); M(0.5)", "M(0.4); H(0.6)", "M(0.6); H(0.4)", "M(0.5); H(0.5)"),
                ("Product Engineering", 0.24, "C2.4", "L(0.6); M(0.4)", "H(0.7); VH(0.3)", "L(0.4); M(0.6)", "M(0.5); H(0.5)"),
                ("Quality Assurance", 0.18, "C2.4", "L(0.5); M(0.5)", "H(0.8); VH(0.2)", "L(0.5); M(0.5)", "M(0.6); H(0.4)"),
                ("Customer Experience", 0.14, "C2.4", "M(0.6); H(0.4)", "M(0.4); H(0.6)", "L(0.5); M(0.5)", "M(0.5); H(0.5)"),
                ("Sales & Operations", 0.22, "C3.3", "H(0.7); VH(0.3)", "H(0.8); VH(0.2)", "L(0.6); M(0.4)", "L(0.5); M(0.5)"),
                ("Logistics", 0.22, "C3.3", "H(0.6); VH(0.4)", "H(0.7); VH(0.3)", "L(0.5); M(0.5)", "L(0.6); M(0.4)"),
                ("Product Engineering", 0.24, "C3.3", "H(0.8); VH(0.2)", "H(0.7); VH(0.3)", "VL(0.3); L(0.7)", "M(0.6); H(0.4)"),
                ("Quality Assurance", 0.18, "C3.3", "H(0.7); VH(0.3)", "H(0.7); VH(0.3)", "L(0.7); M(0.3)", "L(0.4); M(0.6)"),
                ("Customer Experience", 0.14, "C3.3", "H(0.6); VH(0.4)", "H(0.6); VH(0.4)", "VL(0.4); L(0.6)", "M(0.5); H(0.5)"),
            ],
            "bwm": [
                ("MAIN", "C1", "Economy", "NO", "NO", 2, 4),
                ("MAIN", "C2", "Damage Risk", "YES", "NO", 1, 7),
                ("MAIN", "C3", "Customer Satisfaction", "NO", "NO", 2, 4),
                ("MAIN", "C4", "Operations", "NO", "NO", 4, 2),
                ("MAIN", "C5", "Sustainability", "NO", "YES", 7, 1),
                ("C1", "C1.1", "Packaging material cost", "NO", "YES", 5, 1),
                ("C1", "C1.2", "Freight and logistics cost", "YES", "NO", 1, 5),
                ("C1", "C1.3", "Factory assembly & packing labor", "NO", "NO", 3, 2),
                ("C1", "C1.4", "Expected net damage & service cost", "NO", "NO", 2, 4),
                ("C2", "C2.1", "Delamination probability", "YES", "NO", 1, 6),
                ("C2", "C2.2", "Moisture swelling-deformation risk", "NO", "NO", 2, 4),
                ("C2", "C2.3", "Surface & fastener damage risk", "NO", "NO", 3, 3),
                ("C2", "C2.4", "Technical repairability index", "NO", "YES", 6, 1),
                ("C3", "C3.1", "Net assembly experience utility (IKEA)", "YES", "NO", 1, 5),
                ("C3", "C3.2", "Delivery & packaging satisfaction", "NO", "NO", 2, 3),
                ("C3", "C3.3", "After-sales support perception", "NO", "YES", 5, 1),
                ("C3", "C3.4", "Net Consumer Surplus (Price-Value)", "NO", "NO", 2, 3),
                ("C4", "C4.1", "Order fulfillment lead time", "NO", "NO", 2, 3),
                ("C4", "C4.2", "Warehouse & vehicle volume usage", "YES", "NO", 1, 5),
                ("C4", "C4.3", "Missing / defective fastener rate", "NO", "NO", 2, 3),
                ("C4", "C4.4", "Reshipment & reverse logistics rate", "NO", "YES", 5, 1),
                ("C5", "C5.1", "Packaging material consumption", "NO", "NO", 3, 2),
                ("C5", "C5.2", "Transport carbon emissions", "YES", "NO", 1, 5),
                ("C5", "C5.3", "Non-repairable wood scrap", "NO", "NO", 2, 3),
                ("C5", "C5.4", "Packaging recyclability ratio", "NO", "YES", 5, 1),
            ],
            "feedback": [
                ("A1", 40, 2, 4, 2, 0),
                ("A2", 60, 1, 2, 2, 1),
                ("A3", 30, 1, 1, 2, 4),
                ("A4", 0, 0, 0, 0, 0),
            ],
        }

    return {
        "order": [
            ("Order / Product Name", "Laminated Beech Chair — Standard Domestic Order", "Displayed on reports and figure titles"),
            ("Product Family Code", "LBC-STD-2026", "Internal SKU / series tracking code"),
            ("Order Quantity (units)", 120, "Total chairs in this shipment"),
            ("Decision Mode", "STANDARD", "STANDARD (q-ROF-CoCoSo) or LOSS_AVERSE (q-ROF-TODIM)"),
            ("Loss Aversion (theta)", 1.50, "TODIM attenuation factor (1.0 = highly loss-averse, 2.25 = standard, 5.0 = near-neutral)"),
            ("Subjective-Objective Balance (lambda)", 0.60, "Range 0.50-1.00; 0.55-0.65 recommended for mature datasets"),
            ("CRP Consensus Threshold (epsilon)", 0.85, "Expert consensus target (recommended: 0.85)"),
            ("Joints Suitable for RTA Disassembly?", "YES", "If NO, A3 and A4 are eliminated at Layer 1 Feasibility Gate"),
            ("Regional Assembly Network Available?", "YES", "If NO, A4 (Flat-Pack + Regional Assembly) is eliminated at Layer 1"),
            ("Contract Requires Assembled Delivery?", "NO", "If YES, only A1 remains and MCDM is bypassed"),
            ("Min. RTA Batch Size (units)", 30, "Layer 6: Orders below this trigger operational constraint for A3/A4"),
            ("Seasonal Installation Capacity (units)", 150, "Layer 6: Orders exceeding capacity trigger fallback for A4"),
            ("Max Warehouse Volume Limit (m3)", 60.0, "Layer 6: Alternatives exceeding total volume ceiling are constrained"),
            ("Base Unit Selling Price (USD)", 160.0, "Reference selling price for lowest-freight configuration"),
            ("Freight Cost Pass-Through (alpha, 0-1)", 0.50, "0 = Firm absorbs extra freight, 1 = Fully passed to customer price"),
            ("Regional Installation Service Fee (A4, USD)", 9.0, "Separate local assembly service fee for A4"),
            ("Technical Service / Installation Pass-Through (beta, 0-1)", 0.30, "0 = Free service/installation (firm pays), 1 = User-side service & A4 fee passed to customer"),
            ("Units per Customer Set", 4, "1 = Single chair, 4-8 = Dining set (multi-unit fatigue + nested volume savings)"),
            ("Post-Assembly Return Rate (%)", 4.5, "Return-Box Asymmetry: Disassembly scrap/value loss on returned chairs"),
            ("Climate / Route Profile", "TEMPERATE_MIXED", "DRY_DOMESTIC, TEMPERATE_MIXED, HUMID_COASTAL, or MARITIME_CONTAINER"),
            ("Warehouse + Transit Exposure (days)", 14, "Hygro-fatigue exposure duration scaling delamination & moisture swelling"),
            ("Sales Channel Type", "B2C_ECOMMERCE", "B2C_ECOMMERCE (high 1-star penalty), B2B_CORPORATE, or EXPORT_DEALER"),
            ("Reference Transport Distance (km)", 650, "Order position highlighted on the 2D Managerial Policy Map"),
        ],
        "erp": [
            ("C1.1", "Packaging material cost", "MIN", "USD/unit", 6.8, 5.3, 4.2, 4.5, 0.05),
            ("C1.2", "Freight and logistics cost", "MIN", "USD/unit", 18.0, 10.0, 6.0, 6.8, 0.08),
            ("C1.3", "Factory assembly & packing labor", "MIN", "USD/unit", 13.5, 6.9, 2.7, 3.1, 0.05),
            ("C4.1", "Order fulfillment lead time", "MIN", "days", 11.0, 8.0, 6.0, 14.0, 0.08),
            ("C4.2", "Warehouse & vehicle volume usage", "MIN", "m3/unit", 0.44, 0.23, 0.11, 0.12, 0.04),
            ("C4.3", "Missing / defective fastener rate", "MIN", "%", 0.30, 1.20, 4.10, 1.60, 0.12),
            ("C4.4", "Reshipment & reverse logistics rate", "MIN", "%", 2.40, 1.60, 4.80, 2.10, 0.12),
            ("C5.1", "Packaging material consumption", "MIN", "kg/unit", 4.30, 3.10, 2.20, 2.35, 0.05),
            ("C5.2", "Transport carbon emissions", "MIN", "kg CO2e/unit", 14.2, 7.8, 4.5, 5.9, 0.07),
            ("C5.3", "Non-repairable wood component scrap", "MIN", "%", 2.10, 1.30, 3.60, 1.70, 0.10),
            ("C5.4", "Packaging recyclability ratio", "MAX", "%", 76.0, 84.0, 88.0, 85.0, 0.04),
        ],
        "damage": [
            ("A1", 0.022, 0.042, 0.048, 0.010),
            ("A2", 0.013, 0.021, 0.036, 0.018),
            ("A3", 0.011, 0.016, 0.042, 0.078),
            ("A4", 0.011, 0.018, 0.039, 0.028),
        ],
        "damage_param": [
            ("del", "Delamination / glue-line failure", 0.05, 21.0, 110.0, 200),
            ("nem", "Moisture-induced swelling / warping", 0.15, 24.0, 100.0, 200),
            ("yuz", "Surface scratch / impact dent", 0.80, 11.0, 63.0, 200),
            ("bag", "Fastener pull-out / joint loosening", 0.65, 13.5, 76.0, 200),
        ],
        "satisfaction": [
            ("A1", 0.00, 0.99, 0.96, 4.40, 180.0),
            ("A2", 0.35, 0.95, 0.88, 4.55, 195.0),
            ("A3", 0.85, 0.74, 0.59, 3.85, 169.0),
            ("A4", 0.10, 0.94, 0.91, 4.15, 185.0),
        ],
        "ikea_param": [
            ("gamma (Successful effort reward coefficient)", 0.57),
            ("delta (Failed effort penalty coefficient)", 1.25),
        ],
        "plts": [
            ("Sales & Operations", 0.22, "C2.4", "L(0.4); M(0.6)", "M(0.2); H(0.8)", "M(0.5); H(0.5)", "M(0.4); H(0.6)"),
            ("Logistics", 0.20, "C2.4", "L(0.5); M(0.5)", "M(0.3); H(0.7)", "M(0.6); H(0.4)", "M(0.4); H(0.6)"),
            ("Product Engineering", 0.24, "C2.4", "L(0.5); M(0.5)", "H(0.7); VH(0.3)", "L(0.4); M(0.6)", "M(0.5); H(0.5)"),
            ("Quality Assurance", 0.18, "C2.4", "L(0.4); M(0.6)", "H(0.8); VH(0.2)", "L(0.4); M(0.6)", "M(0.5); H(0.5)"),
            ("Customer Experience", 0.16, "C2.4", "M(0.5); H(0.5)", "H(0.7); VH(0.3)", "L(0.5); M(0.5)", "M(0.5); H(0.5)"),
            ("Sales & Operations", 0.22, "C3.3", "H(0.7); VH(0.3)", "H(0.8); VH(0.2)", "L(0.5); M(0.5)", "H(0.6); VH(0.4)"),
            ("Logistics", 0.20, "C3.3", "H(0.7); VH(0.3)", "H(0.7); VH(0.3)", "L(0.5); M(0.5)", "M(0.5); H(0.5)"),
            ("Product Engineering", 0.24, "C3.3", "H(0.8); VH(0.2)", "H(0.8); VH(0.2)", "L(0.6); M(0.4)", "M(0.4); H(0.6)"),
            ("Quality Assurance", 0.18, "C3.3", "H(0.7); VH(0.3)", "H(0.7); VH(0.3)", "L(0.6); M(0.4)", "M(0.5); H(0.5)"),
            ("Customer Experience", 0.16, "C3.3", "H(0.6); VH(0.4)", "H(0.7); VH(0.3)", "L(0.6); M(0.4)", "H(0.7); VH(0.3)"),
        ],
        "bwm": [
            ("MAIN", "C1", "Economy", "YES", "NO", 1, 6),
            ("MAIN", "C2", "Damage Risk", "NO", "NO", 2, 4),
            ("MAIN", "C3", "Customer Satisfaction", "NO", "NO", 2, 4),
            ("MAIN", "C4", "Operations", "NO", "NO", 3, 2),
            ("MAIN", "C5", "Sustainability", "NO", "YES", 6, 1),
            ("C1", "C1.1", "Packaging material cost", "NO", "YES", 4, 1),
            ("C1", "C1.2", "Freight and logistics cost", "YES", "NO", 1, 4),
            ("C1", "C1.3", "Factory assembly & packing labor", "NO", "NO", 2, 2),
            ("C1", "C1.4", "Expected net damage & service cost", "NO", "NO", 2, 3),
            ("C2", "C2.1", "Delamination probability", "YES", "NO", 1, 5),
            ("C2", "C2.2", "Moisture swelling-deformation risk", "NO", "NO", 2, 3),
            ("C2", "C2.3", "Surface & fastener damage risk", "NO", "NO", 2, 3),
            ("C2", "C2.4", "Technical repairability index", "NO", "YES", 5, 1),
            ("C3", "C3.1", "Net assembly experience utility (IKEA)", "YES", "NO", 1, 5),
            ("C3", "C3.2", "Delivery & packaging satisfaction", "NO", "NO", 2, 3),
            ("C3", "C3.3", "After-sales support perception", "NO", "YES", 5, 1),
            ("C3", "C3.4", "Net Consumer Surplus (Price-Value)", "NO", "NO", 2, 3),
            ("C4", "C4.1", "Order fulfillment lead time", "NO", "NO", 2, 3),
            ("C4", "C4.2", "Warehouse & vehicle volume usage", "YES", "NO", 1, 5),
            ("C4", "C4.3", "Missing / defective fastener rate", "NO", "NO", 3, 2),
            ("C4", "C4.4", "Reshipment & reverse logistics rate", "NO", "YES", 5, 1),
            ("C5", "C5.1", "Packaging material consumption", "NO", "NO", 2, 3),
            ("C5", "C5.2", "Transport carbon emissions", "YES", "NO", 1, 5),
            ("C5", "C5.3", "Non-repairable wood scrap", "NO", "NO", 2, 3),
            ("C5", "C5.4", "Packaging recyclability ratio", "NO", "YES", 5, 1),
        ],
        "feedback": [
            ("A1", 0, 0, 0, 0, 0),
            ("A2", 0, 0, 0, 0, 0),
            ("A3", 0, 0, 0, 0, 0),
            ("A4", 0, 0, 0, 0, 0),
        ],
    }


def create_excel_template(target_path: Path, scenario: str = "standard") -> Path:
    """Builds a 7-sheet formatted Excel DSS input workbook with dropdown validations."""
    data = get_scenario_data(scenario)
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "1_Order_and_Constraints"
    _note_banner(ws1, 1, 3, "Edit yellow cells for your order and operational constraints. Layer 1 (Feasibility Gate) and Layer 6 (Policy Gate) read this sheet.")
    _header_row(ws1, 2, ["Parameter", "Value", "Description"])
    for idx, row in enumerate(data["order"], start=3):
        _data_row(ws1, idx, list(row), input_cols={2})
    _style_sheet(ws1, {1: 42, 2: 46, 3: 62})

    dv_mode = DataValidation(type="list", formula1='"STANDARD,LOSS_AVERSE"', allow_blank=False)
    ws1.add_data_validation(dv_mode)
    dv_mode.add("B6")
    dv_yn = DataValidation(type="list", formula1='"YES,NO"', allow_blank=False)
    ws1.add_data_validation(dv_yn)
    dv_yn.add("B10:B12")
    dv_cli = DataValidation(type="list", formula1='"DRY_DOMESTIC,TEMPERATE_MIXED,HUMID_COASTAL,MARITIME_CONTAINER"', allow_blank=False)
    ws1.add_data_validation(dv_cli)
    dv_cli.add("B22")
    dv_ch = DataValidation(type="list", formula1='"B2C_ECOMMERCE,B2B_CORPORATE,EXPORT_DEALER"', allow_blank=False)
    ws1.add_data_validation(dv_ch)
    dv_ch.add("B24")

    ws2 = wb.create_sheet("2_Quantitative_ERP_Data")
    _note_banner(ws2, 1, 9, "A1: Fully Assembled | A2: Semi-Assembled (SKD) | A3: Ready-to-Assemble (RTA) | A4: Flat-Pack + Regional Assembly. Uncertainty_CV maps into q-ROF hesitancy.")
    _header_row(ws2, 2, ["Code", "Sub-Criterion", "Direction", "Unit", "A1", "A2", "A3", "A4", "Uncertainty_CV"])
    for idx, row in enumerate(data["erp"], start=3):
        _data_row(ws2, idx, list(row), input_cols={5, 6, 7, 8, 9})
    _style_sheet(ws2, {1: 9, 2: 38, 3: 10, 4: 14, 5: 11, 6: 11, 7: 11, 8: 11, 9: 15})

    ws3 = wb.create_sheet("3_Damage_SubModel")
    _note_banner(ws3, 1, 6, "Sub-Model 2A: Four-mechanism damage probabilities (0-1) and repairability/cost parameters. E[C_dam] = Sum P_d * [rho_d*C_rep + (1-rho_d)*C_repl].")
    _header_row(ws3, 2, ["Alternative", "P_del (Delamination)", "P_nem (Moisture)", "P_yuz (Surface)", "P_bag (Fastener)"])
    for idx, row in enumerate(data["damage"], start=3):
        _data_row(ws3, idx, list(row), input_cols={2, 3, 4, 5})
    _header_row(ws3, 9, ["Mechanism", "Description", "Repairability (rho)", "Repair Cost (USD)", "Replacement Cost (USD)", "Prior N"], fill=FILL_SUBHEADER)
    for idx, row in enumerate(data["damage_param"], start=10):
        _data_row(ws3, idx, list(row), input_cols={3, 4, 5, 6})
    _style_sheet(ws3, {1: 14, 2: 38, 3: 20, 4: 20, 5: 22, 6: 14})

    ws4 = wb.create_sheet("4_Satisfaction_SubModel")
    _note_banner(ws4, 1, 6, "Sub-Model 2B (Conditional IKEA Effect): Delta_U = gamma*E*(P_suc*C_comp) - delta*E*(1 - P_suc*C_comp). Effort, success, and competence are in [0, 1].")
    _header_row(ws4, 2, ["Alternative", "Effort (E, 0-1)", "Success Prob (P_suc)", "Competence (C_comp)", "C3.2 Delivery (1-5)", "C3.4 WTP (USD)"])
    for idx, row in enumerate(data["satisfaction"], start=3):
        _data_row(ws4, idx, list(row), input_cols={2, 3, 4, 5, 6})
    _header_row(ws4, 9, ["Model Coefficient", "Value"], fill=FILL_SUBHEADER)
    for idx, row in enumerate(data["ikea_param"], start=10):
        _data_row(ws4, idx, list(row), input_cols={2})
    _style_sheet(ws4, {1: 42, 2: 18, 3: 22, 4: 22, 5: 20, 6: 18})

    ws5 = wb.create_sheet("5_Expert_PLTS_Evaluation")
    _note_banner(ws5, 1, 7, "Linguistic scale: VL (Very Low), L (Low), M (Medium), H (High), VH (Very High). Format: 'M(0.4); H(0.6)' or single term 'H'. Criteria: C2.4 & C3.3.")
    _header_row(ws5, 2, ["Expert Role", "Authority Weight", "Criterion", "A1", "A2", "A3", "A4"])
    for idx, row in enumerate(data["plts"], start=3):
        _data_row(ws5, idx, list(row), input_cols={2, 4, 5, 6, 7})
    _style_sheet(ws5, {1: 24, 2: 18, 3: 11, 4: 20, 5: 20, 6: 20, 7: 20})

    ws6 = wb.create_sheet("6_Expert_BWM_Weights")
    _note_banner(ws6, 1, 7, "Hierarchical q-ROF-BWM: Select 1 Best (a_Bj=1) and 1 Worst (a_jW=1) criterion per group (MAIN, C1..C5). Comparison scale: 1 (equal) to 9 (absolute).")
    _header_row(ws6, 2, ["Group", "Criterion Code", "Criterion Name", "Is Best?", "Is Worst?", "Best-to-Others (a_Bj)", "Others-to-Worst (a_jW)"])
    for idx, row in enumerate(data["bwm"], start=3):
        _data_row(ws6, idx, list(row), input_cols={4, 5, 6, 7})
    _style_sheet(ws6, {1: 10, 2: 15, 3: 38, 4: 11, 5: 11, 6: 22, 7: 22})

    ws7 = wb.create_sheet("7_New_Bayesian_Feedback")
    _note_banner(ws7, 1, 6, "Layer 7 (Optional Closed-Loop Bayesian Update): Enter completed shipment count (N) and observed damage counts (k_del..k_bag). Keep N=0 if no new data.")
    _header_row(ws7, 2, ["Alternative", "New Shipments (N)", "k_del (Delamination)", "k_nem (Moisture)", "k_yuz (Surface)", "k_bag (Fastener)"])
    for idx, row in enumerate(data["feedback"], start=3):
        _data_row(ws7, idx, list(row), input_cols={2, 3, 4, 5, 6})
    _style_sheet(ws7, {1: 14, 2: 20, 3: 22, 4: 18, 5: 16, 6: 18})

    target_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target_path)
    return target_path


if __name__ == "__main__":
    root = Path(__file__).resolve().parent.parent
    data_dir = root / "data"
    create_excel_template(data_dir / "01_standard_domestic_scenario.xlsx", "standard")
    create_excel_template(data_dir / "02_export_high_humidity_scenario.xlsx", "export_humid")
    create_excel_template(data_dir / "BLANK_NEW_ORDER_TEMPLATE.xlsx", "standard")
    print("Created English synthetic scenarios in:", data_dir)
