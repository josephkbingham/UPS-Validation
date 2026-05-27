"""Build the UPS lithium validation matrix workbook and sync markdown notes.

This script intentionally avoids openpyxl Table objects because this repository's
workbook history showed Excel/OneDrive repair warnings when table XML was used.
It uses normal ranges with filters, styles, validations, and conditional formats.
"""

from __future__ import annotations

import argparse
import zipfile
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Tuple

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

from validation_matrix_data import (
    HANDOFF_SHEETS,
    INPUT_PARAMETERS,
    INSPECTION_ITEMS,
    MATRIX_ROWS,
    OPEN_ITEMS,
    SOURCE_DOCUMENTS,
    STANDARD_ROWS,
    INTERNAL_ROWS,
    TEST_EQUIPMENT_ITEMS,
)

ROOT = Path(__file__).resolve().parent
WORKBOOK_PATH = ROOT / "UPS_Lithium_Validation_Test_Matrix_fixed.xlsx"
MARKDOWN_PATH = ROOT / "UPS_Lithium_Validation_Test_List.md"

DARK_BLUE = "1F3864"
ACCENT_BLUE = "D9EAF7"
LIGHT_BLUE = "EAF3F8"
BAND_FILL = "F2F2F2"
WHITE = "FFFFFF"
YELLOW = "FFD966"
GREEN = "C6EFCE"
RED = "FFC7CE"
GRAY = "D9E1F2"
ORANGE = "FCE4D6"
BORDER_GRAY = "B7B7B7"
HYPERLINK_BLUE = "0563C1"

RESULT_OPTIONS = "PASS,FAIL,N/A,DEFERRED"
RESULT_VALUES = ["PASS", "FAIL", "N/A", "DEFERRED"]
GATE_STATUS_OPTIONS = "Not Started,In Review,Approved,Rejected,Not Applicable"
CALIBRATION_STATUS_OPTIONS = "Current,Expired,Not Required,Lab Report Controlled"


thin_gray = Side(style="thin", color=BORDER_GRAY)
medium_blue = Side(style="medium", color=DARK_BLUE)
base_border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
blank_border = Border(left=Side(style="thin", color=YELLOW), right=Side(style="thin", color=YELLOW), top=Side(style="thin", color=YELLOW), bottom=Side(style="thin", color=YELLOW))


def add_defined_name(wb: Workbook, name: str, attr_text: str) -> None:
    defined_name = DefinedName(name=name, attr_text=attr_text)
    try:
        wb.defined_names.add(defined_name)
    except AttributeError:  # openpyxl 3.0 compatibility
        wb.defined_names.append(defined_name)


def create_workbook() -> Workbook:
    wb = Workbook()
    default = wb.active
    wb.remove(default)
    for sheet_name in [
        "README",
        "Configuration Inputs",
        "Test Equipment",
        "Test Matrix",
        "Inspection Checklist",
        "Threshold Calculations",
        "Evidence and Results",
        "Source Traceability",
        "Source Documents",
        "Open Items",
    ]:
        wb.create_sheet(sheet_name)
    try:
        wb.calculation.calcMode = "auto"
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except Exception:
        pass
    return wb


def set_tab_colors(wb: Workbook) -> None:
    colors = {
        "README": DARK_BLUE,
        "Configuration Inputs": "70AD47",
        "Test Equipment": "8064A2",
        "Test Matrix": "4472C4",
        "Inspection Checklist": "A5A5A5",
        "Threshold Calculations": "ED7D31",
        "Evidence and Results": "FFC000",
        "Source Traceability": "5B9BD5",
        "Source Documents": "7030A0",
        "Open Items": "C00000",
    }
    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = colors.get(ws.title, DARK_BLUE)


def write_header(ws, headers: Sequence[str]) -> None:
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=DARK_BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(top=medium_blue, left=thin_gray, right=thin_gray, bottom=medium_blue)
    ws.row_dimensions[1].height = 32


def apply_common_sheet_setup(ws, max_col: int, result_col: Optional[int] = None, freeze: str = "C2") -> None:
    ws.freeze_panes = freeze
    ws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{ws.max_row}"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"
    ws.oddFooter.center.text = "Page &P of &N"
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    if result_col:
        add_result_validation_and_formatting(ws, result_col)


def style_data_range(ws, max_col: int, section_rows: Optional[Iterable[int]] = None) -> None:
    section_row_set = set(section_rows or [])
    data_counter = 0
    for row_idx in range(2, ws.max_row + 1):
        if row_idx in section_row_set:
            for col_idx in range(1, max_col + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.fill = PatternFill("solid", fgColor=ACCENT_BLUE)
                cell.font = Font(bold=True, color=DARK_BLUE)
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.border = Border(top=medium_blue, bottom=medium_blue)
            ws.row_dimensions[row_idx].height = 24
            continue
        data_counter += 1
        fill_color = BAND_FILL if data_counter % 2 == 0 else WHITE
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = PatternFill("solid", fgColor=fill_color)
            cell.border = base_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.row_dimensions[row_idx].height = 72


def add_result_validation_and_formatting(ws, result_col: int) -> None:
    col_letter = get_column_letter(result_col)
    result_range = f"{col_letter}2:{col_letter}{ws.max_row}"
    validation = DataValidation(type="list", formula1=f'"{RESULT_OPTIONS}"', allow_blank=True)
    validation.error = "Choose PASS, FAIL, N/A, or DEFERRED."
    validation.errorTitle = "Invalid result"
    validation.prompt = "Choose PASS, FAIL, N/A, or DEFERRED."
    validation.promptTitle = "Result"
    ws.add_data_validation(validation)
    validation.add(result_range)

    green_fill = PatternFill("solid", fgColor=GREEN)
    red_fill = PatternFill("solid", fgColor=RED)
    gray_fill = PatternFill("solid", fgColor=GRAY)
    orange_fill = PatternFill("solid", fgColor=ORANGE)
    ws.conditional_formatting.add(result_range, CellIsRule(operator="equal", formula=['"PASS"'], fill=green_fill))
    ws.conditional_formatting.add(result_range, CellIsRule(operator="equal", formula=['"FAIL"'], fill=red_fill))
    ws.conditional_formatting.add(result_range, CellIsRule(operator="equal", formula=['"N/A"'], fill=gray_fill))
    ws.conditional_formatting.add(result_range, CellIsRule(operator="equal", formula=['"DEFERRED"'], fill=orange_fill))
    dxf = DifferentialStyle(border=blank_border)
    rule = Rule(type="expression", dxf=dxf, stopIfTrue=False)
    rule.formula = [f'LEN(TRIM(${col_letter}2))=0']
    ws.conditional_formatting.add(result_range, rule)


def set_hyperlink(cell, target: Optional[str]) -> None:
    if not target:
        return
    target_path = ROOT / target
    if target_path.exists():
        cell.hyperlink = target
        cell.font = Font(color=HYPERLINK_BLUE, underline="single")


def set_column_widths(ws, widths: Sequence[Tuple[str, float]]) -> None:
    for column, width in widths:
        ws.column_dimensions[column].width = width


def write_readme(wb: Workbook) -> None:
    ws = wb["README"]
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A1"
    ws["A1"] = "UPS Lithium Validation Test Matrix"
    ws["A1"].font = Font(bold=True, size=16, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=DARK_BLUE)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("A1:F1")
    ws.row_dimensions[1].height = 30

    ws["A3"] = "Purpose"
    ws["B3"] = "Reproducible validation workbook for MIL-DTL-24765B, MIL-STD-1399-300-1, NAVSEA lithium safety rows, and internal FAT checks. Procedures and numeric pass/fail text are formula-driven from Configuration Inputs where a numeric threshold exists."
    ws["A5"] = "Build command"
    ws["B5"] = "python build_matrix.py"
    ws["A6"] = "No Excel Tables"
    ws["B6"] = "This workbook uses normal ranges with autofilters because prior table XML caused repair warnings in this repo."
    ws["A7"] = "Generated row counts"
    ws["B7"] = f"{len(STANDARD_ROWS)} standards rows (~70), {len(INSPECTION_ITEMS)} inspection checklist rows, {len(INTERNAL_ROWS)} internal FAT rows, {len(TEST_EQUIPMENT_ITEMS)} test equipment tracking rows."

    ws["A9"] = "Color legend"
    legend = [("Header", DARK_BLUE), ("Section banner", ACCENT_BLUE), ("Banded row", BAND_FILL), ("PASS", GREEN), ("FAIL", RED), ("N/A", GRAY), ("DEFERRED", ORANGE), ("Blank result border", YELLOW)]
    for idx, (label, color) in enumerate(legend, start=10):
        ws.cell(row=idx, column=1, value=label)
        ws.cell(row=idx, column=2, value=color)
        ws.cell(row=idx, column=2).fill = PatternFill("solid", fgColor=color)

    source_start = 10
    ws.cell(row=source_start, column=4, value="Source file").font = Font(bold=True, color=WHITE)
    ws.cell(row=source_start, column=5, value="Role").font = Font(bold=True, color=WHITE)
    ws.cell(row=source_start, column=6, value="Extraction anchor").font = Font(bold=True, color=WHITE)
    for col in range(4, 7):
        ws.cell(row=source_start, column=col).fill = PatternFill("solid", fgColor=DARK_BLUE)
        ws.cell(row=source_start, column=col).alignment = Alignment(wrap_text=True, horizontal="center")
    for row_offset, doc in enumerate(SOURCE_DOCUMENTS, start=1):
        row = source_start + row_offset
        ws.cell(row=row, column=4, value=doc.file_name)
        set_hyperlink(ws.cell(row=row, column=4), doc.file_name)
        ws.cell(row=row, column=5, value=doc.role)
        ws.cell(row=row, column=6, value=doc.extraction_anchor)

    ws["A22"] = "Change log"
    ws["B22"] = "2026-05-26: Regenerated fixed workbook with expanded inputs, formula-driven procedures/criteria, 57-row inspection checklist, formatting, source hyperlinks, and reproducible Python helpers."

    for row in ws.iter_rows(min_row=3, max_row=ws.max_row, min_col=1, max_col=6):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = base_border
    for cell in ["A3", "A5", "A6", "A7", "A9", "A22"]:
        ws[cell].font = Font(bold=True, color=DARK_BLUE)
    set_column_widths(ws, [("A", 22), ("B", 55), ("C", 4), ("D", 34), ("E", 50), ("F", 56)])
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.oddFooter.center.text = "Page &P of &N"


def write_configuration_inputs(wb: Workbook) -> None:
    ws = wb["Configuration Inputs"]
    headers = ["Category", "Parameter Key", "Display Label", "Value / Formula", "Unit", "Source", "Comment"]
    write_header(ws, headers)
    for row_idx, param in enumerate(INPUT_PARAMETERS, start=2):
        values = [param.category, param.key, param.label, param.formula if param.formula else param.value, param.unit, param.source, param.comment]
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = base_border
        value_cell = ws.cell(row=row_idx, column=4)
        if param.formula:
            value_cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        else:
            value_cell.fill = PatternFill("solid", fgColor=WHITE)
        value_cell.protection = Protection(locked=False)
        if param.comment:
            value_cell.comment = Comment(param.comment, "build_matrix.py")
        ref = f"'{ws.title}'!$D${row_idx}"
        add_defined_name(wb, param.key, ref)
        for alias in param.aliases:
            add_defined_name(wb, alias, ref)
        if param.validation:
            dv = DataValidation(type="list", formula1=f'"{param.validation}"', allow_blank=False)
            ws.add_data_validation(dv)
            dv.add(value_cell)
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="C2")
    set_column_widths(ws, [("A", 22), ("B", 34), ("C", 36), ("D", 20), ("E", 14), ("F", 24), ("G", 58)])


def write_test_equipment(wb: Workbook) -> None:
    ws = wb["Test Equipment"]
    headers = [
        "Equipment ID", "Equipment Type / Description", "Manufacturer", "Model", "Serial Number",
        "Asset / Calibration ID", "Calibration Date", "Calibration Due", "Calibration Status",
        "Range / Accuracy", "Used By Test IDs", "Evidence File / Certificate", "Technician Initials", "Notes",
    ]
    write_header(ws, headers)
    for row_idx, item in enumerate(TEST_EQUIPMENT_ITEMS, start=2):
        values = [
            item.equipment_id,
            item.equipment_type,
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            item.range_accuracy,
            item.used_by,
            "",
            "",
            item.notes,
        ]
        for col_idx, value in enumerate(values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)

    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="C2")

    status_col = 9
    status_letter = get_column_letter(status_col)
    status_range = f"{status_letter}2:{status_letter}{ws.max_row}"
    validation = DataValidation(type="list", formula1='"Current,Due,Expired,N/A,Lab Report"', allow_blank=True)
    validation.error = "Choose Current, Due, Expired, N/A, or Lab Report."
    validation.errorTitle = "Invalid calibration status"
    validation.prompt = "Choose calibration status."
    validation.promptTitle = "Calibration Status"
    ws.add_data_validation(validation)
    validation.add(status_range)

    ws.conditional_formatting.add(status_range, CellIsRule(operator="equal", formula=['"Current"'], fill=PatternFill("solid", fgColor=GREEN)))
    ws.conditional_formatting.add(status_range, CellIsRule(operator="equal", formula=['"Due"'], fill=PatternFill("solid", fgColor=ORANGE)))
    ws.conditional_formatting.add(status_range, CellIsRule(operator="equal", formula=['"Expired"'], fill=PatternFill("solid", fgColor=RED)))
    ws.conditional_formatting.add(status_range, CellIsRule(operator="equal", formula=['"N/A"'], fill=PatternFill("solid", fgColor=GRAY)))
    ws.conditional_formatting.add(status_range, CellIsRule(operator="equal", formula=['"Lab Report"'], fill=PatternFill("solid", fgColor=LIGHT_BLUE)))
    dxf = DifferentialStyle(border=blank_border)
    rule = Rule(type="expression", dxf=dxf, stopIfTrue=False)
    rule.formula = [f'LEN(TRIM(${status_letter}2))=0']
    ws.conditional_formatting.add(status_range, rule)

    set_column_widths(ws, [("A", 16), ("B", 38), ("C", 22), ("D", 20), ("E", 20), ("F", 24), ("G", 18), ("H", 18), ("I", 18), ("J", 34), ("K", 48), ("L", 30), ("M", 18), ("N", 42)])


def write_test_matrix(wb: Workbook) -> None:
    ws = wb["Test Matrix"]
    headers = [
        "Section", "Test ID", "Test / Check", "Source", "Classification", "Applies",
        "Procedure (Setpoints)", "Pass/Fail (Numeric)", "Evidence Required", "Result",
        "Evidence Link / Photo", "Inspector Initials", "Notes", "Linked Checklist", "Source Files",
    ]
    write_header(ws, headers)
    row_idx = 2
    section_rows: List[int] = []
    current_section = None
    for row in MATRIX_ROWS:
        if row.section != current_section:
            current_section = row.section
            ws.cell(row=row_idx, column=1, value=current_section)
            ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=len(headers))
            section_rows.append(row_idx)
            row_idx += 1
        values = [
            row.section,
            row.test_id,
            row.name,
            row.source_ref,
            row.classification,
            row.applies,
            row.procedure,
            row.criteria,
            row.evidence,
            "",
            "",
            "",
            row.notes,
            row.linked_checklist,
            ", ".join(row.source_files),
        ]
        for col_idx, value in enumerate(values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        set_hyperlink(ws.cell(row=row_idx, column=4), row.source_files[0] if row.source_files else None)
        set_hyperlink(ws.cell(row=row_idx, column=15), row.source_files[0] if row.source_files else None)
        row_idx += 1
    style_data_range(ws, len(headers), section_rows)
    apply_common_sheet_setup(ws, len(headers), result_col=10, freeze="C2")
    set_column_widths(ws, [("A", 24), ("B", 16), ("C", 34), ("D", 28), ("E", 15), ("F", 26), ("G", 80), ("H", 80), ("I", 42), ("J", 12), ("K", 28), ("L", 15), ("M", 28), ("N", 22), ("O", 34)])


def write_inspection_checklist(wb: Workbook) -> None:
    ws = wb["Inspection Checklist"]
    headers = [
        "Section", "Item ID", "Parent ID", "Inspection Item", "Source", "Procedure (Setpoints)",
        "Pass/Fail (Numeric)", "Evidence Photo / File", "Result", "Inspector Initials", "Notes", "Source Files",
    ]
    write_header(ws, headers)
    row_idx = 2
    section_rows: List[int] = []
    current_section = None
    for item in INSPECTION_ITEMS:
        if item.section != current_section:
            current_section = item.section
            ws.cell(row=row_idx, column=1, value=current_section)
            ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=len(headers))
            section_rows.append(row_idx)
            row_idx += 1
        values = [
            item.section,
            item.item_id,
            item.parent_id,
            item.item,
            item.source_ref,
            item.procedure,
            item.criteria,
            "",
            "",
            "",
            "",
            ", ".join(item.source_files),
        ]
        for col_idx, value in enumerate(values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        set_hyperlink(ws.cell(row=row_idx, column=5), item.source_files[0] if item.source_files else None)
        set_hyperlink(ws.cell(row=row_idx, column=12), item.source_files[0] if item.source_files else None)
        row_idx += 1
    style_data_range(ws, len(headers), section_rows)
    apply_common_sheet_setup(ws, len(headers), result_col=9, freeze="C2")
    set_column_widths(ws, [("A", 24), ("B", 16), ("C", 16), ("D", 36), ("E", 24), ("F", 74), ("G", 70), ("H", 24), ("I", 12), ("J", 16), ("K", 34), ("L", 34)])


def threshold_rows() -> List[Tuple[str, str, str, str, str]]:
    rows: List[Tuple[str, str, str, str, str]] = [
        ("PDC low input voltage", "=input_voltage_low_v", "V", "UPS-24765-007", "Derived from V_nominal and PDC tolerance."),
        ("PDC nominal input voltage", "=V_nominal", "V", "UPS-24765-007", "Editable Configuration Inputs value."),
        ("PDC high input voltage", "=input_voltage_high_v", "V", "UPS-24765-007", "Derived from V_nominal and PDC tolerance."),
        ("1399 transient voltage low", "=V_transient_low", "V", "UPS-1399-002", "0.84 x nominal Type I default."),
        ("1399 transient voltage high", "=V_transient_high", "V", "UPS-1399-002", "1.16 x nominal Type I default."),
        ("1399 worst voltage low", "=V_worst_low", "V", "UPS-24765-007 / UPS-1399-002", "0.80 x nominal Type I default."),
        ("1399 worst voltage high", "=V_worst_high", "V", "UPS-24765-007 / UPS-1399-002", "1.20 x nominal Type I default."),
        ("1399 emergency voltage high", "=V_emergency_high", "V", "UPS-1399-007", "1.35 x nominal Type I default."),
        ("1399 emergency voltage low", "=V_emergency_low", "V", "UPS-1399-006", "-100 percent input loss."),
        ("1399 transient frequency low", "=F_transient_low", "Hz", "UPS-1399-002", "0.96 x nominal Type I default."),
        ("1399 transient frequency high", "=F_transient_high", "Hz", "UPS-1399-002", "1.04 x nominal Type I default."),
        ("1399 worst frequency low", "=F_worst_low", "Hz", "UPS-1399-002", "0.945 x nominal Type I default."),
        ("1399 worst frequency high", "=F_worst_high", "Hz", "UPS-1399-002", "1.055 x nominal Type I default."),
        ("1399 emergency frequency high", "=F_emergency_high", "Hz", "UPS-1399-007", "1.12 x nominal Type I default."),
        ("Input spike peak", "=spike_peak_v", "Vp", "UPS-24765-008 / UPS-1399-003", "1000 Vp for 115 V, 2500 Vp for 440 V."),
        ("Output voltage low", "=output_voltage_low_v", "V", "Most output rows", "Nominal output minus tolerance."),
        ("Output voltage high", "=output_voltage_high_v", "V", "Most output rows", "Nominal output plus tolerance."),
        ("Output frequency low", "=output_frequency_low_hz", "Hz", "UPS-24765-013", "Nominal output frequency minus tolerance."),
        ("Output frequency high", "=output_frequency_high_hz", "Hz", "UPS-24765-013", "Nominal output frequency plus tolerance."),
        ("Transient voltage deviation", "=transient_deviation_v_limit", "V", "UPS-24765-015", "5 percent of output nominal by default."),
        ("Recovery to output band", "=recovery_band_ms", "ms", "UPS-24765-015", "5 ms by default."),
        ("Transfer time", "=transfer_time_limit_ms", "ms", "UPS-24765-026", "1 ms by default."),
        ("Leakage governing current", "=governing_leakage_limit_ma", "mA", "UPS-24765-028", "MIN(MIL1399_30mA, PDC_5mA)."),
        ("Insulation test voltage", "=insulation_test_voltage_vdc", "VDC", "UPS-24765-004 / UPS-1399-012", "150 or 500 VDC selected from nominal voltage."),
        ("Insulation resistance", "=insulation_resistance_min_megohm", "Mohm", "UPS-24765-004 / UPS-1399-012", "Minimum resistance to ground."),
    ]
    for pct_text in [0, 15, 25, 50, 70, 75, 100, 110, 125, 200, 230, 250]:
        rows.append((f"Load point {pct_text} percent", f"=output_power_w*{pct_text}/100", "W", "Load sweep", f"{pct_text} percent of output_power_w."))
    rows.extend([
        ("Rated output current", "=rated_current_a", "A", "UPS-24765-025", "Watts divided by output voltage and PF."),
        ("110 percent current", "=rated_current_a*overcurrent_110_pct/100", "A", "UPS-24765-025", "Indefinite overload point."),
        ("200 percent current", "=rated_current_a*overcurrent_200_pct/100", "A", "UPS-24765-025", "Minimum 100 ms overload point."),
        ("250 percent current", "=rated_current_a*overcurrent_250_pct/100", "A", "UPS-24765-025", "Extreme overload point."),
        ("Voltage modulation", "=voltage_modulation_v_limit", "V", "UPS-24765-016", "1 percent of output nominal by default."),
        ("Frequency modulation", "=frequency_modulation_hz_limit", "Hz", "UPS-24765-016", "0.5 percent of output frequency by default."),
        ("Single harmonic RMS", "=single_harmonic_v_limit", "V", "UPS-24765-017", "3 percent of output nominal by default."),
        ("Phase angle low", "=phase_angle_nominal_deg-phase_angle_tolerance_deg", "deg", "UPS-24765-018", "119 deg default."),
        ("Phase angle high", "=phase_angle_nominal_deg+phase_angle_tolerance_deg", "deg", "UPS-24765-018", "121 deg default."),
        ("Lithium pressure limit", "=lithium_peak_pressure_pct_yield", "percent yield", "UPS-LI-005 through UPS-LI-011", "Maximum peak pressure versus yield."),
        ("Lithium short resistance", "=short_resistance_ohm", "ohm", "UPS-LI-006", "Maximum short-circuit resistance."),
        ("Lithium short duration", "=short_duration_hr", "hr", "UPS-LI-006", "Minimum short-circuit duration."),
        ("Lithium overcharge 1", "=charge_voltage_multiplier_125", "x", "UPS-LI-007 / UPS-LI-010", "First multiplier."),
        ("Lithium overcharge 2", "=charge_voltage_multiplier_150", "x", "UPS-LI-010", "Second multiplier."),
        ("Lithium overcharge 3", "=charge_voltage_multiplier_175", "x", "UPS-LI-010", "Third multiplier."),
        ("Lithium overcharge 4", "=charge_voltage_multiplier_200", "x", "UPS-LI-010", "Fourth multiplier."),
        ("HBI low-frequency current", "=hbi_low_freq_limit_ma", "mA", "UPS-1399-011", "Through 700 Hz."),
        ("HBI high-frequency current", "=hbi_high_freq_limit_ma", "mA", "UPS-1399-011", ">700 Hz to <100 kHz."),
    ])
    return rows


def write_threshold_calculations(wb: Workbook) -> None:
    ws = wb["Threshold Calculations"]
    headers = ["Threshold", "Formula / Value", "Unit", "Used By", "Comment"]
    write_header(ws, headers)
    for row_idx, row_values in enumerate(threshold_rows(), start=2):
        for col_idx, value in enumerate(row_values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="B2")
    set_column_widths(ws, [("A", 34), ("B", 24), ("C", 14), ("D", 34), ("E", 58)])


def required_gates(identifier: str, parent_identifier: str = "") -> str:
    lithium_gates = "PG-001; PG-004; PG-005; PG-006"
    if identifier == "UPS-LI-001":
        return "PG-001; PG-004"
    if identifier in {"UPS-LI-002", "UPS-LI-003"}:
        return "PG-001; PG-004; PG-005; PG-006"
    if identifier.startswith("UPS-LI-"):
        return lithium_gates
    if parent_identifier.startswith("UPS-LI-"):
        return "PG-001; PG-004; PG-006"
    return "PG-001"


def operating_mode_for(identifier: str, name: str, section: str) -> str:
    name_lower = name.lower()
    if identifier.startswith("UPS-LI-") or (identifier.startswith("INS-") and section == "Lithium safeguards"):
        return "Battery mode / lab-controlled safety test"
    if "snmp" in name_lower or identifier in {"UPS-24765-037", "UPS-INT-022", "UPS-INT-023", "UPS-INT-024", "UPS-INT-025"}:
        return "SNMP polling"
    if "transfer" in name_lower:
        return "Transfer event"
    if "bypass" in name_lower:
        return "Bypass mode"
    if "battery" in name_lower or "runtime" in name_lower:
        return "Battery mode"
    if "thermal" in name_lower or "temperature" in name_lower:
        return "Low-line full-load"
    if identifier.startswith("INS-"):
        return "Unpowered inspection"
    return "Online / double-conversion"


def subsystem_for(identifier: str, name: str, section: str) -> str:
    name_lower = name.lower()
    if identifier.startswith("UPS-LI-") or (identifier.startswith("INS-") and section == "Lithium safeguards"):
        return "Battery pack, BMS, charger safety path"
    if "snmp" in name_lower or identifier in {"UPS-24765-037", "UPS-INT-022", "UPS-INT-023", "UPS-INT-024", "UPS-INT-025"}:
        return "Communications card / firmware mapping"
    if "transfer" in name_lower or "bypass" in name_lower:
        return "Static switch / inverter sync / bypass logic"
    if "thermal" in name_lower or "temperature" in name_lower:
        return "Thermal path and power stage"
    if section == "Mechanical/construction":
        return "Mechanical enclosure and wiring harness"
    if section == "Size/weight":
        return "Mechanical envelope and handling interfaces"
    if section == "Enclosure":
        return "Enclosure barriers, drains, and seals"
    if "insulation" in name_lower or "dielectric" in name_lower or "leakage" in name_lower:
        return "Isolation barriers and protective earth path"
    return "PFC front end, inverter, DC bus"


def evidence_limit_for(identifier: str, parent_identifier: str = "") -> Tuple[str, str, str, str]:
    limits = {
        "UPS-24765-004": ("=insulation_resistance_min_megohm", "", "Mohm", "Configuration Inputs: insulation_resistance_min_megohm"),
        "UPS-24765-013": ("=output_voltage_low_v", "=output_voltage_high_v", "V rms", "Configuration Inputs: output_voltage_low_v/output_voltage_high_v"),
        "UPS-24765-015": ("", "=transient_deviation_v_limit", "V", "Configuration Inputs: transient_deviation_v_limit"),
        "UPS-24765-016": ("", "=voltage_modulation_v_limit", "V", "Configuration Inputs: voltage_modulation_v_limit"),
        "UPS-24765-017": ("", "=single_harmonic_v_limit", "V", "Configuration Inputs: single_harmonic_v_limit"),
        "UPS-24765-018": ("=phase_angle_nominal_deg-phase_angle_tolerance_deg", "=phase_angle_nominal_deg+phase_angle_tolerance_deg", "deg", "Configuration Inputs: phase_angle_nominal_deg/phase_angle_tolerance_deg"),
        "UPS-24765-023": ("=battery_runtime_required_min", "", "min", "Configuration Inputs: battery_runtime_required_min"),
        "UPS-24765-026": ("", "=transfer_time_limit_ms", "ms", "Configuration Inputs: transfer_time_limit_ms"),
        "UPS-24765-028": ("", "=governing_leakage_limit_ma", "mA", "Configuration Inputs: governing_leakage_limit_ma"),
        "UPS-1399-002": ("=V_transient_low", "=V_transient_high", "V rms", "Configuration Inputs: V_transient_low/V_transient_high"),
        "UPS-1399-011": ("", "=hbi_high_freq_limit_ma", "mA", "Configuration Inputs: hbi_low_freq_limit_ma/hbi_high_freq_limit_ma"),
        "UPS-1399-012": ("=insulation_resistance_min_megohm", "", "Mohm", "Configuration Inputs: insulation_resistance_min_megohm"),
        "UPS-LI-005": ("", "=lithium_peak_pressure_pct_yield", "percent yield", "Configuration Inputs: lithium_peak_pressure_pct_yield"),
        "INS-SIZE-001": ("", "=max_width_in", "in", "Configuration Inputs: max_width_in"),
        "INS-SIZE-002": ("", "=max_depth_in", "in", "Configuration Inputs: max_depth_in"),
        "INS-SIZE-003": ("", "=max_height_in", "in", "Configuration Inputs: max_height_in"),
        "INS-SIZE-004": ("", "=max_ups_only_weight_lb", "lb", "Configuration Inputs: max_ups_only_weight_lb"),
        "INS-SIZE-005": ("", "=max_ups_battery_weight_lb", "lb", "Configuration Inputs: max_ups_battery_weight_lb"),
    }
    if identifier in limits:
        return limits[identifier]
    if parent_identifier in limits:
        return limits[parent_identifier]
    return ("", "", "", "See Test Matrix/Inspection criteria")


def write_evidence_results(wb: Workbook) -> None:
    ws = wb["Evidence and Results"]
    headers = [
        "ID", "Parent / Section", "Item", "Measurement / Evidence", "Operating Mode", "Subsystem Under Stress",
        "Required Gates", "Gate Status", "Measured Value", "Unit", "Lower Limit", "Upper Limit", "Margin",
        "Uncertainty", "Calibration Status", "Limit Source", "Report Ref / Rev", "Result", "Evidence File",
        "Inspector", "Date", "Notes",
    ]
    write_header(ws, headers)
    row_idx = 2
    for row in MATRIX_ROWS:
        lower_limit, upper_limit, unit, limit_source = evidence_limit_for(row.test_id)
        ws.cell(row=row_idx, column=1, value=row.test_id)
        ws.cell(row=row_idx, column=2, value=row.section)
        ws.cell(row=row_idx, column=3, value=row.name)
        ws.cell(row=row_idx, column=4, value=row.evidence)
        ws.cell(row=row_idx, column=5, value=operating_mode_for(row.test_id, row.name, row.section))
        ws.cell(row=row_idx, column=6, value=subsystem_for(row.test_id, row.name, row.section))
        ws.cell(row=row_idx, column=7, value=required_gates(row.test_id))
        ws.cell(row=row_idx, column=11, value=lower_limit)
        ws.cell(row=row_idx, column=12, value=upper_limit)
        ws.cell(row=row_idx, column=10, value=unit)
        ws.cell(row=row_idx, column=13, value=f'=IFERROR(IF(AND(ISNUMBER(I{row_idx}),ISNUMBER(K{row_idx}),ISNUMBER(L{row_idx})),MIN(I{row_idx}-K{row_idx},L{row_idx}-I{row_idx}),IF(AND(ISNUMBER(I{row_idx}),ISNUMBER(K{row_idx}),L{row_idx}=""),I{row_idx}-K{row_idx},IF(AND(ISNUMBER(I{row_idx}),K{row_idx}="",ISNUMBER(L{row_idx})),L{row_idx}-I{row_idx},""))),"")')
        ws.cell(row=row_idx, column=16, value=limit_source)
        row_idx += 1
    for item in INSPECTION_ITEMS:
        lower_limit, upper_limit, unit, limit_source = evidence_limit_for(item.item_id, item.parent_id)
        ws.cell(row=row_idx, column=1, value=item.item_id)
        ws.cell(row=row_idx, column=2, value=item.parent_id)
        ws.cell(row=row_idx, column=3, value=item.item)
        ws.cell(row=row_idx, column=4, value="Inspection photo/file and initials")
        ws.cell(row=row_idx, column=5, value=operating_mode_for(item.item_id, item.item, item.section))
        ws.cell(row=row_idx, column=6, value=subsystem_for(item.item_id, item.item, item.section))
        ws.cell(row=row_idx, column=7, value=required_gates(item.item_id, item.parent_id))
        ws.cell(row=row_idx, column=11, value=lower_limit)
        ws.cell(row=row_idx, column=12, value=upper_limit)
        ws.cell(row=row_idx, column=10, value=unit)
        ws.cell(row=row_idx, column=13, value=f'=IFERROR(IF(AND(ISNUMBER(I{row_idx}),ISNUMBER(K{row_idx}),ISNUMBER(L{row_idx})),MIN(I{row_idx}-K{row_idx},L{row_idx}-I{row_idx}),IF(AND(ISNUMBER(I{row_idx}),ISNUMBER(K{row_idx}),L{row_idx}=""),I{row_idx}-K{row_idx},IF(AND(ISNUMBER(I{row_idx}),K{row_idx}="",ISNUMBER(L{row_idx})),L{row_idx}-I{row_idx},""))),"")')
        ws.cell(row=row_idx, column=16, value=limit_source)
        row_idx += 1
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), result_col=18, freeze="B2")

    gate_status_range = f"H2:H{ws.max_row}"
    gate_validation = DataValidation(type="list", formula1=f'"{GATE_STATUS_OPTIONS}"', allow_blank=True)
    gate_validation.error = "Choose Not Started, In Review, Approved, Rejected, or Not Applicable."
    gate_validation.errorTitle = "Invalid gate status"
    ws.add_data_validation(gate_validation)
    gate_validation.add(gate_status_range)
    ws.conditional_formatting.add(gate_status_range, CellIsRule(operator="equal", formula=['"Approved"'], fill=PatternFill("solid", fgColor=GREEN)))
    ws.conditional_formatting.add(gate_status_range, CellIsRule(operator="equal", formula=['"Rejected"'], fill=PatternFill("solid", fgColor=RED)))
    ws.conditional_formatting.add(gate_status_range, CellIsRule(operator="equal", formula=['"In Review"'], fill=PatternFill("solid", fgColor=ORANGE)))
    ws.conditional_formatting.add(gate_status_range, CellIsRule(operator="equal", formula=['"Not Started"'], fill=PatternFill("solid", fgColor=GRAY)))

    calibration_range = f"O2:O{ws.max_row}"
    calibration_validation = DataValidation(type="list", formula1=f'"{CALIBRATION_STATUS_OPTIONS}"', allow_blank=True)
    calibration_validation.error = "Choose Current, Expired, Not Required, or Lab Report Controlled."
    calibration_validation.errorTitle = "Invalid calibration status"
    ws.add_data_validation(calibration_validation)
    calibration_validation.add(calibration_range)
    ws.conditional_formatting.add(calibration_range, CellIsRule(operator="equal", formula=['"Current"'], fill=PatternFill("solid", fgColor=GREEN)))
    ws.conditional_formatting.add(calibration_range, CellIsRule(operator="equal", formula=['"Expired"'], fill=PatternFill("solid", fgColor=RED)))
    ws.conditional_formatting.add(calibration_range, CellIsRule(operator="equal", formula=['"Lab Report Controlled"'], fill=PatternFill("solid", fgColor=LIGHT_BLUE)))
    ws.conditional_formatting.add(calibration_range, CellIsRule(operator="equal", formula=['"Not Required"'], fill=PatternFill("solid", fgColor=GRAY)))

    set_column_widths(ws, [("A", 18), ("B", 20), ("C", 30), ("D", 34), ("E", 22), ("F", 34), ("G", 24), ("H", 16), ("I", 16), ("J", 12), ("K", 16), ("L", 16), ("M", 14), ("N", 14), ("O", 20), ("P", 34), ("Q", 24), ("R", 12), ("S", 28), ("T", 16), ("U", 14), ("V", 34)])


def write_source_traceability(wb: Workbook) -> None:
    ws = wb["Source Traceability"]
    headers = ["ID", "Item", "Source Reference", "Local Source", "Extraction Status", "Comment"]
    write_header(ws, headers)
    row_idx = 2
    for row in MATRIX_ROWS:
        ws.cell(row=row_idx, column=1, value=row.test_id)
        ws.cell(row=row_idx, column=2, value=row.name)
        ws.cell(row=row_idx, column=3, value=row.source_ref)
        ws.cell(row=row_idx, column=4, value=", ".join(row.source_files))
        set_hyperlink(ws.cell(row=row_idx, column=4), row.source_files[0] if row.source_files else None)
        ws.cell(row=row_idx, column=5, value="Generated from validation_matrix_data.py")
        ws.cell(row=row_idx, column=6, value=row.notes or "Formula-driven procedure/criteria where numeric limits are in scope.")
        row_idx += 1
    for item in INSPECTION_ITEMS:
        ws.cell(row=row_idx, column=1, value=item.item_id)
        ws.cell(row=row_idx, column=2, value=item.item)
        ws.cell(row=row_idx, column=3, value=item.source_ref)
        ws.cell(row=row_idx, column=4, value=", ".join(item.source_files))
        set_hyperlink(ws.cell(row=row_idx, column=4), item.source_files[0] if item.source_files else None)
        ws.cell(row=row_idx, column=5, value="Generated inspection sub-row")
        ws.cell(row=row_idx, column=6, value=f"Parent row {item.parent_id}")
        row_idx += 1
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="B2")
    set_column_widths(ws, [("A", 18), ("B", 42), ("C", 42), ("D", 38), ("E", 34), ("F", 54)])


def write_source_documents(wb: Workbook) -> None:
    ws = wb["Source Documents"]
    headers = ["Source File", "Role", "Extraction Anchor", "Exists"]
    write_header(ws, headers)
    for row_idx, doc in enumerate(SOURCE_DOCUMENTS, start=2):
        ws.cell(row=row_idx, column=1, value=doc.file_name)
        set_hyperlink(ws.cell(row=row_idx, column=1), doc.file_name)
        ws.cell(row=row_idx, column=2, value=doc.role)
        ws.cell(row=row_idx, column=3, value=doc.extraction_anchor)
        ws.cell(row=row_idx, column=4, value="Yes" if (ROOT / doc.file_name).exists() else "No")
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="A2")
    set_column_widths(ws, [("A", 36), ("B", 54), ("C", 58), ("D", 10)])


def write_open_items(wb: Workbook) -> None:
    ws = wb["Open Items"]
    headers = ["Item", "Why It Matters", "Proposed Resolution", "Owner", "Disposition"]
    write_header(ws, headers)
    for row_idx, item in enumerate(OPEN_ITEMS, start=2):
        ws.cell(row=row_idx, column=1, value=item.item)
        ws.cell(row=row_idx, column=2, value=item.why)
        ws.cell(row=row_idx, column=3, value=item.proposed_resolution)
        ws.cell(row=row_idx, column=4, value=item.owner)
        ws.cell(row=row_idx, column=5, value="Open")
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="A2")
    set_column_widths(ws, [("A", 34), ("B", 58), ("C", 62), ("D", 18), ("E", 18)])


def sync_markdown() -> None:
    start = "<!-- BEGIN GENERATED WORKBOOK SYNC -->"
    end = "<!-- END GENERATED WORKBOOK SYNC -->"
    source_table = "\n".join(
        f"| [{doc.file_name}]({doc.file_name.replace(' ', '%20')}) | {doc.role} | {doc.extraction_anchor} |"
        for doc in SOURCE_DOCUMENTS[:4]
    )
    section = f"""{start}

## Workbook Regeneration Update

This file is now paired with reproducible Python helpers:

| File | Purpose |
| --- | --- |
| [build_matrix.py](build_matrix.py) | Regenerates [UPS_Lithium_Validation_Test_Matrix_fixed.xlsx](UPS_Lithium_Validation_Test_Matrix_fixed.xlsx) and refreshes this generated markdown section. |
| [validation_matrix_data.py](validation_matrix_data.py) | Holds the formula-driven input list, standards rows, internal FAT rows, source links, and expanded inspection checklist. |
| [verify_matrix.py](verify_matrix.py) | Checks workbook structure, row counts, formulas, formatting features, hyperlinks, and absence of Excel Table XML. |
| [.github/skills/ups-validation-matrix/SKILL.md](.github/skills/ups-validation-matrix/SKILL.md) | Repo-local skill/workflow notes for future interactive edits. |

### Generated Workbook Scope

| Row family | Count | Notes |
| --- | ---: | --- |
| Standards-derived rows | {len(STANDARD_ROWS)} | MIL-DTL-24765B, MIL-STD-1399-300-1, and NAVSEA lithium rows; numeric procedures/criteria use Configuration Inputs defined names where limits are in scope. |
| Granular inspection sub-rows | {len(INSPECTION_ITEMS)} | Split from UPS-24765-001/002/006 and UPS-LI-002 into mechanical/construction, size/weight, enclosure, and lithium safeguard checklist rows. |
| Internal FAT rows | {len(INTERNAL_ROWS)} | Measurement accuracy, telemetry, thermal, waveform, BMS, logging, and alarm/status checks. |
| Test equipment tracking rows | {len(TEST_EQUIPMENT_ITEMS)} | Preloaded equipment categories with standard manufacturer/model/serial/calibration/certificate fields for technician completion. |

### Workbook Sheets

| Sheet | Purpose | Key fields |
| --- | --- | --- |
"""
    section += "\n".join(f"| `{sheet.sheet}` | {sheet.purpose} | {sheet.key_fields} |" for sheet in HANDOFF_SHEETS)
    section += f"""

### Technician Pass/Fail Criteria

Every row in `Test Matrix` and `Inspection Checklist` has a dedicated `Pass/Fail (Numeric)` field. Treat that field as the acceptance rule before selecting a result.

| Result | Technician entry rule |
| --- | --- |
| `PASS` | All listed numeric limits, visual checks, functional outcomes, and required evidence for that row are complete and acceptable. |
| `FAIL` | Any required limit, checklist item, functional outcome, or report acceptance criterion is not met. Record the measured value, evidence, and nonconformance reference. |
| `N/A` | The row does not apply to the configured UPS, platform, battery chemistry, or interface. Enter the reason in `Notes`. |
| `DEFERRED` | Testing or report review is not complete. Use only with an owner, expected report/evidence, and planned closure path in `Notes` or `Open Items`. |

Criteria are written as measurable technician instructions: numeric pass bands where available, linked checklist completion where inspection detail is required, or referenced lab-report acceptance where the governing standard remains outside the workbook numeric scope. Configuration-driven formulas should be updated through `Configuration Inputs`; do not replace formula-driven procedure or criteria text with one-off typed values.

### Excel Formatting And Data Entry

| Workbook feature | Documented behavior |
| --- | --- |
| Headers | Dark-blue header rows identify controlled workbook fields and repeat on printed pages. |
| Section banners | Light-blue section rows group standards, lithium, inspection, and internal FAT families for technician scanning. |
| Freeze panes | `Test Matrix` and `Inspection Checklist` freeze the header row and first two identifying columns so ID and test name remain visible while scrolling. |
| Filters | Sheets use normal worksheet ranges with autofilter enabled; Excel Table objects are intentionally avoided to prevent repair warnings. |
| Result dropdowns | Result cells allow only `PASS`, `FAIL`, `N/A`, or `DEFERRED`. Blank result cells are highlighted for follow-up. |
| Conditional formatting | Result cells are color-coded: green PASS, red FAIL, gray N/A, orange DEFERRED, and yellow border for blanks. |
| Evidence fields | Enter report names, photo paths, waveform files, instrument logs, reviewer initials, and notes in the evidence/result columns instead of editing procedure text. |
| Test equipment tracking | The `Test Equipment` sheet records equipment ID, type, manufacturer, model, serial number, asset/calibration ID, calibration dates/status, range/accuracy, used-by test IDs, certificate/evidence file, technician initials, and notes. |
| Print setup | Matrix-style sheets are landscape, fit to page width, repeat the header row, and include page-number footers. |
| Source links | Source-reference cells link to local PDFs/workbooks when the files are present in this folder. |

### Lab-Run Referenced Standards

Shock, vibration, EMI/EMC, and environmental lab standards are intentionally summarized at the workbook level. The technician should verify report completion and acceptance rather than reproduce each lab procedure in the matrix.

| Matrix rows | Lab/report source | Workbook pass/fail handling |
| --- | --- | --- |
| `UPS-24765-029` | MIL-DTL-901 / MIL-S-901 shock | Pass from the lab report when the UPS remains Grade A acceptable, operates as specified, and has no breakage; detailed shock pulse criteria stay in the report. |
| `UPS-24765-030` | MIL-STD-167-1 vibration | Pass from the lab report when operation during/after vibration and post-test condition are acceptable; detailed sweep/profile limits stay in the report. |
| `UPS-24765-033`, `UPS-1399-008` | MIL-STD-461 / CE101 and applicable EMI/EMC methods | Pass from the EMI/EMC report or digitized curve comparison; detailed emissions/susceptibility limits remain report-controlled unless later imported. |
| `UPS-24765-036` | MIL-STD-810 humidity/environmental method | Pass from the environmental lab report when no unsafe condition, degradation causing noncompliance, insulation failure, or functional noncompliance is found. |

### Expanded Configuration Inputs

The `Configuration Inputs` sheet includes editable named cells for nominal voltage/frequency, PDC tolerances, Type I transient/worst-case/emergency voltage and frequency analogs, spike peak/rise/width, recovery and interruption timing, load sweep percentages, output quality limits, overcurrent points, transfer time, modulation, THD/harmonic/phase-angle limits, lithium abuse-test multipliers, insulation/HBI limits, and leakage current governing rule. Key formulas include:

| Input / threshold | Formula or default |
| --- | --- |
| `V_transient_high` / `V_transient_low` | `=V_nominal*1.16` / `=V_nominal*0.84` |
| `V_worst_high` / `V_worst_low` | `=V_nominal*1.20` / `=V_nominal*0.80` |
| `V_emergency_high` / `V_emergency_low` | `=V_nominal*1.35` / `=MAX(0,V_nominal*(1+emergency_voltage_low_pct/100))` |
| `F_transient_high` / `F_transient_low` | `=F_nominal*1.04` / `=F_nominal*0.96` |
| `F_worst_high` / `F_worst_low` | `=F_nominal*1.055` / `=F_nominal*0.945` |
| `F_emergency_high` | `=F_nominal*1.12` |
| `spike_peak_v` | `=IF(V_nominal<=115,1000,2500)` |
| `transient_deviation_v_limit` | `=V_out_nominal*transient_deviation_pct_limit/100` |
| `governing_leakage_limit_ma` | `=MIN(MIL1399_30mA,PDC_5mA)` |
| `insulation_test_voltage_vdc` | `=IF(V_nominal<=115,150,500)` |

### Source Table

| Source | Role | Extraction anchor |
| --- | --- | --- |
{source_table}

### Verification Targets

- Open [UPS_Lithium_Validation_Test_Matrix_fixed.xlsx](UPS_Lithium_Validation_Test_Matrix_fixed.xlsx) in Excel with no repair warning.
- Change `output_power_w` on `Configuration Inputs`; load setpoints in `Test Matrix` and `Threshold Calculations` should recalculate when Excel recalculates formulas.
- Confirm autofilter, freeze panes, banded rows, result dropdowns, result conditional formatting, landscape print setup, repeated header row, and page-number footer are live.
- Spot-check `UPS-24765-007`, `UPS-24765-015`, `UPS-24765-025`, `UPS-1399-003`, and `UPS-LI-006` for explicit numeric setpoints and measurable pass/fail criteria.
- Confirm every `Test Matrix` and `Inspection Checklist` row has nonblank technician procedure and pass/fail criteria fields.
- Confirm lab-run rows for MIL-DTL-901/MIL-S-901, MIL-STD-167-1, MIL-STD-461, and MIL-STD-810 remain report-based and are not over-expanded in the workbook.
- Confirm source-reference hyperlinks open local PDFs.

### Decisions And Assumptions

- Default ship power is Type I (`115 V / 60 Hz`) per FM00038L; change `ship_power_type`, `V_nominal`, and `F_nominal` in Configuration Inputs for other cases.
- Where a source defers to MIL-DTL-901/MIL-S-901, MIL-STD-461, MIL-STD-810, MIL-STD-167-1, MIL-STD-1474, or MIL-STD-740-2, the workbook cites the referenced report and leaves detailed numeric report limits in that report unless later digitized.
- Inspection rows are checklist-style PASS/FAIL/N/A/DEFERRED and are not formula-driven except where a simple numeric checklist limit exists.
- The workbook keeps inspection items on a separate `Inspection Checklist` sheet for readability and links parent standard rows to the relevant checklist ranges.

{end}
"""
    if not MARKDOWN_PATH.exists():
        MARKDOWN_PATH.write_text(section + "\n", encoding="utf-8")
        return
    text = MARKDOWN_PATH.read_text(encoding="utf-8")
    if start in text and end in text:
        before = text.split(start, 1)[0].rstrip()
        after = text.split(end, 1)[1].lstrip("\n")
        new_text = before + "\n\n" + section + "\n" + after
    else:
        lines = text.splitlines()
        insert_at = 0
        for idx, line in enumerate(lines):
            if line.lower().startswith("draft date:"):
                insert_at = idx + 1
                break
        new_lines = lines[:insert_at] + ["", section] + lines[insert_at:]
        new_text = "\n".join(new_lines).rstrip() + "\n"
    MARKDOWN_PATH.write_text(new_text, encoding="utf-8")


def build_workbook(path: Path = WORKBOOK_PATH) -> None:
    wb = create_workbook()
    set_tab_colors(wb)
    write_readme(wb)
    write_configuration_inputs(wb)
    write_test_equipment(wb)
    write_test_matrix(wb)
    write_inspection_checklist(wb)
    write_threshold_calculations(wb)
    write_evidence_results(wb)
    write_source_traceability(wb)
    write_source_documents(wb)
    write_open_items(wb)
    wb.save(path)


def assert_no_table_xml(path: Path) -> None:
    with zipfile.ZipFile(path) as archive:
        table_entries = [name for name in archive.namelist() if name.startswith("xl/tables/")]
    if table_entries:
        raise RuntimeError(f"Workbook contains Excel Table XML entries: {table_entries}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Build UPS lithium validation workbook.")
    parser.add_argument("--workbook", type=Path, default=WORKBOOK_PATH, help="Output xlsx path.")
    parser.add_argument("--no-markdown", action="store_true", help="Do not refresh the generated markdown sync section.")
    args = parser.parse_args()

    output_path = args.workbook if args.workbook.is_absolute() else ROOT / args.workbook
    build_workbook(output_path)
    assert_no_table_xml(output_path)
    if not args.no_markdown:
        sync_markdown()
    print(f"Wrote {output_path.name}")
    print(f"Standards rows: {len(STANDARD_ROWS)}")
    print(f"Inspection rows: {len(INSPECTION_ITEMS)}")
    print(f"Internal FAT rows: {len(INTERNAL_ROWS)}")
    print(f"Test equipment rows: {len(TEST_EQUIPMENT_ITEMS)}")


if __name__ == "__main__":
    main()
