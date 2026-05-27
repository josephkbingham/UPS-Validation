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
    CRITICAL_COMPONENT_TEMPLATES,
    EXECUTION_INFO_OVERRIDES,
    EXTERNAL_LIMIT_REFERENCES,
    HANDOFF_SHEETS,
    INPUT_PARAMETERS,
    INSPECTION_ITEMS,
    INTERNAL_ROWS,
    MATRIX_ROWS,
    OPEN_ITEMS,
    PREREQUISITE_GATES,
    SNMP_OIDS,
    SNMP_TEST_ROWS,
    SOURCE_DOCUMENTS,
    STANDARD_ROWS,
    TEST_EQUIPMENT_ITEMS,
    UL_ROWS,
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
INPUT_FILL = "FFF2CC"
INPUT_VALUE_FILL = "FFE699"
CALC_FILL = "DDEBF7"
CALC_VALUE_FILL = "BDD7EE"
SNMP_SECTION_FILL = "E2EFDA"
SNMP_NOT_IMPL_FILL = "F8CBAD"
SNMP_STUB_FILL = "FFF2CC"
SNMP_OK_FILL = "E2EFDA"

RESULT_OPTIONS = "PASS,FAIL,N/A,DEFERRED"
RESULT_VALUES = ["PASS", "FAIL", "N/A", "DEFERRED"]
GATE_STATUS_OPTIONS = "APPROVED,OPEN,N/A,DEFERRED"
DIGITIZED_STATUS_OPTIONS = "Digitized,Not digitized,Report-controlled,Attachment-controlled,N/A"


def snmp_inventory_counts() -> Tuple[int, int, int, int]:
    trap_rows = sum(1 for oid in SNMP_OIDS if oid.group == "upsTraps")
    object_rows = len(SNMP_OIDS) - trap_rows
    object_groups = len({oid.group for oid in SNMP_OIDS if oid.group != "upsTraps"})
    return len(SNMP_OIDS), object_rows, object_groups, trap_rows


def snmp_inventory_summary() -> str:
    total, object_rows, object_groups, trap_rows = snmp_inventory_counts()
    return f"{total} inventory rows: {object_rows} UPS-MIB object rows across {object_groups} object groups plus {trap_rows} trap notification rows"


def snmp_oid_row_id(index: int) -> str:
    return f"OID-{index:03d}"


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
        "Prerequisite Gates",
        "Critical Components",
        "External Limit References",
        "Test Matrix",
        "UL Tests",
        "Inspection Checklist",
        "SNMP Testing",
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
        "Prerequisite Gates": "C65911",
        "Critical Components": "A64D79",
        "External Limit References": "9E480E",
        "Test Matrix": "4472C4",
        "UL Tests": "00B050",
        "Inspection Checklist": "A5A5A5",
        "SNMP Testing": "2E75B6",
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
    ws["B3"] = "Reproducible validation workbook for MIL-DTL-24765B, MIL-STD-1399-300-1, NAVSEA lithium safety rows, SNMP/RFC 1628 OID checks, and internal FAT checks. Procedures and numeric pass/fail text are formula-driven from Configuration Inputs where a numeric threshold exists."
    ws["A5"] = "Build command"
    ws["B5"] = "python build_matrix.py"
    ws["A6"] = "No Excel Tables"
    ws["B6"] = "This workbook uses normal ranges with autofilters because prior table XML caused repair warnings in this repo."
    ws["A7"] = "Generated row counts"
    tracked_count = len(MATRIX_ROWS) + len(UL_ROWS) + len(INSPECTION_ITEMS) + len(SNMP_TEST_ROWS) + len(SNMP_OIDS)
    ws["B7"] = f"{len(MATRIX_ROWS)} matrix rows, {len(UL_ROWS)} UL rows, {len(INSPECTION_ITEMS)} inspection checklist rows, {len(SNMP_TEST_ROWS)} SNMP procedure rows, {len(SNMP_OIDS)} SNMP OID rows, {len(TEST_EQUIPMENT_ITEMS)} test equipment tracking rows, and {tracked_count} evidence/traceability template rows."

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
    ws["B22"] = "2026-05-26: Hardened template with prerequisite gates, critical-component template, external-limit references, expanded evidence/traceability coverage, structured source revision/date fields, and dynamic SNMP inventory counts."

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
    legend_rows = 3
    ws.cell(row=1, column=1, value="Configuration Inputs - Inputs vs Calculations")
    ws.cell(row=1, column=1).font = Font(bold=True, size=14, color=WHITE)
    ws.cell(row=1, column=1).fill = PatternFill("solid", fgColor=DARK_BLUE)
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("A1:H1")
    ws.row_dimensions[1].height = 24
    ws.cell(row=2, column=1, value="Input")
    ws.cell(row=2, column=1).fill = PatternFill("solid", fgColor=INPUT_VALUE_FILL)
    ws.cell(row=2, column=1).font = Font(bold=True, color=DARK_BLUE)
    ws.cell(row=2, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=2, column=2, value="Editable user value. Type in this cell. Drives downstream Calculations and Test Matrix formulas.")
    ws.cell(row=2, column=2).alignment = Alignment(vertical="center", wrap_text=True)
    ws.merge_cells("B2:H2")
    ws.cell(row=3, column=1, value="Calculation")
    ws.cell(row=3, column=1).fill = PatternFill("solid", fgColor=CALC_VALUE_FILL)
    ws.cell(row=3, column=1).font = Font(bold=True, color=DARK_BLUE)
    ws.cell(row=3, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=3, column=2, value="Derived from Inputs via Excel formula. Do NOT type a value here - edit the source Input instead.")
    ws.cell(row=3, column=2).alignment = Alignment(vertical="center", wrap_text=True)
    ws.merge_cells("B3:H3")
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 20

    header_row = legend_rows + 1
    headers = ["Type", "Category", "Parameter Key", "Display Label", "Value / Formula", "Unit", "Source", "Comment"]
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=DARK_BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(top=medium_blue, left=thin_gray, right=thin_gray, bottom=medium_blue)
    ws.row_dimensions[header_row].height = 32

    sorted_params = sorted(
        INPUT_PARAMETERS,
        key=lambda p: (p.category, 1 if p.formula else 0, p.key),
    )
    for offset, param in enumerate(sorted_params, start=1):
        row_idx = header_row + offset
        is_calc = bool(param.formula)
        type_label = "Calculation" if is_calc else "Input"
        row_fill = CALC_FILL if is_calc else INPUT_FILL
        value_fill = CALC_VALUE_FILL if is_calc else INPUT_VALUE_FILL
        values = [
            type_label,
            param.category,
            param.key,
            param.label,
            param.formula if param.formula else param.value,
            param.unit,
            param.source,
            param.comment,
        ]
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = base_border
            cell.fill = PatternFill("solid", fgColor=row_fill)
        type_cell = ws.cell(row=row_idx, column=1)
        type_cell.font = Font(bold=True, color=DARK_BLUE)
        type_cell.alignment = Alignment(horizontal="center", vertical="center")
        value_cell = ws.cell(row=row_idx, column=5)
        value_cell.fill = PatternFill("solid", fgColor=value_fill)
        value_cell.font = Font(bold=True if not is_calc else False, italic=is_calc, color=DARK_BLUE)
        value_cell.protection = Protection(locked=is_calc)
        if param.comment:
            value_cell.comment = Comment(param.comment, "build_matrix.py")
        ref = f"'{ws.title}'!$E${row_idx}"
        add_defined_name(wb, param.key, ref)
        for alias in param.aliases:
            add_defined_name(wb, alias, ref)
        if param.validation:
            dv = DataValidation(type="list", formula1=f'"{param.validation}"', allow_blank=False)
            ws.add_data_validation(dv)
            dv.add(value_cell)
        ws.row_dimensions[row_idx].height = 28

    ws.freeze_panes = f"D{header_row + 1}"
    last_col_letter = get_column_letter(len(headers))
    ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{ws.max_row}"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.oddFooter.center.text = "Page &P of &N"
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    set_column_widths(ws, [("A", 14), ("B", 20), ("C", 32), ("D", 38), ("E", 24), ("F", 12), ("G", 24), ("H", 50)])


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


def write_prerequisite_gates(wb: Workbook) -> None:
    ws = wb["Prerequisite Gates"]
    headers = [
        "Gate ID", "Gate", "Purpose", "Applies To", "Required Evidence",
        "Linked Test IDs", "Owner", "Gate Status", "Evidence File",
        "Approval / Reviewer", "Date", "Notes",
    ]
    write_header(ws, headers)
    for row_idx, gate in enumerate(PREREQUISITE_GATES, start=2):
        values = [
            gate.gate_id,
            gate.gate,
            gate.purpose,
            gate.applies_to,
            gate.required_evidence,
            gate.linked_test_ids,
            gate.owner,
            "",
            "",
            "",
            "",
            gate.notes,
        ]
        for col_idx, value in enumerate(values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="B2")
    status_col = 8
    status_letter = get_column_letter(status_col)
    status_range = f"{status_letter}2:{status_letter}{ws.max_row}"
    validation = DataValidation(type="list", formula1=f'"{GATE_STATUS_OPTIONS}"', allow_blank=True)
    validation.error = "Choose APPROVED, OPEN, N/A, or DEFERRED."
    validation.errorTitle = "Invalid gate status"
    validation.prompt = "Choose gate status."
    validation.promptTitle = "Gate Status"
    ws.add_data_validation(validation)
    validation.add(status_range)
    ws.conditional_formatting.add(status_range, CellIsRule(operator="equal", formula=['"APPROVED"'], fill=PatternFill("solid", fgColor=GREEN)))
    ws.conditional_formatting.add(status_range, CellIsRule(operator="equal", formula=['"OPEN"'], fill=PatternFill("solid", fgColor=ORANGE)))
    ws.conditional_formatting.add(status_range, CellIsRule(operator="equal", formula=['"N/A"'], fill=PatternFill("solid", fgColor=GRAY)))
    ws.conditional_formatting.add(status_range, CellIsRule(operator="equal", formula=['"DEFERRED"'], fill=PatternFill("solid", fgColor=ORANGE)))
    dxf = DifferentialStyle(border=blank_border)
    rule = Rule(type="expression", dxf=dxf, stopIfTrue=False)
    rule.formula = [f'LEN(TRIM(${status_letter}2))=0']
    ws.conditional_formatting.add(status_range, rule)
    set_column_widths(ws, [("A", 12), ("B", 30), ("C", 58), ("D", 36), ("E", 58), ("F", 42), ("G", 18), ("H", 16), ("I", 28), ("J", 22), ("K", 14), ("L", 38)])


def write_critical_components(wb: Workbook) -> None:
    ws = wb["Critical Components"]
    headers = [
        "Component ID", "Subsystem", "Component / Location", "Max Rated Temp C",
        "Sensor ID", "Sensor Location", "Airflow / Orientation",
        "Ambient Derating Method", "Worst-Case State", "Required Margin C",
        "Evidence Reference", "Notes",
    ]
    write_header(ws, headers)
    for row_idx, component in enumerate(CRITICAL_COMPONENT_TEMPLATES, start=2):
        values = [
            component.component_id,
            component.subsystem,
            component.location,
            component.max_rated_temp_c,
            component.sensor_id,
            component.sensor_location,
            component.airflow_orientation,
            component.ambient_derating_method,
            component.worst_case_state,
            component.required_margin_c,
            component.evidence_reference,
            component.notes,
        ]
        for col_idx, value in enumerate(values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="C2")
    set_column_widths(ws, [("A", 14), ("B", 24), ("C", 34), ("D", 18), ("E", 16), ("F", 30), ("G", 30), ("H", 34), ("I", 34), ("J", 18), ("K", 30), ("L", 46)])


def write_external_limit_references(wb: Workbook) -> None:
    ws = wb["External Limit References"]
    headers = [
        "Reference ID", "Standard / Source", "Affected Rows", "Figure / Table / Method",
        "Limit Scope", "Digitized Status", "Attachment / Report Reference",
        "Measured Value", "Limit Value", "Margin", "Disposition", "Owner", "Notes",
    ]
    write_header(ws, headers)
    for row_idx, ref in enumerate(EXTERNAL_LIMIT_REFERENCES, start=2):
        values = [
            ref.reference_id,
            ref.standard,
            ref.affected_rows,
            ref.figure_table_method,
            ref.limit_scope,
            ref.digitized_status,
            ref.required_attachment,
            "",
            "",
            "",
            "",
            ref.owner,
            ref.notes,
        ]
        for col_idx, value in enumerate(values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="B2")
    status_col = 6
    status_letter = get_column_letter(status_col)
    status_range = f"{status_letter}2:{status_letter}{ws.max_row}"
    validation = DataValidation(type="list", formula1=f'"{DIGITIZED_STATUS_OPTIONS}"', allow_blank=True)
    validation.error = "Choose a digitized-status value."
    validation.errorTitle = "Invalid digitized status"
    validation.prompt = "Choose digitized status."
    validation.promptTitle = "Digitized Status"
    ws.add_data_validation(validation)
    validation.add(status_range)
    set_column_widths(ws, [("A", 14), ("B", 26), ("C", 34), ("D", 34), ("E", 58), ("F", 20), ("G", 42), ("H", 16), ("I", 16), ("J", 16), ("K", 22), ("L", 18), ("M", 42)])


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


def write_ul_tests(wb: Workbook) -> None:
    ws = wb["UL Tests"]
    headers = [
        "Section", "Test ID", "Test / Check", "Source", "Classification", "Applies",
        "Procedure (Setpoints)", "Pass/Fail (Numeric)", "Evidence Required", "Result",
        "Evidence Link / Photo", "Inspector Initials", "Notes", "Linked Checklist", "Source Files",
    ]
    write_header(ws, headers)
    row_idx = 2
    section_rows: List[int] = []
    current_section = None
    for row in UL_ROWS:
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
    set_column_widths(ws, [("A", 18), ("B", 10), ("C", 38), ("D", 30), ("E", 14), ("F", 26), ("G", 80), ("H", 80), ("I", 42), ("J", 12), ("K", 28), ("L", 15), ("M", 28), ("N", 20), ("O", 30)])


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


def _snmp_status_fill(status: str) -> str:
    lower = status.lower()
    if "not implemented" in lower:
        return SNMP_NOT_IMPL_FILL
    if "stub" in lower or "empty" in lower or "hardcoded" in lower:
        return SNMP_STUB_FILL
    if "fa10362" in lower or "fa00007" in lower:
        return SNMP_STUB_FILL
    return SNMP_OK_FILL


def _snmp_trap_fill(trap: str) -> str:
    lower = trap.strip().lower()
    if lower == "yes":
        return SNMP_OK_FILL
    if lower in {"no", "fa10362 only"}:
        return SNMP_STUB_FILL
    return WHITE


def write_snmp_testing(wb: Workbook) -> None:
    ws = wb["SNMP Testing"]
    ws.sheet_view.showGridLines = False
    ws.cell(row=1, column=1, value="SNMP Testing - RFC 1628 UPS-MIB")
    ws.cell(row=1, column=1).font = Font(bold=True, size=14, color=WHITE)
    ws.cell(row=1, column=1).fill = PatternFill("solid", fgColor=DARK_BLUE)
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("A1:N1")
    ws.row_dimensions[1].height = 24

    summary_text = (
        "Section A lists the SNMP test procedures (SNMP-001 through SNMP-009). "
        f"Section B is the complete RFC 1628 OID inventory: {snmp_inventory_summary()}. "
        "Status color: green = implemented (active), yellow = stub/hardcoded/empty-field/build-specific, "
        "orange = not implemented (expect noSuchObject). "
        "Worst-case poll-cycle latency = ~25 s (25-command serial round-robin). "
        "Trap-capable alarms: 7 (ST5 bits 1, 2, 3, 4, 6, 10; bit 12 FA10362 only). "
        "Use the numeric OID address as the test identifier, NOT the firmware command (MAN, ST1, etc.)."
    )
    ws.cell(row=2, column=1, value=summary_text)
    ws.cell(row=2, column=1).alignment = Alignment(vertical="center", wrap_text=True)
    ws.cell(row=2, column=1).fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    ws.merge_cells("A2:N2")
    ws.row_dimensions[2].height = 60

    legend_row = 3
    legend_items = [
        ("Implemented", SNMP_OK_FILL, "Active OID. Test for correct type/access/scaling/value."),
        ("Stub / empty / hardcoded / build-specific", SNMP_STUB_FILL, "Documented constant or empty ST5 bit. Test for expected static value or non-assertion."),
        ("Not implemented", SNMP_NOT_IMPL_FILL, "OID absent from firmware. Test must return noSuchObject / noSuchName."),
    ]
    for idx, (label, fill, description) in enumerate(legend_items):
        col = idx * 5 + 1
        cell = ws.cell(row=legend_row, column=col, value=label)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = Font(bold=True, color=DARK_BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.merge_cells(start_row=legend_row, start_column=col, end_row=legend_row, end_column=col + 1)
        desc_cell = ws.cell(row=legend_row, column=col + 2, value=description)
        desc_cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.merge_cells(start_row=legend_row, start_column=col + 2, end_row=legend_row, end_column=col + 4)
    ws.row_dimensions[legend_row].height = 32

    header_row = legend_row + 1
    headers = [
        "Section", "ID", "Group", "OID Address", "Object / Test Name", "Status",
        "Cmd", "Firmware Variable", "Trap", "Procedure", "Pass/Fail",
        "Result", "Inspector Initials", "Notes",
    ]
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=DARK_BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(top=medium_blue, left=thin_gray, right=thin_gray, bottom=medium_blue)
    ws.row_dimensions[header_row].height = 32

    row_idx = header_row + 1

    section_a_label = "Section A - SNMP Test Procedures (SNMP-001 to SNMP-009)"
    ws.cell(row=row_idx, column=1, value=section_a_label)
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = PatternFill("solid", fgColor=ACCENT_BLUE)
        cell.font = Font(bold=True, color=DARK_BLUE)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = Border(top=medium_blue, bottom=medium_blue)
    ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=len(headers))
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    band_counter = 0
    for test in SNMP_TEST_ROWS:
        band_counter += 1
        fill_color = BAND_FILL if band_counter % 2 == 0 else WHITE
        values = [
            "SNMP Test",
            test.test_id,
            "",
            test.oid_scope,
            test.name,
            "Test procedure",
            "",
            "",
            "",
            test.procedure,
            test.criteria,
            "",
            "",
            test.notes,
        ]
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill = PatternFill("solid", fgColor=fill_color)
            cell.border = base_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.row_dimensions[row_idx].height = 130
        row_idx += 1

    section_b_label = f"Section B - RFC 1628 OID Inventory ({snmp_inventory_summary()})"
    ws.cell(row=row_idx, column=1, value=section_b_label)
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = PatternFill("solid", fgColor=ACCENT_BLUE)
        cell.font = Font(bold=True, color=DARK_BLUE)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = Border(top=medium_blue, bottom=medium_blue)
    ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=len(headers))
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    current_group = None
    oid_counter = 0
    for oid_index, oid in enumerate(SNMP_OIDS, start=1):
        if oid.group != current_group:
            current_group = oid.group
            group_label = f"{oid.group} group"
            ws.cell(row=row_idx, column=1, value=group_label)
            for col in range(1, len(headers) + 1):
                cell = ws.cell(row=row_idx, column=col)
                cell.fill = PatternFill("solid", fgColor=SNMP_SECTION_FILL)
                cell.font = Font(bold=True, color=DARK_BLUE)
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.border = Border(top=thin_gray, bottom=thin_gray)
            ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=len(headers))
            ws.row_dimensions[row_idx].height = 20
            row_idx += 1
            oid_counter = 0
        oid_counter += 1
        status_fill = _snmp_status_fill(oid.status)
        trap_fill = _snmp_trap_fill(oid.trap)
        row_fill = BAND_FILL if oid_counter % 2 == 0 else WHITE

        if "not implemented" in oid.status.lower():
            procedure_text = "SNMP get on this OID address. Expect noSuchObject or noSuchName."
            criteria_text = "PASS if response is noSuchObject/noSuchName. FAIL if a value is returned (firmware change suspected)."
        elif "stub" in oid.status.lower() or "hardcoded" in oid.status.lower():
            procedure_text = "SNMP get on this OID address. Compare to documented stub/hardcoded value."
            criteria_text = "PASS if response matches the documented constant. FAIL on different value or noSuchObject."
        elif "empty field" in oid.status.lower():
            procedure_text = "SNMP get on this OID address and walk the alarm table. The corresponding ST5 bit is reserved but never asserted."
            criteria_text = "PASS if OID returns 0 (or absent from alarm table) and never generates a trap. FAIL if the bit asserts unexpectedly."
        elif "fa10362" in oid.status.lower() or "fa00007" in oid.status.lower():
            procedure_text = "SNMP get on this OID address. Confirm whether this build matches the build-specific notes."
            criteria_text = "PASS if build matches and behavior is as documented; otherwise mark N/A and record the build."
        else:
            procedure_text = "SNMP get on this OID address. Apply documented scaling. Compare to calibrated reference or UPS state."
            criteria_text = f"PASS if response type/access/scaling are correct and value matches reference within +/- oid_value_tolerance_pct (5%) for measured OIDs, or matches induced state for status OIDs."

        values = [
            "OID Inventory",
            snmp_oid_row_id(oid_index),
            oid.group,
            oid.oid,
            oid.name,
            oid.status,
            oid.cmd,
            oid.variable,
            oid.trap,
            procedure_text,
            criteria_text,
            "",
            "",
            oid.notes,
        ]
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill = PatternFill("solid", fgColor=row_fill)
            cell.border = base_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(row=row_idx, column=6).fill = PatternFill("solid", fgColor=status_fill)
        ws.cell(row=row_idx, column=6).font = Font(bold=True, color=DARK_BLUE)
        ws.cell(row=row_idx, column=9).fill = PatternFill("solid", fgColor=trap_fill)
        ws.cell(row=row_idx, column=9).font = Font(bold=True, color=DARK_BLUE)
        ws.cell(row=row_idx, column=9).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        ws.row_dimensions[row_idx].height = 50
        row_idx += 1

    last_col_letter = get_column_letter(len(headers))
    result_letter = get_column_letter(12)
    result_range = f"{result_letter}{header_row + 1}:{result_letter}{ws.max_row}"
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
    blank_rule = Rule(type="expression", dxf=dxf, stopIfTrue=False)
    blank_rule.formula = [f'LEN(TRIM(${result_letter}{header_row + 1}))=0']
    ws.conditional_formatting.add(result_range, blank_rule)

    ws.freeze_panes = f"F{header_row + 1}"
    ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{ws.max_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.oddFooter.center.text = "Page &P of &N"
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    set_column_widths(ws, [
        ("A", 14), ("B", 12), ("C", 14), ("D", 30), ("E", 34), ("F", 22),
        ("G", 10), ("H", 30), ("I", 10), ("J", 60), ("K", 60), ("L", 12),
        ("M", 14), ("N", 36),
    ])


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
        ("Inrush input power rating", "=inrush_input_power_kw", "kW", "UPS-1399-015", "Defaults to output_power_w / 1000; override if approved input kW differs."),
        ("Inrush selected curve", "=inrush_curve_source", "text", "UPS-1399-015", "Selected from ship_power_type and V_nominal."),
        ("Inrush ratio limit", "=inrush_limit_ratio", "ratio", "UPS-1399-015", "Type II/III Figure 27 log-log interpolated limit; Type I remains Figure 26 report-controlled."),
        ("Maximum UPS width", '=IF(max_width_in="","",max_width_in)', "in", "UPS-24765-002 / INS-SIZE-001", "Product-specific PDC/acquisition limit; blank until approved."),
        ("Maximum UPS depth", '=IF(max_depth_in="","",max_depth_in)', "in", "UPS-24765-002 / INS-SIZE-002", "Product-specific PDC/acquisition limit; blank until approved."),
        ("Maximum UPS height", '=IF(max_height_in="","",max_height_in)', "in", "UPS-24765-002 / INS-SIZE-003", "Product-specific PDC/acquisition limit; blank until approved."),
        ("Maximum UPS-only weight", '=IF(max_ups_only_weight_lb="","",max_ups_only_weight_lb)', "lb", "UPS-24765-002 / INS-SIZE-004", "Product-specific PDC/acquisition limit; blank until approved."),
        ("Maximum UPS+battery weight", '=IF(max_ups_battery_weight_lb="","",max_ups_battery_weight_lb)', "lb", "UPS-24765-002 / INS-SIZE-005", "Product-specific PDC/acquisition limit; blank until approved."),
        ("CoG X envelope", '=IF(OR(cog_x_min_in="",cog_x_max_in=""),"",cog_x_min_in&" to "&cog_x_max_in)', "in", "UPS-24765-002 / INS-SIZE-006", "Product-specific CoG X limit; blank until approved."),
        ("CoG Y envelope", '=IF(OR(cog_y_min_in="",cog_y_max_in=""),"",cog_y_min_in&" to "&cog_y_max_in)', "in", "UPS-24765-002 / INS-SIZE-006", "Product-specific CoG Y limit; blank until approved."),
        ("CoG Z envelope", '=IF(OR(cog_z_min_in="",cog_z_max_in=""),"",cog_z_min_in&" to "&cog_z_max_in)', "in", "UPS-24765-002 / INS-SIZE-006", "Product-specific CoG Z limit; blank until approved."),
        ("Creepage required", '=IF(creepage_required_mm="","",creepage_required_mm)', "mm", "UPS-24765-003", "Product-specific insulation distance; blank until approved."),
        ("Clearance required", '=IF(clearance_required_mm="","",clearance_required_mm)', "mm", "UPS-24765-003", "Product-specific insulation distance; blank until approved."),
        ("Low-voltage shutdown threshold", '=IF(battery_low_voltage_threshold_v="","",battery_low_voltage_threshold_v)', "VDC", "UPS-24765-027", "Product-specific BMS/charger threshold; blank until approved."),
        ("Lithium max charge voltage", '=IF(charge_voltage_max_v="","",charge_voltage_max_v)', "VDC", "UPS-LI-007 / UPS-LI-008 / UPS-LI-010", "Battery SDP value; blank until approved."),
        ("Published battery capacity", '=IF(capacity_published_ah="","",capacity_published_ah)', "Ah", "UPS-LI-008 / UPS-LI-010", "Battery SDP value; blank until approved."),
        ("ADC LSB tolerance", '=IF(adc_lsb_tolerance="","",adc_lsb_tolerance)', "LSB", "UPS-INT-001", "Product-specific internal FAT value; blank until approved."),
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


def default_execution_info(row_id: str, row_family: str, section: str) -> Tuple[str, str, str, str, str, str, str, str, str]:
    if row_id.startswith("SNMP-") or row_id.startswith("OID-"):
        return (
            "SNMP response/state",
            "",
            "",
            "OID response",
            "SNMP Testing criteria / snmp-and-rfc1628.md",
            "SNMP polling",
            "SNMP card / firmware interface",
            "SNMP card firmware, security settings, trap destination, required OID list",
            "PG-008",
        )
    if row_family == "Inspection Checklist":
        return (
            "Inspection disposition",
            "",
            "",
            "checklist",
            "Inspection Checklist criteria",
            "Inspection",
            section,
            "Drawing/BOM/work instruction/source artifact, inspector, evidence photo/file, waiver ID if applicable",
            "PG-001",
        )
    if row_family == "UL Tests":
        return (
            "Safety test measurement/check",
            "",
            "",
            "mixed",
            "UL Tests criteria",
            "Per UL procedure",
            section,
            "Sample configuration, input/source setup, load, ambient, firmware/configuration revision, instrument IDs",
            "PG-002",
        )
    return (
        "Standards/internal measurement",
        "",
        "",
        "mixed",
        "Test Matrix criteria",
        "Per procedure",
        section,
        "Input V/F, load level, PF, operating mode, battery SOC/temp, ambient, airflow/orientation, firmware/configuration revision as applicable",
        "PG-001",
    )


def execution_values(row_id: str, row_family: str, section: str) -> Tuple[str, str, str, str, str, str, str, str, str]:
    defaults = default_execution_info(row_id, row_family, section)
    info = EXECUTION_INFO_OVERRIDES.get(row_id)
    if not info:
        return defaults
    values = [
        info.primary_measured_quantity,
        info.lower_limit,
        info.upper_limit,
        info.unit,
        info.limit_source,
        info.operating_mode,
        info.subsystem_under_stress,
        info.setup_lock_fields,
        info.prerequisite_gate_id,
    ]
    return tuple(value or defaults[idx] for idx, value in enumerate(values))  # type: ignore[return-value]


def tracked_rows() -> List[dict]:
    rows: List[dict] = []
    for row in MATRIX_ROWS:
        rows.append({
            "id": row.test_id,
            "family": "Test Matrix",
            "section": row.section,
            "item": row.name,
            "measurement_evidence": row.evidence,
            "source_ref": row.source_ref,
            "source_files": row.source_files,
            "comment": row.notes or "Formula-driven procedure/criteria where numeric limits are in scope.",
        })
    for row in UL_ROWS:
        rows.append({
            "id": row.test_id,
            "family": "UL Tests",
            "section": row.section,
            "item": row.name,
            "measurement_evidence": row.evidence,
            "source_ref": row.source_ref,
            "source_files": row.source_files,
            "comment": row.notes or "UL 60950-1/UL 1778 validation row.",
        })
    for item in INSPECTION_ITEMS:
        rows.append({
            "id": item.item_id,
            "family": "Inspection Checklist",
            "section": item.parent_id,
            "item": item.item,
            "measurement_evidence": "Inspection photo/file, measured value where applicable, and inspector initials.",
            "source_ref": item.source_ref,
            "source_files": item.source_files,
            "comment": f"Parent row {item.parent_id}",
        })
    for test in SNMP_TEST_ROWS:
        rows.append({
            "id": test.test_id,
            "family": "SNMP Testing",
            "section": test.section,
            "item": test.name,
            "measurement_evidence": test.evidence,
            "source_ref": "SNMP/RFC 1628 test procedure",
            "source_files": ("snmp-and-rfc1628.md",),
            "comment": test.notes or test.oid_scope,
        })
    for index, oid in enumerate(SNMP_OIDS, start=1):
        rows.append({
            "id": snmp_oid_row_id(index),
            "family": "SNMP OID Inventory",
            "section": oid.group,
            "item": oid.name,
            "measurement_evidence": "SNMP get/walk transcript with numeric OID address, response type, scaling, value/disposition, and timestamp.",
            "source_ref": oid.oid,
            "source_files": ("snmp-and-rfc1628.md",),
            "comment": f"Status={oid.status}; trap={oid.trap}; {oid.notes}",
        })
    return rows


def write_evidence_results(wb: Workbook) -> None:
    ws = wb["Evidence and Results"]
    headers = [
        "ID", "Row Family", "Parent / Section", "Item", "Measurement / Evidence",
        "Primary Measured Quantity", "Measured Value", "Unit", "Lower Limit",
        "Upper Limit", "Limit Source", "Calculated Margin", "Measurement Uncertainty",
        "Instrument ID", "Calibration Status", "Sample Rate / Integration Window",
        "Operating Mode", "Subsystem Under Stress", "Setup Lock Fields",
        "Prerequisite Gate ID", "Result", "Evidence File", "Inspector", "Date", "Notes",
    ]
    write_header(ws, headers)
    for row_idx, tracked in enumerate(tracked_rows(), start=2):
        (
            primary_quantity,
            lower_limit,
            upper_limit,
            unit,
            limit_source,
            operating_mode,
            subsystem,
            setup_lock,
            prerequisite_gate,
        ) = execution_values(tracked["id"], tracked["family"], tracked["section"])
        values = [
            tracked["id"],
            tracked["family"],
            tracked["section"],
            tracked["item"],
            tracked["measurement_evidence"],
            primary_quantity,
            "",
            unit,
            lower_limit,
            upper_limit,
            limit_source,
            "",
            "",
            "",
            "",
            "",
            operating_mode,
            subsystem,
            setup_lock,
            prerequisite_gate,
            "",
            "",
            "",
            "",
            tracked["comment"],
        ]
        for col_idx, value in enumerate(values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), result_col=21, freeze="B2")

    cal_col = 15
    cal_letter = get_column_letter(cal_col)
    cal_range = f"{cal_letter}2:{cal_letter}{ws.max_row}"
    validation = DataValidation(type="list", formula1='"Current,Due,Expired,N/A,Lab Report"', allow_blank=True)
    validation.error = "Choose Current, Due, Expired, N/A, or Lab Report."
    validation.errorTitle = "Invalid calibration status"
    validation.prompt = "Choose calibration status."
    validation.promptTitle = "Calibration Status"
    ws.add_data_validation(validation)
    validation.add(cal_range)
    ws.conditional_formatting.add(cal_range, CellIsRule(operator="equal", formula=['"Current"'], fill=PatternFill("solid", fgColor=GREEN)))
    ws.conditional_formatting.add(cal_range, CellIsRule(operator="equal", formula=['"Due"'], fill=PatternFill("solid", fgColor=ORANGE)))
    ws.conditional_formatting.add(cal_range, CellIsRule(operator="equal", formula=['"Expired"'], fill=PatternFill("solid", fgColor=RED)))
    ws.conditional_formatting.add(cal_range, CellIsRule(operator="equal", formula=['"N/A"'], fill=PatternFill("solid", fgColor=GRAY)))
    ws.conditional_formatting.add(cal_range, CellIsRule(operator="equal", formula=['"Lab Report"'], fill=PatternFill("solid", fgColor=LIGHT_BLUE)))

    set_column_widths(ws, [
        ("A", 18), ("B", 22), ("C", 20), ("D", 36), ("E", 44), ("F", 28),
        ("G", 16), ("H", 12), ("I", 18), ("J", 18), ("K", 34), ("L", 18),
        ("M", 22), ("N", 18), ("O", 18), ("P", 26), ("Q", 24), ("R", 28),
        ("S", 52), ("T", 18), ("U", 12), ("V", 28), ("W", 16), ("X", 14),
        ("Y", 44),
    ])


def write_source_traceability(wb: Workbook) -> None:
    ws = wb["Source Traceability"]
    headers = [
        "ID", "Row Family", "Item", "Source Reference", "Local Source",
        "Source Revision", "Source Date", "Extraction Status",
        "Prerequisite Gate ID", "External Limit Ref", "Comment",
    ]
    write_header(ws, headers)
    source_lookup = {doc.file_name: doc for doc in SOURCE_DOCUMENTS}
    for row_idx, tracked in enumerate(tracked_rows(), start=2):
        source_files = tuple(tracked["source_files"])
        first_source = source_files[0] if source_files else ""
        source_doc = source_lookup.get(first_source)
        _, _, _, _, _, _, _, _, prerequisite_gate = execution_values(tracked["id"], tracked["family"], tracked["section"])
        external_refs = [
            ref.reference_id for ref in EXTERNAL_LIMIT_REFERENCES
            if tracked["id"] in [part.strip() for part in ref.affected_rows.replace(";", ",").split(",")]
        ]
        values = [
            tracked["id"],
            tracked["family"],
            tracked["item"],
            tracked["source_ref"],
            ", ".join(source_files),
            source_doc.source_revision if source_doc else "",
            source_doc.source_date if source_doc else "",
            "Generated from validation_matrix_data.py; verify official source revision before release.",
            prerequisite_gate,
            ", ".join(external_refs),
            tracked["comment"],
        ]
        for col_idx, value in enumerate(values, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        set_hyperlink(ws.cell(row=row_idx, column=5), first_source if first_source else None)
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="B2")
    set_column_widths(ws, [("A", 18), ("B", 22), ("C", 42), ("D", 42), ("E", 38), ("F", 28), ("G", 22), ("H", 46), ("I", 18), ("J", 20), ("K", 54)])


def write_source_documents(wb: Workbook) -> None:
    ws = wb["Source Documents"]
    headers = ["Source File", "Source Revision", "Source Date", "Role", "Extraction Anchor", "Local Source Note", "Exists"]
    write_header(ws, headers)
    for row_idx, doc in enumerate(SOURCE_DOCUMENTS, start=2):
        ws.cell(row=row_idx, column=1, value=doc.file_name)
        set_hyperlink(ws.cell(row=row_idx, column=1), doc.file_name)
        ws.cell(row=row_idx, column=2, value=doc.source_revision)
        ws.cell(row=row_idx, column=3, value=doc.source_date)
        ws.cell(row=row_idx, column=4, value=doc.role)
        ws.cell(row=row_idx, column=5, value=doc.extraction_anchor)
        ws.cell(row=row_idx, column=6, value=doc.local_source_note)
        ws.cell(row=row_idx, column=7, value="Yes" if (ROOT / doc.file_name).exists() else "No")
    style_data_range(ws, len(headers))
    apply_common_sheet_setup(ws, len(headers), freeze="A2")
    set_column_widths(ws, [("A", 36), ("B", 30), ("C", 24), ("D", 54), ("E", 58), ("F", 52), ("G", 10)])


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
    tracked_count = len(tracked_rows())
    snmp_summary = snmp_inventory_summary()
    source_table = "\n".join(
        f"| [{doc.file_name}]({doc.file_name.replace(' ', '%20')}) | {doc.source_revision} | {doc.source_date} | {doc.role} | {doc.extraction_anchor} |"
        for doc in SOURCE_DOCUMENTS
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
| Internal FAT rows (non-SNMP) | {len(INTERNAL_ROWS)} | Measurement accuracy, telemetry, thermal, waveform, BMS, logging, and alarm/status checks. SNMP rows live on the SNMP Testing tab. |
| SNMP test procedures | {len(SNMP_TEST_ROWS)} | SNMP-001 to SNMP-009: inventory walk, identity/config, battery/input, output/bypass, alarms, traps, control writes, negative tests, and poll-latency/aliasing. |
| SNMP OID inventory rows | {len(SNMP_OIDS)} | {snmp_summary} with implementation status and trap capability. |
| Test equipment tracking rows | {len(TEST_EQUIPMENT_ITEMS)} | Preloaded equipment categories with standard manufacturer/model/serial/calibration/certificate fields for technician completion. |
| Prerequisite gates | {len(PREREQUISITE_GATES)} | Configuration freeze, source revision freeze, calibration approval, safety review, battery preconditioning, BMS/charger firmware, thermal sensor map, SNMP setup, and deviation/N/A approval. |
| Critical component template rows | {len(CRITICAL_COMPONENT_TEMPLATES)} | Product-specific thermal component/rating/sensor placeholders for UPS-INT-020/021. |
| External limit references | {len(EXTERNAL_LIMIT_REFERENCES)} | Controlled attachment/report references for non-digitized or report-controlled external standards limits. |
| Evidence/traceability tracked rows | {tracked_count} | Every Test Matrix, UL Tests, Inspection Checklist, SNMP procedure, and SNMP OID row has a matching Evidence and Results and Source Traceability row. |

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
| Section banners | Light-blue section rows group standards, lithium, inspection, SNMP, and internal FAT families for technician scanning. |
| Inputs vs Calculations | `Configuration Inputs` shows a `Type` column with yellow rows for editable Inputs and blue rows for derived Calculations. Calculation cells are protected; edit the Input that drives them instead. |
| SNMP status colors | `SNMP Testing` Status column colors each OID: green = implemented, yellow = stub/hardcoded/empty/build-specific, orange = not implemented (expect noSuchObject). |
| Freeze panes | `Test Matrix`, `Inspection Checklist`, and `SNMP Testing` freeze the header row and identifying columns so the ID/OID stays visible while scrolling. |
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

### SNMP Testing Tab

The `SNMP Testing` tab is dedicated to SNMP/RFC 1628 validation. Two sections share one common column layout:

| Section | What it contains |
| --- | --- |
| Section A | SNMP-001 through SNMP-009 test procedures: inventory walk, identity/configuration, battery/input telemetry, output/bypass telemetry, alarm OID + ST5 bit mapping, trap notifications, control OID writes, not-implemented/stub negative tests, and poll-cycle latency/aliasing. |
| Section B | RFC 1628 OID inventory: {snmp_summary}. Each row carries OID address, object name, firmware command, firmware variable, implementation status, trap capability, technician procedure, and pass/fail rule. |

Key facts encoded into the SNMP procedures:

- Use numeric OID addresses (1.3.6.1.2.1.33.x) as the test identifier. Serial command keys (`MAN`, `ST1`, `ST5`) are firmware internals, not acceptance evidence.
- Worst-case staleness is approximately 25 s. The NetAgent card walks 25 serial commands sequentially; an OID can be up to one full poll cycle stale. The procedures separate stable-state OID accuracy from sub-cycle aliasing.
- Seven alarms can produce traps: `upsAlarmTempBad`, `upsAlarmOnBattery`, `upsAlarmInputBad`, `upsAlarmOutputBad`, `upsAlarmOutputOverload`, `upsAlarmOutputOffAsRequested`, and `upsAlarmFanFailure`. `upsAlarmGeneralFault` (Bit 12) is FA10362-build only. Alarm OIDs documented as empty-field or hardcoded zero never assert and therefore never trap.
- The four trap notifications are `upsTrapOnBattery` (1.3.6.1.2.1.33.2.0.1, implemented), `upsTrapTestCompleted` (2.0.2, NOT implemented), `upsTrapAlarmEntryAdded` (2.0.3, implemented), and `upsTrapAlarmEntryRemoved` (2.0.4, implemented). The 2.0.2 negative test prevents false PASS from an unimplemented test lifecycle.
- Control writes that touch UPS state (`PSD`, `STD`, `RWD`, `SDA`) require written authorization and a safe load. `ATR` (1.3.6.1.2.1.33.1.8.5) is poll-only despite the `snmp.h` Poll+Set label.
- The OID inventory drives the pass/fail rule per row: implemented rows compare value to reference, stub rows confirm the documented constant, empty-field rows confirm zero/non-assertion, and not-implemented rows confirm `noSuchObject` / `noSuchName`.

### Expanded Configuration Inputs

The `Configuration Inputs` sheet includes editable named cells for nominal voltage/frequency, PDC tolerances, size/weight/CoG envelope values, Type I transient/worst-case/emergency voltage and frequency analogs, spike peak/rise/width, recovery and interruption timing, load sweep percentages, Type II/III inrush curve limits, output quality limits, overcurrent points, transfer time, modulation, THD/harmonic/phase-angle limits, lithium product-data placeholders, lithium abuse-test multipliers, insulation/HBI limits, leakage current governing rule, and SNMP OID poll/trap timing. Key formulas include:

| Input / threshold | Formula or default |
| --- | --- |
| `V_transient_high` / `V_transient_low` | `=V_nominal*1.16` / `=V_nominal*0.84` |
| `V_worst_high` / `V_worst_low` | `=V_nominal*1.20` / `=V_nominal*0.80` |
| `V_emergency_high` / `V_emergency_low` | `=V_nominal*1.35` / `=MAX(0,V_nominal*(1+emergency_voltage_low_pct/100))` |
| `F_transient_high` / `F_transient_low` | `=F_nominal*1.04` / `=F_nominal*0.96` |
| `F_worst_high` / `F_worst_low` | `=F_nominal*1.055` / `=F_nominal*0.945` |
| `F_emergency_high` | `=F_nominal*1.12` |
| `spike_peak_v` | `=IF(V_nominal<=115,1000,2500)` |
| `inrush_input_power_kw` | `=output_power_w/1000` |
| `inrush_limit_ratio` | Selects the Type II/III Figure 27 ratio from `ship_power_type` and `V_nominal`; Type I remains Figure 26 report-controlled. |
| `transient_deviation_v_limit` | `=V_out_nominal*transient_deviation_pct_limit/100` |
| `governing_leakage_limit_ma` | `=MIN(MIL1399_30mA,PDC_5mA)` |
| `insulation_test_voltage_vdc` | `=IF(V_nominal<=115,150,500)` |

### Source Table

| Source | Revision / Baseline | Source Date | Role | Extraction anchor |
| --- | --- | --- | --- | --- |
{source_table}

### Verification Targets

- Open [UPS_Lithium_Validation_Test_Matrix_fixed.xlsx](UPS_Lithium_Validation_Test_Matrix_fixed.xlsx) in Excel with no repair warning.
- Change `output_power_w` on `Configuration Inputs`; load setpoints in `Test Matrix` and `Threshold Calculations` should recalculate when Excel recalculates formulas.
- Confirm autofilter, freeze panes, banded rows, result dropdowns, result conditional formatting, landscape print setup, repeated header row, and page-number footer are live.
- Spot-check `UPS-24765-007`, `UPS-24765-015`, `UPS-24765-025`, `UPS-1399-003`, `UPS-1399-015`, and `UPS-LI-006` for explicit numeric setpoints and measurable pass/fail criteria.
- Confirm every `Test Matrix` and `Inspection Checklist` row has nonblank technician procedure and pass/fail criteria fields.
- Confirm lab-run rows for MIL-DTL-901/MIL-S-901, MIL-STD-167-1, MIL-STD-461, and MIL-STD-810 remain report-based and are not over-expanded in the workbook.
- Confirm source-reference hyperlinks open local PDFs.
- Confirm Evidence and Results and Source Traceability each contain {tracked_count} generated tracking rows, including UL and SNMP rows.
- Confirm no generated workbook or markdown text contains stale SNMP object-count wording.

### Decisions And Assumptions

- Default ship power is Type I (`115 V / 60 Hz`) per FM00038L; change `ship_power_type`, `V_nominal`, and `F_nominal` in Configuration Inputs for other cases.
- Type II/III inrush limits use the digitized Figure 27 points in `surge_current_limits_tables.md`, selected by `ship_power_type` and 115 V versus 440 V nominal input. Type I inrush remains tied to non-digitized Figure 26 unless that curve is added later.
- Where a source defers to MIL-DTL-901/MIL-S-901, MIL-STD-461, MIL-STD-810, MIL-STD-167-1, MIL-STD-1474, or MIL-STD-740-2, the workbook cites the referenced report and leaves detailed numeric report limits in that report unless later digitized.
- Inspection rows are checklist-style PASS/FAIL/N/A/DEFERRED and are not formula-driven except where a simple numeric checklist limit exists.
- The workbook keeps inspection items on a separate `Inspection Checklist` sheet for readability and links parent standard rows to the relevant checklist ranges.
- Blank result/evidence/calibration fields are intentional in this template. Product-specific limits remain blank until approved design data exists.
- Local source revision/date fields are local source facts, not proof that the latest official revision is in the repository.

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
    write_prerequisite_gates(wb)
    write_critical_components(wb)
    write_external_limit_references(wb)
    write_test_matrix(wb)
    write_ul_tests(wb)
    write_inspection_checklist(wb)
    write_snmp_testing(wb)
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
    print(f"UL test rows: {len(UL_ROWS)}")
    print(f"Inspection rows: {len(INSPECTION_ITEMS)}")
    print(f"Internal FAT rows: {len(INTERNAL_ROWS)}")
    print(f"SNMP test rows: {len(SNMP_TEST_ROWS)}")
    print(f"SNMP OID inventory rows: {len(SNMP_OIDS)}")
    print(f"Test equipment rows: {len(TEST_EQUIPMENT_ITEMS)}")
    print(f"Prerequisite gates: {len(PREREQUISITE_GATES)}")
    print(f"Critical component template rows: {len(CRITICAL_COMPONENT_TEMPLATES)}")
    print(f"External limit reference rows: {len(EXTERNAL_LIMIT_REFERENCES)}")
    print(f"Evidence/traceability tracked rows: {len(tracked_rows())}")


if __name__ == "__main__":
    main()
