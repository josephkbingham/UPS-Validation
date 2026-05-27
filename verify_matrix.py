"""Verify the generated UPS lithium validation workbook.

This is a structural verification script. It does not replace opening the file in
Excel, but it checks the features that previously caused regressions.
"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path
from typing import Dict, List

import openpyxl

from validation_matrix_data import INPUT_PARAMETERS, INSPECTION_ITEMS, INTERNAL_ROWS, STANDARD_ROWS, TEST_EQUIPMENT_ITEMS

ROOT = Path(__file__).resolve().parent
WORKBOOK_PATH = ROOT / "UPS_Lithium_Validation_Test_Matrix_fixed.xlsx"
MARKDOWN_PATH = ROOT / "UPS_Lithium_Validation_Test_List.md"
EXPECTED_SHEETS = [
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
]
SPOT_ROWS = ["UPS-24765-007", "UPS-24765-015", "UPS-24765-025", "UPS-1399-003", "UPS-LI-006"]
ESSENTIAL_NAMES = [
    "V_nominal",
    "F_nominal",
    "output_power_w",
    "V_worst_high",
    "V_worst_low",
    "V_transient_high",
    "F_worst_high",
    "spike_peak_v",
    "transient_deviation_v_limit",
    "governing_leakage_limit_ma",
]
EXPECTED_MARKDOWN_SECTIONS = [
    "### Technician Pass/Fail Criteria",
    "### Excel Formatting And Data Entry",
    "### Lab-Run Referenced Standards",
]
LAB_STANDARD_TOKENS = ["MIL-DTL-901", "MIL-S-901", "MIL-STD-167-1", "MIL-STD-461", "MIL-STD-810"]
TEST_EQUIPMENT_HEADERS = [
    "Equipment ID",
    "Equipment Type / Description",
    "Manufacturer",
    "Model",
    "Serial Number",
    "Asset / Calibration ID",
    "Calibration Date",
    "Calibration Due",
    "Calibration Status",
    "Range / Accuracy",
    "Used By Test IDs",
    "Evidence File / Certificate",
    "Technician Initials",
    "Notes",
]
EVIDENCE_HEADERS = [
    "ID",
    "Parent / Section",
    "Item",
    "Measurement / Evidence",
    "Operating Mode",
    "Subsystem Under Stress",
    "Required Gates",
    "Gate Status",
    "Measured Value",
    "Unit",
    "Lower Limit",
    "Upper Limit",
    "Margin",
    "Uncertainty",
    "Calibration Status",
    "Limit Source",
    "Report Ref / Rev",
    "Result",
    "Evidence File",
    "Inspector",
    "Date",
    "Notes",
]
ENGINEERING_CONTROLLED_KEYS = [
    "battery_low_voltage_threshold_v",
    "creepage_required_mm",
    "clearance_required_mm",
    "capacity_published_ah",
    "charge_voltage_max_v",
    "battery_safety_data_package_id",
    "bms_identity",
    "bms_firmware_version",
    "charger_profile_id",
    "cell_identity",
    "cell_chemistry",
    "cell_capacity_ah",
    "pack_configuration",
    "max_width_in",
    "max_depth_in",
    "max_height_in",
    "max_ups_only_weight_lb",
    "max_ups_battery_weight_lb",
    "cog_x_min_in",
    "cog_x_max_in",
    "cog_y_min_in",
    "cog_y_max_in",
    "cog_z_min_in",
    "cog_z_max_in",
]


def fail(message: str) -> None:
    raise AssertionError(message)


def check_no_table_xml(path: Path) -> None:
    with zipfile.ZipFile(path) as archive:
        table_entries = [name for name in archive.namelist() if name.startswith("xl/tables/")]
    if table_entries:
        fail(f"Workbook contains Excel Table XML entries: {table_entries}")


def row_by_id(ws, id_col: int) -> Dict[str, int]:
    mapping: Dict[str, int] = {}
    for row_idx in range(2, ws.max_row + 1):
        value = ws.cell(row=row_idx, column=id_col).value
        if isinstance(value, str) and value.startswith(("UPS-", "INS-", "TE-")):
            mapping[value] = row_idx
    return mapping


def has_data_validation(ws, column_letter: str) -> bool:
    target_prefix = f"{column_letter}"
    for validation in ws.data_validations.dataValidation:
        for cell_range in validation.cells.ranges:
            if str(cell_range).startswith(target_prefix):
                return True
    return False


def has_conditional_formatting(ws) -> bool:
    try:
        return len(ws.conditional_formatting) > 0
    except TypeError:
        return bool(list(ws.conditional_formatting))


def main() -> int:
    if not WORKBOOK_PATH.exists():
        print(f"Missing workbook: {WORKBOOK_PATH}", file=sys.stderr)
        return 1

    check_no_table_xml(WORKBOOK_PATH)
    wb = openpyxl.load_workbook(WORKBOOK_PATH, data_only=False)

    if wb.sheetnames != EXPECTED_SHEETS:
        fail(f"Sheet order mismatch. Found {wb.sheetnames}")

    defined_names = set(wb.defined_names.keys())
    for name in ESSENTIAL_NAMES:
        if name not in defined_names:
            fail(f"Missing defined name: {name}")
    for param in INPUT_PARAMETERS:
        if param.key not in defined_names:
            fail(f"Missing input defined name: {param.key}")

    matrix = wb["Test Matrix"]
    checklist = wb["Inspection Checklist"]
    equipment = wb["Test Equipment"]
    thresholds = wb["Threshold Calculations"]
    evidence = wb["Evidence and Results"]

    equipment_headers = [equipment.cell(row=1, column=idx).value for idx in range(1, len(TEST_EQUIPMENT_HEADERS) + 1)]
    if equipment_headers != TEST_EQUIPMENT_HEADERS:
        fail(f"Test Equipment headers mismatch. Found {equipment_headers}")
    equipment_ids = row_by_id(equipment, 1)
    if len(equipment_ids) != len(TEST_EQUIPMENT_ITEMS):
        fail(f"Expected {len(TEST_EQUIPMENT_ITEMS)} test equipment rows, found {len(equipment_ids)}")
    if not has_data_validation(equipment, "I"):
        fail("Test Equipment calibration status dropdown validation missing")
    if equipment.freeze_panes != "C2":
        fail(f"Test Equipment freeze panes should be C2, found {equipment.freeze_panes}")
    if not equipment.auto_filter.ref:
        fail("Expected autofilter ref on Test Equipment")

    evidence_headers = [evidence.cell(row=1, column=idx).value for idx in range(1, len(EVIDENCE_HEADERS) + 1)]
    if evidence_headers != EVIDENCE_HEADERS:
        fail(f"Evidence headers mismatch. Found {evidence_headers}")
    if not has_data_validation(evidence, "H"):
        fail("Evidence gate-status dropdown validation missing")
    if not has_data_validation(evidence, "O"):
        fail("Evidence calibration-status dropdown validation missing")
    if not has_data_validation(evidence, "R"):
        fail("Evidence result dropdown validation missing")

    matrix_ids = row_by_id(matrix, 2)
    checklist_ids = row_by_id(checklist, 2)
    standard_count = sum(1 for test_id in matrix_ids if test_id.startswith("UPS-") and not test_id.startswith("UPS-INT"))
    internal_count = sum(1 for test_id in matrix_ids if test_id.startswith("UPS-INT"))
    inspection_count = len(checklist_ids)

    if standard_count != len(STANDARD_ROWS):
        fail(f"Expected {len(STANDARD_ROWS)} standard rows, found {standard_count}")
    if internal_count != len(INTERNAL_ROWS):
        fail(f"Expected {len(INTERNAL_ROWS)} internal rows, found {internal_count}")
    if inspection_count != len(INSPECTION_ITEMS):
        fail(f"Expected {len(INSPECTION_ITEMS)} inspection rows, found {inspection_count}")
    if inspection_count < 55:
        fail(f"Inspection checklist target not met: {inspection_count} rows")

    missing_content: List[str] = []
    for test_id, row_idx in matrix_ids.items():
        for col_idx, label in [(7, "procedure"), (8, "criteria"), (9, "evidence")]:
            value = matrix.cell(row=row_idx, column=col_idx).value
            if not (isinstance(value, str) and value.strip()):
                missing_content.append(f"{test_id} missing {label}")
    for item_id, row_idx in checklist_ids.items():
        for col_idx, label in [(6, "procedure"), (7, "criteria")]:
            value = checklist.cell(row=row_idx, column=col_idx).value
            if not (isinstance(value, str) and value.strip()):
                missing_content.append(f"{item_id} missing {label}")
    if missing_content:
        fail("Missing technician-facing content: " + "; ".join(missing_content[:10]))

    config_rows: Dict[str, int] = {}
    config_sheet = wb["Configuration Inputs"]
    for row_idx in range(2, config_sheet.max_row + 1):
        value = config_sheet.cell(row=row_idx, column=2).value
        if isinstance(value, str) and value.strip():
            config_rows[value] = row_idx
    for key in ENGINEERING_CONTROLLED_KEYS:
        row_idx = config_rows.get(key)
        if not row_idx:
            fail(f"Missing engineering-controlled configuration key: {key}")
        value = config_sheet.cell(row=row_idx, column=4).value
        if value in ("", None):
            fail(f"Engineering-controlled key is blank: {key}")

    if not MARKDOWN_PATH.exists():
        fail(f"Missing markdown file: {MARKDOWN_PATH}")
    markdown_text = MARKDOWN_PATH.read_text(encoding="utf-8")
    for heading in EXPECTED_MARKDOWN_SECTIONS:
        if heading not in markdown_text:
            fail(f"Missing markdown documentation section: {heading}")
    for token in LAB_STANDARD_TOKENS:
        if token not in markdown_text:
            fail(f"Missing lab standard documentation token in markdown: {token}")

    for test_id in SPOT_ROWS:
        row_idx = matrix_ids.get(test_id)
        if not row_idx:
            fail(f"Missing spot-check row {test_id}")
        procedure = matrix.cell(row=row_idx, column=7).value
        criteria = matrix.cell(row=row_idx, column=8).value
        if not (isinstance(procedure, str) and procedure.startswith("=")):
            fail(f"Procedure for {test_id} is not formula-driven")
        if not (isinstance(criteria, str) and criteria.startswith("=")):
            fail(f"Criteria for {test_id} is not formula-driven")
        if "meet standard" in procedure.lower() or "meet standard" in criteria.lower():
            fail(f"Vague wording remains in spot-check row {test_id}")

    ups_24765_007 = matrix.cell(row=matrix_ids["UPS-24765-007"], column=7).value or ""
    if "output_power_w" not in ups_24765_007 or "V_worst_high" not in ups_24765_007:
        fail("UPS-24765-007 procedure does not reference output_power_w and V_worst_high")

    load_formula_found = False
    for row_idx in range(2, thresholds.max_row + 1):
        formula = thresholds.cell(row=row_idx, column=2).value
        if isinstance(formula, str) and "output_power_w" in formula:
            load_formula_found = True
            break
    if not load_formula_found:
        fail("Threshold Calculations has no output_power_w-dependent load formulas")

    if matrix.freeze_panes != "C2":
        fail(f"Test Matrix freeze panes should be C2, found {matrix.freeze_panes}")
    if checklist.freeze_panes != "C2":
        fail(f"Inspection Checklist freeze panes should be C2, found {checklist.freeze_panes}")
    if not matrix.auto_filter.ref or not checklist.auto_filter.ref:
        fail("Expected autofilter refs on Test Matrix and Inspection Checklist")
    if matrix.page_setup.orientation != "landscape" or checklist.page_setup.orientation != "landscape":
        fail("Matrix/checklist sheets should print landscape")
    if matrix.print_title_rows not in {"1:1", "$1:$1"} or checklist.print_title_rows not in {"1:1", "$1:$1"}:
        fail("Matrix/checklist sheets should repeat header row")
    if not has_data_validation(matrix, "J"):
        fail("Test Matrix result dropdown validation missing")
    if not has_data_validation(checklist, "I"):
        fail("Inspection Checklist result dropdown validation missing")
    if not has_conditional_formatting(matrix) or not has_conditional_formatting(checklist):
        fail("Conditional formatting missing on matrix/checklist")

    hyperlink_count = 0
    for ws, source_col in [(matrix, 4), (checklist, 5), (wb["Source Documents"], 1)]:
        for row_idx in range(2, ws.max_row + 1):
            if ws.cell(row=row_idx, column=source_col).hyperlink:
                hyperlink_count += 1
    if hyperlink_count < 10:
        fail(f"Expected local source hyperlinks, found {hyperlink_count}")

    evidence_ids = row_by_id(evidence, 1)
    li_001_gates = evidence.cell(row=evidence_ids["UPS-LI-001"], column=7).value or ""
    li_006_gates = evidence.cell(row=evidence_ids["UPS-LI-006"], column=7).value or ""
    if "PG-004" not in li_001_gates:
        fail("UPS-LI-001 evidence row missing lithium gate PG-004")
    for gate in ["PG-004", "PG-005", "PG-006"]:
        if gate not in li_006_gates:
            fail(f"UPS-LI-006 evidence row missing lithium gate {gate}")

    print("Workbook verification passed")
    print(f"Standards rows: {standard_count}")
    print(f"Inspection rows: {inspection_count}")
    print(f"Internal FAT rows: {internal_count}")
    print(f"Test equipment rows: {len(equipment_ids)}")
    print("No Excel Table XML found")
    print("Formula-driven spot rows: " + ", ".join(SPOT_ROWS))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except AssertionError as exc:
        print(f"Verification failed: {exc}", file=sys.stderr)
        raise SystemExit(1)
