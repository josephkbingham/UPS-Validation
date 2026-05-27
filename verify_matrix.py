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

from validation_matrix_data import (
    CRITICAL_COMPONENT_TEMPLATES,
    EXTERNAL_LIMIT_REFERENCES,
    INPUT_PARAMETERS,
    INSPECTION_ITEMS,
    INTERNAL_ROWS,
    PREREQUISITE_GATES,
    SNMP_OIDS,
    SNMP_TEST_ROWS,
    STANDARD_ROWS,
    TEST_EQUIPMENT_ITEMS,
    UL_ROWS,
)

ROOT = Path(__file__).resolve().parent
WORKBOOK_PATH = ROOT / "UPS_Lithium_Validation_Test_Matrix_fixed.xlsx"
MARKDOWN_PATH = ROOT / "UPS_Lithium_Validation_Test_List.md"
EXPECTED_SHEETS = [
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
]
SPOT_ROWS = ["UPS-24765-007", "UPS-24765-015", "UPS-24765-025", "UPS-1399-003", "UPS-1399-015", "UPS-LI-006"]
ESSENTIAL_NAMES = [
    "V_nominal",
    "F_nominal",
    "output_power_w",
    "V_worst_high",
    "V_worst_low",
    "V_transient_high",
    "F_worst_high",
    "spike_peak_v",
    "inrush_input_power_kw",
    "inrush_limit_ratio",
    "inrush_curve_source",
    "transient_deviation_v_limit",
    "governing_leakage_limit_ma",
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
    "cog_reference_origin",
]
PRODUCT_SPECIFIC_BLANK_INPUTS = [
    "creepage_required_mm",
    "clearance_required_mm",
    "battery_low_voltage_threshold_v",
    "charge_voltage_max_v",
    "capacity_published_ah",
    "adc_lsb_tolerance",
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
    "cog_reference_origin",
    "battery_safety_data_package_id",
    "cell_identity",
    "cell_chemistry",
    "cell_capacity_ah",
    "pack_configuration",
    "bms_identity",
    "bms_firmware_version",
    "charger_profile_id",
]
EXPECTED_TRACKED_ROWS = len(STANDARD_ROWS) + len(INTERNAL_ROWS) + len(UL_ROWS) + len(INSPECTION_ITEMS) + len(SNMP_TEST_ROWS) + len(SNMP_OIDS)
EXPECTED_SNMP_SUMMARY = "79 inventory rows: 75 UPS-MIB object rows across 9 object groups plus 4 trap notification rows"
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
SOURCE_DOCUMENT_HEADERS = [
    "Source File",
    "Source Revision",
    "Source Date",
    "Role",
    "Extraction Anchor",
    "Local Source Note",
    "Exists",
]
EVIDENCE_HEADERS = [
    "ID",
    "Row Family",
    "Parent / Section",
    "Item",
    "Measurement / Evidence",
    "Primary Measured Quantity",
    "Measured Value",
    "Unit",
    "Lower Limit",
    "Upper Limit",
    "Limit Source",
    "Calculated Margin",
    "Measurement Uncertainty",
    "Instrument ID",
    "Calibration Status",
    "Sample Rate / Integration Window",
    "Operating Mode",
    "Subsystem Under Stress",
    "Setup Lock Fields",
    "Prerequisite Gate ID",
    "Result",
    "Evidence File",
    "Inspector",
    "Date",
    "Notes",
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
        if isinstance(value, str) and value.strip():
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
    gates = wb["Prerequisite Gates"]
    critical_components = wb["Critical Components"]
    external_limits = wb["External Limit References"]
    thresholds = wb["Threshold Calculations"]
    snmp = wb["SNMP Testing"]
    ul_tests = wb["UL Tests"]
    evidence = wb["Evidence and Results"]
    traceability = wb["Source Traceability"]
    source_documents = wb["Source Documents"]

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

    gate_ids = row_by_id(gates, 1)
    if len(gate_ids) != len(PREREQUISITE_GATES):
        fail(f"Expected {len(PREREQUISITE_GATES)} prerequisite gates, found {len(gate_ids)}")
    if not has_data_validation(gates, "H"):
        fail("Prerequisite Gates status dropdown validation missing")

    component_ids = row_by_id(critical_components, 1)
    if len(component_ids) != len(CRITICAL_COMPONENT_TEMPLATES):
        fail(f"Expected {len(CRITICAL_COMPONENT_TEMPLATES)} critical component template rows, found {len(component_ids)}")
    external_ref_ids = row_by_id(external_limits, 1)
    if len(external_ref_ids) != len(EXTERNAL_LIMIT_REFERENCES):
        fail(f"Expected {len(EXTERNAL_LIMIT_REFERENCES)} external limit reference rows, found {len(external_ref_ids)}")
    if not has_data_validation(external_limits, "F"):
        fail("External Limit References digitized-status dropdown validation missing")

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

    ups_1399_015 = (matrix.cell(row=matrix_ids["UPS-1399-015"], column=7).value or "") + (matrix.cell(row=matrix_ids["UPS-1399-015"], column=8).value or "")
    if "inrush_limit_ratio" not in ups_1399_015 or "ship_power_type" not in ups_1399_015:
        fail("UPS-1399-015 does not reference ship_power_type-driven inrush_limit_ratio")

    load_formula_found = False
    inrush_formula_found = False
    for row_idx in range(2, thresholds.max_row + 1):
        formula = thresholds.cell(row=row_idx, column=2).value
        if isinstance(formula, str) and "output_power_w" in formula:
            load_formula_found = True
        if isinstance(formula, str) and "inrush_limit_ratio" in formula:
            inrush_formula_found = True
        if load_formula_found and inrush_formula_found:
            break
    if not load_formula_found:
        fail("Threshold Calculations has no output_power_w-dependent load formulas")
    if not inrush_formula_found:
        fail("Threshold Calculations has no inrush_limit_ratio formula")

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

    source_document_headers = [source_documents.cell(row=1, column=idx).value for idx in range(1, len(SOURCE_DOCUMENT_HEADERS) + 1)]
    if source_document_headers != SOURCE_DOCUMENT_HEADERS:
        fail(f"Source Documents headers mismatch. Found {source_document_headers}")

    evidence_headers = [evidence.cell(row=1, column=idx).value for idx in range(1, len(EVIDENCE_HEADERS) + 1)]
    if evidence_headers != EVIDENCE_HEADERS:
        fail(f"Evidence and Results headers mismatch. Found {evidence_headers}")
    evidence_ids = row_by_id(evidence, 1)
    traceability_ids = row_by_id(traceability, 1)
    if len(evidence_ids) != EXPECTED_TRACKED_ROWS:
        fail(f"Expected {EXPECTED_TRACKED_ROWS} Evidence and Results rows, found {len(evidence_ids)}")
    if len(traceability_ids) != EXPECTED_TRACKED_ROWS:
        fail(f"Expected {EXPECTED_TRACKED_ROWS} Source Traceability rows, found {len(traceability_ids)}")
    if len(evidence_ids) != len(set(evidence_ids)):
        fail("Duplicate IDs found in Evidence and Results")
    if set(evidence_ids) != set(traceability_ids):
        fail("Evidence and Results IDs do not match Source Traceability IDs")
    if not has_data_validation(evidence, "O"):
        fail("Evidence and Results calibration-status dropdown validation missing")
    if not has_data_validation(evidence, "U"):
        fail("Evidence and Results result dropdown validation missing")

    snmp_test_ids: List[str] = []
    snmp_oid_addresses: List[str] = []
    for row_idx in range(2, snmp.max_row + 1):
        cell_b = snmp.cell(row=row_idx, column=2).value
        cell_d = snmp.cell(row=row_idx, column=4).value
        if isinstance(cell_b, str) and cell_b.startswith("SNMP-"):
            snmp_test_ids.append(cell_b)
        if isinstance(cell_b, str) and cell_b.startswith("OID-") and isinstance(cell_d, str):
            snmp_oid_addresses.append(cell_d)
    if len(snmp_test_ids) != len(SNMP_TEST_ROWS):
        fail(f"Expected {len(SNMP_TEST_ROWS)} SNMP test rows, found {len(snmp_test_ids)}")
    if len(snmp_oid_addresses) != len(SNMP_OIDS):
        fail(f"Expected {len(SNMP_OIDS)} SNMP OID rows, found {len(snmp_oid_addresses)}")
    snmp_text_cells = [
        str(snmp.cell(row=row_idx, column=col_idx).value)
        for row_idx in range(1, min(snmp.max_row, 10) + 1)
        for col_idx in range(1, min(snmp.max_column, 14) + 1)
        if snmp.cell(row=row_idx, column=col_idx).value is not None
    ]
    if not any(EXPECTED_SNMP_SUMMARY in value for value in snmp_text_cells):
        fail(f"SNMP Testing tab missing summary phrase: {EXPECTED_SNMP_SUMMARY}")
    if any("78 objects" in value for value in snmp_text_cells):
        fail("SNMP Testing tab still contains stale '78 objects' wording")
    for required_oid in (
        "1.3.6.1.2.1.33.1.1.1",
        "1.3.6.1.2.1.33.1.2.1",
        "1.3.6.1.2.1.33.1.6.3.2",
        "1.3.6.1.2.1.33.1.8.5",
        "1.3.6.1.2.1.33.2.0.1",
        "1.3.6.1.2.1.33.2.0.2",
        "1.3.6.1.2.1.33.2.0.3",
        "1.3.6.1.2.1.33.2.0.4",
    ):
        if required_oid not in snmp_oid_addresses:
            fail(f"SNMP Testing tab missing OID address {required_oid}")
    if not snmp.auto_filter.ref:
        fail("SNMP Testing tab missing autofilter")
    if not has_conditional_formatting(snmp):
        fail("SNMP Testing tab missing conditional formatting on result column")
    if "SNMP Testing" not in [sheet.sheet for sheet in __import__("validation_matrix_data").HANDOFF_SHEETS]:
        fail("HANDOFF_SHEETS missing SNMP Testing entry")

    ul_test_ids: List[str] = []
    for row_idx in range(2, ul_tests.max_row + 1):
        value = ul_tests.cell(row=row_idx, column=2).value
        if isinstance(value, str) and (value.startswith("T-") or value.startswith("U-")):
            ul_test_ids.append(value)
    if len(ul_test_ids) != len(UL_ROWS):
        fail(f"Expected {len(UL_ROWS)} UL test rows, found {len(ul_test_ids)}")
    if ul_tests.freeze_panes != "C2":
        fail(f"UL Tests freeze panes should be C2, found {ul_tests.freeze_panes}")
    if not ul_tests.auto_filter.ref:
        fail("Expected autofilter ref on UL Tests")
    if not has_data_validation(ul_tests, "J"):
        fail("UL Tests result dropdown validation missing")
    if not has_conditional_formatting(ul_tests):
        fail("Conditional formatting missing on UL Tests")
    ul_missing: List[str] = []
    for row_idx in range(2, ul_tests.max_row + 1):
        test_id = ul_tests.cell(row=row_idx, column=2).value
        if not (isinstance(test_id, str) and (test_id.startswith("T-") or test_id.startswith("U-"))):
            continue
        for col_idx, label in [(7, "procedure"), (8, "criteria"), (9, "evidence")]:
            value = ul_tests.cell(row=row_idx, column=col_idx).value
            if not (isinstance(value, str) and value.strip()):
                ul_missing.append(f"{test_id} missing {label}")
    if ul_missing:
        fail("UL Tests missing technician content: " + "; ".join(ul_missing[:10]))

    snmp_internal_ids = {test_id for test_id in matrix_ids if test_id.startswith("UPS-INT") and test_id in {"UPS-INT-014", "UPS-INT-026", "UPS-INT-027", "UPS-INT-028", "UPS-INT-029", "UPS-INT-030", "UPS-INT-031", "UPS-INT-032"}}
    if snmp_internal_ids:
        fail(f"SNMP test rows still on Test Matrix instead of SNMP Testing tab: {sorted(snmp_internal_ids)}")

    config_inputs = wb["Configuration Inputs"]
    type_header = config_inputs.cell(row=4, column=1).value
    if type_header != "Type":
        fail(f"Configuration Inputs missing Type column (found '{type_header}' in A4)")
    input_count = 0
    calc_count = 0
    config_values: Dict[str, object] = {}
    for row_idx in range(5, config_inputs.max_row + 1):
        type_value = config_inputs.cell(row=row_idx, column=1).value
        key_value = config_inputs.cell(row=row_idx, column=3).value
        if isinstance(key_value, str) and key_value:
            config_values[key_value] = config_inputs.cell(row=row_idx, column=5).value
        if type_value == "Input":
            input_count += 1
        elif type_value == "Calculation":
            calc_count += 1
    if input_count == 0 or calc_count == 0:
        fail(f"Configuration Inputs Type column not populated: inputs={input_count}, calculations={calc_count}")
    for key in PRODUCT_SPECIFIC_BLANK_INPUTS:
        if key not in config_values:
            fail(f"Configuration Inputs missing product-specific template input: {key}")
        if config_values[key] not in (None, ""):
            fail(f"Product-specific template input should remain blank until approved data exists: {key}={config_values[key]!r}")

    workbook_text_hit = False
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and "78 objects" in cell.value:
                    workbook_text_hit = True
                    break
            if workbook_text_hit:
                break
        if workbook_text_hit:
            break
    if workbook_text_hit:
        fail("Generated workbook still contains stale '78 objects' wording")
    if MARKDOWN_PATH.exists():
        markdown_text = MARKDOWN_PATH.read_text(encoding="utf-8")
        if "78 objects" in markdown_text:
            fail("Generated markdown still contains stale '78 objects' wording")
        if EXPECTED_SNMP_SUMMARY not in markdown_text:
            fail(f"Generated markdown missing SNMP summary phrase: {EXPECTED_SNMP_SUMMARY}")

    print("Workbook verification passed")
    print(f"Standards rows: {standard_count}")
    print(f"UL test rows: {len(ul_test_ids)}")
    print(f"Inspection rows: {inspection_count}")
    print(f"Internal FAT rows (non-SNMP): {internal_count}")
    print(f"SNMP test rows: {len(snmp_test_ids)}")
    print(f"SNMP OID inventory rows: {len(snmp_oid_addresses)}")
    print(f"Evidence/traceability rows: {len(evidence_ids)}")
    print(f"Prerequisite gates: {len(gate_ids)}")
    print(f"Critical component template rows: {len(component_ids)}")
    print(f"External limit reference rows: {len(external_ref_ids)}")
    print(f"Configuration Inputs: {input_count} inputs, {calc_count} calculations")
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
