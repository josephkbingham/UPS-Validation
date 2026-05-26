---
name: ups-validation-matrix
description: "Use when: updating the UPS lithium validation markdown, workbook, formula-driven Excel matrix, inspection checklist, or validation helper scripts for MIL-DTL-24765B, MIL-STD-1399-300-1, NAVSEA lithium safety, or internal FAT rows."
---

# UPS Validation Matrix Workflow

Use this workflow for interactive updates to the UPS lithium validation workbook and markdown.

## Source Files

- `validation_matrix_data.py` is the structured source for inputs, rows, formulas, source documents, inspection items, handoff sheet notes, and open items.
- `build_matrix.py` regenerates `UPS_Lithium_Validation_Test_Matrix_fixed.xlsx` and refreshes the generated sync section in `UPS_Lithium_Validation_Test_List.md`.
- `verify_matrix.py` validates workbook structure and formatting promises after generation.
- `UPS_Lithium_Validation_Test_List.md` remains the human-readable planning document; the generated sync block must match the current workbook build.

## Repository Constraints

- Do not use openpyxl `Table` objects. Prior versions of this workbook were repaired by Excel/OneDrive after table XML was added.
- Use normal worksheet ranges with `auto_filter.ref`, frozen panes, banded row fills, data validations, and conditional formatting.
- Keep formulas tied to `Configuration Inputs` defined names, for example `=V_nominal*1.20`.
- Source hyperlinks should point to local files in this folder, especially `MIL-DTL-24765B.pdf`, `MIL-STD-1399-SECT-300_PART-1.pdf`, and `NAVSEA S9310-AQ-SAF-010.PDF`.

## Update Steps

1. Edit `validation_matrix_data.py` for input parameters, procedures, criteria, source links, row metadata, or inspection checklist items.
2. Run `python build_matrix.py` from the workspace root.
3. Run `python verify_matrix.py`.
4. Spot-check formulas for these rows when relevant: `UPS-24765-007`, `UPS-24765-015`, `UPS-24765-025`, `UPS-1399-003`, and `UPS-LI-006`.
5. Keep external-standard deferrals explicit: when numeric limits are only in a referenced report/curve, cite that report and do not invent numbers.

## Expected Workbook Features

- Sheets: `README`, `Configuration Inputs`, `Test Matrix`, `Inspection Checklist`, `Threshold Calculations`, `Evidence and Results`, `Source Traceability`, `Source Documents`, `Open Items`.
- Result dropdowns: `PASS`, `FAIL`, `N/A`, `DEFERRED`.
- Formatting: dark-blue headers, frozen top row and first two columns on matrix/checklist sheets, banded rows, section banners, result conditional formatting, landscape print setup, repeated header rows, and page-number footer.
- Counts should remain near the current targets: about 70 standards-derived rows, at least 55 inspection sub-rows, and 25 internal FAT rows.
