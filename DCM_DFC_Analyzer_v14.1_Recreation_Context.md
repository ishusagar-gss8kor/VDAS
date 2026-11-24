# ETAS DCM DFC Analyzer — Recreation Context / Technical Specification
**Baseline:** v14.1 Fixed  
**Purpose:** This document is a self-contained product, functional, and implementation brief that can be supplied to another GPT or developer to recreate the analyzer. It is based on inspection of the v14.1 Fixed source package and the recorded design requirements. Where historical intent and current implementation differ, the difference is called out explicitly.

---

## 1. Product overview

Build a Windows-friendly Python application that reads ETAS/DAMOS calibration files (`.DCM`) and automatically extracts diagnostic fault-code (DFC/DEM event) information, associated configuration calibrations, diagnostic inhibition (DINH) data, and DCM metadata.

The application has two operating modes:

1. **Single-DCM analysis:** Generate the standard DCM information, DFC overview, DFC configuration, and DINH assessment outputs.
2. **Two-DCM comparison:** Compare DSM-related calibration blocks between a reference DCM and a second DCM. Generate comparison outputs only; do not mix the standard single-file report into comparison mode.

The tool is intended to reduce manual DCM inspection, make DFC configuration easier to review, identify missing P-Codes, and show diagnostic calibration changes between software versions.

**Input:** ETAS DCM text file (`.dcm`; case-insensitive extension).  
**Outputs:** HTML report and Excel workbook.  
**Default output folder:** `Output` beside the first/input DCM.  
**Technology in v14.1:** Python, Tkinter GUI, `openpyxl` for Excel, standard-library regular expressions/HTML generation. No external database or network service is required.

## 2. Baseline and version history

Use v14.1 Fixed as the baseline rather than recreating an older version.

- Earlier iterations established DCM parsing, DFC/PCode extraction, metadata, DFC-linked calibration extraction, Excel/HTML reporting, and the Tkinter interface.
- v12 introduced/defaulted the `Output` directory beside the input DCM.
- v13 introduced optional second-DCM comparison.
- v14 focused the comparison on DSM-related labels and added support for scalar, array, curve, and map-like calibration blocks; it generated comparison-only outputs when a second DCM is selected.
- v14.1 Fixed corrected an invalid nested-quote f-string in the command-line comparison summary and changed the Windows launcher to invoke `py -3 DCM_DFC_Analyzer.py`, then pause on exit so errors remain visible. The two Python entry points were syntax-compiled after the fix.
- v14.1 is a launch/syntax fix, not a new analysis feature release.

**Important source discrepancy:** The module docstring near the top of the v14.1 Python file contains stale statements such as “No DCM comparison functionality” and describes only three report sheets. The actual implementation includes comparison mode and the DINH Assessment sheet/view. Follow the implemented functions and the requirements in this document, not those stale docstring statements.

## 3. Core requirements and non-negotiable conventions

### 3.1 Case-insensitive matching

All relevant prefixes and calibration-label matching must be case-insensitive. This applies at minimum to:

- `DFC_`
- `FID_`
- `DSQ_` (the correct requested prefix; there is no `DFQ` prefix requirement)
- `DINH_`
- `DFES_DTCO`
- `DFES_FaultTyp`
- `DFC_CtlMsk`
- `DFC_DisblMsk`
- `DFES_Cls`
- DSM/DSMA/DSMAD/SMAD/IUMPR-related names

Preserve the original spelling/case of the calibration label for display, but normalize keys to uppercase for matching and comparison.

### 3.2 DFC naming

The source DCM often stores a DFC suffix in calibration names, while reports should display the full identifier with `DFC_` prefix. Do not accidentally double-prefix a value that already includes `DFC_`.

### 3.3 PCode representation

PCode is a three-byte (six-hex-digit) value formed from:
- DTCO as a 16-bit unsigned integer, four hexadecimal digits.
- Fault type / FTB as an 8-bit unsigned integer, two hexadecimal digits.

Formula: `PCode = DTCO(16-bit) concatenated with FaultType(8-bit)`. Display as `0x` followed by six uppercase hexadecimal digits. Example format: `0x123456`.

Do not display PCode in decimal. Validate ranges before formatting:
- DTCO: 0 to 65535.
- Fault type: 0 to 255.
If either value is missing or invalid, the implementation currently leaves the formatted PCode blank. The HTML summary also counts PCode values equal to `0x000000` as missing. Keep that behavior unless explicitly redesigned; consider reporting invalid/missing source values separately in a future improvement.

### 3.4 Output behavior

- Single DCM selected and no comparison DCM: standard analysis only.
- First DCM plus optional second DCM: comparison-only mode.
- Default output directory is `<first DCM parent>/Output`.
- Create the directory automatically if it does not exist.
- Allow the user to override the output directory in GUI and CLI.
- Use input filenames in generated report names to distinguish runs.
- Never overwrite the input DCM.

## 4. Single-DCM analysis — detailed functional specification

### 4.1 DCM file reading and block extraction

Read the file as bytes and decode robustly. The current implementation tries:
1. ISO-8859-1
2. CP1252
3. UTF-8
and falls back to ISO-8859-1 with replacement characters.

The primary standard-analysis parser currently extracts `FESTWERT` blocks using a line-oriented state machine:
- A block starts at a line matching `FESTWERT <calibration-name>`.
- Capture lines until a line containing only `END` (allow surrounding whitespace; case-insensitive).
- Store each block keyed by calibration name.
- If a new block starts before an earlier block is closed, safely flush the earlier block.
- Preserve the block body for field extraction.

For each `FESTWERT`, extract:
- `LANGNAME "..."` → long name/description.
- `WERT <value>` → scalar value.
- `TEXT "..."` → text.
- `EINHEIT_W "..."` → unit.
- `FUNKTION <token>` → function.
String unescaping should handle escaped quotes and escaped backslashes.

Parse numeric values as integer where mathematically integral, otherwise float; preserve nonnumeric text.

**Recreation warning:** The standard parser's primary block extractor is for `FESTWERT` only. Do not assume it extracts all possible DCM block types for the single-file report. The broader block parser is used in comparison mode.

### 4.2 DCM Information report

Extract metadata from DCM header/comment lines. Current implementation recognizes:
- `Dataset:`
- `Version:` → report label **Software Version**
- `ECU:`
- `CPU type:`
- `Created by`
- `Creation date:`

Also report:
- Input filename
- File size in MB (rounded to two decimals)

Dataset normalization:
- Normalize `/` to `\`.
- If Dataset is a path/hierarchy, show only the final/leaf dataset component to avoid duplicated path-like display.

Analysis statistics:
- Total DFCs
- Total DFC-linked parameters
- Unique DFC-linked parameters
- FESTWERT blocks scanned
- Analysis timestamp

The HTML DCM Information view additionally presents summary cards:
- Total DFCs
- DFC-linked parameters
- FESTWERT blocks scanned
- Unique DTCO
- Unique P-Codes
- Missing P-Codes

Unique DTCO count is based on unique non-empty DTCO hex values, excluding `0x0000`. Unique P-Code count is based on unique non-empty PCode strings. Missing P-Codes count is the number of DFC rows with PCode `0x000000`.

Do not add a Project field. Avoid displaying the same dataset hierarchy/path twice.

### 4.3 DFC discovery and DFC Overview

Discover DFCs by finding calibration labels matching these patterns, case-insensitively:

- `DFES_DTCO.DFC_<DFC suffix>_C`
- `DFES_FaultTyp.DFC_<DFC suffix>_C`

The suffix after `DFC_` and before `_C` identifies the DFC. Merge DTCO and FaultType records by normalized DFC suffix so one DFC becomes one report row even if its two source calibrations are separate.

For each DFC:
- DFC identifier
- Description, sourced from `LANGNAME` on the matching calibration (first available non-empty long name)
- DTCO, formatted as `0x` plus four uppercase hex digits
- FTB/Fault Type, formatted as `0x` plus two uppercase hex digits
- 3-byte PCode, formatted as `0x` plus six uppercase hex digits

Sort rows by DFC identifier, case-insensitively.

Required report column labels:
- `DFC`
- `Description`
- `DTCO (DFES_DTCO.DFC_xxx_C)`
- `FTB (DFES_FaultTyp.DFC_xxx_C)`
- `3-Byte PCode`

The HTML interface and Excel sheet should show full DFC identifiers with the `DFC_` prefix. The GUI overview also shows the full DFC identifier. Do not include a Status column.

### 4.4 DFC Configuration — detailed configuration summary

For every discovered DFC, extract the following corresponding `FESTWERT` calibrations, matching names case-insensitively:

- `DFC_CtlMsk.DFC_<suffix>_C` → Control Mask
- `DFC_DisblMsk.DFC_<suffix>_C` → Disable Mask
- `DFES_Cls.DFC_<suffix>_C` → DFC Class / fault class mask

Use the calibration `WERT` as the displayed value. The current implementation displays these values as physical/numeric text, not hex.

Static priority and tester visibility class:
- Find the `FESTWERTEBLOCK DFES_xClsPrio_CA`.
- Extract its `TEXT` array entries in their original order.
- Treat the numeric `DFES_Cls.DFC_xxx_C` value as a zero-based index into that array.
- Display the corresponding text as `Static Priority and Tester Visibility Class`.
- If the class value is missing/out of range or the mapping block is absent, display blank rather than inventing a mapping.

The current summary contains one row per DFC and the columns:
1. DFC
2. Control Mask (`DFC_CtlMsk.DFC_xxx_C`)
3. Disable Mask (`DFC_DisblMsk.DFC_xxx_C`)
4. Fault Class Mask (`DFES_Cls.DFC_xxx_C`)
5. Static Priority and Tester Visibility Class

### 4.5 DFC Configuration — dynamic DFC-linked calibration inventory

In addition to the summary above, dynamically discover all `FESTWERT` parameter names containing a DFC token that matches a known DFC. Matching should be case-insensitive and should support dot-qualified parameter names such as `<prefix>.DFC_<suffix>_C`.

For each matched parameter, capture:
- DFC (display as `DFC_<suffix>`)
- Full calibration parameter name
- Group/prefix (portion before the matched DFC token, with trailing `.` and `_` removed)
- `LANGNAME`
- `WERT`
- `EINHEIT_W`
- `FUNKTION`
- `TEXT`

Sort by DFC and parameter name, case-insensitively.

This dynamic inventory is used for counts and the HTML DFC Configuration table. The Excel workbook's `DFC Configuration` sheet is the compact five-column summary described in section 4.4. Do not silently conflate the dynamic inventory with the compact summary; retain both data structures.

### 4.6 DINH Assessment

Extract text arrays from:
- `FESTWERTEBLOCK DINH_FId.DFC_<suffix>_CA ... END`
- `FESTWERTEBLOCK DINH_Lim.DFC_<suffix>_CA ... END`

The block names and DFC identifiers are case-insensitive. Extract quoted strings from `TEXT` records in order. For every discovered DFC, create exactly one DINH row, even if it has no FID/limit entries.

Pair FID and limit entries positionally:
- First FID with first limit
- Second FID with second limit
- Continue in source order
- If one list is longer, retain the unmatched value with the other side blank; do not shift pairings.

Display each pair on a separate visible line in a single column/cell:
`<FID>  |  <Inhibit limit condition>`

Required columns:
- `DFC`
- `Inhibitable FID / Inhibit Limit Condition`
- `FID Count`

FID Count is the number of non-empty FID entries (not the number of non-empty pairs). The Excel cell must wrap text and row height should be increased sufficiently to make multiple pairs readable. The HTML cell must preserve line breaks (`white-space: pre-line` or equivalent).

## 5. Two-DCM comparison — detailed specification

### 5.1 Mode behavior

The GUI provides:
- Input DCM (DCM 1)
- Additional DCM (optional; DCM 2)
- Output folder

If DCM 2 is supplied, compare DCM 1 and DCM 2 and generate only comparison outputs. Do not also generate the single-DCM analysis workbook/report in that run.

CLI equivalent:
`python DCM_DFC_Analyzer.py <input.dcm> --compare <second.dcm> [--outdir <folder>]`

### 5.2 Supported calibration block types

The comparison parser reads supported block types:
- `FESTWERT`
- `FESTWERTEBLOCK`
- `FESTKENNLINIE`
- `FESTKENNFELD`
- `KENNLINIE`
- `KENNFELD`
- `STUETZSTELLENVERTEILUNG`
- `GRUPPENKENNLINIE`
- `GRUPPENKENNFELD`

A block begins with a supported block keyword followed by a calibration name. Capture through its terminating `END` line. Preserve original calibration label and block type/body.

### 5.3 DSM-related label filtering

Comparison is restricted by a case-insensitive regular expression. In v14.1 the effective scope pattern is:

`DFC_|FID_|DINH_|DSMAppl_|DSMAD|Dsmad|SMAD|DIUMPR|IUMPR|INHIB|DFES_(DTCO|FaultTyp|Cls)`

The current implementation therefore includes labels whose names contain these patterns, even if a broad substring such as `IUMPR` matches more than a narrowly defined DSM naming convention. A future recreation may improve this scope only if it preserves the user's intent and documents any changes. Do not broaden comparison to all unrelated calibrations.

The correct prefix discussed by the user is `DSQ`, not `DFQ`; if DSQ labels are part of the agreed DSM scope, explicitly include case-insensitive `DSQ_` in the comparison regex in the recreated implementation. The v14.1 source regex shown above does not currently include `DSQ_`, so this is a known gap to resolve rather than a feature to falsely claim as implemented.

### 5.4 Canonical comparison payload

For each selected block, compare data records only and intentionally ignore descriptive/metadata records. v14.1 retains lines beginning with:
- `WERT`
- `ST/X`
- `ST/Y`
- `TEXT`
- `WERTELIST`
- `ST/X_LIST`
- `ST/Y_LIST`

Matching is case-insensitive. Normalize internal whitespace by collapsing consecutive whitespace and trimming line ends. Preserve record order. Exclude the block header and `END`.

Rationale:
- Avoid false differences caused only by description, unit, formatting metadata, or other non-data fields.
- Compare scalar values and array/curve/map data, including axes.
- Retain TEXT values because DINH FID/limit arrays and other textual calibration arrays are meaningful calibration content.

### 5.5 Label matching and change classification

Normalize calibration labels to uppercase for matching between DCMs. Preserve one original label for display (prefer DCM 1 spelling if present; otherwise DCM 2 spelling).

For the union of selected labels:
- Present in both, canonical payload identical → `No change`
- Present in both, payload differs and number of data points differs → `Value/content and size changed; <old count> → <new count> data points`
- Present in both, payload differs but data-point count is equal → `Value/content changed`
- Present in DCM 1 only → `Removed from DCM 2`
- Present in DCM 2 only → `Added in DCM 2`

Data-point count algorithm in v14.1:
- Split each canonical data line into record keyword and remaining data.
- If the remaining data contains quoted strings, count the quoted string entries.
- Otherwise count whitespace-separated tokens.
- Sum across canonical data lines.

Comparison columns, in order:
1. `Calibration`
2. `DCM 1 Value`
3. `DCM 2 Value`
4. `Change`

The two value columns contain the normalized canonical data payload, not the full DCM block.

### 5.6 Comparison HTML

Generate a standalone HTML report with:
- Title/header identifying ETAS DCM DSM Calibration Comparison
- DCM 1 and DCM 2 filenames
- Summary cards:
  - DSM-related labels compared
  - Changed/added/removed
  - Unchanged
- Search field that filters by label or displayed value
- Change filter: All changes / Changed-added-removed / No change
- Scrollable, sticky-header result table
- Clear distinction between unchanged and changed rows
- Escaped HTML content to prevent malformed output from calibration strings

### 5.7 Comparison Excel

Generate an Excel workbook with one sheet named `DSM Comparison`:
- Title row
- DCM 1 and DCM 2 filenames
- Table header at row 3
- Data begins row 4
- Columns as specified above
- Wrap text and top-align cells
- Freeze panes at `A4`
- Excel table styling and useful column widths

## 6. Output files and naming

Single-file mode:
- `<input_stem>_DFC_Analysis.xlsx`
- `<input_stem>_DFC_Analysis.html`

Comparison mode:
- `<dcm1_stem>_vs_<dcm2_stem>_Calibration_Comparison.xlsx`
- `<dcm1_stem>_vs_<dcm2_stem>_Calibration_Comparison.html`

Place both in the selected output directory, defaulting to `Output` beside DCM 1.

## 7. User interface requirements

### 7.1 Windows desktop GUI

Use Tkinter/ttk. Main window title: `ETAS DCM – DFC Analyzer`.

Provide:
- Input DCM path field and Browse button
- Additional DCM (optional) path field and Browse button
- Output folder path field and Browse button
- Analyze DCM button
- Open DFC Configuration button
- Open DINH Assessment button
- Exit button

The first time an input DCM is selected, populate output folder with `<input parent>/Output` if the user has not already selected an output folder.

Single-file mode:
- Main GUI has DCM Information and DFC Overview tabs.
- DFC Configuration opens in a separate window.
- DINH Assessment opens in a separate window.
- Configuration and DINH windows include a text filter/search field.
- Overview/configuration/DINH tables should have vertical and horizontal scrollbars.
- Display readable headings and useful column widths.
- Show a completion dialog with report paths and record counts.
- Catch exceptions and show an error dialog rather than silently closing.

Comparison mode:
- Do not run the standard analysis.
- Generate the comparison workbook and HTML report.
- Show a completion dialog with total labels, unchanged, changed, added, removed counts, and report paths.

### 7.2 HTML report

The single-DCM HTML report is a standalone, browser-openable dashboard:
- Left navigation sidebar with DCM Information, DFC Overview, DFC Configuration, DINH Assessment.
- DCM Information page with summary cards and metadata.
- DFC Overview table with search.
- DFC Configuration table with search.
- DINH Assessment table with search and multiline FID/limit cell.
- Sticky table headers, scrollable table containers, responsive layout, clear typography and consistent professional styling.
- No external web resources required.

## 8. Command-line interface

Support:
- GUI launch when no positional input is supplied.
- Single analysis:
  `python DCM_DFC_Analyzer.py <input.dcm> [--outdir <folder>]`
- Comparison:
  `python DCM_DFC_Analyzer.py <input.dcm> --compare <second.dcm> [--outdir <folder>]`

Validate that the input exists and that the comparison DCM exists when specified. Create output directory automatically. Print generated paths and useful counts. Keep command-line exceptions visible.

Windows launcher (`Run_DCM_DFC_Analyzer.cmd`) should:
- Change working directory to its own directory.
- Invoke `py -3 DCM_DFC_Analyzer.py`.
- Pause after execution so command-line errors remain visible.
- Avoid assuming the script's current working directory is the user's DCM folder.

## 9. Dependencies and deployment

Expected Python dependencies:
- Python 3 (Windows Python Launcher `py -3` is used by the launcher).
- `openpyxl` for `.xlsx` generation.
- Tkinter/ttk for GUI (usually included with standard Windows Python installations).

The standard library provides:
- `argparse`, `html`, `re`, `sys`, `pathlib`, `datetime`, and Tkinter file dialogs/message boxes/ttk.

Provide a clear README with:
- Python requirement
- Dependency installation command, e.g. `py -m pip install openpyxl`
- How to launch GUI
- CLI examples
- Single-DCM vs comparison mode behavior
- Output folder and generated filenames
- Troubleshooting steps for missing Python/Tkinter/openpyxl

Do not claim that syntax compilation proves the tool has been tested against every ETAS DCM dialect. Validate with representative real DCM files.

## 10. Quality, robustness, and test plan

### 10.1 Parser tests

Test at least:
- UTF-8, ISO-8859-1 and CP1252 files.
- Mixed-case calibration prefixes.
- DFC with DTCO and FTB present.
- DFC with one source calibration missing.
- Numeric values as integer, float-like integer, nonnumeric text, negative and out-of-range.
- Duplicate DFC suffixes represented in multiple blocks.
- Escaped quotes/backslashes in LANGNAME/TEXT.
- Missing `END` and malformed blocks.
- DINH FID and limit arrays of equal and unequal lengths.
- Empty DINH arrays.
- Calibration labels with mixed-case `DFC_`, `FID_`, `DSQ_`, `DINH_` etc.

### 10.2 Report tests

Check:
- Exactly one DFC overview row per normalized DFC.
- PCode is six hex digits plus `0x`, never decimal.
- No Status column.
- Metadata has Software Version, not Project.
- Dataset leaf name is shown once.
- Unique DTCO, unique P-Codes, missing P-Codes counts are correct.
- Configuration values are displayed in physical/numeric form.
- Priority mapping uses the correct zero-based class index.
- DINH report has one row per DFC, positionally paired FID/limit values, visible newlines, and correct FID count.
- HTML search filters all relevant columns.
- Excel worksheets and headers are correct, freeze panes and wrap text work.

### 10.3 Comparison tests

Create fixtures for:
- Same file compared with itself → all selected labels `No change`.
- Scalar WERT change with same data-point count.
- Array content change with same size.
- Array size change.
- Curve/map axis and value changes.
- Label added to DCM 2.
- Label removed from DCM 2.
- Case-only label differences → same logical label, not added/removed.
- Changes only in descriptions/units/metadata → `No change`.
- DINH TEXT array changes → detected.
- Out-of-scope unrelated calibration changes → excluded.
- DSQ labels in all case variants → included once the known DSQ scope gap is fixed.

### 10.4 Launch tests

- Launch `.pyw` by double-click.
- Launch `.py` by double-click or command prompt.
- Launch `.cmd` and confirm error remains visible because of `pause`.
- Launch GUI on a machine without `openpyxl`; present an actionable dependency error rather than failing obscurely.
- Test paths with spaces and non-ASCII characters.
- Test read-only input DCM and output directory permission failures.
- Confirm no source DCM is modified.

## 11. Known limitations / items requiring explicit validation

1. **DSQ scope gap:** The user's clarified prefix is `DSQ`, not `DFQ`. v14.1's comparison regex does not include `DSQ_`. A faithful recreation should add case-insensitive `DSQ_` matching.
2. **Broad IUMPR match:** `IUMPR` is a substring and can include labels that may not be strictly DSM-related. Consider tightening only after validating the real naming convention and agreeing the intended scope.
3. **Comparison block grammar:** The parser assumes supported block headers and `END` terminators are line-oriented. Real DCM variants may require additional block types or grammar handling.
4. **Comparison payload grammar:** Only WERT/ST/X/ST/Y/TEXT/WERTELIST/ST/X_LIST/ST/Y_LIST lines are included. If a real calibration type stores values in other record keywords, those must be added with tests.
5. **Standard analysis scope:** Standard DFC/config extraction primarily scans FESTWERT blocks. DINH arrays and class-priority map are read from FESTWERTEBLOCKs by dedicated parsers.
6. **Missing PCode definition:** Current HTML counts literal `0x000000` as missing, but invalid/missing DTCO/FTB currently produce blank PCode. Decide whether the report should count both as missing in a future improvement; do not change silently.
7. **Priority mapping assumption:** DFES_Cls is treated as a zero-based index into `DFES_xClsPrio_CA` TEXT entries. Confirm against the ECU's calibration convention.
8. **FID count:** Count is based on non-empty FID array entries, not pairs or limits.
9. **v14.1 fix validation:** The fixed scripts were syntax-compiled. That alone does not guarantee GUI launch on every target PC; local Python/Tkinter/openpyxl installation still matters.

## 12. Architecture recommendation for a clean recreation

Keep parsing, analysis, reporting, and GUI layers separate:

- `dcm_reader.py`: byte decoding, line/block scanner, common string and numeric helpers.
- `standard_analysis.py`: metadata, DFC discovery, PCode, DFC-linked parameter inventory, configuration summary, DINH assessment.
- `comparison.py`: supported block extraction, scope filtering, canonical payload normalization, data-point counting, comparison classifications.
- `report_excel.py`: standard workbook and comparison workbook.
- `report_html.py`: standard dashboard and comparison report.
- `gui.py`: Tkinter GUI and dialogs; call service functions rather than embedding parser logic.
- `cli.py` / `main.py`: argument parsing and mode dispatch.
- `tests/`: representative DCM fixtures and regression tests.
- `README.md`: installation, usage, limitations.

Use typed internal records or dataclasses where practical. Keep calibration names case-insensitive for identity while preserving original labels for display. Do not let HTML or Excel formatting logic alter parsed source values. Ensure all HTML content is escaped. Use deterministic sorting for stable reports. Add logging or a diagnostic log file for failures.

## 13. Acceptance criteria

A recreated tool is acceptable when:
1. It launches reliably on a supported Windows Python installation.
2. It can analyze a representative ETAS DCM and produce the four standard report views and four Excel sheets.
3. It extracts DFC, DTCO, fault type, 3-byte PCode, metadata, dynamic DFC-linked parameters, compact configuration summary, and DINH FID/limit pairs according to this specification.
4. It handles case variants of agreed prefixes consistently.
5. It generates the expected `Output` folder and correctly named HTML/XLSX files.
6. With a second DCM, it generates comparison-only reports for the agreed DSM scope and correctly classifies changed, unchanged, added, and removed labels, including size changes.
7. It passes the parser, reporting, comparison, and launch tests listed above.
8. It documents known gaps instead of silently assuming unsupported DCM grammar.

---

## 14. Master prompt for another GPT

You are an experienced Python software architect and automotive diagnostics/ETAS DCM analysis specialist. Recreate the **ETAS DCM DFC Analyzer v14.1 Fixed** using the complete specification in this document.

Treat the requirements here as the source of truth. Preserve all existing functionality. Do not simplify away the four standard report views, the dynamic DFC-linked parameter inventory, the compact DFC configuration summary, the DINH assessment, or the optional DSM-focused two-DCM comparison mode.

Before coding:
1. Restate the requirements and architecture.
2. Identify ambiguities and known gaps, especially DSQ comparison-scope inclusion, broad IUMPR matching, DCM block grammar, and missing PCode counting.
3. Propose test fixtures for each parser/report/comparison behavior.

Then implement in small, testable modules. Provide a complete runnable Windows package including `.py` entry point, `.pyw` GUI entry point if needed, `.cmd` launcher, README, requirements file, and tests. Ensure the GUI reports actionable errors. Run syntax checks and unit tests, and provide a ZIP package. Do not claim runtime validation unless actually performed.

Never invent DCM calibration labels or assume every ETAS DCM uses the same grammar. If a feature depends on a naming convention not demonstrated by source or test fixtures, make the matching configurable and state the assumption. Maintain case-insensitive matching for DFC/FID/DSQ and other agreed prefixes. For any requested enhancement, modify the existing architecture without regressing the baseline acceptance criteria.
