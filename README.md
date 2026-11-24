# ETAS DCM DFC Analyzer

## DFC Assessment Studio (Windows Desktop)

Launch `dist/Customer_DCM_Inspector.exe`. This portable, single-file application
bundles Python, Tkinter and Excel support. Python and Excel do not need to be
installed on the destination PC. The original scripts and command launcher are
retained for compatibility.

1. Select the primary DCM and optionally a comparison DCM.
2. Select **Run Assessment**. Both the primary assessment and optional calibration
	comparison remain available in the workspace.
3. Use the tabs for metadata, DFC/PCode overview, configuration, DINH FID/limit
	pairs, all linked scalar parameters, the calibration inventory, review findings and comparison.
4. Select **Export Excel** or **Export HTML** to write reports to the selected
	report folder. By default this is `reports` beside the executable (or beside
	the source script when running Python), never Documents or the temporary
	PyInstaller extraction directory. Comparison runs create three reports per
	format: a complete assessment for DCM 1, a complete assessment for DCM 2, and
	the filtered calibration comparison. Existing files require overwrite confirmation.

**Comparison scope** defaults to **All calibrations**, including non-DSM labels.
Choose **DSM** before running when only diagnostic calibrations are required.
In **Comparison**, the **Calibrations** selector defaults to **Value changes
only**, comparing values of labels present in both files. **Common labels**
includes unchanged shared labels. **Differences only** also includes file-only
labels; **All**, **Unchanged**, **Only in DCM 1** and **Only in DCM 2** are
available. Absence from a partial export is not proof of an addition or deletion.
Numeric formatting and data line wrapping do not count as value changes; text
content and calibration block types/dimensions remain significant.
Comparison Excel/HTML exports follow this selector and Search and include a
scope/coverage summary computed before filtering.
Both individual DCM assessments remain complete regardless of the comparison
filter. Select **All** and clear Search to export the entire comparison.
Assessment files use each DCM's own filename; matching filenames from different
folders receive `_DCM1` and `_DCM2` suffixes to prevent overwrites.

The supplied `icon2.png` is used in the header, window/dialog icons, Windows
taskbar identity and executable icon. It is embedded in the executable, so no
external image file is required for the packaged app. CSV save dialogs also
default to the tool's `reports` folder. Choose a writable tool directory; report
creation errors are shown without falling back to Documents.

Enhancements include background processing, debounced search, sortable columns,
250-record pages, comparison status filters, full selected-record details,
copying a selected record with Ctrl+C, and CSV export of all filtered records
(not just the visible page). DINH details retain all FID/limit pairs without
clipping them to a single table row. Review findings flag missing/invalid code
components, zero PCodes and unpaired DINH entries. These are review hints, not
ECU-specific compliance or safety judgments; zero codes may be intentional.

The **PCode / DTC** field in DFC Overview filters the code column specifically.
Enter `0x013300` or `013300` for an exact 3-byte match, or `P0133` / `0133`
to match every fault type for that DTC. Standard `P`, `C`, `B` and `U` notation
is supported, including a fault-type suffix such as `P013300`. Separate multiple
codes with commas, semicolons or spaces. This filter combines with Search;
**Clear** resets both fields. Invalid codes show a validation message instead
of silently matching unrelated text. CSV exports include all matching rows.

Excel and HTML retain the original four assessment views and add **Calibration
Inventory** with every supported scalar, array, curve, map and axis block.
Files without DFES DTCO/fault-type DFC mapping labels show an explicit assessment
status and their actual calibration inventory, rather than an unexplained empty
assessment. DFCs and PCodes cannot be reconstructed if these labels are not in
the input export. Declared DCM encodings, including EUC-KR, are respected.
All Parameters and
Review Findings can be exported separately through their CSV controls. Reports
are generated locally; no input files are uploaded. Report files can contain
proprietary calibration information and should be handled accordingly.

### Rebuild the Executable

Use a full Windows Python 3.10+ installation with Tkinter and pip. In PowerShell:

```powershell
.\Build_Executable.ps1 -Python 'C:\Path\To\Python310\python.exe'
```

Alternatively omit `-Python` when the standard `py` launcher is installed.
The build uses a local `.venv`, installs pinned dependencies, runs the test suite,
and packages a no-console executable in `dist`. Internet/package-index access is
needed only for the initial build dependencies. Rebuild on the target architecture
when a different Windows architecture is required. This is an unsigned executable;
corporate allowlisting or Windows SmartScreen approval may be required.

Build intermediates (`build`, `__pycache__`, the generated `.spec` file and
`.venv`) are disposable and are not needed to run the executable. The build
script recreates the environment and intermediates when required. Inputs,
existing reports, original launchers, source code and tests are retained.

To run from source with the build environment:

```powershell
.\.venv\Scripts\python.exe Customer_DCM_Inspector.py
.\.venv\Scripts\python.exe -m unittest test_assessment_studio -v
```

## Original Analyzer

Single DCM mode preserves the existing DCM Information, DFC Overview, DFC Configuration and DINH Assessment reports in `Output`.

With two DCMs, the tool generates a DSM-focused comparison report only. It compares supported DCM calibration/data blocks (scalar values, arrays, curves and maps) whose labels relate to DFC, FID, DINH/inhibit, DSM/DSMA/SMAD, DFES, DIUMPR/IUMPR, DTC or OBD. Label matching is case-insensitive.

Comparison columns are Calibration, DCM 1 Value, DCM 2 Value, and Change. Change identifies unchanged content, changed content/size, or labels present only in one file. The HTML report includes search and change filters.
