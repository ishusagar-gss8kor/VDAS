<p align="center">
  <img src="docs/hero.svg" alt="Customer DCM Inspector overview" width="100%">
</p>

<p align="center">
  <img alt="platform" src="https://img.shields.io/badge/platform-Windows-0078d4">
  <img alt="install" src="https://img.shields.io/badge/install-none%20(.exe)-0f8a5f">
  <img alt="input" src="https://img.shields.io/badge/input-.dcm-007c89">
  <img alt="output" src="https://img.shields.io/badge/output-HTML%20%2B%20Excel-b86e00">
</p>

# Customer DCM Inspector

> Open an Customer Calibration file (`.dcm`) and instantly see its DFC fault codes, P-Codes, DFC configuration and DINH inhibition data. Add a second DCM to see what changed between two software versions.

Run the executable from the `dist` folder.

## What you can do

| I want to… | How |
|---|---|
| Review the DFCs in a DCM, with DTCO, FTB and P-Code | Select one DCM and click **Analyze DCM** |
| Check DFC masks, fault class and priority | Click **Open DFC Configuration** after analysis |
| See which FIDs inhibit each DFC | Click **Open DINH Assessment** after analysis |
| Find missing P-Codes | Check the **Missing P-Codes** card on the DCM Information page |
| See what changed between two DCMs | Select a second DCM, then click **Analyze DCM** |

## Quick start

```mermaid
flowchart LR
    A["1. Open<br/>dist/ folder"] --> B["2. Run the<br/>.exe"]
    B --> C["3. Select<br/>Input DCM"]
    C --> D["4. Optional:<br/>second DCM"]
    D --> E["5. Click<br/>Analyze DCM"]
    E --> F["6. Open the<br/>Output folder"]
```

1. Open the `dist` folder and double-click `Customer_DCM_Inspector.exe`.
2. Click **Browse** next to **Input DCM** and select your `.dcm` file.
3. *(Optional)* Select an **Additional DCM** to compare against.
4. *(Optional)* Change the **Output folder**. By default it is an `Output` folder next to your first DCM.
5. Click **Analyze DCM**.
6. When the completion dialog appears, open the HTML or Excel report from the path it shows.

> [!NOTE]
> Your DCM files are only read. They are never modified.

> [!TIP]
> If your build file has a different name, run that `.exe` in `dist`. The steps are the same.

## Choose a mode

```mermaid
flowchart TD
    S["Start"] --> Q{"Did you select an<br/>Additional DCM?"}
    Q -- No --> A["Single-DCM analysis<br/>4 report views"]
    Q -- Yes --> B["Comparison only<br/>DSM calibration changes"]
```

| | Single DCM | Compare two DCMs |
|---|---|---|
| Inputs | Input DCM | Input DCM + Additional DCM |
| You get | DCM Information, DFC Overview, DFC Configuration, DINH Assessment | DSM Comparison |
| Standard report | Yes | **No**, comparison files only |

## Where your reports go

| Mode | Files created in the `Output` folder |
|---|---|
| Single | `<name>_DFC_Analysis.html` and `<name>_DFC_Analysis.xlsx` |
| Comparison | `<dcm1>_vs_<dcm2>_Calibration_Comparison.html` and `.xlsx` |

The HTML report opens in any browser and works offline. The Excel workbook has matching sheets with wrapped text and frozen headers.

## Reading the single-DCM report

| View | What you see |
|---|---|
| **DCM Information** | Dataset, Software Version, ECU, CPU type, creator, creation date, file size, and summary cards: total DFCs, DFC-linked parameters, `FESTWERT` blocks scanned, unique DTCO, unique P-Codes, missing P-Codes |
| **DFC Overview** | One row per DFC with description, DTCO, FTB and 3-byte PCode |
| **DFC Configuration** | Control mask, disable mask, fault class mask and priority class per DFC. The HTML view also lists every DFC-linked calibration parameter. |
| **DINH Assessment** | Each DFC's inhibitable FIDs and limit conditions, one pair per line, plus an FID count |

Use the search box on each HTML page and in the Configuration and DINH windows to filter rows.

### How to read a PCode

A PCode is the DTCO followed by the fault type (FTB), shown as `0x` and six hex digits.

```text
DTCO 0x1A2B  +  FTB 0x1C  →  PCode 0x1A2B1C
```

- A blank PCode means the DTCO or fault type was missing or invalid in the DCM.
- `0x000000` is counted as a **missing P-Code** in the summary.

### Priority and tester visibility class

The class value of each DFC is looked up in the `DFES_xClsPrio_CA` list, counting from zero. If the value is missing or out of range, or the list is not in the DCM, the cell is left blank instead of guessed.

### DINH reading guide

Each line reads `<FID>  |  <inhibit limit condition>`. FIDs and limits are paired by position in the DCM. If one list is longer, the extra entry appears with an empty partner. **FID Count** is the number of FIDs listed for that DFC.

## Reading a comparison report

The comparison covers DSM-related calibrations only. Each one gets a result:

| Result | Meaning |
|---|---|
| ⚪ **No change** | Same data in both DCMs |
| 🟡 **Value/content changed** | Data differs, same number of data points |
| 🟡 **Value/content and size changed** | Data differs and the count changed, shown as `old → new data points` |
| 🟢 **Added in DCM 2** | Only in the second DCM |
| 🔴 **Removed from DCM 2** | Only in the first DCM |

Only calibration data is compared, including curve and map axes. Descriptions, units and other metadata are ignored, so they never show up as changes. In the HTML report, use the search box and the change filter (**All**, **Changed/added/removed**, **No change**) to focus on what matters.

## Troubleshooting

| Problem | What to try |
|---|---|
| Windows SmartScreen or antivirus warns about the `.exe` | Unsigned internal tools can trigger this. Confirm the file came from your team, then choose **Run anyway** or ask IT to allow it. |
| Nothing happens after clicking Analyze | Check that the Input DCM path is set and the file ends in `.dcm`. |
| Error about the output folder | Choose a folder you can write to in the **Output folder** field. |
| Report has few or no DFCs | The DCM may not use the expected naming. See Limitations. |
| Special characters look wrong | The tool tries several text encodings. Check the original file in a text editor. |
| Path contains unusual characters | Copy the DCM to a simple path such as `C:\Work\` and try again. |

## Known limitations

<details>
<summary><b>Show limitations</b></summary>

- **DSQ labels:** `DSQ_` calibrations are not yet in the comparison scope.
- **Broad IUMPR match:** any label containing `IUMPR` is compared, so a few non-DSM labels may appear.
- **DCM variants:** the tool expects standard line-based DCM blocks. Unusual files may be partially read, so check the counts on the DCM Information page.
- **Standard analysis scope:** DFCs and configuration come from `FESTWERT` calibrations, while DINH and the priority list use their own block readers.
- **Missing P-Codes:** only `0x000000` is counted, while invalid values leave the PCode blank.
- **Priority mapping:** the class value is treated as a zero-based index. Confirm this matches your ECU's convention.
- **Validation:** check results against a DCM you know before using them for release decisions.

</details>

## Folder layout

```text
Customer-DCM-Inspector/
├── dist/
│   └── Customer_DCM_Inspector.exe   ← run this
├── docs/
│   └── hero.svg
├── README.md
└── <your DCM folder>/
    └── Output/                      ← reports appear here
```
