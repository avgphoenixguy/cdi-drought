# Fusion Finance CDI Branch Downloader

This repository contains a small Python tool that refreshes Fusion Finance's district-linked drought-risk workbook from the latest published India Drought Monitor (IDM) data.

The normal run needs **one command after setup**. The branch mapping is embedded in the script, so employees do not need to prepare an Excel or CSV input for routine weekly refreshes.

## 1. What the tool does

When you run `download_fusion_cdi.py`, it:

1. Checks the latest IDM release date.
2. Downloads the latest national CDI, 7/15/30-day forecast CDI, and 3-month SPI, SRI and SSMI grids.
3. Downloads the IDM district raster-node files for the 22 states/UTs represented in the embedded Fusion branch mapping.
4. Calculates district-level CDI averages, drought-class shares, historical change, forecast indicators and data-quality checks.
5. Maps those district indicators to the Fusion branch register.
6. Recalculates the Fusion project risk category and creates one consolidated Excel workbook.

**Important:** the drought indicators come from IDM at district level. Branches mapped to the same district receive that district's indicators and risk category. This is not a separate weather or drought measurement for each individual branch.

The tool does not download or calculate POS, PAR, loan counts, collection efficiency or other portfolio-performance metrics. The POS and CE columns in the output template are left blank for employees to populate from the appropriate internal source. PAR metrics are not part of the current branch-sheet template.

## 2. Before you start

You need:

- Python **3.10 or newer**.
- An internet connection that can access GitHub and `raw.githubusercontent.com`.
- Access to this GitHub repository. **The repository is private**, so a new employee must be granted access before downloading it.
- The files in this repository: `download_fusion_cdi.py` and `requirements.txt`.

Microsoft Excel is not required to run the Python script. It is only needed (or another compatible spreadsheet application) to open and work with the generated workbook.

## 3. First-time setup and run

### Windows

1. Download the repository as a ZIP using GitHub's **Code → Download ZIP** option.
2. Extract the ZIP into a normal working folder, for example `Documents\Fusion CDI`.
3. Open PowerShell or Command Prompt in the extracted folder. This folder should contain `download_fusion_cdi.py` and `requirements.txt`.
4. Check that Python is installed:

```powershell
py --version
```

5. Install the one required Python package:

```powershell
py -m pip install -r requirements.txt
```

6. Run the downloader:

```powershell
py download_fusion_cdi.py
```

### macOS or Linux

Open Terminal in the extracted repository folder, then run:

```bash
python3 --version
python3 -m pip install -r requirements.txt
python3 download_fusion_cdi.py
```

If your computer uses `python` instead of `python3`, use that command consistently.

### Where is the output?

A file named **`Fusion_CDI_Branch_Wise.xlsx`** is created in the same folder as the Python script. The script prints the IDM release date and progress messages while it runs.

The workbook is replaced when the script completes successfully. Close the workbook in Excel before running the script again, otherwise Excel may lock the file and prevent it from being replaced.

## 4. What is inside the Excel workbook?

The workbook contains four tabs:

| Tab | What it contains |
| --- | --- |
| **Fusion CDI Branch wise** | One row per branch in the embedded register, all states in one sheet. Includes previous and current drought-risk categories, district, state, CDI class shares, trend, SPI/SRI/SSMI and forecast indicators. POS and CE fields are intentionally blank. |
| **District Data & Quality** | One row per Fusion-relevant IDM district, with district indicators, mapped and valid raster-node counts, distinct CDI grid-cell support, trend, risk category and data-quality flag. |
| **Mapping Review** | Branches requiring manual attention, such as unresolved districts, legacy parent-district proxies, non-direct mappings or insufficient grid support. Review this tab before relying on flagged results. |
| **Run Info** | The IDM release date, comparison date, number of branches/states, methodology, risk rules, source links and attribution. |

The main branch sheet retains the full embedded branch list. A branch that cannot be matched confidently is not silently dropped; it remains in the workbook and is marked **Data Review Required**.

## 5. How the drought categories are calculated

The script applies the Fusion project screening rules below. These are **project-defined portfolio screening categories**, not official risk labels issued by IIT Gandhinagar.

### CDI drought classes

Each sampled CDI value is assigned to a class:

| CDI value | Class |
| --- | --- |
| Greater than -0.5 | No D0-D4 drought |
| -0.8 to -0.5 | D0 |
| -1.3 to -0.8 | D1 |
| -1.6 to -1.3 | D2 |
| -2.0 to -1.6 | D3 |
| -2.0 or lower | D4 |

Boundary values are assigned to the drier class at the boundary (for example, exactly -0.8 is D1).

### Fusion project risk rules

The data-quality gate is applied first. If current CDI metrics are missing, the district has fewer than **3 distinct valid 0.25-degree CDI grid cells**, there is no current district match, or the script has to rely on an unverified legacy parent-district proxy, the branch is marked **Data Review Required**.

For districts that pass the data-quality gate:

- **High:** D0-D4 area share is at least 50% and D2-D4 area share is at least 20%; or mean CDI is -1.6 or lower; or mean CDI is -1.3 or lower with a deteriorating trend.
- **Medium:** D0-D4 area share is at least 30% and D2-D4 area share is at least 10%; or the trend is deteriorating.
- **Low:** neither the High nor Medium rule is met.

High is evaluated before Medium.

### Historical trend

The latest weekly observation is compared with the fourth previous weekly observation (normally about 28 days earlier):

- **Deteriorating:** mean CDI falls by at least 0.20, or D0-D4 area share increases by at least 10 percentage points.
- **Improving:** mean CDI rises by at least 0.20, or D0-D4 area share decreases by at least 10 percentage points.
- **Mixed:** both a deterioration and an improvement trigger are met.
- **Stable or small change:** neither direction reaches its threshold.

### Spatial calculation

The script follows the IDM district-builder approach. It samples the 0.25-degree CDI grid at the IDM's 0.0625-degree district raster nodes, assigning each node to the nearest CDI grid coordinate. It does **not** calculate a generic area-weighted polygon average.

Grid data availability is the number of raster nodes with valid CDI data divided by the total mapped raster nodes. The minimum-three-distinct-grid-cell rule is an additional Fusion project screening rule, not an official IDM quality threshold.

## 6. District and branch mapping

The embedded mapping contains **1,477 branch rows** across 22 states/UTs. Its branch names/categories are based on the June 2026 branch register, and its portfolio branch/district labels are based on the August 2026 portfolio mapping. The initial previous-risk baseline is dated **30 September 2026**.

This mapping is a snapshot. The downloader updates the drought indicators from IDM; it does **not** automatically refresh Fusion's branch register, branch names, branch categories or portfolio district assignments. New branches or administrative changes need an updated mapping file.

For district matching, the script:

1. Tries the current `Portfolio District` against the latest IDM district names, including the maintained name aliases.
2. Uses the previous district crosswalk only if the current portfolio district does not match.
3. Keeps a legacy parent-district proxy as **Data Review Required** rather than presenting it as a confirmed district match.

The **Mapping Review** tab records the mapping basis and the reason a row needs attention.

## 7. Weekly refresh and previous-category carry-forward

For each weekly refresh:

1. Keep the previous `Fusion_CDI_Branch_Wise.xlsx` in the same folder as the script.
2. Close the workbook in Excel.
3. Run the same command again.

The script reads the existing workbook before replacing it:

- **First run:** the Previous Drought Risk Category column is populated from the embedded baseline categories (30 September 2026).
- **New IDM release:** the previous workbook's current risk category becomes the new Previous Drought Risk Category; the current category is recalculated from the new release.
- **Same IDM release rerun:** the Previous category is preserved and is not shifted a second time.

Do not delete or move the previous workbook if you want to retain category history. If you use the optional `--output` argument, use the **same output path every time** so the script can find the previous run.

The script checks that the IDM district index date and national weekly time-series date agree. It also refuses to replace a workbook with an older IDM release.

## 8. Optional: use an updated branch mapping

Routine runs do not need a mapping file. When the Fusion branch register or district assignments change, a maintainer can export an updated CSV and run:

```bash
python download_fusion_cdi.py --mapping branch_mapping.csv
```

The CSV must contain these **exact column headers** (additional columns are ignored):

```csv
Branch Code,Branch Name (June Register),Branch with Code (June Register),Branch State (June Register),Branch Category (June 2026),Portfolio Branch With Code (Aug 2026),Portfolio State,Portfolio District,Drought Risk Category,Matched Drought District,District Mapping Method,Mapping Status,District Crosswalk Note
```

The script checks for all required headers before processing. It does not import POS, PAR, loan-count or CE values from the mapping CSV. If you do not manage the branch register, do not create or edit this file; use the embedded mapping.

## 9. Useful commands

Run the local code checks without downloading IDM data:

```bash
python download_fusion_cdi.py --self-test
```

Show the available command-line options:

```bash
python download_fusion_cdi.py --help
```

Choose a different output file:

```bash
python download_fusion_cdi.py --output "D:\\Reports\\Fusion_CDI_Branch_Wise.xlsx"
```

On macOS/Linux, replace the Windows path with a valid local path. Use the same output path for each weekly run if you want previous-category carry-forward.

The self-test checks local calculation logic only. It does not download IDM data or prove that the computer has internet access.

## 10. Troubleshooting

| Message or symptom | What to do |
| --- | --- |
| `No module named openpyxl` | Run the package-install command in Section 3, from the folder containing `requirements.txt`. |
| `Could not download ...` | Check the internet connection and whether your network/VPN allows access to `raw.githubusercontent.com`. Retry after connectivity is restored. |
| IDM release dates do not match | The source files may still be updating. Do not edit the dates manually; try again after the IDM files are aligned. |
| A Fusion state is not found in the IDM index | The branch mapping may contain a new or differently named state. Ask the mapping maintainer to review the state label. |
| `Mapping CSV is missing required columns` | Use the exact headers in Section 8, including spaces and punctuation. |
| The workbook cannot be saved | Close `Fusion_CDI_Branch_Wise.xlsx` in Excel and check that the folder is writable. |
| The script exits with an error | Treat the run as unsuccessful. Check the error printed in the terminal and the IDM release date in the last successfully generated workbook. |

Do not treat an older workbook as the latest result when a run fails. The script reports an error and exits rather than claiming that a refresh completed.

## 11. Data sources and attribution

- IDM data download page: https://indiadroughtmonitor.in/data-download.html
- IDM source repository: https://github.com/wcl-iitgn/IndianDroughtMonitor
- IDM district sampling implementation: https://github.com/wcl-iitgn/IndianDroughtMonitor/blob/main/build_districts.py

The IDM data download page states that its products are released under **Creative Commons Attribution 4.0 International (CC BY 4.0)**. Attribute the **Water and Climate Lab, IIT Gandhinagar, and the India Drought Monitor** when using these data.
