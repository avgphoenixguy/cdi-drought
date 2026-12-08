# Fusion Finance CDI Branch Downloader

A one-file Python utility that downloads the latest India Drought Monitor (IDM) data, maps it to the Fusion Finance branch register, recalculates project drought-risk categories, and generates one consolidated Excel workbook for Fusion branches across the 22 states/UTs in the embedded branch mapping.

## Run it

Requirements: Python 3.10 or newer and an internet connection.

```bash
python -m pip install -r requirements.txt
python download_fusion_cdi.py
```

The script embeds the 1,477-row Fusion branch mapping, so the default run does not require a separate input file. It downloads the latest CDI and related indicator grids, the comparison-week CDI grid, and the IDM district raster-node maps for the states/UTs represented in the Fusion register.

Output: `Fusion_CDI_Branch_Wise.xlsx`, saved beside the script.

## Workbook tabs

- **Fusion CDI Branch wise**: one consolidated row per Fusion branch, with a State column so all 22 states/UTs can be filtered in one sheet. The current risk category is recalculated using the latest IDM release. POS and CE/business-performance columns are deliberately blank.
- **District Data & Quality**: district-level CDI indicators, grid support, historical trend and calculated risk category.
- **Mapping Review**: unverified proxies, unresolved/currently unmatched districts, and insufficient-grid-support records.
- **Run Info**: source dates, methodology, risk rules and attribution.

## Project risk rules

These are Fusion project screening rules, not official drought-risk labels issued by IIT Gandhinagar:

- **High**: D0-D4 share at least 50% and D2-D4 share at least 20%; or mean CDI at or below -1.6; or mean CDI at or below -1.3 with a deteriorating trend.
- **Medium**: D0-D4 share at least 30% and D2-D4 share at least 10%; or a deteriorating trend.
- **Low**: neither High nor Medium is triggered and data support is adequate.
- **Data Review Required**: missing current CDI metrics, fewer than 3 distinct valid 0.25-degree CDI grid cells, no current district match, or an unresolved legacy parent-district proxy.

The trend screen compares the latest observation with the fourth prior weekly observation. Deteriorating: CDI change <= -0.20 OR D0-D4 share rises by at least 10 percentage points. Improving: CDI change >= +0.20 OR D0-D4 share falls by at least 10 percentage points. Both triggers: MIXED; neither: STABLE_OR_SMALL_CHANGE.

## Spatial method

The script reproduces the IDM district builder approach: sample the 0.25-degree CDI grid at the IDM 0.0625-degree district raster nodes. It does not substitute a generic area-weighted polygon average. Grid availability is reported as valid sampled nodes divided by mapped district nodes. The minimum-three-cell screening gate is a project rule, not an official IDM quality cutoff.

The current Portfolio District is checked against current IDM district names first. Only when that does not resolve does the script fall back to the previous district crosswalk. A fallback to an unverified parent-district proxy remains Data Review Required; the mapping is exposed on the Mapping Review tab.

## Weekly refresh and previous category carry-forward

Run the script again from the **same folder** when a new weekly IDM release is available. The existing workbook is read before replacement:

- on a new release, the prior workbook's current risk category becomes the new Previous Drought Risk Category;
- the current risk category is recalculated from the newest data;
- rerunning the same release date does not shift the Previous category again.

Keep the generated workbook beside the script between runs to preserve this history.

## Updating the branch mapping

The 1,477-row mapping is embedded so employees can run the script without preparing a separate input. When the branch register changes, export a CSV using the same required columns as `01_Branch_Level_Mapping.csv`, then run:

```bash
python download_fusion_cdi.py --mapping branch_mapping.csv
```

The downloader does not import POS, PAR, loan-count or CE values from the mapping.

## Sources and attribution

- IDM data download page: https://indiadroughtmonitor.in/data-download.html
- IDM source repository: https://github.com/wcl-iitgn/IndianDroughtMonitor
- IDM district sampling implementation: https://github.com/wcl-iitgn/IndianDroughtMonitor/blob/main/build_districts.py

The IDM data download page states that products are released under **CC BY 4.0**. Attribute the Water and Climate Lab, IIT Gandhinagar, and the India Drought Monitor when using these data.
