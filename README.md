# CDI Drought Analysis

A Python tool for analysing district-level drought conditions using the India Drought Monitor (IDM). It downloads the latest published CDI, forecast CDI, SPI, SRI and SSMI grids, calculates district-level indicators, applies configurable screening thresholds and exports an Excel workbook.

The repository contains the analysis code and a blank input template. Location-level records are provided at run time and are not included in the repository.

## Requirements

- Python 3.10 or newer
- Internet access to the IDM data sources and GitHub
- The Python package listed in `requirements.txt`

Install the dependency:

```bash
python -m pip install -r requirements.txt
```

## Input file

The script requires a CSV mapping file. Start with `location_mapping_template.csv` and save a populated copy as `location_mapping.csv`.

Required columns:

| Column | Description |
| --- | --- |
| `State` | State or union territory name used by IDM |
| `District` | District name to match against the current IDM district list |
| `Location Name` | Name used to identify the location in the output |

Optional columns:

| Column | Description |
| --- | --- |
| `Location Code` | Identifier for the location |
| `Location Category` | Optional grouping or category |
| `IDM District Override` | Alternate IDM district name, used only when the `District` value does not match |
| `Previous Drought Risk Category` | Optional baseline category: High, Medium, Low or Others |
| `Mapping Status` | Optional mapping status. A value containing `PROXY` is treated as provisional when the override is used |
| `Mapping Method` | Optional mapping method. A value containing `PROXY` is treated as provisional when the override is used |
| `Mapping Note` | Optional note displayed in the Mapping Review tab |

The CSV template contains headers only. Do not add confidential, personal or organisation-owned records to a public repository.

## Run

Windows:

```powershell
py cdi_drought_analysis.py --mapping location_mapping.csv
```

macOS or Linux:

```bash
python3 cdi_drought_analysis.py --mapping location_mapping.csv
```

The output workbook, `CDI_Drought_Analysis.xlsx`, is created beside the script by default. To choose another path:

```bash
python cdi_drought_analysis.py --mapping location_mapping.csv --output "output/CDI_Drought_Analysis.xlsx"
```

Keep the previous output workbook at the same path between runs to carry forward the previous risk category. The first run uses the optional baseline category in the CSV, when supplied.

## Workbook contents

The workbook contains four tabs:

| Tab | Contents |
| --- | --- |
| **CDI Location Analysis** | Location-level output, including previous and current risk category, district, state, CDI class shares, historical trend, SPI/SRI/SSMI and forecast indicators |
| **District Data & Quality** | District indicators, valid and mapped raster-node counts, distinct CDI grid-cell support, trend and data-quality flags |
| **Mapping Review** | Unmatched locations, provisional overrides and records requiring data-quality review |
| **Run Info** | IDM release date, comparison date, methodology, screening thresholds and source attribution |

## CDI classes

Each sampled CDI value is assigned to a drought class:

| CDI value | Class |
| --- | --- |
| Greater than -0.5 | No D0-D4 drought |
| -0.8 to -0.5 | D0 |
| -1.3 to -0.8 | D1 |
| -1.6 to -1.3 | D2 |
| -2.0 to -1.6 | D3 |
| -2.0 or lower | D4 |

Boundary values are assigned to the drier class at the boundary.

## Risk screening

The data-quality gate is applied first. Missing CDI metrics or fewer than three distinct valid 0.25-degree CDI grid cells result in **Data Review Required**.

For districts that pass the data-quality gate:

- **High:** D0-D4 area share is at least 50% and D2-D4 area share is at least 20%; or mean CDI is -1.6 or lower; or mean CDI is -1.3 or lower with a deteriorating trend.
- **Medium:** D0-D4 area share is at least 30% and D2-D4 area share is at least 10%; or the trend is deteriorating.
- **Low:** neither the High nor Medium rule is met.

High is evaluated before Medium. These are analytical screening categories, not official risk labels issued by IIT Gandhinagar.

## Trend and spatial method

The latest weekly observation is compared with the fourth previous weekly observation, normally about 28 days earlier:

- **Deteriorating:** mean CDI falls by at least 0.20, or D0-D4 area share increases by at least 10 percentage points.
- **Improving:** mean CDI rises by at least 0.20, or D0-D4 area share decreases by at least 10 percentage points.
- **Mixed:** both a deterioration and an improvement trigger are met.
- **Stable or small change:** neither direction reaches its threshold.

The script samples the 0.25-degree CDI grid at the IDM 0.0625-degree district raster nodes, assigning each node to the nearest 0.25-degree CDI grid coordinate. It does not calculate a generic area-weighted polygon average.

## Local checks

Run the local calculation checks without downloading IDM data:

```bash
python cdi_drought_analysis.py --self-test
```

Show command-line options:

```bash
python cdi_drought_analysis.py --help
```

## Data sources and attribution

- IDM data download page: https://indiadroughtmonitor.in/data-download.html
- IDM source repository: https://github.com/wcl-iitgn/IndianDroughtMonitor
- IDM district sampling implementation: https://github.com/wcl-iitgn/IndianDroughtMonitor/blob/main/build_districts.py

The IDM data download page states that its products are released under **Creative Commons Attribution 4.0 International (CC BY 4.0)**. Attribute the **Water and Climate Lab, IIT Gandhinagar, and the India Drought Monitor** when using these data.
