#!/usr/bin/env python3
"""District-level CDI downloader and Excel analysis workbook builder.

A single-file, end-to-end runner. It reads a user-supplied location mapping, downloads
the latest India Drought Monitor (IDM) grids and district raster-node maps,
computes location-linked district indicators, refreshes the risk categories,
and writes one consolidated Excel workbook.

First run:
    python -m pip install openpyxl
    python cdi_drought_analysis.py --mapping location_mapping.csv

Required input mapping:
    python cdi_drought_analysis.py --mapping location_mapping.csv

The output workbook is written next to this script unless --output is given.
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import math
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.request
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime
from pathlib import Path
from statistics import mean
from typing import Any

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
except ImportError as exc:  # pragma: no cover - dependency message for end users
    raise SystemExit(
        "Missing dependency: openpyxl. Install it with:\n"
        "  python -m pip install openpyxl\n"
        "Then run this script again."
    ) from exc

# IDM's public source repository contains the exact text grids and the 0.0625-degree
# district raster-node maps used by its own district statistics builder.
IDM_RAW = "https://raw.githubusercontent.com/wcl-iitgn/IndianDroughtMonitor/main"
IDM_DOWNLOAD_PAGE = "https://indiadroughtmonitor.in/data-download.html"
IDM_METHOD_SOURCE = (
    "https://github.com/wcl-iitgn/IndianDroughtMonitor/blob/main/build_districts.py"
)
CDI_STEP = 0.25
OUTPUT_NAME = "CDI_Drought_Analysis.xlsx"
REQUEST_TIMEOUT = 90
MAX_RETRIES = 3
USER_AGENT = "CDI-Drought-Analysis/1.0 (IDM data attribution: WCL, IIT Gandhinagar)"


# State-name variants used to match the public IDM index.
STATE_ALIASES = {
    "Delhi": ["NCT of Delhi", "Delhi"],
    "Jammu and Kashmir": ["Jammu & Kashmir", "Jammu and Kashmir"],
}

# Output fields are generic and work with any user-supplied location mapping.
BASE_COLUMNS = [
    "Previous Drought Risk Category ({previous_date})",
    "Drought Risk Category ({current_date})",
    "Latest District Name",
    "State",
    "Location Name",
    "Location Category",
    "Location Code",
    "Current CDI Mean",
    "% Area No Drought",
    "% Area D0",
    "% Area D1",
    "% Area D2",
    "% Area D3",
    "% Area D4",
    "% Area D0-D4",
    "% Area D2-D4",
    "Historical Trend Screen",
    "CDI Change vs 4 Previous Observations",
    "Drought-Area Change (in pp)",
    "SPI 3-Month Mean",
    "SRI 3-Month Mean",
    "SSMI 3-Month Mean",
    "CDI Forecast 7-Day Mean",
    "CDI Forecast 7-Day % Area D0-D4",
    "CDI Forecast 7-Day % Area D2-D4",
    "CDI Forecast 15-Day Mean",
    "CDI Forecast 15-Day % Area D0-D4",
    "CDI Forecast 15-Day % Area D2-D4",
    "CDI Forecast 30-Day Mean",
    "CDI Forecast 30-Day % Area D0-D4",
    "CDI Forecast 30-Day % Area D2-D4",
]

REQUIRED_MAPPING_FIELDS = ["State", "District", "Location Name"]
OPTIONAL_MAPPING_FIELDS = [
    "Location Code",
    "Location Category",
    "IDM District Override",
    "Previous Drought Risk Category",
    "Mapping Status",
    "Mapping Method",
    "Mapping Note",
]
MAPPING_FIELDS = REQUIRED_MAPPING_FIELDS + OPTIONAL_MAPPING_FIELDS


def log(message: str) -> None:
    print(f"[CDI Analysis] {message}", flush=True)


def name_key(value: Any) -> str:
    """Normalise Indian state/district labels for exact, punctuation-safe joins."""
    if value is None:
        return ""
    text = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode()
    text = text.lower().replace("&", " and ")
    return re.sub(r"[^a-z0-9]+", "", text)


# Keep optional alias support available for user-defined, non-sensitive district names.
DISTRICT_ALIASES: dict[str, str] = {}


def parse_float(value: Any) -> float | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def download_bytes(path: str) -> bytes:
    url = f"{IDM_RAW}/{path.lstrip('/')}"
    last_error: Exception | None = None
    for attempt in range(1, MAX_RETRIES + 1):
        request = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
        try:
            with urllib.request.urlopen(request, timeout=REQUEST_TIMEOUT) as response:
                payload = response.read()
                if not payload:
                    raise RuntimeError(f"Empty response from {url}")
                return payload
        except urllib.error.HTTPError as exc:
            last_error = exc
            if exc.code == 404:
                break
        except Exception as exc:  # network timeout, connection reset, etc.
            last_error = exc
        if attempt < MAX_RETRIES:
            time.sleep(1.5 * attempt)
    raise RuntimeError(
        f"Could not download {url}. Last error: {last_error}. "
        "Check the internet connection and confirm the IDM source files are available."
    )


def download_text(path: str) -> str:
    return download_bytes(path).decode("utf-8-sig", errors="replace")


def fetch_json(path: str) -> dict[str, Any]:
    try:
        return json.loads(download_text(path))
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"IDM returned invalid JSON for {path}: {exc}") from exc


def load_mapping(mapping_path: Path | None) -> list[dict[str, str]]:
    if mapping_path is None:
        raise RuntimeError(
            "A location mapping CSV is required. Use --mapping location_mapping.csv. "
            "See location_mapping_template.csv for the required format."
        )
    if not mapping_path.exists():
        raise FileNotFoundError(f"Location mapping file not found: {mapping_path}")
    with mapping_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        if not reader.fieldnames:
            raise RuntimeError("Location mapping CSV has no header row.")
        missing = [field for field in REQUIRED_MAPPING_FIELDS if field not in reader.fieldnames]
        if missing:
            raise RuntimeError(
                "Location mapping CSV is missing required columns: " + ", ".join(missing)
            )
        rows = [
            {field: str(row.get(field) or "").strip() for field in MAPPING_FIELDS}
            for row in reader
        ]
    if not rows:
        raise RuntimeError("Location mapping CSV contains no location rows.")
    for index, row in enumerate(rows, start=2):
        if not row["State"] or not row["District"] or not row["Location Name"]:
            raise RuntimeError(
                f"Location mapping CSV row {index} must contain State, District and Location Name."
            )
    log(f"Loaded {len(rows):,} locations from mapping: {mapping_path.name}")
    return rows

def parse_timeseries_dates(text: str) -> list[date]:
    dates: list[date] = []
    for line in text.splitlines():
        parts = line.split()
        if len(parts) < 3:
            continue
        try:
            parsed = date(int(float(parts[0])), int(float(parts[1])), int(float(parts[2])))
        except (TypeError, ValueError):
            continue
        dates.append(parsed)
    if len(dates) < 5:
        raise RuntimeError(
            "The IDM national time series did not contain at least five weekly dates; "
            "cannot calculate the four-observation trend."
        )
    return dates


def grid_date_text(parsed: date) -> str:
    return parsed.strftime("%Y%m%d")


def load_numeric_grid(text: str, label: str) -> dict[tuple[float, float], float]:
    """Read the IDM whitespace grid: latitude longitude value (0.25 degrees)."""
    grid: dict[tuple[float, float], float] = {}
    bad_rows = 0
    for line in text.splitlines():
        fields = line.split()
        if len(fields) < 3:
            continue
        lat, lon, value = (parse_float(fields[i]) for i in range(3))
        if lat is None or lon is None or value is None:
            bad_rows += 1
            continue
        key = (
            round(round(lat / CDI_STEP) * CDI_STEP, 5),
            round(round(lon / CDI_STEP) * CDI_STEP, 5),
        )
        grid[key] = value
    if not grid:
        raise RuntimeError(f"Downloaded {label}, but no valid latitude/longitude/value rows were found.")
    log(f"Loaded {len(grid):,} grid cells for {label}" + (f" ({bad_rows:,} skipped rows)" if bad_rows else ""))
    return grid


def classify_cdi(value: float | None) -> str | None:
    if value is None:
        return None
    if value > -0.5:
        return "none"
    if value > -0.8:
        return "d0"
    if value > -1.3:
        return "d1"
    if value > -1.6:
        return "d2"
    if value > -2.0:
        return "d3"
    return "d4"


def historical_trend(
    current_mean: float | None,
    previous_mean: float | None,
    current_drought_pct: float | None,
    previous_drought_pct: float | None,
) -> tuple[str, float | None, float | None]:
    if any(v is None for v in (current_mean, previous_mean, current_drought_pct, previous_drought_pct)):
        return "NOT_AVAILABLE", None, None
    cdi_change = current_mean - previous_mean  # type: ignore[operator]
    area_change = current_drought_pct - previous_drought_pct  # type: ignore[operator]
    deteriorating = cdi_change <= -0.20 or area_change >= 10.0
    improving = cdi_change >= 0.20 or area_change <= -10.0
    if deteriorating and improving:
        trend = "MIXED"
    elif deteriorating:
        trend = "DETERIORATING"
    elif improving:
        trend = "IMPROVING"
    else:
        trend = "STABLE_OR_SMALL_CHANGE"
    return trend, cdi_change, area_change


def risk_category(
    current_mean: float | None,
    d0_d4_pct: float | None,
    d2_d4_pct: float | None,
    trend: str,
    grid_cells: int,
) -> tuple[str, str]:
    """Apply project screening thresholds after the minimum grid-support gate."""
    if grid_cells < 3 or any(v is None for v in (current_mean, d0_d4_pct, d2_d4_pct)):
        quality = "SPARSE_GRID_SUPPORT" if grid_cells < 3 else "NO_CURRENT_CDI"
        return "Data Review Required", quality
    quality = "GRID_DATA_AVAILABLE"
    is_high = (
        (d0_d4_pct >= 50.0 and d2_d4_pct >= 20.0)
        or current_mean <= -1.6
        or (current_mean <= -1.3 and trend == "DETERIORATING")
    )
    if is_high:
        return "High", quality
    is_medium = (
        (d0_d4_pct >= 30.0 and d2_d4_pct >= 10.0)
        or trend == "DETERIORATING"
    )
    return ("Medium" if is_medium else "Low"), quality


def make_accumulator(district_id: int, state_name: str, district_name: str, lgd: Any) -> dict[str, Any]:
    return {
        "district_id": district_id,
        "state": state_name,
        "district": district_name,
        "lgd": lgd,
        "mapped_nodes": 0,
        "current_values": [],
        "current_classes": Counter(),
        "current_cells": set(),
        "previous_values": [],
        "previous_classes": Counter(),
        "forecast_7_values": [],
        "forecast_7_classes": Counter(),
        "forecast_15_values": [],
        "forecast_15_classes": Counter(),
        "forecast_30_values": [],
        "forecast_30_classes": Counter(),
        "spi_values": [],
        "sri_values": [],
        "ssmi_values": [],
    }


def mean_or_none(values: list[float]) -> float | None:
    return mean(values) if values else None


def pct_or_none(counts: Counter, keys: tuple[str, ...], denominator: int) -> float | None:
    if denominator <= 0:
        return None
    return 100.0 * sum(counts.get(key, 0) for key in keys) / denominator


def district_metrics(acc: dict[str, Any]) -> dict[str, Any]:
    current = acc["current_values"]
    previous = acc["previous_values"]
    n_valid = len(current)
    n_mapped = acc["mapped_nodes"]
    current_mean = mean_or_none(current)
    previous_mean = mean_or_none(previous)
    class_count = acc["current_classes"]
    none_pct = pct_or_none(class_count, ("none",), n_valid)
    d0_pct = pct_or_none(class_count, ("d0",), n_valid)
    d1_pct = pct_or_none(class_count, ("d1",), n_valid)
    d2_pct = pct_or_none(class_count, ("d2",), n_valid)
    d3_pct = pct_or_none(class_count, ("d3",), n_valid)
    d4_pct = pct_or_none(class_count, ("d4",), n_valid)
    d0_d4_pct = pct_or_none(class_count, ("d0", "d1", "d2", "d3", "d4"), n_valid)
    d2_d4_pct = pct_or_none(class_count, ("d2", "d3", "d4"), n_valid)
    previous_d0_d4 = pct_or_none(
        acc["previous_classes"], ("d0", "d1", "d2", "d3", "d4"), len(previous)
    )
    trend, cdi_change, drought_area_change = historical_trend(
        current_mean, previous_mean, d0_d4_pct, previous_d0_d4
    )
    category, quality = risk_category(current_mean, d0_d4_pct, d2_d4_pct, trend, len(acc["current_cells"]))
    availability = (100.0 * n_valid / n_mapped) if n_mapped else 0.0

    def forecast_pack(prefix: str) -> dict[str, float | None]:
        values = acc[f"{prefix}_values"]
        counts = acc[f"{prefix}_classes"]
        denominator = len(values)
        return {
            "mean": mean_or_none(values),
            "d0_d4": pct_or_none(counts, ("d0", "d1", "d2", "d3", "d4"), denominator),
            "d2_d4": pct_or_none(counts, ("d2", "d3", "d4"), denominator),
        }

    return {
        **{key: acc[key] for key in ("state", "district", "district_id", "lgd")},
        "current_cdi_mean": current_mean,
        "none_pct": none_pct,
        "d0_pct": d0_pct,
        "d1_pct": d1_pct,
        "d2_pct": d2_pct,
        "d3_pct": d3_pct,
        "d4_pct": d4_pct,
        "d0_d4_pct": d0_d4_pct,
        "d2_d4_pct": d2_d4_pct,
        "valid_nodes": n_valid,
        "mapped_nodes": n_mapped,
        "grid_cells": len(acc["current_cells"]),
        "grid_availability_pct": availability,
        "historical_trend": trend,
        "cdi_change_4_obs": cdi_change,
        "drought_area_change_pp": drought_area_change,
        "spi_3m_mean": mean_or_none(acc["spi_values"]),
        "sri_3m_mean": mean_or_none(acc["sri_values"]),
        "ssmi_3m_mean": mean_or_none(acc["ssmi_values"]),
        "forecast_7": forecast_pack("forecast_7"),
        "forecast_15": forecast_pack("forecast_15"),
        "forecast_30": forecast_pack("forecast_30"),
        "risk_category": category,
        "data_quality_flag": quality,
    }


def choose_state_entry(state_name: str, entries: list[dict[str, Any]]) -> dict[str, Any] | None:
    by_key = {name_key(entry.get("state")): entry for entry in entries}
    candidates = [state_name] + STATE_ALIASES.get(state_name, [])
    for candidate in candidates:
        entry = by_key.get(name_key(candidate))
        if entry:
            return entry
    return None


def resolve_district_name(raw_name: str, district_names: dict[str, dict[str, Any]]) -> dict[str, Any] | None:
    if not raw_name:
        return None
    direct = district_names.get(name_key(raw_name))
    if direct:
        return {**direct, "match_type": "EXACT_CURRENT_IDM_NAME"}
    alias_name = DISTRICT_ALIASES.get(name_key(raw_name))
    if alias_name:
        resolved = district_names.get(name_key(alias_name))
        if resolved:
            return {**resolved, "match_type": "APPROVED_CURRENT_NAME_ALIAS"}
    return None


def process_state(
    state_entry: dict[str, Any],
    state_json: dict[str, Any],
    grid_csv_text: str,
    grids: dict[str, dict[tuple[float, float], float]],
) -> dict[int, dict[str, Any]]:
    state_name = state_entry["state"]
    district_lookup: dict[int, dict[str, Any]] = {}
    for district in state_json.get("districts", []):
        try:
            district_id = int(district["id"])
        except (KeyError, TypeError, ValueError):
            continue
        district_lookup[district_id] = make_accumulator(
            district_id, state_name, str(district.get("name", "")), district.get("lgd")
        )

    reader = csv.DictReader(io.StringIO(grid_csv_text))
    required = {"lat", "lng", "district_id"}
    if not reader.fieldnames or not required.issubset(set(reader.fieldnames)):
        raise RuntimeError(
            f"Unexpected district raster-node CSV format for {state_name}. "
            f"Expected columns: lat,lng,district_id; got {reader.fieldnames}."
        )

    for row in reader:
        try:
            lat = float(row["lat"])
            lon = float(row["lng"])
            district_id = int(row["district_id"])
        except (TypeError, ValueError, KeyError):
            continue
        acc = district_lookup.get(district_id)
        if acc is None:
            continue
        acc["mapped_nodes"] += 1
        cell = (
            round(round(lat / CDI_STEP) * CDI_STEP, 5),
            round(round(lon / CDI_STEP) * CDI_STEP, 5),
        )

        current_value = grids["current"].get(cell)
        current_class = classify_cdi(current_value)
        if current_class is not None:
            acc["current_values"].append(current_value)  # type: ignore[arg-type]
            acc["current_classes"][current_class] += 1
            acc["current_cells"].add(cell)

        previous_value = grids["previous"].get(cell)
        previous_class = classify_cdi(previous_value)
        if previous_class is not None:
            acc["previous_values"].append(previous_value)  # type: ignore[arg-type]
            acc["previous_classes"][previous_class] += 1

        for key, target in (
            ("forecast_7", "forecast_7"),
            ("forecast_15", "forecast_15"),
            ("forecast_30", "forecast_30"),
        ):
            value = grids[key].get(cell)
            cls = classify_cdi(value)
            if cls is not None:
                acc[f"{target}_values"].append(value)  # type: ignore[arg-type]
                acc[f"{target}_classes"][cls] += 1

        for key in ("spi", "sri", "ssmi"):
            value = grids[key].get(cell)
            if value is not None:
                acc[f"{key}_values"].append(value)

    return {district_id: district_metrics(acc) for district_id, acc in district_lookup.items()}


def collect_all_district_metrics(
    mapping: list[dict[str, str]],
    state_index: dict[str, Any],
    grids: dict[str, dict[tuple[float, float], float]],
) -> tuple[dict[tuple[str, str], dict[str, Any]], dict[str, Any]]:
    mapped_states = sorted({row.get("State") for row in mapping if row.get("State")})
    entries = state_index.get("states", [])
    selected: dict[str, dict[str, Any]] = {}
    for mapped_state in mapped_states:
        entry = choose_state_entry(mapped_state, entries)
        if not entry:
            raise RuntimeError(
                f"Mapped state '{mapped_state}' was not found in the latest IDM index. "
                "Check the location mapping state label or update STATE_ALIASES in the script."
            )
        selected[mapped_state] = entry

    downloaded: dict[str, tuple[dict[str, Any], str]] = {}
    errors: list[str] = []
    log(f"Downloading district-node maps for {len(selected)} mapped states")
    with ThreadPoolExecutor(max_workers=min(6, max(1, len(selected)))) as pool:
        futures = {}
        for mapped_state, entry in selected.items():
            state_file = entry.get("file")
            grid_file = entry.get("grid")
            if not state_file or not grid_file:
                errors.append(f"{mapped_state}: missing file/grid path in IDM index")
                continue
            f_state = pool.submit(fetch_json, f"data/districts/{state_file}")
            f_grid = pool.submit(download_text, f"data/districts/{grid_file}")
            futures[f_state] = (mapped_state, "state")
            futures[f_grid] = (mapped_state, "grid")
        results: dict[str, dict[str, Any]] = defaultdict(dict)
        for future in as_completed(futures):
            mapped_state, kind = futures[future]
            try:
                results[mapped_state][kind] = future.result()
            except Exception as exc:
                errors.append(f"{mapped_state} {kind}: {exc}")
        if errors:
            raise RuntimeError("Could not download the IDM maps required for the selected states:\n- " + "\n- ".join(errors))
        for mapped_state, parts in results.items():
            downloaded[mapped_state] = (parts["state"], parts["grid"])

    district_metrics_by_key: dict[tuple[str, str], dict[str, Any]] = {}
    source_state_names: dict[str, str] = {}
    for mapped_state, (state_json, grid_csv) in downloaded.items():
        entry = selected[mapped_state]
        log(f"Processing {mapped_state}: {entry['state']}")
        metrics_by_id = process_state(entry, state_json, grid_csv, grids)
        district_metadata = {
            int(d["id"]): d
            for d in state_json.get("districts", [])
            if str(d.get("id", "")).isdigit()
        }
        for district_id, metrics in metrics_by_id.items():
            meta = district_metadata.get(district_id, {})
            canonical_state = entry["state"]
            canonical_name = str(meta.get("name") or metrics["district"])
            key = (name_key(canonical_state), name_key(canonical_name))
            district_metrics_by_key[key] = metrics
            source_state_names[name_key(mapped_state)] = canonical_state
    return district_metrics_by_key, {
        "selected_states": selected,
        "source_state_names": source_state_names,
        "state_count": len(selected),
    }


def map_location_rows(
    mapping: list[dict[str, str]],
    state_index: dict[str, Any],
    district_metrics: dict[tuple[str, str], dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[tuple[str, str], dict[str, Any]]]:
    entries = state_index.get("states", [])
    state_entry_by_name: dict[str, dict[str, Any]] = {}
    for row in mapping:
        state_name = row.get("State", "")
        if state_name and state_name not in state_entry_by_name:
            state_entry = choose_state_entry(state_name, entries)
            if state_entry:
                state_entry_by_name[state_name] = state_entry

    location_rows: list[dict[str, Any]] = []
    mapping_review: list[dict[str, Any]] = []
    district_rollup: dict[tuple[str, str], dict[str, Any]] = {}

    for row in mapping:
        state_name = row.get("State", "")
        state_entry = state_entry_by_name.get(state_name)
        canonical_state = state_entry.get("state") if state_entry else state_name
        district_name = row.get("District", "")
        override_district = row.get("IDM District Override", "")
        resolved = None
        mapping_basis = "UNRESOLVED"

        if canonical_state and district_name:
            resolved = district_metrics.get((name_key(canonical_state), name_key(district_name)))
            if resolved:
                mapping_basis = "DIRECT_DISTRICT_MATCH"

        if resolved is None and canonical_state and override_district:
            resolved = district_metrics.get((name_key(canonical_state), name_key(override_district)))
            if resolved:
                mapping_basis = "IDM_DISTRICT_OVERRIDE"

        original_status = row.get("Mapping Status", "")
        original_method = row.get("Mapping Method", "")
        is_proxy = "PROXY" in original_status.upper() or "PROXY" in original_method.upper()
        provisional = bool(is_proxy and mapping_basis == "IDM_DISTRICT_OVERRIDE")

        location_name = row.get("Location Name", "")
        location_code = row.get("Location Code", "")
        location_category = row.get("Location Category", "")

        if resolved:
            current_risk = "Data Review Required" if provisional else resolved["risk_category"]
            latest_district = resolved["district"]
            canonical_state_for_row = resolved["state"]
            district_key = (name_key(resolved["state"]), name_key(resolved["district"]))
            if district_key not in district_rollup:
                district_rollup[district_key] = {**resolved, "location_count": 0, "location_names": []}
            district_rollup[district_key]["location_count"] += 1
            district_rollup[district_key]["location_names"].append(location_name)
        else:
            current_risk = "Data Review Required"
            latest_district = ""
            canonical_state_for_row = canonical_state
            district_key = None

        metrics = resolved or {}
        row_out = {
            "Previous Drought Risk Category": "",
            "Drought Risk Category": current_risk,
            "Latest District Name": latest_district,
            "State": canonical_state_for_row,
            "Location Name": location_name,
            "Location Category": location_category,
            "Location Code": location_code,
            "Original Mapping Status": original_status,
            "Original Mapping Method": original_method,
            "District Mapping Basis": mapping_basis,
            "Provisional Proxy": provisional,
            "Matched District Metric": resolved,
        }
        if resolved:
            row_out.update({
                "Current CDI Mean": metrics.get("current_cdi_mean"),
                "% Area No Drought": metrics.get("none_pct"),
                "% Area D0": metrics.get("d0_pct"),
                "% Area D1": metrics.get("d1_pct"),
                "% Area D2": metrics.get("d2_pct"),
                "% Area D3": metrics.get("d3_pct"),
                "% Area D4": metrics.get("d4_pct"),
                "% Area D0-D4": metrics.get("d0_d4_pct"),
                "% Area D2-D4": metrics.get("d2_d4_pct"),
                "Historical Trend Screen": metrics.get("historical_trend"),
                "CDI Change vs 4 Previous Observations": metrics.get("cdi_change_4_obs"),
                "Drought-Area Change (in pp)": metrics.get("drought_area_change_pp"),
                "SPI 3-Month Mean": metrics.get("spi_3m_mean"),
                "SRI 3-Month Mean": metrics.get("sri_3m_mean"),
                "SSMI 3-Month Mean": metrics.get("ssmi_3m_mean"),
                "CDI Forecast 7-Day Mean": metrics.get("forecast_7", {}).get("mean"),
                "CDI Forecast 7-Day % Area D0-D4": metrics.get("forecast_7", {}).get("d0_d4"),
                "CDI Forecast 7-Day % Area D2-D4": metrics.get("forecast_7", {}).get("d2_d4"),
                "CDI Forecast 15-Day Mean": metrics.get("forecast_15", {}).get("mean"),
                "CDI Forecast 15-Day % Area D0-D4": metrics.get("forecast_15", {}).get("d0_d4"),
                "CDI Forecast 15-Day % Area D2-D4": metrics.get("forecast_15", {}).get("d2_d4"),
                "CDI Forecast 30-Day Mean": metrics.get("forecast_30", {}).get("mean"),
                "CDI Forecast 30-Day % Area D0-D4": metrics.get("forecast_30", {}).get("d0_d4"),
                "CDI Forecast 30-Day % Area D2-D4": metrics.get("forecast_30", {}).get("d2_d4"),
            })
        location_rows.append(row_out)

        needs_review = (
            provisional
            or not resolved
            or (resolved and resolved.get("data_quality_flag") != "GRID_DATA_AVAILABLE")
        )
        if needs_review:
            mapping_review.append({
                "Location Code": location_code,
                "Location Name": location_name,
                "State": canonical_state_for_row,
                "District": district_name,
                "IDM District Override": override_district,
                "Latest IDM District Used": latest_district,
                "Original Mapping Status": original_status,
                "Original Mapping Method": original_method,
                "District Mapping Basis": mapping_basis,
                "Mapping Note": row.get("Mapping Note", ""),
                "Indicative District Risk": metrics.get("risk_category", "Data Review Required"),
                "Location Risk Category": current_risk,
                "Data Quality Flag": metrics.get("data_quality_flag", "NO_DISTRICT_MATCH"),
            })

    return location_rows, mapping_review, district_rollup

def previous_categories_from_workbook(
    output_path: Path,
) -> tuple[dict[tuple[str, str], str], str | None, dict[tuple[str, str], str], str | None]:
    """Return current and previous category columns from an earlier output workbook."""
    if not output_path.exists():
        return {}, None, {}, None
    try:
        wb = load_workbook(output_path, read_only=True, data_only=True)
        ws = wb["CDI Location Analysis"] if "CDI Location Analysis" in wb.sheetnames else wb[wb.sheetnames[0]]
        headers = [cell.value for cell in ws[1]]
        current_col = next((i + 1 for i, h in enumerate(headers) if isinstance(h, str) and h.startswith("Drought Risk Category (")), None)
        previous_col = next((i + 1 for i, h in enumerate(headers) if isinstance(h, str) and h.startswith("Previous Drought Risk Category (")), None)
        state_col = headers.index("State") + 1 if "State" in headers else None
        location_col = headers.index("Location Name") + 1 if "Location Name" in headers else None
        if not (current_col and previous_col and state_col and location_col):
            wb.close()
            return {}, None, {}, None

        current_header = str(headers[current_col - 1])
        current_match = re.search(r"\(([^)]+)\)", current_header)
        current_as_of = current_match.group(1) if current_match else None
        previous_header = str(headers[previous_col - 1])
        previous_match = re.search(r"\(([^)]+)\)", previous_header)
        previous_as_of = previous_match.group(1) if previous_match else None
        current_values: dict[tuple[str, str], str] = {}
        previous_values: dict[tuple[str, str], str] = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            state_value = row[state_col - 1]
            location_value = row[location_col - 1]
            if not state_value or not location_value:
                continue
            key = (name_key(state_value), name_key(location_value))
            if row[current_col - 1]:
                current_values[key] = str(row[current_col - 1])
            if row[previous_col - 1]:
                previous_values[key] = str(row[previous_col - 1])
        wb.close()
        return current_values, current_as_of, previous_values, previous_as_of
    except Exception as exc:
        log(f"Could not read previous output workbook for category carry-forward: {exc}")
        return {}, None, {}, None


def prior_risk_from_mapping(row: dict[str, str]) -> str:
    value = row.get("Previous Drought Risk Category", "")
    if value in {"High", "Medium", "Low", "Others"}:
        return value
    return ""


def workbook_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, float) and not math.isfinite(value):
        return None
    return value


def style_header(ws, row: int = 1) -> None:
    yellow = PatternFill("solid", fgColor="FFF2CC")
    thin_grey = Side(style="thin", color="D9E1F2")
    for cell in ws[row]:
        cell.fill = yellow
        cell.font = Font(name="Aptos", size=10, bold=True, color="1F2937")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=thin_grey)
    ws.row_dimensions[row].height = 42


def add_excel_table(ws, table_name: str) -> None:
    if ws.max_row < 2 or ws.max_column < 1:
        return
    ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    table = Table(displayName=table_name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False,
    )
    ws.add_table(table)


def set_column_widths(ws, widths: dict[str, float]) -> None:
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def build_workbook(
    location_rows: list[dict[str, Any]],
    mapping: list[dict[str, str]],
    mapping_review: list[dict[str, Any]],
    district_rollup: dict[tuple[str, str], dict[str, Any]],
    current_date: date,
    previous_date: date,
    output_path: Path,
    mapping_path: Path | None,
    source_info: dict[str, Any],
) -> None:
    current_label = current_date.strftime("%d %b %Y")
    old_current_values, old_current_as_of, old_previous_values, old_previous_as_of = previous_categories_from_workbook(output_path)
    if old_current_as_of:
        try:
            old_date = datetime.strptime(old_current_as_of, "%d %b %Y").date()
        except ValueError:
            old_date = None
        if old_date and current_date < old_date:
            raise RuntimeError(
                f"The downloaded IDM release ({current_label}) is older than the workbook already present "
                f"({old_current_as_of}). The workbook was not overwritten."
            )
    if old_current_as_of == current_label:
        # Same release rerun: preserve the previous column exactly as it was.
        previous_label = old_previous_as_of or previous_date.strftime("%d %b %Y")
        carry_forward = old_previous_values
    elif old_current_as_of:
        # New release: prior run's current category becomes this run's Previous column.
        previous_label = old_current_as_of
        carry_forward = old_current_values
    else:
        previous_label = previous_date.strftime("%d %b %Y")
        carry_forward = {}

    for i, row_out in enumerate(location_rows):
        source_row = mapping[i]
        state_value = row_out.get("State", "")
        location_value = row_out.get("Location Name", "")
        key = (name_key(state_value), name_key(location_value))
        old_value = carry_forward.get(key)
        row_out["Previous Drought Risk Category"] = old_value or prior_risk_from_mapping(source_row)

    headers = [
        col.format(previous_date=previous_label, current_date=current_label)
        for col in BASE_COLUMNS
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "CDI Location Analysis"
    ws.append(headers)

    for row in location_rows:
        excel_row = []
        for header in headers:
            value = row.get(header)
            if header.startswith("Previous Drought Risk Category"):
                value = row.get("Previous Drought Risk Category")
            elif header.startswith("Drought Risk Category"):
                value = row.get("Drought Risk Category")
            excel_row.append(workbook_value(value))
        ws.append(excel_row)

    style_header(ws)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    ws.sheet_view.showGridLines = False
    add_excel_table(ws, "CDILocationAnalysis")
    set_column_widths(ws, {
        "A": 25, "B": 25, "C": 24, "D": 20, "E": 25, "F": 16,
        "G": 15, "H": 12, "I": 12, "J": 12, "K": 12, "L": 18, "M": 18,
        "N": 15, "O": 15, "P": 12, "Q": 12, "R": 12, "S": 12, "T": 12,
        "U": 14, "V": 14, "W": 27, "X": 22, "Y": 20, "Z": 16, "AA": 16,
        "AB": 16, "AC": 18, "AD": 18, "AE": 18, "AF": 18, "AG": 18,
        "AH": 18, "AI": 18, "AJ": 18, "AK": 18,
    })
    # Date-aware category fields are highlighted for quick scanning.
    for row_idx in range(2, ws.max_row + 1):
        cell = ws.cell(row_idx, 2)
        value = cell.value
        if value == "High":
            cell.fill = PatternFill("solid", fgColor="F4CCCC")
        elif value == "Medium":
            cell.fill = PatternFill("solid", fgColor="FCE5CD")
        elif value == "Low":
            cell.fill = PatternFill("solid", fgColor="D9EAD3")
        elif value == "Data Review Required":
            cell.fill = PatternFill("solid", fgColor="FFF2CC")
        for col_idx in list(range(8, 17)) + list(range(18, len(headers) + 1)):
            ws.cell(row_idx, col_idx).number_format = "0.000"

    # District Data & Quality: one row per latest matched district.
    district_ws = wb.create_sheet("District Data & Quality")
    district_headers = [
        "State", "Latest IDM District", "LGD Code", "Location Count",
        "Current CDI Mean", "% Area No Drought", "% Area D0", "% Area D1",
        "% Area D2", "% Area D3", "% Area D4", "% Area D0-D4", "% Area D2-D4",
        "Grid Data Availability (%)", "Valid Raster Nodes", "Mapped Raster Nodes",
        "CDI Grid Cells (0.25°)", "Historical Trend Screen",
        "CDI Change vs 4 Previous Observations", "Drought-Area Change (in pp)",
        "SPI 3-Month Mean", "SRI 3-Month Mean", "SSMI 3-Month Mean",
        "CDI Forecast 7-Day Mean", "CDI Forecast 7-Day % Area D0-D4",
        "CDI Forecast 7-Day % Area D2-D4", "CDI Forecast 15-Day Mean",
        "CDI Forecast 15-Day % Area D0-D4", "CDI Forecast 15-Day % Area D2-D4",
        "CDI Forecast 30-Day Mean", "CDI Forecast 30-Day % Area D0-D4",
        "CDI Forecast 30-Day % Area D2-D4", "Drought Risk Category",
        "Data Quality Flag",
    ]
    district_ws.append(district_headers)
    for key in sorted(district_rollup):
        d = district_rollup[key]
        f7, f15, f30 = d["forecast_7"], d["forecast_15"], d["forecast_30"]
        district_ws.append([
            d["state"], d["district"], d.get("lgd"), d["location_count"],
            d["current_cdi_mean"], d["none_pct"], d["d0_pct"], d["d1_pct"],
            d["d2_pct"], d["d3_pct"], d["d4_pct"], d["d0_d4_pct"], d["d2_d4_pct"],
            d["grid_availability_pct"], d["valid_nodes"], d["mapped_nodes"], d["grid_cells"],
            d["historical_trend"], d["cdi_change_4_obs"], d["drought_area_change_pp"],
            d["spi_3m_mean"], d["sri_3m_mean"], d["ssmi_3m_mean"],
            f7["mean"], f7["d0_d4"], f7["d2_d4"],
            f15["mean"], f15["d0_d4"], f15["d2_d4"],
            f30["mean"], f30["d0_d4"], f30["d2_d4"],
            d["risk_category"], d["data_quality_flag"],
        ])
    style_header(district_ws)
    district_ws.freeze_panes = "A2"
    district_ws.auto_filter.ref = f"A1:{get_column_letter(district_ws.max_column)}{district_ws.max_row}"
    district_ws.sheet_view.showGridLines = False
    add_excel_table(district_ws, "DistrictDataQuality")
    set_column_widths(district_ws, {
        "A": 20, "B": 28, "C": 12, "D": 18, "E": 15, "F": 16, "G": 12,
        "H": 12, "I": 12, "J": 12, "K": 12, "L": 14, "M": 14, "N": 20,
        "O": 16, "P": 16, "Q": 18, "R": 26, "S": 22, "T": 20, "U": 16,
        "V": 16, "W": 16, "X": 18, "Y": 18, "Z": 18, "AA": 18, "AB": 18,
        "AC": 18, "AD": 18, "AE": 18, "AF": 18, "AG": 22, "AH": 22,
    })

    # Mapping Review is kept separate from the main sheet so the familiar location
    # template stays clean, while users can resolve unverified/proxy mappings.
    review_ws = wb.create_sheet("Mapping Review")
    review_headers = list(mapping_review[0].keys()) if mapping_review else [
        "Location Code", "Location Name", "State", "District",
        "IDM District Override", "Latest IDM District Used", "Original Mapping Status",
        "Original Mapping Method", "District Mapping Basis", "Mapping Note",
        "Indicative District Risk", "Location Risk Category", "Data Quality Flag",
    ]
    review_ws.append(review_headers)
    for row in mapping_review:
        review_ws.append([workbook_value(row.get(header)) for header in review_headers])
    style_header(review_ws)
    review_ws.freeze_panes = "A2"
    review_ws.sheet_view.showGridLines = False
    if mapping_review:
        review_ws.auto_filter.ref = f"A1:{get_column_letter(review_ws.max_column)}{review_ws.max_row}"
        add_excel_table(review_ws, "MappingReview")
    set_column_widths(review_ws, {
        "A": 13, "B": 26, "C": 20, "D": 24, "E": 25, "F": 26,
        "G": 28, "H": 32, "I": 34, "J": 48, "K": 28, "L": 30, "M": 22,
    })

    # Run Info records the release, methodology and source attribution.
    info_ws = wb.create_sheet("Run Info")
    info_ws.append(["Item", "Value"])
    info_rows = [
        ("Workbook purpose", "District-linked CDI drought analysis using public India Drought Monitor data."),
        ("IDM release date", current_label),
        ("Historical comparison date", previous_date.strftime("%d %b %Y") + " (four weekly observations earlier)"),
        ("Mapped location rows", len(location_rows)),
        ("Matched districts", len(district_rollup)),
        ("States downloaded", source_info.get("state_count")),
        ("Rows requiring mapping/data review", len(mapping_review)),
        ("Grid method", "IDM 0.25° CDI grid sampled at the IDM 0.0625° district raster nodes. Each raster node is assigned to the nearest 0.25° CDI grid coordinate using Python round(), matching the IDM district builder."),
        ("CDI classes", "CDI > -0.5: No D0-D4; > -0.8: D0; > -1.3: D1; > -1.6: D2; > -2.0: D3; otherwise D4."),
        ("Trend screen", "Compared with the fourth prior weekly observation: DETERIORATING if ΔCDI ≤ -0.20 OR D0-D4 share rises by at least 10 pp; IMPROVING if ΔCDI ≥ +0.20 OR D0-D4 share falls by at least 10 pp; MIXED if both; otherwise STABLE_OR_SMALL_CHANGE."),
        ("High risk", "D0-D4 ≥ 50% AND D2-D4 ≥ 20%; OR mean CDI ≤ -1.6; OR mean CDI ≤ -1.3 with DETERIORATING trend."),
        ("Medium risk", "D0-D4 ≥ 30% AND D2-D4 ≥ 10%; OR DETERIORATING trend. Applied only after the data-quality gate."),
        ("Low risk", "Does not meet High or Medium criteria, with acceptable data support."),
        ("Data quality gate", "Fewer than 3 distinct valid 0.25° CDI grid cells or missing CDI metrics results in Data Review Required. The 3-cell rule is an analytical screening rule, not an official IDM threshold."),
        ("Previous category", "On the first run, the Previous Risk column uses a value supplied in the input CSV when available. On later runs, it carries forward the prior workbook's current category when the release date advances."),
        ("IDM data download page", IDM_DOWNLOAD_PAGE),
        ("IDM district-grid method source", IDM_METHOD_SOURCE),
        ("IDM source repository", "https://github.com/wcl-iitgn/IndianDroughtMonitor"),
        ("IDM licence / attribution", "Creative Commons Attribution 4.0 International (CC BY 4.0). Attribute Water and Climate Lab, IIT Gandhinagar, India Drought Monitor."),
        ("Run timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Refresh instructions", "Run: python cdi_drought_analysis.py --mapping location_mapping.csv. Keep the previous output workbook in the same folder between runs so the previous risk category carries forward."),
    ]
    for item in info_rows:
        info_ws.append(list(item))
    style_header(info_ws)
    info_ws.freeze_panes = "A2"
    info_ws.sheet_view.showGridLines = False
    set_column_widths(info_ws, {"A": 30, "B": 120})
    for row_idx in range(2, info_ws.max_row + 1):
        info_ws.cell(row_idx, 2).alignment = Alignment(vertical="top", wrap_text=True)
        info_ws.row_dimensions[row_idx].height = 34

    # The main analysis sheet is active when the workbook opens.
    wb.active = 0
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def self_test() -> None:
    assert classify_cdi(0.0) == "none"
    assert classify_cdi(-0.5) == "d0"
    assert classify_cdi(-0.8) == "d1"
    assert classify_cdi(-1.3) == "d2"
    assert classify_cdi(-1.6) == "d3"
    assert classify_cdi(-2.0) == "d4"
    assert historical_trend(-1.0, -0.7, 60.0, 40.0)[0] == "DETERIORATING"
    assert historical_trend(-0.5, -0.8, 20.0, 40.0)[0] == "IMPROVING"
    assert risk_category(-1.7, 35, 12, "STABLE_OR_SMALL_CHANGE", 5)[0] == "High"
    assert risk_category(-1.0, 40, 15, "STABLE_OR_SMALL_CHANGE", 5)[0] == "Medium"
    assert risk_category(0.1, 10, 0, "STABLE_OR_SMALL_CHANGE", 2)[0] == "Data Review Required"
    assert name_key("Jammu & Kashmir") == name_key("Jammu and Kashmir")
    log("Self-test passed.")


def main() -> int:
    parser = argparse.ArgumentParser(description="Analyse district-level CDI drought indicators using public IDM data.")
    parser.add_argument("--mapping", type=Path, default=None, help="CSV containing State, District and Location Name, plus optional mapping fields.")
    parser.add_argument("--output", type=Path, default=None, help=f"Output workbook path (default: script folder/{OUTPUT_NAME}).")
    parser.add_argument("--self-test", action="store_true", help="Run local logic checks without downloading files.")
    args = parser.parse_args()
    if args.self_test:
        self_test()
        return 0

    script_dir = Path(__file__).resolve().parent
    output_path = (args.output or (script_dir / OUTPUT_NAME)).expanduser().resolve()
    mapping_path = args.mapping.expanduser().resolve() if args.mapping else None
    mapping = load_mapping(mapping_path)

    log("Downloading the IDM release index and national weekly time series")
    state_index = fetch_json("data/districts/index.json")
    timeseries_text = download_text("data/India_Drought_Area_Timeseries.txt")
    weekly_dates = parse_timeseries_dates(timeseries_text)
    current_date = weekly_dates[-1]
    previous_date = weekly_dates[-5]
    index_date_text = state_index.get("week_ending")
    if index_date_text:
        index_date = date.fromisoformat(index_date_text)
        if index_date != current_date:
            raise RuntimeError(
                f"IDM source release mismatch: district index says {index_date}, but national time series says {current_date}. "
                "No workbook was generated, to avoid mixing release dates. Try again when IDM files are aligned."
            )
    log(f"Latest IDM release: {current_date.isoformat()} (trend comparison: {previous_date.isoformat()})")

    files = {
        "current": "data/Current_CDI.txt",
        "previous": f"data/Drough_TS/CDI_{grid_date_text(previous_date)}.txt",
        "forecast_7": "data/Future_CDI_7day.txt",
        "forecast_15": "data/Future_CDI_15day.txt",
        "forecast_30": "data/Future_CDI_30day.txt",
        "spi": "data/SPI_3month.txt",
        "sri": "data/SRI_3month.txt",
        "ssmi": "data/SSMI_3month.txt",
    }
    grids: dict[str, dict[tuple[float, float], float]] = {}
    for key, remote_path in files.items():
        grids[key] = load_numeric_grid(download_text(remote_path), key)

    log("Computing district indicators from the downloaded IDM raster-node maps")
    district_metrics, source_info = collect_all_district_metrics(mapping, state_index, grids)
    location_rows, mapping_review, district_rollup = map_location_rows(mapping, state_index, district_metrics)

    # Preserve the input order so prior-category carry-forward remains deterministic.
    matched = sum(1 for row in location_rows if row.get("Matched District Metric"))
    review_count = sum(1 for row in location_rows if row.get("Drought Risk Category") == "Data Review Required")
    risk_counts = Counter(row.get("Drought Risk Category") for row in location_rows)
    log(f"Location rows: {len(location_rows):,}; mapped to current IDM districts: {matched:,}; review required: {review_count:,}")
    log("Risk categories: " + ", ".join(f"{key}: {value:,}" for key, value in sorted(risk_counts.items())))

    build_workbook(
        location_rows=location_rows,
        mapping=mapping,
        mapping_review=mapping_review,
        district_rollup=district_rollup,
        current_date=current_date,
        previous_date=previous_date,
        output_path=output_path,
        mapping_path=mapping_path,
        source_info=source_info,
    )
    log(f"Excel generated: {output_path}")
    log("Main sheet: CDI Location Analysis | Supporting tabs: District Data & Quality, Mapping Review, Run Info")
    log("Attribution: Water and Climate Lab, IIT Gandhinagar, India Drought Monitor (CC BY 4.0).")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        raise SystemExit("Interrupted by user.")
    except Exception as exc:
        print(f"\nERROR: {exc}", file=sys.stderr)
        print("No workbook should be treated as current unless this run completes successfully.", file=sys.stderr)
        raise SystemExit(1)