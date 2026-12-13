# -*- coding: utf-8 -*-
"""Optional. Download the four main datasets again from the live API of the State Statistics Service of Ukraine
and compare them with the copies in data/raw/. The livestock dataset (DF_STOCKBREEDING_FODDER_A, used only in a
sensitivity check) is not covered.

    python scripts/run_api.py              # all four datasets (the machinery dataset is ~110 MB)
    python scripts/run_api.py labour       # only datasets whose name contains "labour" (or "area", "machinery", ...)

Downloads go to data/api_snapshot/ (ignored by git). The main pipeline (run_all.py) never uses the network.
The statistics service may revise its data; a difference therefore means "the live data changed since
9 October 2026", not necessarily an error. The comparison covers the indicators and years used in the paper,
for all regions and breakdowns present in the data.
"""
import io
import sys
import urllib.request
import zipfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
SNAPSHOT_DIR = ROOT / "data" / "api_snapshot"
API_BASE_URL = "https://stat.gov.ua/sdmx/workspaces/default:integration/registry/sdmx/3.0/data/dataflow/SSSU"
ACCEPT = "application/vnd.sdmx.data+csv;version=2.0.0"
KEY_COLUMNS = ["INDICATOR", "REGION", "BREAKDOWN_CATEGORY", "BREAKDOWN", "FARM_TYPE", "SIZE_AREA", "BASE",
               "TYPES_AGR_PROD", "COST_DIRECTION", "BASE_PERIOD", "TIME_PERIOD"]

# name: (dataflow, series key, file in data/raw, filter that keeps the indicators and years used in the paper)
DATASETS = {
    "machinery": ("DF_AGR_MACHINERY_AVAILABILITY", "*", "DF_AGR_MACHINERY_AVAILABILITY.csv.zip",
                  lambda table: table[(table.TIME_PERIOD == 2025)
                                      & table.INDICATOR.isin(["IFS_MAC_EQU_TEX_NR", "IFS_MAC_EQU_NR_END"])]),
    "area": ("DF_AREA_HARVESTS_CROP_YIELD_A", "NMBR_ENTERPRISE.*.*.*.*.*.*.*.*",
             "DF_AREA_HARVESTS_CROP_YIELD_A_NMBR_ENTERPRISE.csv",
             lambda table: table[(table.TIME_PERIOD == 2025) & (table.BREAKDOWN == "LAND_AGRI")]),
    "labour": ("DF_LABOR_PRODUCTIVITY_AGRICULTURAL_ENTERPRISES", "*",
               "DF_LABOR_PRODUCTIVITY_AGRICULTURAL_ENTERPRISES.csv",
               lambda table: table[table.BASE == "PER_EMP"]),
    "investment": ("DF_CAPITAL_INVESTMENTS_A", "*.*.*.*.*.01.*.*", "DF_CAPITAL_INVESTMENTS_A_NACE_01.csv",
                   lambda table: table[(table.INDICATOR == "CAP_INV_UAH") & (table.BREAKDOWN_CATEGORY == "_T")
                                       & (table.COST_DIRECTION == "_T") & table.TIME_PERIOD.between(2018, 2025)]),
}


def read_raw(file_name):
    path = RAW_DIR / file_name
    if path.suffix == ".zip":
        with zipfile.ZipFile(path) as archive:
            with archive.open(archive.namelist()[0]) as csv_file:
                return pd.read_csv(csv_file, low_memory=False)
    return pd.read_csv(path, low_memory=False)


def main():
    selected = [arg.lower() for arg in sys.argv[1:]]
    SNAPSHOT_DIR.mkdir(parents=True, exist_ok=True)
    for name, (dataflow, series_key, raw_file, keep_used_rows) in DATASETS.items():
        if selected and not any(word in name for word in selected):
            continue
        url = f"{API_BASE_URL}/{dataflow}/~/{series_key}"
        print(f"\n{name}: GET {url}")
        request = urllib.request.Request(url, headers={"Accept": ACCEPT, "User-Agent": "replication-script"})
        with urllib.request.urlopen(request, timeout=600) as response:
            body = response.read()
        snapshot_file = SNAPSHOT_DIR / f"{dataflow}.csv"
        snapshot_file.write_bytes(body)
        live_rows = keep_used_rows(pd.read_csv(io.BytesIO(body), low_memory=False))
        raw_rows = keep_used_rows(read_raw(raw_file))
        join_keys = [col for col in KEY_COLUMNS if col in raw_rows.columns and col in live_rows.columns]
        merged = raw_rows.merge(live_rows, on=join_keys, how="outer", suffixes=("_raw", "_live"), indicator=True)
        in_both = merged[merged._merge == "both"]
        unchanged = ((in_both.OBS_VALUE_raw == in_both.OBS_VALUE_live)
                     | (in_both.OBS_VALUE_raw.isna() & in_both.OBS_VALUE_live.isna()))
        print(f"  saved {snapshot_file.relative_to(ROOT)} ({len(body) / 1e6:.1f} MB); rows used in the paper: "
              f"{len(raw_rows)}; only in data/raw: {(merged._merge == 'left_only').sum()}; "
              f"only live: {(merged._merge == 'right_only').sum()}; values changed: {(~unchanged).sum()}")


if __name__ == "__main__":
    main()
