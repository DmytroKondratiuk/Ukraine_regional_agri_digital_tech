# -*- coding: utf-8 -*-
"""Step 1. Extract the tables used in the paper from the original API responses in data/raw/.

Input:  data/raw/ (State Statistics Service of Ukraine, SDMX 3.0 API, downloaded 9 October 2026, the livestock
        dataset 12 December 2026; see MANIFEST.json)
Output: data/source/*.csv  (values are copied unchanged; only the rows for Ukraine and the oblasts are kept: 2025 for
        technology users, machinery and land; 2020-2025 for labour productivity; 2018-2025 for capital investment;
        2023-2024 for livestock enterprises)

    python scripts/build_data.py

data/source/regions_security.csv and raions_security.csv are NOT produced here: they are built by
build_security_groups.py (see README).
"""
import json
import zipfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
SOURCE_DIR = ROOT / "data" / "source"
SOURCE_DIR.mkdir(parents=True, exist_ok=True)
UKRAINE_CODE = "UA00000000000000000"

labels = json.loads((RAW_DIR / "DF_AGR_MACHINERY_AVAILABILITY_labels.json").read_text(encoding="utf-8"))
region_labels = labels["REGION"]["codes"]
oblast_labels = {code: label for code, label in region_labels.items()
                 if label.get("parent") == UKRAINE_CODE}               # first-level regions (KATOTTG)
breakdown_labels = labels["BREAKDOWN"]["codes"]
farm_type_labels = labels["FARM_TYPE"]["codes"]


def region_name_uk(code):
    return "Україна" if code == UKRAINE_CODE else oblast_labels[code]["uk"]


def region_level(code):
    return "national" if code == UKRAINE_CODE else "oblast"


def keep_ukraine_and_oblasts(table):
    return table[table.REGION.isin([UKRAINE_CODE, *oblast_labels])].copy()


# --- machinery dataset (technology users and machinery stock) --------------------------------------------
with zipfile.ZipFile(RAW_DIR / "DF_AGR_MACHINERY_AVAILABILITY.csv.zip") as archive:
    with archive.open("DF_AGR_MACHINERY_AVAILABILITY.csv") as csv_file:
        machinery_raw = pd.read_csv(csv_file, low_memory=False,
                                    usecols=["INDICATOR", "REGION", "BREAKDOWN_CATEGORY", "BREAKDOWN",
                                             "FARM_TYPE", "TIME_PERIOD", "OBS_VALUE", "OBS_FLAG"])
machinery_raw = keep_ukraine_and_oblasts(
    machinery_raw[(machinery_raw.TIME_PERIOD == 2025) & machinery_raw.FARM_TYPE.isin(["ENTERPRISES", "PRIVATE"])])

# 1. Number of agricultural enterprises using innovative equipment and technologies, 2025
tech_users = machinery_raw[(machinery_raw.INDICATOR == "IFS_MAC_EQU_TEX_NR")
                           & (machinery_raw.BREAKDOWN_CATEGORY == "INN_EQUIP")]
tech_counts = pd.DataFrame({
    "year": tech_users.TIME_PERIOD,
    "technology_code": tech_users.BREAKDOWN,
    "technology_label_uk": tech_users.BREAKDOWN.map(lambda code: breakdown_labels[code]["uk"]),
    "technology_label_en": tech_users.BREAKDOWN.map(lambda code: breakdown_labels[code]["en"]),
    "farm_type_code": tech_users.FARM_TYPE,
    "farm_type_label_uk": tech_users.FARM_TYPE.map(lambda code: farm_type_labels[code]["uk"]),
    "region_level": tech_users.REGION.map(region_level),
    "region_code": tech_users.REGION,
    "region_label_uk": tech_users.REGION.map(region_name_uk),
    "value": tech_users.OBS_VALUE,
    "obs_flag": tech_users.OBS_FLAG})
tech_counts.sort_values(["farm_type_code", "region_level", "region_code", "technology_code"]).to_csv(
    SOURCE_DIR / "tech_counts_2025.csv", index=False)

# 2. Machinery stock at the end of 2025
MACHINERY_TYPES = ["TRACTORS", "TRACTORS_MORE100", "COMBINES_GRAINE", "MACHINES_PLANT_PROTECTION",
                   "MACHINERY_SEEDING", "FEED_DISTRIBUTORS", "MILKING_DAIRY_EQUIPMENT", "MANURE_CONVEYERS"]
machinery_stock = machinery_raw[(machinery_raw.INDICATOR == "IFS_MAC_EQU_NR_END")
                                & machinery_raw.BREAKDOWN.isin(MACHINERY_TYPES)]
pd.DataFrame({
    "region_code": machinery_stock.REGION,
    "machinery_code": machinery_stock.BREAKDOWN,
    "farm_type_code": machinery_stock.FARM_TYPE,
    "year": machinery_stock.TIME_PERIOD,
    "value": machinery_stock.OBS_VALUE,
    "obs_flag": machinery_stock.OBS_FLAG,
    "machinery_uk": machinery_stock.BREAKDOWN.map(lambda code: breakdown_labels[code]["uk"]),
    "region_uk": machinery_stock.REGION.map(region_name_uk)}).sort_values(
    ["farm_type_code", "machinery_code", "region_code"]).to_csv(SOURCE_DIR / "machinery_end_2025.csv", index=False)

# 3. Enterprises with agricultural land by land-size group, 2025
land_enterprises = pd.read_csv(RAW_DIR / "DF_AREA_HARVESTS_CROP_YIELD_A_NMBR_ENTERPRISE.csv", low_memory=False)
land_enterprises = keep_ukraine_and_oblasts(
    land_enterprises[(land_enterprises.BREAKDOWN == "LAND_AGRI") & (land_enterprises.TIME_PERIOD == 2025)])
pd.DataFrame({
    "region_code": land_enterprises.REGION,
    "farm_type_code": land_enterprises.FARM_TYPE,
    "size_area": land_enterprises.SIZE_AREA,
    "year": land_enterprises.TIME_PERIOD,
    "value": land_enterprises.OBS_VALUE,
    "obs_flag": land_enterprises.OBS_FLAG,
    "region_uk": land_enterprises.REGION.map(region_name_uk)}).sort_values(
    ["farm_type_code", "region_code", "size_area"]).to_csv(
    SOURCE_DIR / "enterprises_with_land_by_size_2025.csv", index=False)

# 4. Labour productivity (thousand UAH per employed, constant 2021 prices)
labour_productivity = keep_ukraine_and_oblasts(
    pd.read_csv(RAW_DIR / "DF_LABOR_PRODUCTIVITY_AGRICULTURAL_ENTERPRISES.csv", low_memory=False))
labour_productivity = labour_productivity[labour_productivity.BASE == "PER_EMP"]
pd.DataFrame({
    "year": labour_productivity.TIME_PERIOD,
    "production_type_code": labour_productivity.TYPES_AGR_PROD,
    "measure_code": labour_productivity.BASE,
    "region_level": labour_productivity.REGION.map(region_level),
    "region_code": labour_productivity.REGION,
    "region_label_uk": labour_productivity.REGION.map(region_name_uk),
    "value": labour_productivity.OBS_VALUE,
    "obs_flag": labour_productivity.OBS_FLAG}).sort_values(
    ["production_type_code", "region_code", "year"]).to_csv(
    SOURCE_DIR / "labour_productivity_2020_2025.csv", index=False)

# 5. Capital investment, NACE 01, total (thousand UAH, current prices)
capital_investment = keep_ukraine_and_oblasts(
    pd.read_csv(RAW_DIR / "DF_CAPITAL_INVESTMENTS_A_NACE_01.csv", low_memory=False))
capital_investment = capital_investment[(capital_investment.INDICATOR == "CAP_INV_UAH")
                                        & (capital_investment.BREAKDOWN_CATEGORY == "_T")
                                        & (capital_investment.COST_DIRECTION == "_T")
                                        & capital_investment.TIME_PERIOD.between(2018, 2025)]
pd.DataFrame({
    "nace_code": "01",
    "asset_type_code": "_T",
    "region_level": capital_investment.REGION.map(region_level),
    "region_code": capital_investment.REGION,
    "region_label_uk": capital_investment.REGION.map(region_name_uk),
    "year": capital_investment.TIME_PERIOD,
    "value_thousand_uah": capital_investment.OBS_VALUE,
    "obs_flag": capital_investment.OBS_FLAG}).sort_values(
    ["region_code", "year"]).to_csv(SOURCE_DIR / "capital_investments_nace01_2018_2025.csv", index=False)

# 6. Enterprises keeping farm animals of all kinds (livestock survey, 2023-2024; 2024 is the latest year), by oblast
livestock_enterprises = keep_ukraine_and_oblasts(
    pd.read_csv(RAW_DIR / "DF_STOCKBREEDING_FODDER_A_NMBR_ENTERPRISE.csv", low_memory=False))
livestock_enterprises = livestock_enterprises[
    (livestock_enterprises.INDICATOR == "NMBR_ENTERPRISE")
    & (livestock_enterprises.BREAKDOWN == "FARM_ANIMALS_OF_ALL_KINDS")
    & (livestock_enterprises.SIZE == "_T")
    & (livestock_enterprises.FARM_TYPE == "ENTERPRISES")]
pd.DataFrame({
    "farm_type_code": livestock_enterprises.FARM_TYPE,
    "region_level": livestock_enterprises.REGION.map(region_level),
    "region_code": livestock_enterprises.REGION,
    "region_label_uk": livestock_enterprises.REGION.map(region_name_uk),
    "year": livestock_enterprises.TIME_PERIOD,
    "value": livestock_enterprises.OBS_VALUE,
    "obs_flag": livestock_enterprises.OBS_FLAG}).sort_values(["region_code", "year"]).to_csv(
    SOURCE_DIR / "livestock_enterprises_2023_2024.csv", index=False)

# 7. Region labels
pd.DataFrame([{"region_code": code, "region_uk": label["uk"], "region_en": label["en"]}
              for code, label in oblast_labels.items()]).to_csv(SOURCE_DIR / "regions_labels.csv", index=False)
print("data/source:", ", ".join(sorted(path.name for path in SOURCE_DIR.iterdir())))
