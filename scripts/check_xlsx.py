# -*- coding: utf-8 -*-
"""Step 4. Check that the Excel formulas give the same numbers as the Python calculation.

Each workbook (English and Ukrainian) is evaluated independently with the `formulas` library (no Excel needed) and compared with
data/results/ (denominators, shares, indices, inequality measures, factors, farm gap, Spearman correlations, medians of
the frontline and other oblasts). Values computed in Python and the charts are not checked.

    python scripts/check_xlsx.py                # both workbooks
    python scripts/check_xlsx.py --lang en      # or --lang uk
"""
import json
import re
import shutil
import tempfile
from pathlib import Path

import formulas
import pandas as pd

from translations import WORKBOOK_NAME, languages_from_args, translator

HERE = Path(__file__).resolve().parent
RESULTS_DIR = HERE.parent / "data" / "results"
TECH = ["ROBOTICS", "MAC_ROB_PPP", "BAND_SPRAY_PPP", "VAR_RATE_TECH", "PREC_MON_CROPS", "SOIL_ANALYSIS",
        "MON_ANIMALS", "AUTO_FEED_SYS", "AUTO_REG_CLIMATE", "MILK_ROBOTS"]
TECH_COLUMNS = "BCDEFGHIJK"      # Excel columns of the ten technologies on the sheet Частки (shares)
FIRST_DATA_ROW = 5               # first data row on every sheet checked here


def evaluate_workbook(workbook_path):
    """Evaluate all formulas of the workbook; returns {(SHEET NAME, cell): value}."""
    workbook_copy = Path(tempfile.mkdtemp()) / "wb.xlsx"
    shutil.copy(workbook_path, workbook_copy)
    solution = formulas.ExcelModel().loads(str(workbook_copy)).finish().calculate()
    excel_values = {}
    for address, value in solution.items():
        address_match = re.match(r"'\[wb\.xlsx\](.+)'!([A-Z]+\d+)$", address)
        if not address_match:
            continue
        sheet, cell_ref = address_match.group(1).upper(), address_match.group(2)
        try:
            value = value.value[0, 0]
        except Exception:
            pass
        try:
            excel_values[(sheet, cell_ref)] = float(value)
        except (TypeError, ValueError):
            excel_values[(sheet, cell_ref)] = str(value)
    return excel_values


# ------------------------------------------------------------------ Python results
table1_shares = pd.read_csv(RESULTS_DIR / "table1_shares_by_oblast.csv", index_col=0)
table2_inequality = pd.read_csv(RESULTS_DIR / "table2_inequality.csv")
factors = pd.read_csv(RESULTS_DIR / "factors.csv", index_col=0)
farm_gap = pd.read_csv(RESULTS_DIR / "table_gap_farms_vs_other.csv", index_col=0)
correlations = pd.read_csv(RESULTS_DIR / "table_correlations.csv")
results = json.loads((RESULTS_DIR / "results.json").read_text(encoding="utf-8"))
OBLASTS = list(table1_shares.index)


def check_workbook(language):
    """Compare the workbook in one language with the Python results; returns the number of mismatches."""
    tr = translator(language)                                # sheet names differ between the languages
    excel_values = evaluate_workbook(HERE.parent / "excel" / WORKBOOK_NAME[language])
    mismatches, n_checked = [], 0

    def excel_value(sheet, cell_ref):
        return excel_values.get((sheet.upper(), cell_ref))

    def compare(label, excel, python, tolerance):
        nonlocal n_checked
        n_checked += 1
        if excel is None or isinstance(excel, str) or abs(excel - python) > tolerance:
            mismatches.append((label, excel, python))

    # ------------------------------------------------------------------ oblast-level values
    FACTOR_COLUMNS = list(zip("BCDEFGHIJ", ["large_1000ha_pct", "small_lt50ha_pct", "tractors_per_ent",
                                            "tractors_100hp_pct", "feed_distr_per_100_tractors", "farms_pct",
                                            "labour_prod_2025", "capinv_per_ent_2023_25", "war_intensity"]))
    for position, oblast in enumerate(OBLASTS):
        row = FIRST_DATA_ROW + position
        compare(f"D {oblast}", excel_value(tr("Знаменники"), f"B{row}"), table1_shares.loc[oblast, "D_enterprises"], 0.5)
        for tech_column, tech in zip(TECH_COLUMNS, TECH):
            compare(f"частка {oblast} {tech}", excel_value(tr("Частки"), f"{tech_column}{row}"),
                    table1_shares.loc[oblast, tech], 0.006)
        compare(f"рослинн. індекс {oblast}", excel_value(tr("LQ_індекси"), f"L{row}"), factors.loc[oblast, "crop_index"], 0.0006)
        compare(f"тварин. індекс {oblast}", excel_value(tr("LQ_індекси"), f"M{row}"), factors.loc[oblast, "live_index"], 0.0006)
        for factor_column, factor in FACTOR_COLUMNS:
            python_value = factors.loc[oblast, factor]
            workbook_value = excel_value(tr("Чинники"), f"{factor_column}{row}")
            if pd.isna(python_value):
                n_checked += 1
                if workbook_value not in ("", None, "empty"):
                    mismatches.append((f"{factor} {oblast} (має бути порожньо)", workbook_value, python_value))
            else:
                compare(f"{factor} {oblast}", workbook_value, python_value, 0.0006 * max(1, abs(python_value)))
        compare(f"розрив {oblast}", excel_value(tr("Фермерські_розрив"), f"P{row}"),
                farm_gap.loc[oblast, "ratio_other_to_farms"], 0.006)

    # ------------------------------------------------------------------ inequality (one row per technology)
    INEQUALITY_COLUMNS = [("B", "users_23", 0.5), ("C", "share_23_pct", 0.006), ("G", "cv", 0.006),
                          ("H", "gini", 0.0006), ("I", "hoover", 0.0006), ("J", "hhi_users", 0.0006),
                          ("K", "top5_users_share", 0.0006), ("L", "small_regions_lt4", 0.1)]
    for position, tech_row in table2_inequality.iterrows():
        row = FIRST_DATA_ROW + position
        for column, key, tolerance in INEQUALITY_COLUMNS:
            compare(f"{key} {tech_row.tech}", excel_value(tr("Нерівномірність"), f"{column}{row}"), tech_row[key], tolerance)

    # ------------------------------------------------------------------ Spearman correlations
    for position, pair in correlations.iterrows():
        row = FIRST_DATA_ROW + position
        compare(f"rho {pair.y}~{pair.x}", excel_value(tr("Кореляції"), f"D{row}"), pair.rho, 0.0006)
        compare(f"p {pair.y}~{pair.x}", excel_value(tr("Кореляції"), f"F{row}"), pair.p, 0.00006 + 1e-3 * pair.p)
        compare(f"n {pair.y}~{pair.x}", excel_value(tr("Кореляції"), f"C{row}"), pair.n, 0.1)

    # ------------------------------------------------------------------ summary cells
    farm_gap_summary = results["farm_gap_regions"]
    compare("медіана розриву", excel_value(tr("Фермерські_розрив"), "B31"), farm_gap_summary["median_ratio"], 0.006)
    compare("областей з розривом > 1", excel_value(tr("Фермерські_розрив"), "B32"), farm_gap_summary["regions_ratio_gt1"], 0.1)
    frontline_test = results["frontline_test"]
    compare("медіана тварин., прифронтові", excel_value(tr("Чинники"), "O29"),
            frontline_test["live_index"]["frontline_median"], 0.006)
    compare("медіана тварин., інші", excel_value(tr("Чинники"), "P29"), frontline_test["live_index"]["rear_median"], 0.006)

    print(f"{WORKBOOK_NAME[language]}: checked {n_checked} values against data/results/; mismatches: {len(mismatches)}")
    for mismatch in mismatches[:40]:
        print("  ", mismatch)
    return len(mismatches)


n_mismatches = sum([check_workbook(language) for language in languages_from_args()])
raise SystemExit(1 if n_mismatches else 0)
