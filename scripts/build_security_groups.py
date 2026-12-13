# -*- coding: utf-8 -*-
"""Step 1b (run after build_data.py). Classify oblasts by security situation from the official list of territories of hostilities.

Source: List of territories where hostilities are (were) conducted or temporarily occupied by the russian
federation, approved by Order of the Ministry for Development of Communities and Territories of Ukraine
No. 376 of 28 February 2025, as amended by Order No. 1151 of 15 July 2025 (data/raw/perelik-nakaz-1151-vid-15-lypnja-2025.pdf).

    python scripts/build_security_groups.py            # uses data/raw/perelik_376_1151.csv
    python scripts/build_security_groups.py --pdf      # re-extracts that CSV from the PDF first (needs pypdf)

Rule (baseline): an oblast is "frontline" if at least one of its territorial units is listed as a territory of
active hostilities (sections I.2 and I.3 of the list) or as temporarily occupied (section II) for a period that
overlaps calendar year 2025 (start <= 31.12.2025 and no end date or end >= 01.01.2025). Territories of *possible*
hostilities (section I.1) do not count. The list reflects the state as of 15 July 2025.
Intensity: war_intensity = share of the oblast's hromadas (territorial communities, KATOTTG codifier of
21.07.2025, data/raw/kodifikator-21-07-2025.xlsx) with at least one unit listed as active hostilities or occupied in
2025. A hromada counts once, whether the whole hromada or one of its settlements is listed.
Output: data/source/regions_security.csv (24 oblasts; Kyiv city, Sevastopol and the Autonomous Republic of Crimea are
left out), data/source/raions_security.csv (raions with at least one listed unit, for reference).
"""
import datetime as dt
import json
import re
import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
LIST_PDF = RAW_DIR / "perelik-nakaz-1151-vid-15-lypnja-2025.pdf"
LIST_CSV = RAW_DIR / "perelik_376_1151.csv"
CODIFIER_XLSX = RAW_DIR / "kodifikator-21-07-2025.xlsx"   # official KATOTTG codifier, Ministry for Development
SOURCE_DIR = ROOT / "data" / "source"
UKRAINE_CODE = "UA00000000000000000"
YEAR_START, YEAR_END = dt.date(2025, 1, 1), dt.date(2025, 12, 31)
SECTION_NAME = {"possible": "I.1 можливі бойові дії", "active": "I.2 активні бойові дії",
                "active_eres": "I.3 активні бойові дії (з функціонуванням державних е-ресурсів)",
                "occupied": "II тимчасово окуповані"}
DATE_PATTERN = r"\d{2}\.\d{2}\.+\d{4}"   # tolerates the typo "22.05..2023" in the source


def extract_from_pdf():
    """Parse the PDF into one row per listed territorial unit: code, section, name, start and end dates."""
    from pypdf import PdfReader
    pdf_lines = "\n".join(page.extract_text() or "" for page in PdfReader(str(LIST_PDF)).pages).split("\n")
    section, entries, current_entry = None, [], None
    for raw_line in pdf_lines:
        line = raw_line.strip()
        if line.startswith("1. Території можливих бойових дій"):
            section = "possible"
        elif line.startswith("2. Території активних бойових дій"):
            section = "active"
        elif line.startswith("3. Території активних бойових дій, на яких функціонують"):
            section = "active_eres"
        elif line.startswith("ІІ. Тимчасово окуповані"):
            section = "occupied"
        code_match = re.match(r"(UA\d{17})\s*(.*)", line)
        is_table_header = re.search(r"ОБЛАСТЬ|район\s*$|^Код|Найменування|Дата|^\d+$|Території|Тимчасово окуповані", line)
        if code_match and section:
            current_entry = {"code": code_match.group(1), "section": section, "text": code_match.group(2)}
            entries.append(current_entry)
        elif (current_entry is not None and line and not is_table_header
              and not re.search(DATE_PATTERN, current_entry["text"])):
            current_entry["text"] += " " + line          # name or dates wrapped onto the next line(s)
    units = []
    for entry in entries:
        dates = [re.sub(r"\.+", ".", found) for found in re.findall(DATE_PATTERN, entry["text"])]
        name = re.sub(r"\s*" + DATE_PATTERN + ".*$", "", entry["text"]).strip()
        units.append({"code": entry["code"], "oblast_code": entry["code"][:4], "raion_code": entry["code"][:6],
                      "section": entry["section"], "name": name, "start": dates[0] if dates else "",
                      "end": dates[1] if len(dates) > 1 else ""})
    pd.DataFrame(units).to_csv(LIST_CSV, index=False)
    print(f"{LIST_CSV.relative_to(ROOT)}: {len(units)} rows")


def parse_date(text):
    return dt.datetime.strptime(text, "%d.%m.%Y").date() if isinstance(text, str) and text else None


# ------------------------------------------------------------------ listed territorial units
if "--pdf" in sys.argv or not LIST_CSV.exists():
    extract_from_pdf()
listed_units = pd.read_csv(LIST_CSV, dtype=str).fillna("")
listed_units["start_date"] = listed_units.start.map(parse_date)
listed_units["end_date"] = listed_units.end.map(parse_date)
listed_units["in_2025"] = listed_units.apply(
    lambda unit: unit.start_date is not None and unit.start_date <= YEAR_END
    and (unit.end_date is None or unit.end_date >= YEAR_START), axis=1)
listed_units["counts"] = listed_units.section.isin(["active", "active_eres", "occupied"]) & listed_units.in_2025

# ------------------------------------------------------------------ oblast and raion names
region_labels = json.loads((RAW_DIR / "DF_AGR_MACHINERY_AVAILABILITY_labels.json")
                           .read_text(encoding="utf-8"))["REGION"]["codes"]
oblast_codes_full = {code for code, label in region_labels.items() if label.get("parent") == UKRAINE_CODE}
oblast_by_code = {code[:4]: label for code, label in region_labels.items() if code in oblast_codes_full}
raion_by_code = {code[:6]: label for code, label in region_labels.items() if label.get("parent") in oblast_codes_full}

# ------------------------------------------------------------------ hromadas from the codifier
# Hromadas (territorial communities) per oblast from the official codifier (KATOTTG, version of 21.07.2025).
# A listed unit is a hromada (level 3), a settlement inside a hromada (level 4/5) or a whole raion (level 2).
codifier = pd.read_excel(CODIFIER_XLSX, header=None, skiprows=4, dtype=str)
codifier.columns = ["level1", "level2", "level3", "level4", "level5", "category", "name"]
hromadas = codifier.loc[codifier.category == "H", ["level1", "level2", "level3"]].drop_duplicates("level3")
hromada_codes = set(hromadas.level3)
hromada_of_settlement = {settlement: row.level3 for row in codifier.itertuples()
                         for settlement in (row.level4, row.level5) if isinstance(settlement, str)}
hromadas_by_raion = hromadas.groupby("level2").level3.apply(list).to_dict()


def hromadas_covered(unit_code):
    """Hromadas covered by a listed unit (a raion-level entry covers all hromadas of the raion)."""
    if unit_code in hromada_codes:
        return [unit_code]
    if unit_code in hromada_of_settlement:
        return [hromada_of_settlement[unit_code]]
    return hromadas_by_raion.get(unit_code, [])


affected_hromadas = {hromada for unit_code in listed_units.loc[listed_units.counts, "code"]
                     for hromada in hromadas_covered(unit_code)}

# ------------------------------------------------------------------ oblast table
oblast_rows = []
for oblast_code, oblast in oblast_by_code.items():
    if oblast["uk"] in ("Київ", "Севастополь", "Автономна Республіка Крим"):
        continue
    oblast_units = listed_units[listed_units.oblast_code == oblast_code]
    counted_units = oblast_units[oblast_units.counts]
    basis = "; ".join(f"{SECTION_NAME[section]}: {n_units} од."
                      for section, n_units in counted_units.section.value_counts().items())
    n_possible = int((oblast_units.section.eq("possible") & oblast_units.in_2025).sum())
    oblast_hromadas = hromadas.loc[hromadas.level3.str[:4] == oblast_code, "level3"]
    n_affected = int(oblast_hromadas.isin(affected_hromadas).sum())
    oblast_rows.append({
        "region_uk": oblast["uk"], "region_en": oblast["en"],
        "security_group": "frontline" if len(counted_units) else "rear",
        "hromadas_total": len(oblast_hromadas), "hromadas_active_or_occupied_2025": n_affected,
        "war_intensity": round(n_affected / len(oblast_hromadas), 4),
        "units_active_or_occupied_2025": len(counted_units), "units_possible_2025": n_possible,
        "basis": basis or ("лише території можливих бойових дій" if n_possible else "")})
pd.DataFrame(oblast_rows).sort_values("region_uk").to_csv(SOURCE_DIR / "regions_security.csv", index=False)

# ------------------------------------------------------------------ raion table (reference only)
raion_table = listed_units.groupby("raion_code").agg(
    units_active_or_occupied_2025=("counts", "sum"),
    units_possible_2025=("in_2025", lambda in_2025: int(
        (in_2025 & listed_units.loc[in_2025.index, "section"].eq("possible")).sum())))
raion_table["raion_uk"] = raion_table.index.map(lambda code: raion_by_code.get(code, {}).get("uk", ""))
raion_table["oblast_uk"] = raion_table.index.map(lambda code: oblast_by_code.get(code[:4], {}).get("uk", ""))
raion_table["security_group"] = raion_table.units_active_or_occupied_2025.gt(0).map(
    {True: "frontline", False: "possible_only"})
raion_table.reset_index().to_csv(SOURCE_DIR / "raions_security.csv", index=False)

frontline_oblasts = sorted((row for row in oblast_rows if row["security_group"] == "frontline"),
                           key=lambda row: -row["war_intensity"])
print("frontline oblasts:", "; ".join(
    f"{row['region_uk']} {row['hromadas_active_or_occupied_2025']}/{row['hromadas_total']}"
    for row in frontline_oblasts))
