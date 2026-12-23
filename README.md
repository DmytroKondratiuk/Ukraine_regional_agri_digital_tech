# Regional differentiation of digital technologies in Ukrainian agricultural enterprises

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25556911.svg)](https://doi.org/10.5281/zenodo.25556911)

**English** | [Українська](README.uk.md)

Replication package for the paper

> Kondratiuk, D. Regional differentiation of digital technologies in Ukrainian agricultural enterprises.

The paper uses the first official regional data on digital technologies in Ukrainian agriculture: the number of agricultural enterprises using ten types of innovative equipment and technologies in 2025, published by the State Statistics Service of Ukraine (Derzhstat) by oblast and separately for private farms. The package contains these data in their original form, the Python scripts that reproduce every number, table and figure of the paper, and an Excel workbook in which the derived indicators are live formulas.

## How to check the results

**Option 1: Python (everything).**

```
python -m venv .venv && source .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python scripts/run_all.py                              # or --lang en / --lang uk
```

The Excel workbook and Figure 2 are produced in English and Ukrainian. `--lang en` or `--lang uk` builds only one language; the calculations do not depend on it. The same option works for `compute_regional.py`, `build_charts_xlsx.py` and `check_xlsx.py`.

`run_all.py` works only with the local files in `data/raw/` (no internet). It rebuilds `data/source/`, `data/results/` and the Excel workbooks, verifies that the workbook formulas give the same numbers as Python, and finally compares the 140 numbers quoted in the text of the paper (`data/results/paper_numbers.json`) with the recomputed ones. It ends with `140 of 140 numbers match.` Random procedures (bootstrap, Monte Carlo) use a fixed seed, so repeated runs give identical results.

**Option 2: Excel (no code).** Open `excel/regional_digital_tech_workbook.xlsx` (the Ukrainian version is `regional_digital_tech_workbook.uk.xlsx`; the data and formulas are the same). Blue cells hold the official values, black cells are formulas: restoration of confidential cells, denominators, shares (Table 1), location quotients and indices, inequality measures (Table 2), the farm gap, regional factors and Spearman correlations with p-values. Figures 1 and 3 are native Excel charts over these formulas; Figure 2 (heatmap) is a colour-scaled table on the sheet Fig2_LQ, and its image for the paper is drawn by `compute_regional.py`. Grey italics mark the few values that Excel cannot compute and that are taken from Python: cluster membership, Mann-Whitney and Wilcoxon tests, partial correlations and Benjamini-Hochberg q-values.

**Option 3: check the data against the live source (optional).** `python scripts/run_api.py` downloads the four main datasets again from the Derzhstat API into `data/api_snapshot/` and reports any difference from `data/raw/`; the livestock dataset, used only in a sensitivity check, is not covered (the machinery dataset is about 110 MB; `python scripts/run_api.py labour area investment` skips it). Derzhstat may revise its data, so a difference means that the live data changed after 9 October 2026.

## Contents

```
data/
  raw/                  original Derzhstat API responses, downloaded 9 October 2026
    MANIFEST.json       request URL, download date, size and SHA-256 of every file
  source/               tables extracted from raw/ by build_data.py (values unchanged)
    regions_security.csv  war intensity and frontline status by oblast (build_security_groups.py), see "Decisions" below
  results/              tables, results.json, paper_numbers.json; figures/ (Figure 2, 300 dpi):
                        fig2_lq_heatmap.png (English), fig2_lq_heatmap.uk.png (Ukrainian)
excel/
  regional_digital_tech_workbook.xlsx     English
  regional_digital_tech_workbook.uk.xlsx  Ukrainian
scripts/
  build_data.py         step 1: data/raw -> data/source
  compute_regional.py   step 2: all calculations of the paper -> data/results
  build_charts_xlsx.py  step 3: Excel workbook with formulas and charts
  check_xlsx.py         step 4: evaluates the workbook formulas and compares them with Python
  run_all.py            runs steps 1–4 and checks the numbers quoted in the paper
  run_api.py            optional: re-downloads the data from the live API and compares
  translations.py       --lang option, file names and English texts of the workbook and Figure 2
```

## Data

| File in `data/raw/` | Derzhstat dataflow | Used for |
|---|---|---|
| `DF_AGR_MACHINERY_AVAILABILITY.csv.zip` | Availability of agricultural machinery (DSS 2.03.07.16) | numerator: enterprises using each technology (`IFS_MAC_EQU_TEX_NR`, `INN_EQUIP`, 2025), all enterprises and private farms; machinery stock (`IFS_MAC_EQU_NR_END`) |
| `DF_AREA_HARVESTS_CROP_YIELD_A_NMBR_ENTERPRISE.csv` | Areas, gross harvests and yields of agricultural crops (DSS 2.03.07.03) | denominator: enterprises with agricultural land, 2025, by land-size group |
| `DF_LABOR_PRODUCTIVITY_AGRICULTURAL_ENTERPRISES.csv` | Labour productivity in agricultural enterprises | regional factor |
| `DF_CAPITAL_INVESTMENTS_A_NACE_01.csv` | Capital investment, NACE 01 | regional factor |
| `DF_AGR_MACHINERY_AVAILABILITY_labels.json` | dataflow structure | Ukrainian and English labels of codes |
| `DF_STOCKBREEDING_FODDER_A_NMBR_ENTERPRISE.csv` | Livestock and fodder (number of enterprises keeping farm animals) | sensitivity check: livestock denominator, 2024 |

Three more files in `data/raw/` describe the security situation (see below): `perelik-nakaz-1151-vid-15-lypnja-2025.pdf`, the official list of territories of hostilities and occupation, with `perelik_376_1151.csv`, one row per listed unit extracted from it, and `kodifikator-21-07-2025.xlsx`, the official KATOTTG codifier.

Since 2022 Derzhstat publishes these data without the temporarily occupied territories and part of the territories of hostilities. "Enterprises" include private farms (this is stated in the metadata of the land dataset and agrees with the data: private farms never exceed enterprises).

## Decisions and limitations

- **Shares are estimates.** The numerator and the denominator come from different surveys; Derzhstat does not publish the share itself.
- **Coverage: 23 oblasts.** Kyiv city has no denominator, Luhansk oblast has no data, the Autonomous Republic of Crimea and Sevastopol are not covered. The 23 oblasts account for 97–99% of the national number of users of each technology.
- **Confidential cells** (flag `c`, mostly one to three enterprises) are restored under the national total: the national value minus the sum of the disclosed regional values is split equally among the confidential cells of each technology. Results are checked against 1,000 random integer allocations of the same residual and against fixed values 1 and 3.
- **Gap between private farms and other enterprises.** The number of other enterprises is all enterprises minus private farms. If, after the confidential values are restored, private-farm users exceed all users (one case), the number of other users is set to zero (`clip(lower=0)` in `scripts/compute_regional.py`).
- **Zakarpattia oblast:** the total number of enterprises with land is confidential. It is restored from the national total: the national value minus the disclosed oblast totals leaves 155 for Zakarpattia and Luhansk. Luhansk, where only the group of 5,000 ha and more is confidential, gets 2, and Zakarpattia gets the rest (153). The admissible range is 152–154: the lower bound is the disclosed land-size groups (122) plus the 30 private farms disclosed in its "below 5 ha" group. Results for Zakarpattia are checked over this whole range. The group "up to 10 ha" overlaps "below 5 ha" and "5–10 ha" and is not used in sums.
- **Livestock denominator (sensitivity).** Shares of livestock technologies are also computed among enterprises keeping farm animals (DF_STOCKBREEDING_FODDER_A, 2024, the latest year), for the 21 oblasts where this number is disclosed. The same data give the number of enterprises keeping animals as a percentage of enterprises with agricultural land (2025), compared as medians of 6 frontline and 15 other oblasts (`results.json` -> `livestock_denominator_sensitivity`, `data/results/table_livestock_denominator.csv`).
- **Security situation** (`data/source/regions_security.csv`, built by `scripts/build_security_groups.py`) comes from the official List of territories where hostilities are (were) conducted or temporarily occupied by the russian federation (Order of the Ministry for Development of Communities and Territories of Ukraine No. 376 of 28 February 2025, as amended by Order No. 1151 of 15 July 2025; `data/raw/perelik-nakaz-1151-vid-15-lypnja-2025.pdf`). The main measure is **war intensity**: the share of the oblast's hromadas (territorial communities, official KATOTTG codifier of 21 July 2025, `data/raw/kodifikator-21-07-2025.xlsx`) with at least one unit listed as active hostilities or temporarily occupied in 2025. Territories of *possible* hostilities are not counted. An oblast is **frontline** if this share is above zero (eight oblasts in the sample); this binary grouping is used only for the Mann-Whitney test, Table 3 and Figure 3. The sensitivity test drops Chernihiv oblast, which has only four listed hromadas (since December 2024). `data/source/raions_security.csv` gives the same status by raion, for reference.
- **Clusters:** Ward's method on standardised ln(1 + share) of nine technologies (milking robots are excluded: fewer than four users in 13 of 23 oblasts); three clusters are chosen by silhouette and stability (details in `data/results/results.json`, key `cluster_diagnostics`).

## Use of AI tools

The Python code in `scripts/` was written with the assistance of Claude (Anthropic, model Claude Opus 5.5) in December 2026, under the author's direction. The author defined the research design and methodological decisions, reviewed the code and the results, and is responsible for them. All data come from Derzhstat without modification; every number of the paper can be reproduced with `scripts/run_all.py`.

## Licence and citation

- Code (`scripts/`): MIT licence, see `LICENSE`.
- Derived data (`data/source/`, `data/results/`), figures and the Excel workbook: CC BY 4.0, see `LICENSE-DATA.md`.
- `data/raw/`: official statistics of the State Statistics Service of Ukraine and the official list of territories of hostilities, redistributed unchanged under the terms of their publishers.

Please cite the paper and this package: https://doi.org/10.5281/zenodo.25556911 (see `CITATION.cff`).
