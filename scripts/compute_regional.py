# -*- coding: utf-8 -*-
"""Step 2. Regional differentiation of digital technologies in Ukrainian agricultural enterprises, 2025.

Input:  data/source/*.csv (built by build_data.py; regions_security.csv by build_security_groups.py)
Output: data/results/ – CSV tables, results.json, tables.md, figures/fig2_lq_heatmap.png (English) and
        fig2_lq_heatmap.uk.png (Ukrainian), 300 dpi
        (Figures 1 and 3 are native Excel charts, built by build_charts_xlsx.py)

    python scripts/compute_regional.py                # Figure 2 in both languages
    python scripts/compute_regional.py --lang en      # or --lang uk; the calculations are the same

Notation
  n_rt  – number of enterprises using technology t in oblast r (IFS_MAC_EQU_TEX_NR, 2025);
  D_r   – number of enterprises with agricultural land (DF_AREA_HARVESTS_CROP_YIELD_A, NMBR_ENTERPRISE, 2025);
  s_rt  = n_rt / D_r x 100 – an ESTIMATED share (numerator and denominator come from different surveys);
  LQ_rt = s_rt / s_t, where s_t is the share over the 23 oblasts combined (location quotient).
Confidential cells (flag "c") are restored under the national total: the national value minus the sum of the
disclosed oblast values (Kyiv city included) is split equally among the "c" cells of each technology (baseline).
Sensitivity: 1,000 random integer allocations of the same residual (multinomial) and fixed values 1 and 3.
Random seed is fixed (20261212), so every run gives identical numbers.
Labels in the CSV tables, results.json and tables.md are in Ukrainian, as in the Ukrainian draft of the paper.
"""
import json
from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats
from scipy.cluster.hierarchy import fcluster, linkage
from sklearn.cluster import KMeans
from sklearn.metrics import adjusted_rand_score, silhouette_score

from translations import HEATMAP_NAME, languages_from_args, translator

FIGURE_LANGUAGES = languages_from_args()
HERE = Path(__file__).resolve().parent
SOURCE_DIR = HERE.parent / "data" / "source"
RESULTS_DIR = HERE.parent / "data" / "results"
RESULTS_DIR.mkdir(parents=True, exist_ok=True)

CROP_TECH = ["ROBOTICS", "MAC_ROB_PPP", "BAND_SPRAY_PPP", "VAR_RATE_TECH", "PREC_MON_CROPS", "SOIL_ANALYSIS"]
LIVESTOCK_TECH = ["MON_ANIMALS", "AUTO_FEED_SYS", "AUTO_REG_CLIMATE", "MILK_ROBOTS"]
TECH = CROP_TECH + LIVESTOCK_TECH
# The livestock index leaves out milking robots: hidden ("c") in 13 of 23 oblasts, so their LQ in small oblasts would
# rest on the restored values only (the same reason they are left out of the clustering). They stay in Tables 1-2.
LIVESTOCK_INDEX_TECH = ["MON_ANIMALS", "AUTO_FEED_SYS", "AUTO_REG_CLIMATE"]
# Technologies that are digital in the narrow sense: they collect data or steer machinery on the basis of data.
# Band spraying, soil analysis equipment, automatic feeding and barn climate control can work without collecting
# or analysing data; they are left out in the sensitivity check of the indices (section 5).
DIGITAL_CROP_TECH = ["ROBOTICS", "MAC_ROB_PPP", "VAR_RATE_TECH", "PREC_MON_CROPS"]
DIGITAL_LIVESTOCK_TECH = ["MON_ANIMALS"]
TECH_UK = {"ROBOTICS": "Робототехніка для точного землеробства",
           "MAC_ROB_PPP": "Робототехніка для засобів захисту рослин",
           "BAND_SPRAY_PPP": "Стрічкове розпилення засобів захисту рослин", "VAR_RATE_TECH": "Технологія змінних норм",
           "PREC_MON_CROPS": "Моніторинг посівів", "SOIL_ANALYSIS": "Аналіз ґрунту",
           "MON_ANIMALS": "Моніторинг здоров'я тварин", "AUTO_FEED_SYS": "Автоматичне годування",
           "AUTO_REG_CLIMATE": "Регулювання мікроклімату", "MILK_ROBOTS": "Доїльна робототехніка"}
# Substitute for a confidential ("c") cell: baseline (only for the denominator, when the oblast total is hidden) and
# two alternatives for the sensitivity check (for the number of users)
CONFIDENTIAL_BASE, CONFIDENTIAL_LOW, CONFIDENTIAL_HIGH = 2, 1, 3
RNG = np.random.default_rng(20261212)

results = {}


def round_or_none(value, digits=2):
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return None
    return round(float(value), digits)


# ---------------------------------------------------------------- 1. Data
tech_counts = pd.read_csv(SOURCE_DIR / "tech_counts_2025.csv")
security = pd.read_csv(SOURCE_DIR / "regions_security.csv").set_index("region_uk")

national_users = tech_counts[tech_counts.region_level == "national"].pivot_table(
    index="farm_type_code", columns="technology_code", values="value", aggfunc="first")[TECH]


def users_matrix(farm_type, confidential="resid", rng=None):
    """Oblast x technology matrix (number of enterprises using the technology) with the "c" cells restored.

    confidential: a number (fixed substitute), "resid" (equal split of the residual to the national total)
    or "random" (random integer split of the residual; needs rng).
    """
    rows = tech_counts[(tech_counts.farm_type_code == farm_type) & (tech_counts.region_level == "oblast")].copy()
    rows["restored"] = rows.value.fillna(0).astype(float)
    for tech in TECH:
        is_hidden = (rows.technology_code == tech) & (rows.obs_flag == "c")
        n_hidden = int(is_hidden.sum())
        if not n_hidden:
            continue
        if not isinstance(confidential, str):
            rows.loc[is_hidden, "restored"] = confidential
            continue
        disclosed_sum = rows.loc[(rows.technology_code == tech) & (rows.obs_flag != "c"), "restored"].sum()
        residual = national_users.loc[farm_type, tech] - disclosed_sum
        if confidential == "resid":
            rows.loc[is_hidden, "restored"] = residual / n_hidden
        else:
            rows.loc[is_hidden, "restored"] = rng.multinomial(int(residual), np.ones(n_hidden) / n_hidden)
    matrix = rows.pivot_table(index="region_label_uk", columns="technology_code", values="restored", aggfunc="first")
    return matrix.reindex(columns=TECH).fillna(0)


# Check: national value minus the disclosed oblast values = volume of the confidential "c" cells
# (Kyiv city is among the oblast rows: its disclosed values are subtracted, its hidden ones count as "c")
confidential_check = []
for farm_type in ["ENTERPRISES", "PRIVATE"]:
    oblast_rows = tech_counts[(tech_counts.farm_type_code == farm_type) & (tech_counts.region_level == "oblast")]
    for tech in TECH:
        tech_rows = oblast_rows[oblast_rows.technology_code == tech]
        disclosed_sum = tech_rows.value.where(tech_rows.obs_flag != "c").fillna(0).sum()
        n_hidden = int((tech_rows.obs_flag == "c").sum())
        residual = national_users.loc[farm_type, tech] - disclosed_sum
        confidential_check.append({
            "farm_type": farm_type, "tech": tech, "national": int(national_users.loc[farm_type, tech]),
            "disclosed_sum": int(disclosed_sum), "residual": int(residual), "n_c": n_hidden,
            "residual_per_c": round_or_none(residual / n_hidden) if n_hidden else None})
confidential_check = pd.DataFrame(confidential_check)
confidential_check.to_csv(RESULTS_DIR / "check_confidential_residuals.csv", index=False)
results["confidential_check"] = confidential_check.to_dict("records")

# Denominators: enterprises with agricultural land by land-size group
land_by_size = pd.read_csv(SOURCE_DIR / "enterprises_with_land_by_size_2025.csv")


def enterprises_with_land(farm_type):
    rows = land_by_size[land_by_size.farm_type_code == farm_type]
    total = rows[rows.size_area == "_T"].set_index("region_uk").value
    # Used only for PRIVATE (private farms). Fallback if a total is missing: sum of the disclosed groups + 2 for each
    # hidden group (estimate). In 2025 it applies only to Luhansk, which is not among the 23 oblasts.
    # Hidden ENTERPRISES totals (Zakarpattia, Luhansk) are restored from the national total in enterprise_size_table()
    for region in total.index[total.isna()]:
        # HA_10 overlaps HA_5 + HA_5_10 (the groups without HA_10 add up to _T)
        size_groups = rows[(rows.region_uk == region) & (~rows.size_area.isin(["_T", "HA_10"]))]
        total[region] = (size_groups.value.fillna(0).sum()
                         + CONFIDENTIAL_BASE * (size_groups.obs_flag == "c").sum())
        results.setdefault("denominator_imputed", []).append(
            {"farm_type": farm_type, "region": region, "value": int(total[region])})
    return total


SIZE_GROUPS = ["HA_5", "HA_5_10", "HA_10_20", "HA_20_50", "HA_50_100", "HA_100_500", "HA_500_1000",
               "HA_1000_5000", "HA_5000"]                       # non-overlapping groups; together they make up _T
SMALL_GROUPS = ["HA_5", "HA_5_10", "HA_10_20", "HA_20_50"]      # < 50 ha
LARGE_GROUPS = ["HA_1000_5000", "HA_5000"]                      # >= 1000 ha


def enterprise_size_table():
    """Enterprises with land by size group (ENTERPRISES) with the hidden ("c") cells restored.

    1. Hidden oblast totals (Zakarpattia, Luhansk) are restored from the national total: national _T minus the
       disclosed oblast totals leaves 155 for the two. Luhansk has only one hidden group (>= 5,000 ha), estimated at
       CONFIDENTIAL_BASE; Zakarpattia gets the rest (153). Lower bound for Zakarpattia: disclosed groups (122) plus
       the 30 private farms disclosed in its < 5 ha group = 152; Luhansk 1-3 -> Zakarpattia 152-154.
    2. Hidden size groups inside an oblast: the gap between _T and the disclosed groups is split so that each
       hidden large group (>= 1,000 ha) gets CONFIDENTIAL_BASE; each hidden smaller group first gets its lower bound
       (the private farms disclosed in the same group, at least 1) and then an equal share of what is left.
    """
    rows = land_by_size[(land_by_size.farm_type_code == "ENTERPRISES") & (land_by_size.region_uk != "Україна")]
    values = rows.pivot(index="region_uk", columns="size_area", values="value")
    hidden = rows.pivot(index="region_uk", columns="size_area", values="obs_flag").eq("c")
    farm_rows = land_by_size[(land_by_size.farm_type_code == "PRIVATE") & (land_by_size.region_uk != "Україна")]
    farms_by_group = farm_rows.pivot(index="region_uk", columns="size_area", values="value")
    national_total = land_by_size[(land_by_size.farm_type_code == "ENTERPRISES") & (land_by_size.region_uk == "Україна")
                                  & (land_by_size.size_area == "_T")].value.iloc[0]

    def farms_in(region, group):
        """Private farms disclosed in a size group (a lower bound for all enterprises in it); NaN if not disclosed."""
        if region in farms_by_group.index and group in farms_by_group.columns:
            return farms_by_group.loc[region, group]
        return np.nan

    def provisional_total(region):
        return values.loc[region, SIZE_GROUPS].fillna(0).sum() + sum(
            CONFIDENTIAL_BASE for group in SIZE_GROUPS if hidden.loc[region, group])

    total = values["_T"].copy()
    hidden_total_regions = list(total.index[hidden["_T"]])
    remainder = national_total - total.drop(hidden_total_regions).sum()
    disclosed_size = values.loc[hidden_total_regions, SIZE_GROUPS].fillna(0).sum(axis=1)
    takes_remainder = disclosed_size.idxmax()                     # Zakarpattia; the others (Luhansk) get the estimate
    for region in hidden_total_regions:
        if region != takes_remainder:
            total[region] = provisional_total(region)
    total[takes_remainder] = remainder - total[[r for r in hidden_total_regions if r != takes_remainder]].sum()
    results["denominator_imputed"] = [{"farm_type": "ENTERPRISES", "region": region, "value": int(total[region])}
                                      for region in hidden_total_regions]
    # bounds: every hidden group holds at least 1 enterprise and at least the private farms disclosed in it
    lower_bound = disclosed_size[takes_remainder] + sum(
        max(np.nan_to_num(farms_in(takes_remainder, group)), 1)
        for group in SIZE_GROUPS if hidden.loc[takes_remainder, group])
    upper_bound = remainder - sum(int(hidden.loc[region, SIZE_GROUPS].sum())
                                  for region in hidden_total_regions if region != takes_remainder)
    assert lower_bound <= total[takes_remainder] <= upper_bound, (lower_bound, total[takes_remainder], upper_bound)
    results["denominator_bounds"] = {takes_remainder: [int(lower_bound), int(upper_bound)]}

    restored = values[SIZE_GROUPS].copy()
    imputed_cells = []
    for region in restored.index:
        hidden_groups = [group for group in SIZE_GROUPS if hidden.loc[region, group]]
        if not hidden_groups:
            continue
        gap = total[region] - values.loc[region, SIZE_GROUPS].fillna(0).sum()
        hidden_large = [group for group in hidden_groups if group in LARGE_GROUPS]
        hidden_other = [group for group in hidden_groups if group not in LARGE_GROUPS]
        large_value = min(CONFIDENTIAL_BASE, gap / len(hidden_large)) if hidden_large and hidden_other else (
            gap / len(hidden_large) if hidden_large else 0)
        for group in hidden_large:
            restored.loc[region, group] = large_value
        floors = {group: max(np.nan_to_num(farms_in(region, group)), 1) for group in hidden_other}
        rest = gap - large_value * len(hidden_large) - sum(floors.values())
        assert rest >= 0, (region, gap, floors)
        for group in hidden_other:                                   # lower bound first, then an equal share of the rest
            restored.loc[region, group] = floors[group] + rest / len(hidden_other)
        for group in hidden_groups:
            farms_in_group = farms_in(region, group)
            assert pd.isna(farms_in_group) or restored.loc[region, group] >= farms_in_group - 1e-9, (region, group)
            imputed_cells.append({"region": region, "group": group, "value": round_or_none(restored.loc[region, group])})
    results["size_groups_imputed"] = imputed_cells
    return total, restored


denominator_all_regions, enterprises_by_size = enterprise_size_table()
denominator_farms_all_regions = enterprises_with_land("PRIVATE")
large_enterprises = enterprises_by_size[LARGE_GROUPS].sum(axis=1)                    # >= 1000 ha
small_enterprises = enterprises_by_size[SMALL_GROUPS].sum(axis=1)                    # < 50 ha

users = users_matrix("ENTERPRISES")
users_farms = users_matrix("PRIVATE")
OBLASTS = [region for region in users.index
           if region in denominator_all_regions.index and region not in ("Україна", "Луганська")]  # 23 oblasts (Kyiv city, Crimea and Sevastopol have no denominator)
results["oblasts_n"] = len(OBLASTS)
results["excluded"] = sorted(set(users.index) - set(OBLASTS))
users, users_farms = users.loc[OBLASTS], users_farms.reindex(OBLASTS).fillna(0)
denominator = denominator_all_regions.loc[OBLASTS]
denominator_farms = denominator_farms_all_regions.reindex(OBLASTS)


def compute_shares(users_table, denominator_series):
    return users_table.div(denominator_series, axis=0) * 100


shares = compute_shares(users, denominator)
share_23_oblasts = users.sum() / denominator.sum() * 100           # share over the 23 oblasts combined
location_quotient = shares / share_23_oblasts
# 30201: enterprises with agricultural land, Ukraine, 2025 (national total, enterprises_with_land_by_size_2025.csv)
# number of oblasts where each technology has the highest share of all ten
results["oblasts_where_tech_leads"] = shares[TECH].idxmax(axis=1).value_counts().to_dict()
results["coverage_23_vs_national"] = {
    tech: {"sum23": int(users[tech].sum()), "national": int(national_users.loc["ENTERPRISES", tech]),
           "share23": round_or_none(share_23_oblasts[tech]),
           "share_national_D1": round_or_none(national_users.loc["ENTERPRISES", tech] / 30201 * 100)}
    for tech in TECH}

# ---------------------------------------------------------------- 2. Table 1: shares by oblast
table1 = shares.round(2)
table1.insert(0, "D_enterprises", denominator.astype(int))
table1["any_crop_max"] = shares[CROP_TECH].max(axis=1).round(2)
table1.to_csv(RESULTS_DIR / "table1_shares_by_oblast.csv")


# ---------------------------------------------------------------- 3. Table 2: inequality
def gini(values):
    values = np.sort(np.asarray(values, float))
    n_values = len(values)
    return (2 * np.sum(np.arange(1, n_values + 1) * values) / (n_values * values.sum())) - (n_values + 1) / n_values


def inequality_table(users_table, denominator_series, shares_table):
    rows = []
    for tech in TECH:
        tech_shares = shares_table[tech]
        users_distribution = users_table[tech] / users_table[tech].sum()
        enterprises_distribution = denominator_series / denominator_series.sum()
        rows.append({
            "tech": tech, "tech_uk": TECH_UK[tech], "users_23": int(users_table[tech].sum()),
            "share_23_pct": round_or_none(users_table[tech].sum() / denominator_series.sum() * 100),
            "min_pct": round_or_none(tech_shares.min()), "max_pct": round_or_none(tech_shares.max()),
            "max_region": tech_shares.idxmax(),
            "cv": round_or_none(tech_shares.std(ddof=1) / tech_shares.mean()),
            "gini": round_or_none(gini(tech_shares), 3),
            # mismatch between the distributions of users and of enterprises
            "hoover": round_or_none(0.5 * np.abs(users_distribution - enterprises_distribution).sum(), 3),
            "hhi_users": round_or_none((users_distribution ** 2).sum(), 3),
            "top5_users_share": round_or_none(users_distribution.sort_values(ascending=False).head(5).sum(), 3),
            "small_regions_lt4": int((users_table[tech] < 4).sum()),
        })
    return pd.DataFrame(rows)


table2 = inequality_table(users, denominator, shares)
table2.to_csv(RESULTS_DIR / "table2_inequality.csv", index=False)
results["inequality"] = table2.to_dict("records")
enterprises_distribution = denominator / denominator.sum()
results["hhi_enterprises"] = round_or_none((enterprises_distribution ** 2).sum(), 3)
results["top5_enterprises_share"] = round_or_none(enterprises_distribution.sort_values(ascending=False).head(5).sum(), 3)

# sensitivity to the "c" cells
inequality_sensitivity = {}
for confidential_value in (CONFIDENTIAL_LOW, CONFIDENTIAL_HIGH):
    users_alt = users_matrix("ENTERPRISES", confidential_value).loc[OBLASTS]
    table2_alt = inequality_table(users_alt, denominator, compute_shares(users_alt, denominator))
    inequality_sensitivity[confidential_value] = table2_alt.set_index("tech")[["cv", "gini", "hoover"]].to_dict("index")
results["inequality_sensitivity_c"] = inequality_sensitivity

# ---------------------------------------------------------------- 4. Gap between private farms and other enterprises
users_other = (users - users_farms).clip(lower=0)
denominator_other = denominator - denominator_farms
shares_farms = compute_shares(users_farms, denominator_farms)
shares_other = compute_shares(users_other, denominator_other)
farm_gap_national = {}
for tech in CROP_TECH:
    farms_pct = users_farms[tech].sum() / denominator_farms.sum() * 100
    other_pct = users_other[tech].sum() / denominator_other.sum() * 100
    farm_gap_national[tech] = {"farms_pct": round_or_none(farms_pct), "other_pct": round_or_none(other_pct),
                               "ratio_other_to_farms": round_or_none(other_pct / farms_pct)}
results["farm_gap_23"] = farm_gap_national
results["farms_share_of_enterprises_23"] = round_or_none(denominator_farms.sum() / denominator.sum() * 100)
crop_mean_farms = shares_farms[CROP_TECH].mean(axis=1)
crop_mean_other = shares_other[CROP_TECH].mean(axis=1)
farm_gap = pd.DataFrame({"farms_share_of_D": (denominator_farms / denominator * 100).round(1),
                         "crop_mean_farms": crop_mean_farms.round(2), "crop_mean_other": crop_mean_other.round(2),
                         "ratio_other_to_farms": (crop_mean_other / crop_mean_farms).round(2)})
farm_gap.to_csv(RESULTS_DIR / "table_gap_farms_vs_other.csv")
gap_ratio = farm_gap.ratio_other_to_farms
results["farm_gap_regions"] = {"median_ratio": round_or_none(gap_ratio.median()),
                               "regions_ratio_gt1": int((gap_ratio > 1).sum()),
                               "min": round_or_none(gap_ratio.min()), "min_region": gap_ratio.idxmin(),
                               "max": round_or_none(gap_ratio.max()), "max_region": gap_ratio.idxmax()}
# Sensitivity of the oblast whose denominator is restored (Zakarpattia) to the bounds of that denominator
denominator_sensitivity = {}
for region, bounds in results["denominator_bounds"].items():
    for bound in bounds:
        other_denominator = bound - denominator_farms[region]
        other_mean = (users_other.loc[region, CROP_TECH] / other_denominator * 100).mean()
        denominator_sensitivity[f"{region} D={bound}"] = {
            "ratio_other_to_farms": round_or_none(other_mean / crop_mean_farms[region]),
            "regions_ratio_gt1": int((gap_ratio.drop(region) > 1).sum() + (other_mean / crop_mean_farms[region] > 1))}
results["farm_gap_denominator_sensitivity"] = denominator_sensitivity
wilcoxon = stats.wilcoxon(crop_mean_other, crop_mean_farms)
results["farm_gap_wilcoxon"] = {"stat": round_or_none(wilcoxon.statistic), "p": round_or_none(wilcoxon.pvalue, 4)}

# Hidden "c" cells behind the farm gap: in the PRIVATE matrix they are more frequent than in ENTERPRISES
private_hidden = tech_counts[(tech_counts.farm_type_code == "PRIVATE") & (tech_counts.region_level == "oblast")
                             & (tech_counts.region_label_uk.isin(OBLASTS)) & (tech_counts.technology_code.isin(CROP_TECH))
                             & (tech_counts.obs_flag == "c")]
private_check = confidential_check[(confidential_check.farm_type == "PRIVATE") & confidential_check.tech.isin(CROP_TECH)]
results["farm_gap_hidden_cells"] = {
    "per_tech": private_hidden.technology_code.value_counts().reindex(CROP_TECH).fillna(0).astype(int).to_dict(),
    "total": len(private_hidden),
    "per_oblast_max": private_hidden.region_label_uk.value_counts().head(4).to_dict(),
    "residual_per_c_max": round_or_none(private_check.residual_per_c.max()),
    # cells where the restored farm count exceeds the restored count of all enterprises (other enterprises set to 0)
    "cells_farms_gt_all": int(((users_farms[CROP_TECH] - users[CROP_TECH]) > 1e-9).sum().sum())}


def farm_gap_summary(users_all, users_private):
    """Median oblast ratio other/farms, number of oblasts with ratio > 1 and the Wilcoxon test."""
    other_mean = compute_shares((users_all - users_private).clip(lower=0), denominator_other)[CROP_TECH].mean(axis=1)
    farms_mean = compute_shares(users_private, denominator_farms)[CROP_TECH].mean(axis=1)
    ratio = other_mean / farms_mean
    return ratio.median(), int((ratio > 1).sum()), stats.wilcoxon(other_mean, farms_mean).pvalue


# Sensitivity of the farm gap to the "c" cells: fixed 1 or 3 users per hidden cell in both matrices, and random
# integer splits of the national residuals (own generator, so the cluster simulations below keep their draws)
farm_gap_sensitivity = {}
for confidential_value in (CONFIDENTIAL_LOW, CONFIDENTIAL_HIGH):
    median_ratio, regions_gt1, p_value = farm_gap_summary(
        users_matrix("ENTERPRISES", confidential_value).loc[OBLASTS],
        users_matrix("PRIVATE", confidential_value).reindex(OBLASTS).fillna(0))
    farm_gap_sensitivity[f"c={confidential_value}"] = {
        "median_ratio": round_or_none(median_ratio), "regions_ratio_gt1": regions_gt1, "p": round_or_none(p_value, 4)}
gap_rng = np.random.default_rng(20261219)
simulated_gap = [farm_gap_summary(users_matrix("ENTERPRISES", "random", gap_rng).loc[OBLASTS],
                                  users_matrix("PRIVATE", "random", gap_rng).reindex(OBLASTS).fillna(0))
                 for _ in range(1000)]
simulated_gap = pd.DataFrame(simulated_gap, columns=["median_ratio", "regions_gt1", "p"])
farm_gap_sensitivity["random_1000"] = {
    "median_ratio_p5": round_or_none(simulated_gap.median_ratio.quantile(0.05)),
    "median_ratio_p95": round_or_none(simulated_gap.median_ratio.quantile(0.95)),
    "regions_gt1_min": int(simulated_gap.regions_gt1.min()), "regions_gt1_max": int(simulated_gap.regions_gt1.max()),
    "p_max": round_or_none(simulated_gap.p.max(), 4)}
results["farm_gap_confidential_sensitivity"] = farm_gap_sensitivity

# Small oblasts: change of a share per one user enterprise (p.p.) and number of hidden cells in Table 1
enterprises_hidden = tech_counts[(tech_counts.farm_type_code == "ENTERPRISES") & (tech_counts.region_level == "oblast")
                                 & (tech_counts.obs_flag == "c") & tech_counts.technology_code.isin(TECH)]
hidden_per_oblast = enterprises_hidden.region_label_uk.value_counts().reindex(OBLASTS).fillna(0).astype(int)
results["table1_hidden_cells"] = {"total": int(hidden_per_oblast.sum()),
                                  "per_oblast": hidden_per_oblast[hidden_per_oblast > 0].to_dict()}
results["small_oblasts"] = {
    region: {"D": int(denominator[region]), "pp_per_enterprise": round_or_none(100 / denominator[region]),
             "hidden_cells": int(hidden_per_oblast[region]),
             "hidden_crop_cells": int(enterprises_hidden[(enterprises_hidden.region_label_uk == region)
                                                         & enterprises_hidden.technology_code.isin(CROP_TECH)].shape[0])}
    for region in denominator.sort_values().index[:4]}

# ---------------------------------------------------------------- 5. Indices and clustering
indices = pd.DataFrame({"crop_index": location_quotient[CROP_TECH].mean(axis=1),
                        "live_index": location_quotient[LIVESTOCK_INDEX_TECH].mean(axis=1)})
# Rank of the small oblasts by the crop index (1 = highest) under fixed substitutes for the "c" cells
for region in results["small_oblasts"]:
    results["small_oblasts"][region]["crop_rank"] = {"resid": int(indices.crop_index.rank(ascending=False)[region])}
for confidential_value in (CONFIDENTIAL_LOW, CONFIDENTIAL_HIGH):
    users_alt = users_matrix("ENTERPRISES", confidential_value).loc[OBLASTS]
    shares_alt = compute_shares(users_alt, denominator)
    crop_alt = (shares_alt / (users_alt.sum() / denominator.sum() * 100))[CROP_TECH].mean(axis=1)
    for region in results["small_oblasts"]:
        results["small_oblasts"][region]["crop_rank"][f"c={confidential_value}"] = int(
            crop_alt.rank(ascending=False)[region])

# Sensitivity: indices from the narrowly digital technologies only, compared with the main indices
digital_subset = {}
for index_name, subset in [("crop_index", DIGITAL_CROP_TECH), ("live_index", DIGITAL_LIVESTOCK_TECH)]:
    narrow_index = location_quotient[subset].mean(axis=1)
    main_index = indices[index_name]
    digital_subset[index_name] = {
        "technologies": subset,
        "rho_vs_main": round_or_none(stats.spearmanr(main_index, narrow_index)[0], 3),
        "top3_main": main_index.sort_values(ascending=False).head(3).index.tolist(),
        "top3_narrow": narrow_index.sort_values(ascending=False).head(3).index.tolist(),
        "bottom3_main": main_index.sort_values().head(3).index.tolist(),
        "bottom3_narrow": narrow_index.sort_values().head(3).index.tolist()}
results["digital_subset_sensitivity"] = digital_subset

CLUSTER_FEATURES = [tech for tech in TECH if tech != "MILK_ROBOTS"]  # milking robots: hidden ("c") in 13 of 23 oblasts


def standardized_features(shares_table, features=CLUSTER_FEATURES):
    log_shares = np.log1p(shares_table[features])                      # compresses the right tail
    return ((log_shares - log_shares.mean()) / log_shares.std(ddof=0)).values


def ward_clusters(z_scores, n_clusters):
    return fcluster(linkage(z_scores, "ward"), n_clusters, "maxclust")


# Monte Carlo: 1,000 random allocations of the hidden "c" values
mc_shares = [compute_shares(users_matrix("ENTERPRISES", "random", RNG).loc[OBLASTS], denominator)
             for _ in range(1000)]
z_scores = standardized_features(shares)
# diagnostics for several technology sets and k = 2-5 (ARI over the first 300 allocations; for the chosen k, see below,
# over all 1,000)
cluster_diagnostics = {}
for feature_set_name, feature_set in [("9tech", CLUSTER_FEATURES), ("10tech", TECH), ("crop6", CROP_TECH)]:
    z_set = standardized_features(shares, feature_set)
    for n_clusters in range(2, 6):
        labels = ward_clusters(z_set, n_clusters)
        ari_random = [adjusted_rand_score(labels, ward_clusters(standardized_features(mc, feature_set), n_clusters))
                      for mc in mc_shares[:300]]
        kmeans_k = KMeans(n_clusters, n_init=100, random_state=1).fit(z_set)
        cluster_diagnostics[f"{feature_set_name}_k{n_clusters}"] = {
            "silhouette": round_or_none(silhouette_score(z_set, labels), 3),
            "ari_kmeans": round_or_none(adjusted_rand_score(labels, kmeans_k.labels_), 3),
            "ari_mc_median": round_or_none(np.median(ari_random), 3),
            "ari_mc_p10": round_or_none(np.percentile(ari_random, 10), 3),
            "sizes": sorted(np.bincount(labels)[1:].tolist(), reverse=True)}
results["cluster_diagnostics"] = cluster_diagnostics
N_CLUSTERS = 3  # chosen from the diagnostics (see cluster_diagnostics and README)
results["k_used"] = N_CLUSTERS
ward_labels = ward_clusters(z_scores, N_CLUSTERS)
# Stable numbering, independent of the order in which Ward's method returns the groups: cluster 1 has the highest mean
# of the two indices, the last cluster the lowest (labels do not affect ARI or co-clustering)
cluster_level = pd.Series(indices.mean(axis=1).values).groupby(ward_labels).mean().sort_values(ascending=False)
ward_labels = pd.Series(ward_labels).map({old: new for new, old in enumerate(cluster_level.index, start=1)}).values
kmeans_fit = KMeans(N_CLUSTERS, n_init=200, random_state=1).fit(z_scores)
results["ari_ward_vs_kmeans"] = round_or_none(adjusted_rand_score(ward_labels, kmeans_fit.labels_), 3)
ari_leave_one_tech_out = [adjusted_rand_score(ward_labels, ward_clusters(np.delete(z_scores, column, axis=1), N_CLUSTERS))
                          for column in range(z_scores.shape[1])]
results["ari_leave_one_tech_out"] = {"min": round_or_none(min(ari_leave_one_tech_out), 3),
                                     "median": round_or_none(np.median(ari_leave_one_tech_out), 3)}
ari_random_allocation = [adjusted_rand_score(ward_labels, ward_clusters(standardized_features(mc), N_CLUSTERS))
                         for mc in mc_shares]
results["ari_mc_c_allocation"] = {"median": round_or_none(np.median(ari_random_allocation), 3),
                                  "p10": round_or_none(np.percentile(ari_random_allocation, 10), 3),
                                  "share_identical": round_or_none(np.mean(np.isclose(ari_random_allocation, 1)), 3)}
for confidential_value in (CONFIDENTIAL_LOW, CONFIDENTIAL_HIGH):
    shares_alt = compute_shares(users_matrix("ENTERPRISES", confidential_value).loc[OBLASTS], denominator)
    results[f"ari_c_{confidential_value}"] = round_or_none(
        adjusted_rand_score(ward_labels, ward_clusters(standardized_features(shares_alt), N_CLUSTERS)), 3)

# Bootstrap of oblasts: how often two oblasts fall into the same cluster
n_oblasts = len(OBLASTS)
together_count, sampled_count = np.zeros((n_oblasts, n_oblasts)), np.zeros((n_oblasts, n_oblasts))
for _ in range(1000):
    sample = np.unique(RNG.choice(n_oblasts, n_oblasts, replace=True))
    sample_labels = ward_clusters(z_scores[sample], N_CLUSTERS)
    together_count[np.ix_(sample, sample)] += (sample_labels[:, None] == sample_labels[None, :])
    sampled_count[np.ix_(sample, sample)] += 1
coclustering = np.divide(together_count, sampled_count, out=np.zeros_like(together_count), where=sampled_count > 0)
within_cluster_pairs = [coclustering[i, j] for i in range(n_oblasts) for j in range(i + 1, n_oblasts)
                        if ward_labels[i] == ward_labels[j]]
results["bootstrap_coclustering_within_mean"] = round_or_none(np.mean(within_cluster_pairs), 3)
member_stability = {
    OBLASTS[i]: round_or_none(np.mean([coclustering[i, j] for j in range(n_oblasts)
                                       if j != i and ward_labels[j] == ward_labels[i]])
                              if (ward_labels == ward_labels[i]).sum() > 1 else 1.0, 2)
    for i in range(n_oblasts)}

clusters = pd.DataFrame({"cluster": ward_labels, "kmeans": kmeans_fit.labels_ + 1}, index=OBLASTS) \
    .join(indices).join(security.security_group)
clusters["stability"] = pd.Series(member_stability)
clusters.round(3).to_csv(RESULTS_DIR / "clusters.csv")
results["cluster_member_stability"] = member_stability

# ---------------------------------------------------------------- 6. Factors
machinery = pd.read_csv(SOURCE_DIR / "machinery_end_2025.csv")
machinery_by_region = machinery[machinery.farm_type_code == "ENTERPRISES"].pivot_table(
    index="region_uk", columns="machinery_code", values="value", aggfunc="first")
labour_productivity = pd.read_csv(SOURCE_DIR / "labour_productivity_2020_2025.csv")
labour_productivity_2025 = labour_productivity[(labour_productivity.year == 2025)
                                               & (labour_productivity.production_type_code == "AGR_PROD")] \
    .set_index("region_label_uk").value
capital_investment = pd.read_csv(SOURCE_DIR / "capital_investments_nace01_2018_2025.csv")
capital_investment_avg = capital_investment[(capital_investment.region_level == "oblast")
                                            & capital_investment.year.between(2023, 2025)] \
    .groupby("region_label_uk").value_thousand_uah.mean()   # mean of the available years 2023-2025, as some annual values are hidden

factors = pd.DataFrame(index=OBLASTS)
factors["large_1000ha_pct"] = (large_enterprises / denominator_all_regions * 100).reindex(OBLASTS)
factors["small_lt50ha_pct"] = (small_enterprises / denominator_all_regions * 100).reindex(OBLASTS)
factors["tractors_per_ent"] = (machinery_by_region["TRACTORS"] / denominator_all_regions).reindex(OBLASTS)
factors["tractors_100hp_pct"] = (machinery_by_region["TRACTORS_MORE100"]
                                 / machinery_by_region["TRACTORS"] * 100).reindex(OBLASTS)
factors["feed_distr_per_100_tractors"] = (machinery_by_region["FEED_DISTRIBUTORS"]
                                          / machinery_by_region["TRACTORS"] * 100).reindex(OBLASTS)
factors["farms_pct"] = denominator_farms / denominator * 100
factors["labour_prod_2025"] = labour_productivity_2025.reindex(OBLASTS)
factors["capinv_per_ent_2023_25"] = (capital_investment_avg / denominator_all_regions).reindex(OBLASTS)
# share of hromadas with active hostilities / occupation in 2025
factors["war_intensity"] = security.war_intensity.reindex(OBLASTS)
factors = factors.join(indices)
# binary indicator (at least one listed hromada): only for the Mann-Whitney test, Table 3 and Figure 3; not used in the
# correlations
is_frontline = (security.security_group.reindex(OBLASTS) == "frontline").astype(int)
factors.round(3).to_csv(RESULTS_DIR / "factors.csv")

correlations = []
for index_name in ["crop_index", "live_index"]:
    for factor_name in [col for col in factors.columns if col not in ("crop_index", "live_index")]:  # 9 factors
        pair = factors[[factor_name, index_name]].dropna()
        rho, p_value = stats.spearmanr(pair[factor_name], pair[index_name])
        correlations.append({"y": index_name, "x": factor_name, "n": len(pair),
                             "rho": round_or_none(rho, 3), "p": round_or_none(p_value, 4)})
correlations = pd.DataFrame(correlations)
# Benjamini-Hochberg correction within each dependent variable
for index_name in correlations.y.unique():
    in_group = correlations.y == index_name
    p_values = correlations.loc[in_group, "p"].values
    order = np.argsort(p_values)
    ranks = np.arange(1, len(p_values) + 1)
    q_values = np.empty_like(p_values)
    q_values[order] = np.minimum.accumulate((p_values[order] * len(p_values) / ranks)[::-1])[::-1]
    correlations.loc[in_group, "q_bh"] = np.round(np.minimum(q_values, 1), 4)
correlations.to_csv(RESULTS_DIR / "table_correlations.csv", index=False)
results["correlations"] = correlations.to_dict("records")

frontline_test = {}
for index_name in ["crop_index", "live_index"]:
    frontline_values = factors.loc[is_frontline == 1, index_name]
    rear_values = factors.loc[is_frontline == 0, index_name]
    mann_whitney = stats.mannwhitneyu(frontline_values, rear_values, alternative="two-sided")
    frontline_test[index_name] = {
        "frontline_median": round_or_none(frontline_values.median()), "rear_median": round_or_none(rear_values.median()),
        "n_front": len(frontline_values), "n_rear": len(rear_values),
        "U": round_or_none(mann_whitney.statistic), "p": round_or_none(mann_whitney.pvalue, 4)}
# sensitivity: without Chernihiv oblast (only 4 hromadas listed with active hostilities, since 01.12.2024)
is_frontline_without_chernihiv = is_frontline.copy()
is_frontline_without_chernihiv["Чернігівська"] = 0
for index_name in ["crop_index", "live_index"]:
    mann_whitney = stats.mannwhitneyu(factors.loc[is_frontline_without_chernihiv == 1, index_name],
                                      factors.loc[is_frontline_without_chernihiv == 0, index_name],
                                      alternative="two-sided")
    frontline_test[index_name]["p_without_chernihiv"] = round_or_none(mann_whitney.pvalue, 4)
results["frontline_test"] = frontline_test

# Partial association: crop_index ~ size + machinery + war_intensity (OLS on ranks, n = 23; descriptive)
OLS_REGRESSORS = ["large_1000ha_pct", "tractors_per_ent", "war_intensity"]
ranks_table = factors[["crop_index", *OLS_REGRESSORS]].dropna().rank()
design = np.column_stack([np.ones(len(ranks_table)), ranks_table[OLS_REGRESSORS].values])
beta, *_ = np.linalg.lstsq(design, ranks_table.crop_index.values, rcond=None)
fitted = design @ beta
crop_rank = ranks_table.crop_index
results["rank_ols_crop"] = {
    "beta": dict(zip(["const", *OLS_REGRESSORS], [round_or_none(coef, 3) for coef in beta])),
    "r2": round_or_none(1 - ((crop_rank - fitted) ** 2).sum() / ((crop_rank - crop_rank.mean()) ** 2).sum(), 3)}


def partial_spearman(data, y, x, controls):
    """Partial Spearman coefficient between y and x, controlling for controls (correlation of rank residuals)."""
    ranks = data[[y, x, *controls]].dropna().rank()
    controls_design = np.column_stack([np.ones(len(ranks)), ranks[controls].values])
    residual_y = ranks[y] - controls_design @ np.linalg.lstsq(controls_design, ranks[y], rcond=None)[0]
    residual_x = ranks[x] - controls_design @ np.linalg.lstsq(controls_design, ranks[x], rcond=None)[0]
    r_partial = np.corrcoef(residual_y, residual_x)[0, 1]
    degrees_freedom = len(ranks) - 2 - len(controls)
    t_stat = r_partial * np.sqrt(degrees_freedom / (1 - r_partial ** 2))
    return {"r_partial": round_or_none(r_partial, 3),
            "p": round_or_none(2 * stats.t.sf(abs(t_stat), degrees_freedom), 4), "n": len(ranks)}


# Partial association of live_index with war intensity, controlling for livestock orientation (ranks, n = 22)
war_feed_rho, war_feed_p = stats.spearmanr(
    *factors[["war_intensity", "feed_distr_per_100_tractors"]].dropna().T.values)
results["partial"] = {
    "live~war|feed": partial_spearman(factors, "live_index", "war_intensity", ["feed_distr_per_100_tractors"]),
    "live~feed|war": partial_spearman(factors, "live_index", "feed_distr_per_100_tractors", ["war_intensity"]),
    "live~capinv|feed": partial_spearman(factors, "live_index", "capinv_per_ent_2023_25", ["feed_distr_per_100_tractors"]),
    "crop~farms|feed": partial_spearman(factors, "crop_index", "farms_pct", ["feed_distr_per_100_tractors"]),
    "war~feed": {"rho": round_or_none(war_feed_rho, 4), "p": round_or_none(war_feed_p, 4)},
}

# Sensitivity: denominator for livestock technologies = enterprises keeping animals (2024, the latest available year)
livestock = pd.read_csv(SOURCE_DIR / "livestock_enterprises_2023_2024.csv")
livestock = livestock[livestock.year == 2024]
livestock_national = float(livestock.loc[livestock.region_level == "national", "value"].iloc[0])
livestock_oblasts = livestock[livestock.region_level != "national"].set_index("region_label_uk")
hidden_livestock_oblasts = livestock_oblasts.index[livestock_oblasts.obs_flag == "c"]
hidden_residual = livestock_national - livestock_oblasts.value.sum()        # hidden "c" values -> the residual split equally
livestock_denominator = livestock_oblasts.value.copy()
livestock_denominator[hidden_livestock_oblasts] = hidden_residual / len(hidden_livestock_oblasts)
OBLASTS_21 = [region for region in OBLASTS if region not in hidden_livestock_oblasts]  # without hidden denominators
livestock_denominator = livestock_denominator.reindex(OBLASTS_21)
livestock_shares = users.loc[OBLASTS_21, LIVESTOCK_TECH].div(livestock_denominator, axis=0) * 100
livestock_lq = livestock_shares / (users.loc[OBLASTS_21, LIVESTOCK_TECH].sum() / livestock_denominator.sum() * 100)
factors["live_index_alt"] = livestock_lq[LIVESTOCK_INDEX_TECH].mean(axis=1).reindex(OBLASTS)
factors_21 = factors.loc[OBLASTS_21]
livestock_share_of_land = livestock_denominator / denominator[OBLASTS_21] * 100
livestock_sensitivity = {
    "denominator_year": 2024, "oblasts_n": len(OBLASTS_21),
    "excluded_hidden_denominator": [region for region in hidden_livestock_oblasts if region in OBLASTS],
    "livestock_enterprises_21": int(livestock_denominator.sum()), "national": int(livestock_national),
    "tech": {tech: {"share_21_pct": round_or_none(users.loc[OBLASTS_21, tech].sum() / livestock_denominator.sum() * 100),
                    "cv": round_or_none(livestock_shares[tech].std(ddof=1) / livestock_shares[tech].mean()),
                    "gini": round_or_none(gini(livestock_shares[tech]), 3)} for tech in LIVESTOCK_TECH},
    "crop_gini_same_21": {tech: round_or_none(gini(shares.loc[OBLASTS_21, tech]), 3) for tech in CROP_TECH},
    "crop_cv_same_21": {tech: round_or_none(shares.loc[OBLASTS_21, tech].std(ddof=1) / shares.loc[OBLASTS_21, tech].mean())
                        for tech in CROP_TECH},
    "main_live_gini_same_21": {tech: round_or_none(gini(shares.loc[OBLASTS_21, tech]), 3) for tech in LIVESTOCK_TECH},
    "rho_alt_vs_main": round_or_none(stats.spearmanr(factors_21.live_index, factors_21.live_index_alt)[0], 3),
    "livestock_ent_pct_of_land_ent": {"min": round_or_none(livestock_share_of_land.min(), 1),
                                      "max": round_or_none(livestock_share_of_land.max(), 1)}}
for factor_name in ["feed_distr_per_100_tractors", "war_intensity", "labour_prod_2025", "capinv_per_ent_2023_25",
                    "farms_pct"]:
    pair = factors_21[[factor_name, "live_index_alt"]].dropna()
    rho, p_value = stats.spearmanr(pair[factor_name], pair.live_index_alt)
    livestock_sensitivity[f"rho_{factor_name}"] = {"rho": round_or_none(rho, 3), "p": round_or_none(p_value, 4),
                                                   "n": len(pair)}
is_frontline_21 = is_frontline.loc[OBLASTS_21]
frontline_21, rear_21 = factors_21.loc[is_frontline_21 == 1], factors_21.loc[is_frontline_21 == 0]
mann_whitney_alt = stats.mannwhitneyu(frontline_21.live_index_alt, rear_21.live_index_alt, alternative="two-sided")
mann_whitney_main = stats.mannwhitneyu(frontline_21.live_index, rear_21.live_index, alternative="two-sided")
livestock_sensitivity["frontline_test"] = {
    "n_front": int(is_frontline_21.sum()),
    "frontline_median": round_or_none(frontline_21.live_index_alt.median()),
    "rear_median": round_or_none(rear_21.live_index_alt.median()),
    "p": round_or_none(mann_whitney_alt.pvalue, 4),
    "main_index_same_21_p": round_or_none(mann_whitney_main.pvalue, 4),
    "main_index_same_21_frontline_median": round_or_none(frontline_21.live_index.median()),
    "main_index_same_21_rear_median": round_or_none(rear_21.live_index.median()),
    # enterprises keeping animals (2024) as % of enterprises with agricultural land (2025), medians of the two groups
    "livestock_ent_pct_frontline_median": round_or_none(livestock_share_of_land[is_frontline_21 == 1].median(), 1),
    "livestock_ent_pct_rear_median": round_or_none(livestock_share_of_land[is_frontline_21 == 0].median(), 1)}
livestock_sensitivity["partial_war|feed"] = partial_spearman(factors_21, "live_index_alt", "war_intensity",
                                                             ["feed_distr_per_100_tractors"])
livestock_sensitivity["top3"] = factors_21.live_index_alt.sort_values(ascending=False).head(3).round(2).to_dict()
results["livestock_denominator_sensitivity"] = livestock_sensitivity
factors = factors.drop(columns="live_index_alt")
livestock_shares.round(2).assign(D_livestock=livestock_denominator.round(0)).to_csv(
    RESULTS_DIR / "table_livestock_denominator.csv")

# Cluster profiles (Table 3)
cluster_data = shares.join(clusters[["cluster"]]) \
    .join(factors[["large_1000ha_pct", "tractors_per_ent", "feed_distr_per_100_tractors"]]) \
    .assign(frontline=is_frontline)
cluster_data["D"] = denominator
table3 = cluster_data.groupby("cluster").agg(
    regions=("D", "size"), enterprises=("D", "sum"),
    **{tech: (tech, "median") for tech in TECH},
    large_1000ha_pct=("large_1000ha_pct", "median"), tractors_per_ent=("tractors_per_ent", "median"),
    feed_distr_per_100_tractors=("feed_distr_per_100_tractors", "median"), frontline=("frontline", "sum"))
table3["members"] = pd.Series({cluster: ", ".join(clusters.index[clusters.cluster == cluster])
                               for cluster in table3.index})
table3.round(2).to_csv(RESULTS_DIR / "table3_cluster_profiles.csv")
results["clusters"] = table3.round(2).reset_index().to_dict("records")
# Composition of the clusters: share of private farms and the farm / other crop-technology shares (medians)
results["farm_gap_by_cluster"] = {
    int(cluster): {"farms_share_of_D": round_or_none(group.farms_share_of_D.median(), 1),
                   "crop_mean_farms": round_or_none(group.crop_mean_farms.median()),
                   "crop_mean_other": round_or_none(group.crop_mean_other.median())}
    for cluster, group in farm_gap.join(clusters.cluster).groupby("cluster")}

# ---------------------------------------------------------------- 7. Figure 2: LQ heatmap
# Figures 1 and 3 are Excel charts (build_charts_xlsx.py); Excel has no heatmap chart type, so it is drawn here.
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

FIGURES_DIR = RESULTS_DIR / "figures"
FIGURES_DIR.mkdir(exist_ok=True)
LQ_COLOR_CAP = 3            # LQ values > 3 are coloured as 3, so that a few outliers do not wash out the rest
plt.rcParams.update({"font.family": "Times New Roman", "font.size": 10})
heatmap_order = clusters.sort_values(["cluster", "crop_index"], ascending=[True, False]).index
heatmap_values = location_quotient.loc[heatmap_order, TECH].clip(upper=LQ_COLOR_CAP)


def draw_heatmap(language):
    """Draw Figure 2 with labels in one language ("en" or "uk")."""
    tr = translator(language)
    decimal_mark = "," if language == "uk" else "."
    fig, ax = plt.subplots(figsize=(7.5, 6.5))
    image = ax.imshow(heatmap_values.values, cmap="Blues", aspect="auto", vmin=0, vmax=LQ_COLOR_CAP)
    ax.set_xticks(range(len(TECH)), [tr(TECH_UK[tech]) for tech in TECH], rotation=60, ha="right")
    ax.set_yticks(range(len(heatmap_order)),
                  [f"{tr(oblast)} ({clusters.loc[oblast, 'cluster']})" for oblast in heatmap_order])
    for row_pos, oblast in enumerate(heatmap_order):
        for col_pos, tech in enumerate(TECH):
            lq_value = location_quotient.loc[oblast, tech]
            text_color = "white" if min(lq_value, LQ_COLOR_CAP) > 1.6 else "black"   # white text on dark cells
            ax.text(col_pos, row_pos, f"{lq_value:.1f}".replace(".", decimal_mark), ha="center", va="center",
                    fontsize=7, color=text_color)
    colorbar = fig.colorbar(image, ax=ax, shrink=0.6)
    colorbar.set_label(tr("Коефіцієнт локалізації (обрізано на 3,0)"))
    fig.tight_layout()
    fig.savefig(FIGURES_DIR / HEATMAP_NAME[language], dpi=300)
    plt.close(fig)


for figure_language in FIGURE_LANGUAGES:
    draw_heatmap(figure_language)

# ---------------------------------------------------------------- 8. Output
(RESULTS_DIR / "results.json").write_text(json.dumps(results, ensure_ascii=False, indent=1, default=str),
                                          encoding="utf-8")
with open(RESULTS_DIR / "tables.md", "w", encoding="utf-8") as tables_md:
    tables_md.write("# Результати розрахунків (згенеровано compute_regional.py)\n\n")
    for heading, table in [("Табл. 1. Частки (%) за областями", table1),
                           ("Табл. 2. Нерівномірність", table2.set_index("tech")),
                           ("Розрив фермерські / інші", farm_gap), ("Кластери", clusters.round(2)),
                           ("Табл. 3. Профілі кластерів (медіани)", table3.round(2)), ("Чинники", factors.round(2)),
                           ("Кореляції Спірмена", correlations.set_index(["y", "x"]))]:
        tables_md.write(f"## {heading}\n\n{table.to_markdown()}\n\n")
SUMMARY_KEYS = ["oblasts_n", "excluded", "cluster_diagnostics", "k_used", "ari_ward_vs_kmeans", "ari_leave_one_tech_out",
                "ari_mc_c_allocation", "ari_c_1", "ari_c_3", "bootstrap_coclustering_within_mean", "frontline_test",
                "rank_ols_crop", "partial", "farm_gap_regions", "farm_gap_wilcoxon"]
print(json.dumps({key: results[key] for key in SUMMARY_KEYS}, ensure_ascii=False, indent=1))
