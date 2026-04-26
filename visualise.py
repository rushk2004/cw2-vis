"""
NHS emergency admissions heatmap - shows % change vs pre-COVID baseline
across ICD-10 diagnosis categories, 2015-16 to 2023-24.

Each cell shows the % change in emergency Finished Admission Episodes (FAE)
for one ICD-10 Primary Diagnosis Summary category in one NHS financial year,
relative to a 3 year pre COVID baseline (mean of 2017-18, 2018-19, 2019-20).

The top 25 categories by baseline emergency volume are shown, sorted so the
categories with the largest 2020-21 drops appear at the top of the chart.
"""

import os
import re

import openpyxl
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.colors import TwoSlopeNorm, LinearSegmentedColormap



# file locations
# write out the exact file names to be used in the dataset
# the dataset must be next to the python file, as it is relative

BASE_FOLDER = os.path.dirname(os.path.abspath(__file__))
DATA_FOLDER = os.path.join(BASE_FOLDER, "NHS Hospital Admissions")

NHS_FILES = {
    "2015-16": "hosp-epis-stat-admi-diag-2015-16-tab.xlsx",
    "2016-17": "hosp-epis-stat-admi-diag-2016-17-tab.xlsx",
    "2017-18": "hosp-epis-stat-admi-diag-2017-18-tab.xlsx",
    "2018-19": "hosp-epis-stat-admi-diag-2018-19-tab.xlsx",
    "2019-20": "hosp-epis-stat-admi-diag-2019-20-tab supp.xlsx",
    "2020-21": "hosp-epis-stat-admi-diag-2020-21-tab.xlsx",
    "2021-22": "hosp-epis-stat-admi-diag-2021-22-tab.xlsx",
    "2022-23": "hosp-epis-stat-admi-diag-2022-23-tab_V2.xlsx",
    "2023-24": "hosp-epis-stat-admi-diag-2023-24-tab.xlsx",
}


# helpers for loading data
# Some rows have a leading asterisk or bullet char before the ICD code
def clean_code(raw_code):
    if not raw_code:
        return ""
    return re.sub(r"^[^A-Za-z0-9]+", "", str(raw_code)).strip()


def find_header_row(rows):
    for i in range(len(rows)):
        row = rows[i]
        if row[2] and "Finished" in str(row[2]):
            return i
    raise ValueError("Could not find the table header row.")


def load_year(filepath):
    workbook = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    sheet = workbook["Primary Diagnosis Summary"]
    rows = list(sheet.iter_rows(values_only=True))

    header_idx = find_header_row(rows)
    header = rows[header_idx]

    # Find which column has "Emergency" in the header
    emergency_col = None
    for col in range(len(header)):
        value = header[col]
        if value and "Emergency" in str(value):
            emergency_col = col
            break

    # Find admissions column. Header wording changed between years:
    # "Admissions" in older files, "Admission Episodes" in some newer ones.
    # Skip cols 0-2 because the word sometimes appears in an intro header too.
    admissions_col = None
    for col in range(3, len(header)):
        value = header[col]
        if value and ("Admissions" in str(value) or "Admission Episodes" in str(value)):
            admissions_col = col
            break

    year_data = {}

    for row in rows[header_idx + 2:]:  # +2 skips the sub-header row
        code = clean_code(row[0])
        description = row[1]
        emergency_admissions = row[emergency_col]
        total_admissions = row[admissions_col]

        # Skip blank rows, totals, and rows where the emergency value isn't a number
        if not code or code == "Total" or not description:
            continue
        if not isinstance(emergency_admissions, (int, float)):
            continue

        if isinstance(total_admissions, (int, float)):
            total = int(total_admissions)
        else:
            total = None

        year_data[code] = {
            "desc": str(description).strip(),
            "emergency": int(emergency_admissions),
            "admissions": total,
        }

    return year_data


def shorten_label(text, max_length=42):
    if len(text) <= max_length:
        return text
    return text[:max_length - 1] + "..."



# load and prepare the data
all_years_data = {}
for year, filename in NHS_FILES.items():
    filepath = os.path.join(DATA_FOLDER, filename)
    all_years_data[year] = load_year(filepath)
    print(f"Loaded {year}: {len(all_years_data[year])} categories")

years = list(NHS_FILES.keys())

# Only keep ICD codes that appear in every year, otherwise the heatmap
# ends up with gaps and the % change calc breaks.
# Start with the first year's codes, then keep intersecting.
common_codes = set(all_years_data[years[0]].keys())
for year in years[1:]:
    year_codes = set(all_years_data[year].keys())
    common_codes = common_codes & year_codes

# Build a table of emergency admissions: rows = years, columns = ICD codes
table = {}
for year in years:
    row = {}
    for code in common_codes:
        row[code] = all_years_data[year][code]["emergency"]
    table[year] = row

emergency_admissions = pd.DataFrame(table).T

# Build description lookup. Prefer the 2023-24 description, fall back to
# 2018-19 if the code wasn't in 2023-24.
descriptions = {}
for code in common_codes:
    if code in all_years_data["2023-24"]:
        descriptions[code] = all_years_data["2023-24"][code]["desc"]
    elif code in all_years_data["2018-19"]:
        descriptions[code] = all_years_data["2018-19"][code]["desc"]
    else:
        descriptions[code] = code

# Pre-COVID baseline = mean of the 3 years before lockdown.
# Using a 3-year mean smooths out year-on-year noise.
baseline_years = ["2017-18", "2018-19", "2019-20"]
baseline = emergency_admissions.loc[baseline_years].mean()

pct_change = (emergency_admissions - baseline) / baseline * 100

# Top 25 by pre-COVID volume. More than 25 and the y-axis becomes unreadable.
sorted_baseline = baseline.sort_values(ascending=False)
top_codes = list(sorted_baseline.index[:25])
plot_data = pct_change[top_codes].T

row_labels = []
for code in top_codes:
    label = f"{shorten_label(descriptions[code])}  [{code}]"
    row_labels.append(label)

# Sort so the biggest 2020-21 drops appear at the top
plot_data = plot_data.sort_values(by="2020-21", ascending=True)

# Re-order row_labels to match the new row order
new_row_labels = []
for code in plot_data.index:
    idx = top_codes.index(code)
    new_row_labels.append(row_labels[idx])
row_labels = new_row_labels


# plotting

fig, ax = plt.subplots(figsize=(17, 13))
fig.patch.set_facecolor("#0f1923")
ax.set_facecolor("#0f1923")

# Diverging palette: blue for drops, off-white at zero, red for increases.
# Had to pick these manually - the built-in 'RdBu_r' was too saturated
# against the dark background.
cmap_colors = ["#1a6b8a", "#4ba3c3", "#f5f0e8", "#e07b39", "#c0392b"]
cmap = LinearSegmentedColormap.from_list("nhs_heatmap", cmap_colors, N=512)
norm = TwoSlopeNorm(vmin=-60, vcenter=0, vmax=60)

heatmap_values = plot_data.values

im = ax.imshow(
    heatmap_values,
    cmap=cmap,
    norm=norm,
    aspect="auto",
    interpolation="nearest",
)

ax.set_xticks(range(len(years)))
ax.set_xticklabels(years, color="#dce8f0", fontsize=8.5, fontweight="bold")
ax.tick_params(top=True, labeltop=True, bottom=True, labelbottom=True)

ax.set_yticks(range(len(row_labels)))
ax.set_yticklabels(row_labels, color="#dce8f0", fontsize=8.2)

# Write the % value inside each cell. Use dark text for near-zero cells
# (light background) and white text elsewhere so it stays readable.
# FIXME: threshold of 25 is a bit arbitrary - works well enough though
for row_idx in range(len(row_labels)):
    for col_idx in range(len(years)):
        val = heatmap_values[row_idx, col_idx]
        if abs(val) < 25:
            text_color = "#0f1923"
        else:
            text_color = "#ffffff"
        ax.text(
            col_idx, row_idx,
            f"{val:+.0f}%",
            ha="center", va="center",
            fontsize=6.8, color=text_color, fontweight="bold",
        )


# annotations
# Box around the lockdown column
lockdown_col = years.index("2020-21")
ax.add_patch(
    mpatches.FancyBboxPatch(
        (lockdown_col - 0.5, -0.5),
        1,
        len(row_labels),
        boxstyle="square,pad=0",
        linewidth=2.5,
        edgecolor="#f5c518",
        facecolor="none",
    )
)

ax.annotate(
    "COVID-19 Lockdown",
    xy=(lockdown_col, len(row_labels) - 0.5),
    xytext=(lockdown_col, len(row_labels) + 3),
    ha="center",
    va="top",
    color="#f5c518",
    fontsize=8.5,
    fontweight="bold",
    arrowprops=dict(arrowstyle="->", color="#f5c518", lw=1.4),
    clip_on=False,
)

sorted_codes = list(plot_data.index)
gall_bladder_code = None
for code in sorted_codes:
    if "K80" in code:
        gall_bladder_code = code
        break

if gall_bladder_code is not None:
    gall_bladder_row = sorted_codes.index(gall_bladder_code)

    ax.add_patch(
        mpatches.FancyBboxPatch(
            (lockdown_col - 0.5, gall_bladder_row - 0.5),
            1, 1,
            boxstyle="square,pad=0",
            linewidth=2.8,
            edgecolor="#FF0000",
            facecolor="none",
        )
    )

    ax.annotate(
        "Unique observation: only category to increase during lockdown (+3%)",
        xy=(lockdown_col, gall_bladder_row),
        xytext=(lockdown_col + 0.5, len(row_labels) + 2),
        ha="left",
        va="top",
        color="#FF0000",
        fontsize=10,
        fontweight="bold",
        clip_on=False,
        arrowprops=dict(arrowstyle="->", color="#FF0000", lw=1.3),
    )


# colour bar

cbar = fig.colorbar(im, ax=ax, fraction=0.022, pad=0.02, aspect=28)
cbar.set_label(
    "Colour = % Change in Emergency Admissions\n"
    "vs. Pre-COVID Baseline: mean of 2017-18, 2018-19, 2019-20\n"
    "Teal-Blue = Decrease  |  Off-White = No Change  |  Amber-Red = Increase",
    color="#dce8f0",
    fontsize=7.8,
    labelpad=10,
)
cbar.ax.yaxis.set_tick_params(color="#dce8f0", labelcolor="#dce8f0")
cbar.outline.set_edgecolor("#dce8f0")
cbar.set_ticks([-60, -40, -20, 0, 20, 40, 60])
cbar.set_ticklabels([
    "-60%\nStrong decrease",
    "-40%",
    "-20%",
    "0%\nBaseline",
    "+20%",
    "+40%",
    "+60%\nStrong increase",
])


# titles

ax.set_title(
    "COVID-19 Lockdown Impact on Emergency Hospital Admissions by Diagnosis Category\n"
    "NHS England - Financial Years 2015-16 to 2023-24",
    color="#ffffff",
    fontsize=12.5,
    fontweight="bold",
    pad=28,
)

fig.text(
    0.5, 0.955,
    "Data Level: Primary Diagnosis Summary (ICD-10 Chapter Groups) - "
    "Focus Cohort: All Age Groups (0-90+) - All Genders - England NHS",
    color="#a8c8e0",
    fontsize=8.2,
    ha="center", va="bottom",
    style="italic",
)


# labels
ax.set_xlabel(
    "Financial Year (NHS England, April-March)",
    color="#dce8f0", fontsize=10, labelpad=10,
)
ax.set_ylabel(
    "ICD-10 Diagnosis Category (sorted by 2020-21 % change, biggest drops at top)",
    color="#dce8f0", fontsize=8.5, labelpad=10,
)

# legend

fig.text(
    0.01, 0.01,
    "Visual Mappings:\n"
    "  Colour      ->  % change in emergency admissions vs. pre-COVID baseline\n"
    "  X-axis      ->  NHS financial year, April-March\n"
    "  Y-axis      ->  ICD-10 diagnosis category\n"
    "  Cell value  ->  Exact percentage change for that category and year\n"
    "  Gold border ->  2020-21 COVID-19 lockdown year\n"
    "  Red border  ->  Gall bladder category: unique increase during lockdown",
    color="#8ab8d0", fontsize=12,
    ha="left", va="bottom",
    bbox=dict(boxstyle="round,pad=0.4", facecolor="#132030",
              edgecolor="#2e4a5e", alpha=0.9),
)

ax.tick_params(axis="both", colors="#dce8f0", length=3)
for spine in ax.spines.values():
    spine.set_edgecolor("#2e4a5e")

fig.tight_layout(rect=[0, 0.07, 1, 0.95])


# save the image

output_path = os.path.join(BASE_FOLDER, "nhs_emergency_admissions_heatmap.png")
fig.savefig(output_path, dpi=600, bbox_inches="tight", facecolor=fig.get_facecolor())
plt.close(fig)

print(f"Saved to {output_path}")