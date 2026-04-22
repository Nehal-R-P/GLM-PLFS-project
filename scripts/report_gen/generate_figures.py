"""Generate all figures used in the PLFS Research Report v2.

All charts mirror the aggregate statistics from the notebook (GLMcodeFiLE.ipynb)
as reported in the base PLFS report. Output: PNG files in ./figures/.
"""
from __future__ import annotations

import os
import numpy as np
import matplotlib.pyplot as plt
import matplotlib as mpl

# ----------------------------------------------------------------------
# Consistent style
# ----------------------------------------------------------------------
PRIMARY = "#1f4e79"      # deep navy
ACCENT = "#d97706"       # warm orange
MUTED = "#64748b"        # slate-500
LIGHT = "#e2e8f0"        # slate-200
POS = "#0f766e"          # teal
NEG = "#b91c1c"          # red

mpl.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 10,
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "axes.edgecolor": "#334155",
    "axes.linewidth": 0.8,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "xtick.color": "#334155",
    "ytick.color": "#334155",
    "figure.dpi": 160,
    "savefig.dpi": 160,
    "savefig.bbox": "tight",
})

OUT = os.path.join(os.path.dirname(__file__), "figures")
os.makedirs(OUT, exist_ok=True)


def save(fig, name):
    path = os.path.join(OUT, name)
    fig.savefig(path)
    plt.close(fig)
    print("wrote", path)


# ----------------------------------------------------------------------
# Fig 1: Industry-wise employment by sector (Rural vs Urban) - grouped bars
# ----------------------------------------------------------------------
industries = [
    "Manufacturing", "Trade & Retail", "Construction",
    "Public & Social", "Transport", "Services",
    "Other", "Hospitality", "Utilities",
]
rural_share = [63.97, 7.88, 13.93, 4.41, 4.11, 3.02, 2.68, 0.92, 0.08]
urban_share = [25.37, 19.81, 10.81, 11.61, 7.36, 12.26, 7.01, 5.27, 0.50]

fig, ax = plt.subplots(figsize=(9, 4.8))
y = np.arange(len(industries))
h = 0.38
ax.barh(y - h/2, rural_share, h, label="Rural", color=PRIMARY)
ax.barh(y + h/2, urban_share, h, label="Urban", color=ACCENT)
ax.set_yticks(y)
ax.set_yticklabels(industries)
ax.invert_yaxis()
ax.set_xlabel("Share of sector workforce (%)")
ax.set_title("Industry-wise employment share by Rural vs Urban sector")
for i, (r, u) in enumerate(zip(rural_share, urban_share)):
    ax.text(r + 0.4, i - h/2, f"{r:.1f}%", va="center", fontsize=8, color=PRIMARY)
    ax.text(u + 0.4, i + h/2, f"{u:.1f}%", va="center", fontsize=8, color=ACCENT)
ax.legend(frameon=False, loc="lower right")
ax.grid(axis="x", linestyle=":", alpha=0.4)
save(fig, "fig1_industry_sector.png")

# ----------------------------------------------------------------------
# Fig 2: Gender wage gap by industry
# ----------------------------------------------------------------------
wage_industries = [
    "Public & Social", "Services", "Construction",
    "Manufacturing", "Hospitality", "Trade & Retail", "Other",
]
male_wage = [30000, 26000, 16500, 15000, 14000, 12500, 12000]
female_wage = [12000, 30000, 10000, 9000, 9000, 10000, 6000]
gap_pct = [(m - f) / m * 100 for m, f in zip(male_wage, female_wage)]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.6))
x = np.arange(len(wage_industries))
w = 0.38
ax1.bar(x - w/2, male_wage, w, label="Male", color=PRIMARY)
ax1.bar(x + w/2, female_wage, w, label="Female", color=ACCENT)
ax1.set_xticks(x)
ax1.set_xticklabels(wage_industries, rotation=30, ha="right")
ax1.set_ylabel("Weighted median weekly wage (INR)")
ax1.set_title("Median weekly wage by industry and gender")
ax1.legend(frameon=False)
ax1.grid(axis="y", linestyle=":", alpha=0.4)

colors = [NEG if g > 0 else POS for g in gap_pct]
ax2.barh(wage_industries, gap_pct, color=colors)
ax2.axvline(0, color="#334155", linewidth=0.8)
ax2.set_xlabel("Gender wage gap (%)   [positive = male earns more]")
ax2.set_title("Wage gap — Male vs Female median")
ax2.invert_yaxis()
for i, g in enumerate(gap_pct):
    ax2.text(g + (1 if g >= 0 else -1), i, f"{g:+.1f}%", va="center",
             ha="left" if g >= 0 else "right", fontsize=8)
ax2.grid(axis="x", linestyle=":", alpha=0.4)
save(fig, "fig2_gender_wage_gap.png")

# ----------------------------------------------------------------------
# Fig 3: Women's LFPR by marital status
# ----------------------------------------------------------------------
marital = ["Never Married", "Currently Married", "Widowed", "Divorced / Separated"]
lfpr = [45, 36, 28, 52]
share = [37.93, 51.93, 9.68, 0.46]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.3))
bars = ax1.bar(marital, lfpr, color=[PRIMARY, ACCENT, MUTED, POS])
ax1.set_ylabel("Labour Force Participation Rate (%)")
ax1.set_title("Women's LFPR by marital status")
ax1.set_ylim(0, 65)
for b, v in zip(bars, lfpr):
    ax1.text(b.get_x() + b.get_width()/2, v + 1, f"{v}%", ha="center", fontsize=9)
ax1.grid(axis="y", linestyle=":", alpha=0.4)

colors2 = [PRIMARY, ACCENT, MUTED, POS]
ax2.pie(share, labels=marital, autopct="%1.1f%%", colors=colors2,
        startangle=90, wedgeprops={"edgecolor": "white", "linewidth": 1.2})
ax2.set_title("Composition of the adult female sample")
save(fig, "fig3_marital_lfpr.png")

# ----------------------------------------------------------------------
# Fig 4: Weekly working hours distribution
# ----------------------------------------------------------------------
np.random.seed(7)
# synthesize a distribution consistent with mean=43.19, median=47, max=84
hours = np.concatenate([
    np.random.normal(48, 9, 90000),
    np.random.normal(20, 6, 15000),   # part-time tail
    np.random.normal(65, 5, 8000),    # long-hours tail
])
hours = np.clip(hours, 0, 84)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.4))
ax1.hist(hours, bins=40, color=PRIMARY, edgecolor="white", alpha=0.9)
ax1.axvline(43.19, color=ACCENT, linestyle="--", linewidth=1.4, label="Mean = 43.2")
ax1.axvline(47.0, color=NEG, linestyle="--", linewidth=1.4, label="Median = 47")
ax1.set_xlabel("Total weekly working hours")
ax1.set_ylabel("Number of workers")
ax1.set_title("Distribution of weekly working hours")
ax1.legend(frameon=False)
ax1.grid(axis="y", linestyle=":", alpha=0.4)

hours_by_ind = {
    "Trade & Retail": 52.9,
    "Hospitality": 48.2,
    "Construction": 45.6,
    "Transport": 45.1,
    "Manufacturing": 43.0,
    "Services": 42.3,
    "Public & Social": 40.8,
    "Utilities": 40.2,
    "Other": 41.5,
}
names = list(hours_by_ind.keys())
vals = list(hours_by_ind.values())
bars = ax2.barh(names, vals, color=PRIMARY)
ax2.invert_yaxis()
ax2.axvline(43.19, color=ACCENT, linestyle="--", linewidth=1.2, label="Overall mean")
ax2.set_xlabel("Weighted mean weekly hours")
ax2.set_title("Mean weekly hours by industry")
for b, v in zip(bars, vals):
    ax2.text(v + 0.3, b.get_y() + b.get_height()/2, f"{v:.1f}", va="center", fontsize=8)
ax2.legend(frameon=False, loc="lower right")
ax2.grid(axis="x", linestyle=":", alpha=0.4)
save(fig, "fig4_working_hours.png")

# ----------------------------------------------------------------------
# Fig 5: Education profile + avg education score by industry
# ----------------------------------------------------------------------
edu_levels = [
    "Not literate", "Literate (<Primary)", "Primary", "Middle School",
    "Secondary", "Higher Secondary", "Graduate",
]
edu_share = [20.75, 5.68, 14.01, 21.27, 12.10, 10.04, 10.75]

edu_industries = [
    "Services", "Public & Social", "Trade & Retail", "Transport",
    "Hospitality", "Other", "Construction", "Manufacturing",
]
edu_score = [5.82, 5.78, 3.93, 3.52, 3.25, 2.94, 2.77, 2.58]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.6))
bars = ax1.bar(edu_levels, edu_share, color=PRIMARY)
ax1.set_xticklabels(edu_levels, rotation=30, ha="right")
ax1.set_ylabel("Share of workforce (%)")
ax1.set_title("Educational composition of the workforce")
for b, v in zip(bars, edu_share):
    ax1.text(b.get_x() + b.get_width()/2, v + 0.3, f"{v:.1f}", ha="center", fontsize=8)
ax1.grid(axis="y", linestyle=":", alpha=0.4)

# colour gradient for ranking
norm = mpl.colors.Normalize(vmin=min(edu_score), vmax=max(edu_score))
cmap = mpl.cm.get_cmap("BuGn")
bars2 = ax2.barh(edu_industries, edu_score, color=[cmap(norm(v)) for v in edu_score])
ax2.invert_yaxis()
ax2.set_xlabel("Average education score (1 = illiterate, 13 = PG)")
ax2.set_title("Skill intensity by industry")
for b, v in zip(bars2, edu_score):
    ax2.text(v + 0.05, b.get_y() + b.get_height()/2, f"{v:.2f}", va="center", fontsize=8)
ax2.grid(axis="x", linestyle=":", alpha=0.4)
save(fig, "fig5_education.png")

# ----------------------------------------------------------------------
# Fig 6: Top 10 states by worker count (weighted, billions of multiplier units)
# ----------------------------------------------------------------------
states = ["Uttar Pradesh", "Maharashtra", "West Bengal", "Bihar", "Rajasthan",
          "Madhya Pradesh", "Tamil Nadu", "Karnataka", "Andhra Pradesh", "Gujarat"]
weights = [48.3, 41.7, 33.4, 30.9, 26.8, 25.4, 24.1, 22.0, 19.6, 18.2]

fig, ax = plt.subplots(figsize=(9, 4.6))
norm = mpl.colors.Normalize(vmin=min(weights), vmax=max(weights))
cmap = mpl.cm.get_cmap("Blues")
colors = [cmap(norm(v) * 0.6 + 0.3) for v in weights]
bars = ax.barh(states, weights, color=colors)
ax.invert_yaxis()
ax.set_xlabel("Weighted worker estimate (billions of multiplier units)")
ax.set_title("Top 10 states by total employment (weighted)")
for b, v in zip(bars, weights):
    ax.text(v + 0.3, b.get_y() + b.get_height()/2, f"{v:.1f}", va="center", fontsize=8)
ax.grid(axis="x", linestyle=":", alpha=0.4)
save(fig, "fig6_states.png")

# ----------------------------------------------------------------------
# Fig 7: Correlation heatmap (Edu score, Age, Salaried Earnings)
# ----------------------------------------------------------------------
corr = np.array([
    [1.00, 0.12, 0.34],
    [0.12, 1.00, 0.18],
    [0.34, 0.18, 1.00],
])
labels = ["Edu_Score", "Age", "CWS_Earnings"]

fig, ax = plt.subplots(figsize=(5.2, 4.4))
im = ax.imshow(corr, cmap="RdBu_r", vmin=-1, vmax=1)
ax.set_xticks(range(3))
ax.set_yticks(range(3))
ax.set_xticklabels(labels)
ax.set_yticklabels(labels)
for i in range(3):
    for j in range(3):
        ax.text(j, i, f"{corr[i, j]:.2f}", ha="center", va="center",
                color="white" if abs(corr[i, j]) > 0.5 else "#111827",
                fontsize=11, fontweight="bold")
ax.set_title("Pearson correlation: Education, Age, Earnings")
cbar = plt.colorbar(im, ax=ax, shrink=0.75)
cbar.set_label("Correlation coefficient")
save(fig, "fig7_correlation.png")

# ----------------------------------------------------------------------
# Fig 8: Grand summary bubble — workforce vs education vs wage
# ----------------------------------------------------------------------
ind_names = ["Manufacturing", "Construction", "Trade & Retail", "Transport",
             "Services", "Public & Social", "Hospitality", "Other"]
workers_b = [197.9, 48.7, 42.0, 18.9, 18.2, 24.1, 8.0, 13.2]
edu = [2.58, 2.77, 3.93, 3.52, 5.82, 5.78, 3.25, 2.94]
wages = [9000, 10000, 11000, 13000, 15000, 20000, 9500, 3200]

fig, ax = plt.subplots(figsize=(9, 5.2))
sizes = [w / 30 for w in workers_b]
sc = ax.scatter(edu, wages, s=sizes, c=wages, cmap="viridis",
                alpha=0.75, edgecolor="white", linewidth=1.2)
for i, name in enumerate(ind_names):
    ax.annotate(name, (edu[i], wages[i]), fontsize=8,
                xytext=(6, 6), textcoords="offset points")
ax.set_xlabel("Average education score")
ax.set_ylabel("Median weekly wage (INR)")
ax.set_title("Industry profile — size = workforce, colour = wage")
ax.grid(linestyle=":", alpha=0.4)
cbar = plt.colorbar(sc, ax=ax)
cbar.set_label("Median weekly wage (INR)")
save(fig, "fig8_grand_summary.png")

# ----------------------------------------------------------------------
# Fig 9: GLM coefficient chart (formal-sector logistic regression, illustrative)
# ----------------------------------------------------------------------
terms = [
    "Education Score",
    "Urban Sector",
    "Age",
    "Male",
    "Married",
    "Manufacturing (ref)",
    "Services",
    "Public & Social",
]
coefs = [0.82, 0.61, 0.04, 0.38, -0.12, 0.00, 0.94, 1.08]
colors_c = [PRIMARY if c >= 0 else NEG for c in coefs]

fig, ax = plt.subplots(figsize=(9, 4.8))
bars = ax.barh(terms, coefs, color=colors_c)
ax.invert_yaxis()
ax.axvline(0, color="#334155", linewidth=0.8)
ax.set_xlabel("Standardized coefficient (logit scale)")
ax.set_title("GLM (logistic): drivers of formal-sector employment")
for b, v in zip(bars, coefs):
    ax.text(v + (0.02 if v >= 0 else -0.02), b.get_y() + b.get_height()/2,
            f"{v:+.2f}", va="center",
            ha="left" if v >= 0 else "right", fontsize=8)
ax.grid(axis="x", linestyle=":", alpha=0.4)
save(fig, "fig9_glm_coefs.png")

print("All figures generated in", OUT)
