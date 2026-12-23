r"""Automatically build the 4-week COSMIC-2 ionPrf QC final PowerPoint (.pptx).

Combines:
  - Week 1 verified report metrics (COSMIC2_ionPrf_Data_Quality_Report.docx)
  - Week 2 verified report metrics (COSMIC2_ionPrf_Smoothness_Fluctuations_Report (2).docx)
  - Week 3 live CSV outputs (peaks_summary/*.csv) auto-discovered from C:\ionprf_data
  - Week 4 live v2.1.0 outputs (qc_summary.json, validation/*.csv & *.png) with verified fallback
"""
from __future__ import annotations

import argparse
import json
import math
import os
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

# ---------------------------------------------------------------------------
# Visual theme (modern space-science academic palette)
# ---------------------------------------------------------------------------
NAVY      = RGBColor(0x0B, 0x1F, 0x3A)
NAVY_MID  = RGBColor(0x13, 0x2F, 0x54)
TEAL      = RGBColor(0x0F, 0x76, 0x6E)
TEAL_LT   = RGBColor(0xCC, 0xFB, 0xF1)
BLUE      = RGBColor(0x1D, 0x4E, 0xD8)
AMBER     = RGBColor(0xD9, 0x77, 0x06)
AMBER_LT  = RGBColor(0xFE, 0xF3, 0xC7)
CRIMSON   = RGBColor(0xDC, 0x26, 0x26)
RED_LT    = RGBColor(0xFE, 0xE2, 0xE2)
GREEN     = RGBColor(0x15, 0x80, 0x3D)
GREEN_LT  = RGBColor(0xDC, 0xFC, 0xE7)
BG_LIGHT  = RGBColor(0xF8, 0xFA, 0xFC)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
TEXT_DARK = RGBColor(0x0F, 0x17, 0x2A)
TEXT_MUT  = RGBColor(0x47, 0x55, 0x69)
TEXT_LT   = RGBColor(0xCB, 0xD5, 0xE1)
BORDER    = RGBColor(0xCB, 0xD5, 0xE1)
ROW_ALT   = RGBColor(0xF1, 0xF5, 0xF9)

FONT_MAIN = "Segoe UI"
SLIDE_W = 13.333
SLIDE_H = 7.5

# Matplotlib hex versions
C_NAVY    = "#0B1F3A"
C_TEAL    = "#0F766E"
C_BLUE    = "#1D4ED8"
C_AMBER   = "#D97706"
C_RED     = "#DC2626"
C_GREEN   = "#15803D"
C_SLATE   = "#475569"
C_MUTED   = "#94A3B8"
C_PURPLE  = "#6D28D9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.titlesize": 11.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "xtick.labelsize": 8.5,
    "ytick.labelsize": 8.5,
    "legend.fontsize": 8.5,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

# ---------------------------------------------------------------------------
# Verified Week 1 & Week 2 report constants (exact from attached .docx files)
# ---------------------------------------------------------------------------
W1_YEARS = ["2020", "2021", "2022", "2023", "2024"]
W1_PROFILES_YR = [1018917, 1562303, 1454096, 1419609, 1269408]
W1_HARD_PCT_YR = [0.1060, 0.3005, 0.7211, 0.0051, 0.0069]
W1_GT1E7_YR    = [0.1011, 0.2811, 0.6565, 0.0038, 0.0035]
W1_OOR_YR      = [0.0748, 0.2153, 0.5249, 0.0001, 0.0000]
W1_EDGE_YR     = [1.4176, 1.0483, 1.3246, 2.5963, 4.2762]
W1_SATS        = ["C2E1", "C2E2", "C2E3", "C2E4", "C2E5", "C2E6"]
W1_SAT_HARD    = [0.2722, 0.1835, 0.2477, 0.2560, 0.2715, 0.2366]

W2_YEARS       = ["2020", "2021", "2022", "2023", "2024"]
W2_GPS_SIGMA   = [332, 337, 350, 382, 405]
W2_GLO_SIGMA   = [416, 660, 1167, 1622, 1874]
W2_GPS_GT1     = [7.70, 4.70, 1.78, 1.70, 1.75]
W2_GLO_GT1     = [11.77, 16.83, 11.36, 9.15, 8.91]
W2_GPS_CORE    = [13.4, 17.0, 19.8, 22.0, 21.9]
W2_GLO_CORE    = [30.2, 36.9, 39.9, 40.6, 41.2]
W2_GPS_CORE10  = [2.37, 2.35, 2.72, 3.65, 3.97]
W2_GLO_CORE10  = [6.91, 5.70, 5.32, 5.46, 6.01]
W2_GPS_END     = [5.4, 8.1, 11.2, 14.1, 14.3]
W2_GLO_END     = [6.7, 8.3, 10.6, 12.5, 12.7]
W2_GPS_NEGP    = [7.92, 6.36, 3.03, 2.01, 1.91]
W2_GLO_NEGP    = [11.66, 10.83, 5.34, 3.61, 3.33]

W2_PRNS        = ["G21", "G16", "G13", "G20", "G22", "G28", "G19", "G02", "G11", "G14", "Other 22\n(med.)"]
W2_PRN_SHARE   = [23.2, 21.1, 20.6, 20.2, 15.3, 14.4, 11.5, 10.7, 8.3, 6.9, 3.8]
W2_PRN_SIGMA   = [903, 862, 827, 810, 661, 644, 568, 534, 350, 320, 304]

W2_LT_LABELS   = ["|lat|<15\nDay", "|lat|<15\nNight", "15-30\nDay", "15-30\nNight", ">30\nDay", ">30\nNight"]
W2_LT_NEGF     = [6.6, 47.0, 7.0, 41.1, 8.4, 54.2]
W2_LT_STRUCT   = [14.0, 38.1, 10.0, 25.6, 21.6, 39.8]

# Verified Week 4 v2.0 / v2.1.0 fallback (used ONLY if live files not located)
W4_V20_FALLBACK = {
    "PASS_CLEAN": 51.83,
    "PASS_CAUTION": 23.45,
    "REVIEW_STRUCTURE": 12.94,
    "REJECT": 11.79,
}
W4_V21_FALLBACK = {
    "PASS_CLEAN": (4488657, 66.75),
    "PASS_CAUTION": (703919, 10.47),
    "REVIEW_STRUCTURE": (934838, 13.90),
    "REJECT": (596924, 8.88),
}
W4_UP_FALLBACK = [
    ("A_PRIME",    2369238, 107171, 54693,  59088, 2590190),
    ("B_ADVISORY", 1596530, 141822, 328866, 63933, 2131151),
    ("C_SUSPECT",   522613, 441932, 522033, 357716, 1844294),
    ("D_REJECT",       276,  12994,  29246, 116187,  158703),
]
W4_ABLATION_FALLBACK = [
    ("NEG_DEPTH_F_HIGH",      "HARD", 3.145, 0,      110432),
    ("NEG_DEPTH_F_ELEVATED",  "SOFT", 13.537, 178083, 52109),
    ("HIGH_BOT_ALT",          "HARD", 0.770, 34867,   47079),
    ("TEC_NEG_ELEVATED",      "SOFT", 7.984, 8972,    46846),
    ("ATTR_HM_DISAGREE",      "SOFT", 2.250, 421,     41969),
    ("PEAK_FIT_FAIL",         "HARD", 2.121, 10052,   41713),
    ("ATTR_NM_DISAGREE",      "SOFT", 1.894, 353,     39599),
    ("MAX_SPIKE_Z_CORE_HIGH", "HARD", 0.805, 0,       39024),
    ("DRIFT_KM_HIGH",         "SOFT", 4.410, 116691,  25940),
    ("PTEC_LOW_ALT_SPIKE",    "SOFT", 1.816, 31293,   25861),
    ("SPIKE_CORE_DETECTED",   "SOFT", 4.224, 103632,  20626),
    ("PTEC_SLAB_OUTLIER",     "SOFT", 1.367, 2993,    19725),
    ("ROUGH_REL_F_HIGH",      "HARD", 0.510, 20,      14030),
    ("JUMP_F_REL_HIGH",       "HARD", 0.490, 1,        3889),
]
W4_LT_FALLBACK = [
    ("00-04", 42.69, 15.27, 28.65, 13.40),
    ("04-08", 69.37,  7.73, 15.48,  7.41),
    ("08-12", 86.89,  6.38,  3.62,  3.11),
    ("12-16", 85.94,  6.37,  3.58,  4.10),
    ("16-20", 70.81, 13.07,  7.01,  9.11),
    ("20-24", 42.10, 14.49, 26.47, 16.94),
]
W4_LAT_FALLBACK = [
    ("[-60,-30)", 58.81, 15.66, 16.33,  9.20),
    ("[-30,-10)", 73.03,  9.17, 11.11,  6.70),
    ("[-10,10)",  62.52, 10.89, 15.64, 10.94),
    ("[10,30)",   68.16,  9.77, 13.56,  8.50),
    ("[30,60)",   57.49, 14.17, 18.39,  9.95),
]
W4_YR_FALLBACK = [
    ("2020", 64.91, 10.31, 15.08,  9.70),
    ("2021", 64.88, 10.47, 16.16,  8.48),
    ("2022", 67.93, 10.81, 13.46,  7.79),
    ("2023", 68.60, 10.26, 12.54,  8.60),
    ("2024", 67.12, 10.43, 12.20, 10.25),
]

# ---------------------------------------------------------------------------
# Auto-discovery helpers
# ---------------------------------------------------------------------------
def first_existing(paths: Sequence[Path]) -> Optional[Path]:
    for p in paths:
        if p.exists():
            return p
    return None


def safe_json(path: Optional[Path]) -> Optional[dict]:
    if not path or not path.exists():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8", errors="replace"))
    except Exception:
        return None


def safe_csv(path: Optional[Path], **kwargs: Any) -> pd.DataFrame:
    if not path or not path.exists():
        return pd.DataFrame()
    try:
        return pd.read_csv(path, low_memory=False, **kwargs)
    except Exception:
        return pd.DataFrame()


def discover_sources(root: Path) -> Dict[str, Optional[Path]]:
    sub = root / "IITK_Internship_Submission"
    w3_peaks = first_existing([
        sub / "Week3_Peaks_and_TEC" / "results" / "peaks_summary",
        root / "03_Week3_Peaks_and_TEC" / "peaks_summary",
    ])
    w4_res = first_existing([
        sub / "Week4_QC_Classification_and_Tool" / "results",
        root / "qc_out_v21_final",
        root / "qc_out_v21",
    ])
    w4_val = first_existing([
        (w4_res / "validation") if w4_res else Path("__none__"),
        root / "qc_out_v21_final" / "validation",
        root / "qc_out_v21" / "validation",
    ])
    w4_v20 = first_existing([
        root / "qc_out_full",
    ])
    w1_val = first_existing([
        sub / "Week1_Data_Integrity" / "results" / "qc_summary" / "validation",
        root / "01_Week1_Data_Integrity" / "qc_summary" / "validation",
    ])
    return {
        "sub": sub if sub.exists() else None,
        "w1_val": w1_val,
        "w3_peaks": w3_peaks,
        "w4_res": w4_res,
        "w4_val": w4_val,
        "w4_v20": w4_v20,
    }


def collect_existing_pngs(root: Path, src: Dict[str, Optional[Path]]) -> Dict[str, List[Path]]:
    out: Dict[str, List[Path]] = {"w1": [], "w2": [], "w3": [], "w4": []}
    seen = set()

    def _add(key: str, folder: Optional[Path]) -> None:
        if not folder or not folder.exists():
            return
        for p in sorted(folder.rglob("*.png")):
            if "presentation_assets" in p.parts:
                continue
            rp = str(p.resolve()).lower()
            if rp not in seen:
                seen.add(rp)
                out[key].append(p)

    sub = src.get("sub")
    if sub:
        _add("w1", sub / "Week1_Data_Integrity" / "figures")
        _add("w2", sub / "Week2_Smoothness_Fluctuations" / "figures")
        _add("w3", sub / "Week3_Peaks_and_TEC" / "figures")
        _add("w4", sub / "Week4_QC_Classification_and_Tool" / "figures")
    _add("w4", src.get("w4_val"))
    _add("w3", root / "03_Week3_Peaks_and_TEC" / "peaks_summary")
    return out


# ---------------------------------------------------------------------------
# Matplotlib chart generators (300 DPI)
# ---------------------------------------------------------------------------
def _clean_ax(ax: Any, grid_axis: str = "y") -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    if grid_axis:
        ax.grid(axis=grid_axis, linestyle="--", alpha=0.35, color=C_MUTED)
        ax.set_axisbelow(True)


def make_w1_gnss_year_chart(out: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.15), gridspec_kw={"width_ratios": [1.25, 1.0]})
    x = np.arange(len(W1_YEARS))
    w = 0.27
    b1 = ax1.bar(x - w, W1_HARD_PCT_YR, w, color=C_RED, label="Any hard flag")
    b2 = ax1.bar(x, W1_GT1E7_YR, w, color=C_AMBER, label="Density > 1e7 el/cm\u00b3")
    b3 = ax1.bar(x + w, W1_OOR_YR, w, color=C_BLUE, label="Out of valid range")
    for bars in (b1, b2, b3):
        for rect in bars:
            hv = rect.get_height()
            if hv >= 0.05:
                ax1.text(rect.get_x() + rect.get_width() / 2, hv + 0.018, f"{hv:.2f}", ha="center", va="bottom", fontsize=7)
    ax1.set_xticks(x)
    ax1.set_xticklabels(W1_YEARS)
    ax1.set_ylabel("Flagged profiles (%)")
    ax1.set_ylim(0, 0.88)
    ax1.set_title("Hard-Reject Rate by Year (2022 Peak)")
    ax1.legend(frameon=False, loc="upper right")
    _clean_ax(ax1)

    cats = ["GPS\n(54.1%)", "GLONASS\n(45.9%)"] + W1_SATS
    vals = [0.4476, 0.0044] + W1_SAT_HARD
    cols = [C_RED, C_TEAL] + [C_NAVY] * 6
    xc = np.arange(len(cats))
    bars2 = ax2.bar(xc, vals, color=cols, width=0.68)
    ax2.axvline(1.5, color=C_MUTED, linestyle=":", linewidth=1.2)
    for rect, v in zip(bars2, vals):
        ax2.text(rect.get_x() + rect.get_width() / 2, v + 0.012, f"{v:.3f}%" if v < 0.02 else f"{v:.2f}%", ha="center", va="bottom", fontsize=6.6)
    ax2.set_xticks(xc)
    ax2.set_xticklabels(cats, fontsize=7.5)
    ax2.set_ylabel("Any hard flag (%)")
    ax2.set_ylim(0, 0.56)
    ax2.set_title("GPS vs. GLONASS (~100x) & Uniform Satellites")
    _clean_ax(ax2)

    fig.tight_layout(pad=1.6)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w1_profile_volume_chart(out: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 3.85))
    x = np.arange(len(W1_YEARS))
    profs_m = [v / 1e6 for v in W1_PROFILES_YR]
    bars = ax1.bar(x, profs_m, color=[C_BLUE, C_TEAL, C_TEAL, C_TEAL, C_TEAL], width=0.58)
    for rect, v in zip(bars, profs_m):
        ax1.text(rect.get_x() + rect.get_width() / 2, v + 0.03, f"{v:.2f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(W1_YEARS)
    ax1.set_ylabel("Profiles (millions)")
    ax1.set_ylim(0, 1.85)
    ax1.set_title("Annual Profile Counts (Total: 6.72M)")
    _clean_ax(ax1)

    ax2.plot(x, W1_EDGE_YR, marker="o", linewidth=2.4, markersize=7, color=C_AMBER, label="Peak at window edge (%)")
    for xi, yv in zip(x, W1_EDGE_YR):
        ax2.text(xi, yv + 0.22, f"{yv:.2f}%", ha="center", va="bottom", fontsize=8, color=C_NAVY)
    ax2.set_xticks(x)
    ax2.set_xticklabels(W1_YEARS)
    ax2.set_ylabel("Edge-peak share (%)")
    ax2.set_ylim(0, 5.2)
    ax2.set_title("Edge-Peak Incidence Rising Toward Solar Max")
    _clean_ax(ax2)

    fig.tight_layout(pad=1.6)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w2_noise_chart(out: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.15))
    x = np.arange(len(W2_YEARS))
    w = 0.34
    b1 = ax1.bar(x - w / 2, W2_GPS_SIGMA, w, color=C_BLUE, label="GPS")
    b2 = ax1.bar(x + w / 2, W2_GLO_SIGMA, w, color=C_AMBER, label="GLONASS")
    for bars in (b1, b2):
        for rect in bars:
            hv = rect.get_height()
            ax1.text(rect.get_x() + rect.get_width() / 2, hv + 35, f"{int(hv)}", ha="center", va="bottom", fontsize=7.5)
    ax1.set_xticks(x)
    ax1.set_xticklabels(W2_YEARS)
    ax1.set_ylabel("Median sigma_F (el/cm\u00b3)")
    ax1.set_ylim(0, 2220)
    ax1.set_title("Absolute F-Region Roughness (Median sigma_F)")
    ax1.legend(frameon=False, loc="upper left")
    _clean_ax(ax1)

    ax2.plot(x, W2_GPS_GT1, marker="o", linewidth=2.4, markersize=7, color=C_BLUE, label="GPS (>1% NmF2)")
    ax2.plot(x, W2_GLO_GT1, marker="s", linewidth=2.4, markersize=7, color=C_AMBER, label="GLONASS (>1% NmF2)")
    for xi, vg, vr in zip(x, W2_GPS_GT1, W2_GLO_GT1):
        ax2.text(xi, vg - 1.1 if xi == 0 else vg - 1.2, f"{vg:.1f}%", ha="center", fontsize=7.5, color=C_BLUE)
        ax2.text(xi, vr + 0.65, f"{vr:.1f}%", ha="center", fontsize=7.5, color=C_AMBER)
    ax2.set_xticks(x)
    ax2.set_xticklabels(W2_YEARS)
    ax2.set_ylabel("Profiles with sigma_F / NmF2 > 1% (%)")
    ax2.set_ylim(0, 20.5)
    ax2.set_title("Relative Noise (>1% of NmF2) by Year")
    ax2.legend(frameon=False, loc="upper right")
    _clean_ax(ax2)

    fig.tight_layout(pad=1.6)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w2_prn_chart(out: Path) -> Path:
    fig, ax = plt.subplots(figsize=(7.6, 4.35))
    y = np.arange(len(W2_PRNS))[::-1]
    cols = [C_AMBER] * 10 + [C_TEAL]
    bars = ax.barh(y, W2_PRN_SHARE, color=cols, height=0.66)
    ax.axvline(3.8, color=C_TEAL, linestyle="--", linewidth=1.2, alpha=0.8)
    for rect, pct, sig in zip(bars, W2_PRN_SHARE, W2_PRN_SIGMA):
        ax.text(pct + 0.35, rect.get_y() + rect.get_height() / 2, f"{pct:.1f}%  (med {sig} el/cm\u00b3)", va="center", fontsize=8)
    ax.set_yticks(y)
    ax.set_yticklabels(W2_PRNS)
    ax.set_xlabel("High-noise profile share: sigma_F > 1,800 el/cm\u00b3 (%)")
    ax.set_xlim(0, 32.5)
    ax.set_title("Top 10 Elevated GPS PRNs vs. Other 22 PRNs (2020-2024)")
    _clean_ax(ax, grid_axis="x")
    fig.tight_layout(pad=1.3)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w2_spikes_lt_chart(out: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.8, 4.05))
    x = np.arange(len(W2_YEARS))
    ax1.plot(x, W2_GLO_CORE, marker="s", lw=2.2, color=C_AMBER, label="GLONASS core >5\u03c3")
    ax1.plot(x, W2_GPS_CORE, marker="o", lw=2.2, color=C_BLUE, label="GPS core >5\u03c3")
    ax1.plot(x, W2_GLO_NEGP, marker="^", lw=1.9, ls="--", color=C_RED, label="GLONASS neg near peak")
    ax1.plot(x, W2_GPS_NEGP, marker="v", lw=1.9, ls="--", color=C_TEAL, label="GPS neg near peak")
    ax1.set_xticks(x)
    ax1.set_xticklabels(W2_YEARS)
    ax1.set_ylabel("Profiles (%)")
    ax1.set_ylim(0, 48)
    ax1.set_title("Core Spikes & Near-Peak Negatives")
    ax1.legend(frameon=False, fontsize=7.5, loc="upper left")
    _clean_ax(ax1)

    xl = np.arange(len(W2_LT_LABELS))
    w = 0.36
    b1 = ax2.bar(xl - w / 2, W2_LT_NEGF, w, color=C_RED, label="Negative F density (%)")
    b2 = ax2.bar(xl + w / 2, W2_LT_STRUCT, w, color=C_PURPLE, label="Initial structure cand. (%)")
    for bars in (b1, b2):
        for rect in bars:
            hv = rect.get_height()
            ax2.text(rect.get_x() + rect.get_width() / 2, hv + 1.0, f"{hv:.0f}", ha="center", va="bottom", fontsize=7.2)
    ax2.set_xticks(xl)
    ax2.set_xticklabels(W2_LT_LABELS, fontsize=7.8)
    ax2.set_ylabel("Profiles (%)")
    ax2.set_ylim(0, 64)
    ax2.set_title("Day vs. Night & Latitude Dependence")
    ax2.legend(frameon=False, fontsize=7.8, loc="upper left")
    _clean_ax(ax2)

    fig.tight_layout(pad=1.5)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w3_flag_chart(df: pd.DataFrame, out: Path) -> Optional[Path]:
    if df.empty:
        return None
    label_col = next((c for c in df.columns if any(k in c.lower() for k in ("flag", "metric", "name", "rule"))), df.columns[0])
    num_cols = [c for c in df.columns if c != label_col and pd.api.types.is_numeric_dtype(df[c])]
    if not num_cols:
        return None
    val_col = next((c for c in num_cols if any(k in c.lower() for k in ("pct", "percent", "rate", "frac", "share"))), num_cols[0])
    sub = df[[label_col, val_col]].dropna().copy()
    sub[val_col] = pd.to_numeric(sub[val_col], errors="coerce")
    sub = sub.dropna()
    if sub.empty:
        return None
    vals = sub[val_col].to_numpy(dtype=float)
    is_frac = (np.nanmax(vals) <= 1.01) and not any(k in val_col.lower() for k in ("pct", "%", "percent"))
    if is_frac:
        sub["plot_val"] = vals * 100.0
    else:
        sub["plot_val"] = vals
    sub = sub.sort_values("plot_val", ascending=True).tail(10)
    fig, ax = plt.subplots(figsize=(6.8, 3.8))
    y = np.arange(len(sub))
    bars = ax.barh(y, sub["plot_val"], color=C_TEAL, height=0.64)
    xmax = float(sub["plot_val"].max())
    for rect, pv in zip(bars, sub["plot_val"]):
        ax.text(pv + xmax * 0.02 + 0.05, rect.get_y() + rect.get_height() / 2, f"{pv:.2f}%", va="center", fontsize=8)
    ax.set_yticks(y)
    ax.set_yticklabels([str(s)[:28] for s in sub[label_col]], fontsize=8)
    ax.set_xlabel("Share of profiles (%)")
    ax.set_xlim(0, max(xmax * 1.25, 1.0))
    ax.set_title("Week 3 Flag Rates (Live peaks_summary)")
    _clean_ax(ax, grid_axis="x")
    fig.tight_layout(pad=1.2)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w3_year_chart(df: pd.DataFrame, title: str, out: Path) -> Optional[Path]:
    if df.empty:
        return None
    yr_col = next((c for c in df.columns if "year" in c.lower()), None)
    if not yr_col:
        return None
    num_cols = [c for c in df.columns if c != yr_col and pd.api.types.is_numeric_dtype(df[c])]
    skip_like = ("count", "n_total", "total", "profiles", "n_profiles", "rows", "n_obs")
    rate_cols = [c for c in num_cols if not any(k in c.lower() for k in skip_like)]
    use_cols = (rate_cols if rate_cols else num_cols)[:4]
    if not use_cols:
        return None
    work = df.copy()
    work[yr_col] = work[yr_col].astype(str)
    grp = work.groupby(yr_col, sort=True)[use_cols].mean().reset_index()
    if len(grp) < 2:
        return None
    fig, ax = plt.subplots(figsize=(6.8, 3.65))
    x = np.arange(len(grp))
    colors = [C_BLUE, C_TEAL, C_AMBER, C_RED]
    for ci, col in enumerate(use_cols):
        ax.plot(x, grp[col].to_numpy(dtype=float), marker="o", lw=2.1, color=colors[ci % len(colors)], label=col[:24])
    ax.set_xticks(x)
    ax.set_xticklabels(grp[yr_col].tolist())
    ax.set_title(title)
    ax.legend(frameon=False, fontsize=7.5, loc="best")
    _clean_ax(ax)
    fig.tight_layout(pad=1.2)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w4_v20_v21_chart(v20_pcts: Dict[str, float], v21_pcts: Dict[str, float], out: Path) -> Path:
    tiers = ["PASS_CLEAN", "PASS_CAUTION", "REVIEW_STRUCTURE", "REJECT"]
    labels = ["PASS_CLEAN", "PASS_CAUTION", "REVIEW_\nSTRUCTURE", "REJECT"]
    y20 = [v20_pcts.get(t, 0.0) for t in tiers]
    y21 = [v21_pcts.get(t, 0.0) for t in tiers]
    x = np.arange(len(tiers))
    w = 0.35
    fig, ax = plt.subplots(figsize=(7.2, 4.05))
    b1 = ax.bar(x - w / 2, y20, w, color="#94A3B8", label="v2.0 (27 rules)")
    b2 = ax.bar(x + w / 2, y21, w, color=[C_GREEN, C_AMBER, C_BLUE, C_RED], label="v2.1.0 (31 rules)")
    for bars in (b1, b2):
        for rect in bars:
            hv = rect.get_height()
            ax.text(rect.get_x() + rect.get_width() / 2, hv + 1.0, f"{hv:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.5)
    ax.set_ylabel("Share of 6,724,338 profiles (%)")
    ax.set_ylim(0, 79)
    ax.set_title("Classification Shift: v2.0 \u2192 v2.1.0")
    ax.legend(frameon=False, loc="upper right")
    _clean_ax(ax)
    fig.tight_layout(pad=1.3)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w4_ablation_chart(rows: List[Tuple[str, str, float, int, int]], out: Path) -> Path:
    top = sorted(rows, key=lambda r: r[4], reverse=True)[:12]
    top = list(reversed(top))
    fig, ax = plt.subplots(figsize=(6.8, 4.25))
    y = np.arange(len(top))
    vals = [r[4] / 1000.0 for r in top]
    cols = [C_RED if r[1] == "HARD" else C_AMBER for r in top]
    bars = ax.barh(y, vals, color=cols, height=0.66)
    xmax = max(vals) if vals else 1.0
    for rect, r in zip(bars, top):
        ax.text(rect.get_width() + xmax * 0.015, rect.get_y() + rect.get_height() / 2, f"{r[4]:,}  ({r[2]:.2f}%)", va="center", fontsize=7.5)
    ax.set_yticks(y)
    ax.set_yticklabels([r[0] for r in top], fontsize=7.6)
    ax.set_xlabel("Unique rejects (thousands of profiles)")
    ax.set_xlim(0, xmax * 1.34)
    ax.set_title("Top 12 Rules by Unique Rejects (HARD=Red, SOFT=Amber)")
    _clean_ax(ax, grid_axis="x")
    fig.tight_layout(pad=1.2)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w4_bias_chart(lt_rows: List[Tuple[str, float, float, float, float]],
                       lat_rows: List[Tuple[str, float, float, float, float]],
                       yr_rows: List[Tuple[str, float, float, float, float]],
                       global_rej: float,
                       out: Path) -> Path:
    fig, axes = plt.subplots(1, 3, figsize=(11.9, 4.1), sharey=False)
    specs = [
        (axes[0], lt_rows, "By Local Time (LT)", "Night-day gap: 21.7 \u2192 13.8 pp"),
        (axes[1], lat_rows, "By Latitude (deg)", "Within -2.2 to +2.1 pp"),
        (axes[2], yr_rows, "By Year (Solar Cycle)", "PASS_CAUTION flat (10.3-10.8%)"),
    ]
    for ax, rows, title, sub in specs:
        labels = [r[0] for r in rows]
        rej = [r[4] for r in rows]
        rev = [r[3] for r in rows]
        cau = [r[2] for r in rows]
        x = np.arange(len(labels))
        w = 0.27
        ax.bar(x - w, rej, w, color=C_RED, label="REJECT")
        ax.bar(x, rev, w, color=C_BLUE, label="REVIEW_STRUCT")
        ax.bar(x + w, cau, w, color=C_AMBER, label="PASS_CAUTION")
        ax.axhline(global_rej, color=C_NAVY, ls="--", lw=1.0, alpha=0.8, label=f"Global rej {global_rej:.2f}%")
        ax.set_xticks(x)
        ax.set_xticklabels(labels, fontsize=7.6, rotation=18 if len(labels) > 5 else 0)
        ax.set_title(f"{title}\n({sub})", fontsize=9.8)
        ax.set_ylabel("Profiles (%)")
        ax.set_ylim(0, max(max(rej + rev + cau, default=20.0) * 1.25, 22.0))
        _clean_ax(ax)
    axes[0].legend(frameon=False, fontsize=7.4, loc="upper center")
    fig.tight_layout(pad=1.4)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


# ---------------------------------------------------------------------------
# python-pptx layout helpers
# ---------------------------------------------------------------------------
def set_slide_bg(slide: Any, color: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide: Any, x: float, y: float, w: float, h: float,
             fill: Optional[RGBColor] = None, line_color: Optional[RGBColor] = None,
             line_pt: float = 0.75, rounded: bool = False) -> Any:
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.shadow.inherit = False
    if rounded:
        try:
            sh.adjustments[0] = 0.05
        except Exception:
            pass
    if fill is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if line_color is not None:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    return sh


def add_text(slide: Any, x: float, y: float, w: float, h: float, text: str,
             size: float = 11.5, color: RGBColor = TEXT_DARK, bold: bool = False,
             italic: bool = False, align: Any = PP_ALIGN.LEFT,
             valign: Any = MSO_ANCHOR.TOP, font: str = FONT_MAIN,
             line_spacing: float = 1.15) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
    return tb


def add_bullets(slide: Any, x: float, y: float, w: float, h: float,
                items: Sequence[Tuple[str, str]], size: float = 10.8,
                color: RGBColor = TEXT_DARK, lead_color: RGBColor = NAVY,
                space_after: float = 5.5) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for idx, (lead, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.14
        r0 = p.add_run()
        r0.text = "\u25aa  "
        r0.font.name = FONT_MAIN
        r0.font.size = Pt(size - 0.5)
        r0.font.bold = True
        r0.font.color.rgb = TEAL
        if lead:
            r1 = p.add_run()
            r1.text = lead + " "
            r1.font.name = FONT_MAIN
            r1.font.size = Pt(size)
            r1.font.bold = True
            r1.font.color.rgb = lead_color
        r2 = p.add_run()
        r2.text = body
        r2.font.name = FONT_MAIN
        r2.font.size = Pt(size)
        r2.font.color.rgb = color
    return tb


def set_cell_borders(cell: Any, top: Optional[str] = None, bottom: Optional[str] = "CBD5E1",
                     left: Optional[str] = None, right: Optional[str] = None, sz_pt: float = 0.6) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    w_emu = str(int(sz_pt * 12700))
    for tag, color in (("a:lnL", left), ("a:lnR", right), ("a:lnT", top), ("a:lnB", bottom)):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
        ln = OxmlElement(tag)
        ln.set("w", w_emu)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        if color:
            sf = OxmlElement("a:solidFill")
            clr = OxmlElement("a:srgbClr")
            clr.set("val", color.lstrip("#"))
            sf.append(clr)
            ln.append(sf)
        else:
            ln.append(OxmlElement("a:noFill"))
        tcPr.append(ln)


def add_table(slide: Any, x: float, y: float, w: float, h: float,
              headers: Sequence[str], rows: Sequence[Sequence[str]],
              col_widths: Optional[Sequence[float]] = None,
              font_size: float = 9.0, header_fill: RGBColor = NAVY,
              align_cols: Optional[Sequence[Any]] = None) -> Any:
    nrows = len(rows) + 1
    ncols = len(headers)
    shape = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = shape.table
    tblPr = tbl._tbl.tblPr
    if tblPr is not None:
        tblPr.set("firstRow", "0")
        tblPr.set("bandRow", "0")
    if col_widths and len(col_widths) == ncols:
        tot = float(sum(col_widths))
        for ci, cw in enumerate(col_widths):
            tbl.columns[ci].width = Inches(w * cw / tot)
    row_h = h / max(nrows, 1)
    for ri in range(nrows):
        tbl.rows[ri].height = Inches(row_h)

    for ci, htxt in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_fill
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.07)
        cell.margin_right = Inches(0.06)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        set_cell_borders(cell, top="0B1F3A", bottom="0B1F3A", sz_pt=0.8)
        p = cell.text_frame.paragraphs[0]
        p.alignment = align_cols[ci] if align_cols else (PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER)
        r = p.add_run()
        r.text = str(htxt)
        r.font.name = FONT_MAIN
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE

    for ri, rdata in enumerate(rows, start=1):
        bg = WHITE if (ri % 2 == 1) else ROW_ALT
        for ci, val in enumerate(rdata):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.07)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.02)
            cell.margin_bottom = Inches(0.02)
            set_cell_borders(cell, bottom="CBD5E1", sz_pt=0.5)
            p = cell.text_frame.paragraphs[0]
            p.alignment = align_cols[ci] if align_cols else (PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER)
            r = p.add_run()
            r.text = str(val)
            r.font.name = FONT_MAIN
            r.font.size = Pt(font_size - 0.3)
            r.font.bold = (ci == 0)
            r.font.color.rgb = TEXT_DARK
    return shape


def fit_image(slide: Any, img_path: Optional[Path], x: float, y: float,
              box_w: float, box_h: float, frame: bool = True) -> bool:
    if not img_path or not img_path.exists():
        return False
    try:
        with Image.open(img_path) as im:
            iw, ih = im.size
        if iw <= 0 or ih <= 0:
            return False
    except Exception:
        return False
    pad = 0.08 if frame else 0.0
    avail_w = max(box_w - 2 * pad, 0.2)
    avail_h = max(box_h - 2 * pad, 0.2)
    scale = min(avail_w / iw, avail_h / ih)
    dw, dh = iw * scale, ih * scale
    left = x + (box_w - dw) / 2
    top = y + (box_h - dh) / 2
    if frame:
        add_rect(slide, x, y, box_w, box_h, fill=WHITE, line_color=BORDER, line_pt=0.6, rounded=False)
    slide.shapes.add_picture(str(img_path), Inches(left), Inches(top), width=Inches(dw), height=Inches(dh))
    return True


def add_header_footer(slide: Any, kicker: str, title: str, footer_left: str,
                      slide_num: int, total_slides: int, accent: RGBColor = TEAL) -> None:
    set_slide_bg(slide, BG_LIGHT)
    add_rect(slide, 0, 0, 0.14, 0.96, fill=accent)
    add_rect(slide, 0.14, 0, SLIDE_W - 0.14, 0.96, fill=WHITE)
    add_rect(slide, 0, 0.96, SLIDE_W, 0.03, fill=accent)
    add_text(slide, 0.48, 0.13, 11.5, 0.24, kicker.upper(), size=9.0, color=accent, bold=True)
    add_text(slide, 0.48, 0.36, 12.2, 0.48, title, size=22.0, color=NAVY, bold=True)
    add_rect(slide, 0.48, 7.03, SLIDE_W - 0.96, 0.015, fill=BORDER)
    add_text(slide, 0.48, 7.09, 10.6, 0.28, footer_left, size=8.0, color=TEXT_MUT)
    add_text(slide, 11.4, 7.09, 1.45, 0.28, f"{slide_num} / {total_slides}", size=8.5, color=NAVY, bold=True, align=PP_ALIGN.RIGHT)


def add_section_slide(prs: Any, blank: Any, num_label: str, title: str, subtitle: str,
                      highlights: Sequence[str], accent: RGBColor, notes: str) -> Any:
    s = prs.slides.add_slide(blank)
    set_slide_bg(s, NAVY)
    add_rect(s, 0, 0, 0.24, SLIDE_H, fill=accent)
    add_rect(s, 9.6, 0, 3.733, SLIDE_H, fill=NAVY_MID)
    add_text(s, 0.85, 1.65, 8.2, 0.45, num_label.upper(), size=13, color=accent, bold=True)
    add_text(s, 0.85, 2.20, 8.4, 1.75, title, size=36, color=WHITE, bold=True, line_spacing=1.12)
    add_rect(s, 0.85, 4.18, 1.6, 0.07, fill=accent)
    add_text(s, 0.85, 4.48, 8.2, 1.1, subtitle, size=15, color=TEXT_LT, line_spacing=1.3)
    y0 = 2.05
    add_text(s, 10.05, 1.55, 2.8, 0.35, "KEY DELIVERABLES", size=10, color=accent, bold=True)
    for h in highlights:
        add_rect(s, 10.05, y0, 2.85, 0.92, fill=NAVY, line_color=accent, line_pt=0.9, rounded=True)
        add_text(s, 10.22, y0 + 0.14, 2.52, 0.65, h, size=11, color=WHITE, valign=MSO_ANCHOR.MIDDLE)
        y0 += 1.12
    s.notes_slide.notes_text_frame.text = notes
    return s


def add_kpi_card(slide: Any, x: float, y: float, w: float, h: float,
                 value: str, label: str, sub: str = "", accent: RGBColor = TEAL) -> None:
    add_rect(slide, x, y, w, h, fill=WHITE, line_color=BORDER, line_pt=0.75, rounded=True)
    add_rect(slide, x, y, w, 0.08, fill=accent)
    add_text(slide, x + 0.16, y + 0.22, w - 0.32, 0.58, value, size=27, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, x + 0.12, y + 0.82, w - 0.24, 0.30, label, size=10.5, color=accent, bold=True, align=PP_ALIGN.CENTER)
    if sub:
        add_text(slide, x + 0.12, y + 1.12, w - 0.24, 0.42, sub, size=8.5, color=TEXT_MUT, align=PP_ALIGN.CENTER)


def fmt_cell(val: Any) -> str:
    if pd.isna(val):
        return "-"
    if isinstance(val, (bool, np.bool_)):
        return str(bool(val))
    if isinstance(val, (int, np.integer)):
        return f"{int(val):,}"
    if isinstance(val, (float, np.floating)):
        fv = float(val)
        if not math.isfinite(fv):
            return str(fv)
        if fv == 0.0:
            return "0"
        if abs(fv) < 0.001:
            return f"{fv:.2e}"
        if abs(fv) < 1.0:
            return f"{fv:.4f}"
        if abs(fv) >= 1000:
            return f"{fv:,.1f}" if abs(fv) < 1e6 else f"{fv:.2e}"
        return f"{fv:.3f}".rstrip("0").rstrip(".")
    return str(val)[:26]


def df_to_table_data(df: pd.DataFrame, max_rows: int = 9, max_cols: int = 7) -> Tuple[List[str], List[List[str]]]:
    cols = list(df.columns)[:max_cols]
    sub = df[cols].head(max_rows)
    headers = [str(c)[:18] for c in cols]
    rows = [[fmt_cell(v) for v in row] for row in sub.itertuples(index=False, name=None)]
    return headers, rows


# ---------------------------------------------------------------------------
# Main deck builder
# ---------------------------------------------------------------------------
def build_deck(args: argparse.Namespace) -> Path:
    root = Path(args.root).resolve()
    out_pptx = Path(args.out).resolve()
    assets = Path(args.assets).resolve()
    assets.mkdir(parents=True, exist_ok=True)
    out_pptx.parent.mkdir(parents=True, exist_ok=True)

    src = discover_sources(root)
    pngs = collect_existing_pngs(root, src)
    print(f"Discovered sources: w3_peaks={src['w3_peaks']} | w4_res={src['w4_res']} | w4_val={src['w4_val']}")
    print(f"Existing PNG counts: w1={len(pngs['w1'])}, w2={len(pngs['w2'])}, w3={len(pngs['w3'])}, w4={len(pngs['w4'])}")

    # Load live Week 3 CSVs
    w3_dir = src["w3_peaks"]
    w3_desc = safe_csv(w3_dir / "descriptive.csv") if w3_dir else pd.DataFrame()
    w3_flags = safe_csv(w3_dir / "flag_rates.csv") if w3_dir else pd.DataFrame()
    w3_disag = safe_csv(w3_dir / "attribute_disagreement_by_year.csv") if w3_dir else pd.DataFrame()
    w3_rel = safe_csv(w3_dir / "reliability_by_year_con.csv") if w3_dir else pd.DataFrame()
    w3_tec = safe_csv(w3_dir / "tec_consistency_by_year_con.csv") if w3_dir else pd.DataFrame()
    w3_tgap = safe_csv(w3_dir / "topgap_by_year.csv") if w3_dir else pd.DataFrame()
    w3_lat = safe_csv(w3_dir / "by_lat_lt.csv") if w3_dir else pd.DataFrame()

    # Load live Week 4 files (with verified fallback)
    w4_res = src["w4_res"]
    w4_val = src["w4_val"]
    w4_sum = safe_json(w4_res / "qc_summary.json") if w4_res else None
    w4_v20 = safe_json(src["w4_v20"] / "qc_summary.json") if src["w4_v20"] else None
    w4_ab_df = safe_csv(w4_val / "rule_ablation.csv") if w4_val else pd.DataFrame()
    w4_up_mat = safe_csv(w4_val / "upstream_agreement_matrix.csv", index_col=0) if w4_val else pd.DataFrame()
    w4_up_pass = safe_csv(w4_val / "upstream_pass_comparison.csv") if w4_val else pd.DataFrame()
    w4_strata = safe_csv(w4_val / "stratified_bias_audit.csv") if w4_val else pd.DataFrame()
    w4_manual = safe_json(w4_res / "manual_validation" / "manual_eval_summary.json") if w4_res else None

    w4_live = w4_sum is not None
    w4_tot = int(w4_sum.get("total_profiles", 6724338)) if w4_sum else 6724338
    w4_days = int(w4_sum.get("days_processed", 1827)) if w4_sum else 1827
    w4_v20_pcts = w4_v20.get("class_pcts", W4_V20_FALLBACK) if w4_v20 else W4_V20_FALLBACK
    if w4_sum and "class_counts" in w4_sum and "class_pcts" in w4_sum:
        w4_v21_data = {t: (int(w4_sum["class_counts"].get(t, 0)), float(w4_sum["class_pcts"].get(t, 0.0))) for t in W4_V21_FALLBACK}
    else:
        w4_v21_data = W4_V21_FALLBACK
    w4_v21_pcts = {k: v[1] for k, v in w4_v21_data.items()}

    if not w4_ab_df.empty and {"rule_id", "severity", "triggered_pct", "unique_triggers", "unique_rejects"}.issubset(w4_ab_df.columns):
        w4_ab_rows = [
            (str(r.rule_id), str(r.severity), float(r.triggered_pct), int(r.unique_triggers), int(r.unique_rejects))
            for r in w4_ab_df.itertuples(index=False)
        ]
    else:
        w4_ab_rows = W4_ABLATION_FALLBACK

    if not w4_up_mat.empty and {"PASS_CLEAN", "PASS_CAUTION", "REVIEW_STRUCTURE", "REJECT", "row_total"}.issubset(w4_up_mat.columns):
        w4_up_rows = [
            (str(idx), int(r.PASS_CLEAN), int(r.PASS_CAUTION), int(r.REVIEW_STRUCTURE), int(r.REJECT), int(r.row_total))
            for idx, r in w4_up_mat.iterrows()
        ]
    else:
        w4_up_rows = W4_UP_FALLBACK

    def _get_strata(dim: str, fb: List[Tuple[str, float, float, float, float]]) -> List[Tuple[str, float, float, float, float]]:
        need = {"dimension", "stratum", "pass_clean_pct", "pass_caution_pct", "review_structure_pct", "reject_pct"}
        if not w4_strata.empty and need.issubset(w4_strata.columns):
            sub = w4_strata[w4_strata["dimension"] == dim]
            if not sub.empty:
                return [
                    (str(r.stratum), float(r.pass_clean_pct), float(r.pass_caution_pct), float(r.review_structure_pct), float(r.reject_pct))
                    for r in sub.itertuples(index=False)
                ]
        return fb

    lt_rows = _get_strata("local_time", W4_LT_FALLBACK)
    lat_rows = _get_strata("latitude", W4_LAT_FALLBACK)
    yr_rows = _get_strata("year", W4_YR_FALLBACK)

    # Generate 300-DPI matplotlib figures
    print("Generating 300-DPI matplotlib charts...")
    ch_w1_gnss   = make_w1_gnss_year_chart(assets / "w1_gnss_year.png")
    ch_w1_vol    = make_w1_profile_volume_chart(assets / "w1_volume_edge.png")
    ch_w2_noise  = make_w2_noise_chart(assets / "w2_noise_year.png")
    ch_w2_prn    = make_w2_prn_chart(assets / "w2_gps_prns.png")
    ch_w2_spikes = make_w2_spikes_lt_chart(assets / "w2_spikes_lt.png")
    ch_w3_flags  = make_w3_flag_chart(w3_flags, assets / "w3_flag_rates.png")
    ch_w3_disag  = make_w3_year_chart(w3_disag, "Week 3: Attribute Disagreement by Year", assets / "w3_attr_disagree.png")
    ch_w3_tec    = make_w3_year_chart(w3_tec, "Week 3: TEC Consistency by Year", assets / "w3_tec_consistency.png")
    ch_w4_shift  = make_w4_v20_v21_chart(w4_v20_pcts, w4_v21_pcts, assets / "w4_v20_v21_shift.png")
    ch_w4_abl    = make_w4_ablation_chart(w4_ab_rows, assets / "w4_rule_ablation.png")
    ch_w4_bias   = make_w4_bias_chart(lt_rows, lat_rows, yr_rows, w4_v21_pcts.get("REJECT", 8.88), assets / "w4_stratified_bias.png")

    # Select bonus gallery slides for original Week 4 validation PNGs (up to 6 images, 3 per slide)
    orig_w4_pngs = [p for p in pngs["w4"] if p.exists()][:6]
    bonus_slides = (len(orig_w4_pngs) + 2) // 3 if orig_w4_pngs else 0
    total_slides = 19 + bonus_slides

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank = prs.slide_layouts[6]

    # -----------------------------------------------------------------------
    # SLIDE 1: Cover (Dark Navy)
    # -----------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, NAVY)
    add_rect(s1, 0, 0, 0.28, SLIDE_H, fill=TEAL)
    add_rect(s1, 9.85, 0, 3.483, SLIDE_H, fill=NAVY_MID)
    # Decorative geometric accent bars representing altitude profile
    bar_specs = [(0.65, 1.45, C_TEAL), (0.95, 2.05, C_TEAL), (1.35, 2.55, C_BLUE),
                 (1.90, 2.85, C_AMBER), (2.40, 2.40, C_BLUE), (1.65, 1.75, C_TEAL),
                 (1.10, 1.15, C_TEAL), (0.75, 0.72, C_MUTED)]
    yb = 1.65
    for bw, _, _ in bar_specs:
        add_rect(s1, 10.25, yb, bw, 0.16, fill=TEAL if bw < 2.2 else AMBER, rounded=True)
        yb += 0.34
    add_text(s1, 10.25, 4.75, 2.7, 0.4, "2020 \u2013 2024", size=22, color=WHITE, bold=True)
    add_text(s1, 10.25, 5.18, 2.7, 0.8, "1,827 daily files\n6.72M ionPrf profiles\n31 transparent QC rules", size=11, color=TEXT_LT, line_spacing=1.35)

    add_text(s1, 0.82, 1.35, 8.6, 0.4, f"{args.institution.upper()}  |  FINAL INTERNSHIP SUBMISSION", size=11.5, color=RGBColor(0x5E, 0xEA, 0xD4), bold=True)
    add_text(s1, 0.82, 1.95, 8.6, 2.0, "Quality Assessment & Screening of\nFORMOSAT-7/COSMIC-2 ionPrf\nElectron Density Profiles", size=34, color=WHITE, bold=True, line_spacing=1.12)
    add_rect(s1, 0.82, 4.22, 1.9, 0.07, fill=AMBER)
    add_text(s1, 0.82, 4.50, 8.5, 0.9, "Four-Week Pipeline: Structural Integrity, Smoothness & Fluctuations,\nPeak/TEC Diagnostics, and Calibrated v2.1.0 Python QC Classifier", size=14.5, color=TEXT_LT, line_spacing=1.3)
    add_text(s1, 0.82, 6.05, 8.5, 0.8, f"Presented by: {args.author}   |   Supervisor: {args.supervisor}\nDate: {datetime.now().strftime('%B %d, %Y')}   |   Data: UCAR CDAAC ionPrf_prov1", size=11, color=RGBColor(0x94, 0xA3, 0xB8), line_spacing=1.35)
    s1.notes_slide.notes_text_frame.text = "Welcome. This presentation summarizes the complete 4-week quality assessment and screening pipeline for 5 years (2020-2024) of FORMOSAT-7/COSMIC-2 ionPrf electron density profiles."

    # -----------------------------------------------------------------------
    # SLIDE 2: Executive Summary & 4-Week Architecture
    # -----------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    add_header_footer(s2, "Executive Summary", "End-to-End 4-Week Quality Control Pipeline (2020\u20132024)", "Source: Week 1 & Week 2 reports + Week 3 peaks_summary + Week 4 v2.1.0 run", 2, total_slides)
    add_kpi_card(s2, 0.48, 1.24, 2.86, 1.62, "1,827 / 1,827", "DAY COMPLETENESS", "100% readable (1 Jan 2020\u201331 Dec 2024)", TEAL)
    add_kpi_card(s2, 3.60, 1.24, 2.86, 1.62, "6.72M", "PROFILES ANALYZED", "6,724,333 W1 / 6,724,338 W4 table", BLUE)
    add_kpi_card(s2, 6.72, 1.24, 2.86, 1.62, "99.76%", "W1 VALIDITY RATE", "0 altitude-order or >10 km gap fails", GREEN)
    add_kpi_card(s2, 9.84, 1.24, 3.01, 1.62, "66.8% / 8.9%", "CLEAN / REJECT (v2.1)", "13.9% REVIEW_STRUCTURE retained", AMBER)

    add_text(s2, 0.48, 3.16, 12.2, 0.32, "INTEGRATED FOUR-WEEK WORKFLOW", size=10.5, color=NAVY, bold=True)
    steps = [
        ("WEEK 1", "Data Integrity", "Invalid values, fill points,\naltitude gaps, drift,\norbit lowering (qc1/qc2)", TEAL),
        ("WEEK 2", "Smoothness & Noise", "SG residual roughness,\nspikes, gradients, GLONASS\nhigh-noise mode (rough)", BLUE),
        ("WEEK 3", "Peaks & TEC", "NmF2/hmF2 fits, prominence,\nmulti-peak flags, integrated\n& partial TEC (peaks/ptec)", AMBER),
        ("WEEK 4", "QC Classifier Tool", "31 transparent rules,\n4 tiers, ablation, bias audit\n& reusable Python CLI v2.1", NAVY),
    ]
    xs = 0.48
    for idx, (tag, hd, desc, col) in enumerate(steps):
        add_rect(s2, xs, 3.55, 2.86, 2.15, fill=WHITE, line_color=col, line_pt=1.3, rounded=True)
        add_rect(s2, xs, 3.55, 2.86, 0.42, fill=col)
        add_text(s2, xs + 0.14, 3.61, 2.58, 0.30, tag, size=10.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
        add_text(s2, xs + 0.16, 4.10, 2.54, 0.36, hd, size=13.5, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
        add_text(s2, xs + 0.16, 4.52, 2.54, 1.0, desc, size=10.0, color=TEXT_MUT, align=PP_ALIGN.CENTER, line_spacing=1.28)
        if idx < 3:
            chv = s2.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(xs + 2.91), Inches(4.42), Inches(0.22), Inches(0.36))
            chv.fill.solid(); chv.fill.fore_color.rgb = col; chv.line.fill.background(); chv.shadow.inherit = False
        xs += 3.17

    add_rect(s2, 0.48, 5.95, 12.37, 0.85, fill=RGBColor(0xF0, 0xFD, 0xFA), line_color=TEAL, line_pt=0.9, rounded=True)
    add_text(s2, 0.72, 6.07, 11.9, 0.60,
             "Core Design Principle:  Separate true instrumental/inversion defects from genuine ionospheric structure "
             "(plasma bubbles, TIDs, double peaks, F3 layers) instead of aggressively rejecting complex nightside profiles.",
             size=11.5, color=NAVY, bold=False, valign=MSO_ANCHOR.MIDDLE)
    s2.notes_slide.notes_text_frame.text = "Four sequential deliverables feed one unified classifier: Week 1 checks structural integrity, Week 2 measures noise/roughness, Week 3 adds peak/TEC physics diagnostics, and Week 4 integrates all 31 rules into a calibrated CLI tool."

    # -----------------------------------------------------------------------
    # SLIDE 3: Dataset Scope & Table Alignment
    # -----------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank)
    add_header_footer(s3, "Data & Architecture", "UCAR CDAAC ionPrf Archive & Cross-Table Inventory", "Stream: ionPrf_prov1 (only public stream containing ionPrf)  |  Duplicates & pilot files excluded", 3, total_slides)
    ds_headers = ["Week", "Table", "Format / Source", "Coverage", "Core Role"]
    ds_rows = [
        ["Week 1", "qc1", "ionPrf_qc1_YYYY_DOY.csv.gz", "1,827 days (100.0%)", "Integrity metadata, gaps, drift, structural_fail"],
        ["Week 1", "qc2", "ionPrf_qc2_YYYY_DOY.csv.gz", "1,827 days (100.0%)", "Regional E/F/topside neg counts & rough summary"],
        ["Week 1", "qc (upstream)", "qc_YYYY_DOY.csv.gz", "1,827 days (100.0%)", "Operational A/B/C/D labels & pass_* flags"],
        ["Week 2", "rough + flags", "ionPrf_rough*_YYYY_DOY.csv.gz", "1,827 days (99.75%)", "Savitzky-Golay noise, jumps, spikes, neg_depth_F"],
        ["Week 3", "peaks + flags", "ionPrf_peaks*_YYYY_DOY.csv.gz", "1,827 days (99.75%)", "NmF2/hmF2 fits, prominence, multi-peak & TEC"],
        ["Week 3", "peak_tec", "peak_tec_YYYY_DOY.csv.gz", "1,827 days (100.0%)", "Band TEC, vertical spacing (max_dh_km), double peaks"],
        ["Week 4", "qc_out_v21_final", "classified_profiles_YYYY.csv.gz", "5 yearly files", "31-rule bitmask, qc_class, score, validation suite"],
    ]
    add_table(s3, 0.48, 1.24, 12.37, 3.25, ds_headers, ds_rows, col_widths=[1.0, 1.65, 3.2, 2.0, 4.5], font_size=9.2)

    add_bullets(s3, 0.48, 4.78, 6.0, 1.95, [
        ("Daily volume:", "Mean 3,681 profiles/day (SD 777, CV 21.1%, median 3,849); min 44,554 (Feb 2020) to max 147,350 (Jul 2021)."),
        ("GNSS mix:", "GPS 54.11% (3,638,349) vs. GLONASS 45.89% (3,085,984); GLONASS share rose 27.6% (2020) \u2192 50.3% (2022)."),
        ("Format & fill:", "One NetCDF file per profile; electron density in el/cm\u00b3, fill value = -999; 99.9974% point validity."),
    ], size=10.4)
    add_rect(s3, 6.78, 4.76, 6.07, 1.92, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
    add_rect(s3, 6.78, 4.76, 6.07, 0.36, fill=NAVY)
    add_text(s3, 6.95, 4.80, 5.7, 0.28, "Profile Metric Baseline (All 6.72M Profiles, W1 Table 2)", size=9.8, color=WHITE, bold=True)
    m_hdr = ["Metric", "P1", "Median", "P99", "Max"]
    m_rows = [
        ["Valid pts / profile", "273", "330", "460", "589"],
        ["Median step (km)", "1.16", "1.53", "1.76", "1.95"],
        ["Largest gap (km)", "1.77", "2.07", "2.59", "5.40"],
        ["Lowest alt (km)", "0.06", "49.1", "116.7", "713.8"],
        ["Highest alt (km)", "516.7", "537.0", "718.7", "727.4"],
        ["Tangent drift (km)", "90.2", "1,316", "5,133", "12,856"],
    ]
    add_table(s3, 6.92, 5.18, 5.79, 1.40, m_hdr, m_rows, col_widths=[2.0, 0.9, 1.0, 0.9, 0.95], font_size=8.2, header_fill=TEAL)
    s3.notes_slide.notes_text_frame.text = "Note the exact 99.747% join rate for Week 2 roughness and Week 3 peaks tables, matching the post-cascade count (6,707,227-6,707,352 profiles). Five-profile difference (6,724,333 vs 6,724,338) reflects occultation-time window edge vs file-date count."

    # -----------------------------------------------------------------------
    # SLIDE 4: Week 1 Section Divider
    # -----------------------------------------------------------------------
    add_section_slide(
        prs, blank, "Week 1  |  Data Integrity",
        "Invalid Values, Coverage &\nStructural Profile Checks",
        "Screening 6,724,333 profiles across 1,827 daily zip files directly from UCAR CDAAC ionPrf_prov1.",
        ["99.7558% pass hard checks\n(16,420 hard rejects)",
         "0 altitude-order or\n>10 km gap failures",
         "~100x GPS vs. GLONASS\ninvalid-density gap",
         "Orbit lowering captured\n(703 \u2192 551 \u2192 537 km)"],
        TEAL,
        "Week 1 evaluates file readability, missing variables, duplicate/non-monotonic altitudes, gaps, fill values, valid density bounds, coverage, and orbit geometry."
    )

    # -----------------------------------------------------------------------
    # SLIDE 5: Week 1 — Structural & Validity Summary
    # -----------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank)
    add_header_footer(s5, "Week 1  |  Data Integrity", "Structural Checks & Post-Cascade Validity Metrics", "Source: COSMIC2_ionPrf_Data_Quality_Report.docx (Tables 1 & 7; 95% Wilson score CIs)", 5, total_slides)
    w1_hdr = ["Data-Quality Metric", "All Profiles", "95% CI (All)", "Post-Cascade"]
    w1_rows = [
        ["Profiles analyzed", "6,724,333*", "\u2014", "6,707,352"],
        ["Profile validity rate (%)", "99.7558%", "99.7521\u201399.7595", "100.0000%"],
        ["Hard-reject rate (%)", "0.2442% (16,420)", "0.2405\u20130.2479", "0.0000%"],
        ["Value-validity failure (%)", "0.2406%", "0.2369\u20130.2443", "0.0000%"],
        ["Coverage failure (%)", "0.0036%", "0.0032\u20130.0041", "0.0000%"],
        ["Altitude-structure failure (%)", "0.0000%", "0.0000\u20130.0001", "0.0000%"],
        ["Duplicate retrieval (%)", "0.0079% (532)", "0.0073\u20130.0086", "0\u2020"],
        ["Point validity (% of points)", "99.9974%", "\u2014", "99.9999%"],
        ["Negative density (info, %)", "68.4193%", "68.3841\u201368.4544", "68.3563%"],
        ["Peak at window edge (info, %)", "2.1002%", "2.0894\u20132.1110", "2.1029%"],
    ]
    add_table(s5, 0.48, 1.24, 6.75, 4.90, w1_hdr, w1_rows, col_widths=[2.75, 1.45, 1.45, 1.15], font_size=8.8)
    add_text(s5, 0.48, 6.26, 6.75, 0.55, "*Table 7 structural pass counts 6,724,338 profiles (5 boundary profiles outside occultation window).\n\u2020Cascade keeps one copy of each duplicate occultation; 16,981 profiles removed total (0.253%).", size=7.8, color=TEXT_MUT)

    add_rect(s5, 7.52, 1.24, 5.33, 5.45, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
    add_rect(s5, 7.52, 1.24, 5.33, 0.40, fill=TEAL)
    add_text(s5, 7.72, 1.30, 4.95, 0.28, "Detailed Structural Check Audit (Table 7)", size=10.5, color=WHITE, bold=True)
    add_bullets(s5, 7.70, 1.78, 4.95, 4.7, [
        ("Zero format failures:", "0 unreadable files, missing vars, array mismatches, bad times, or invalid lat/lon."),
        ("Flawless altitude grid:", "0 non-monotonic or duplicate altitudes; 0 gaps > 10 km (max anywhere = 5.4 km)."),
        ("Fill / NaN values:", "369 profiles (58,066 pts); 66 completely empty; 242 with fill in 150\u2013500 km."),
        ("Invalid density:", "11,759 outside file valid range (\u00b11e8); 15,066 > 1e7 el/cm\u00b3 (99.99% GPS)."),
        ("Negative altitudes:", "499 profiles < 0 km (430 clustered in 2022; min = \u2212220.5 km)."),
        ("Step > 3 km:", "511 profiles overall; only 38 inside 150\u2013500 km."),
        ("Tangent jumps >100 km:", "121,068 profiles (1.80%), always above 510 km altitude."),
        ("Low-volume days:", "72 days < half median count (57 of 72 in Jan\u2013Mar 2020)."),
    ], size=9.8, space_after=7.5)
    s5.notes_slide.notes_text_frame.text = "Key takeaway: COSMIC-2 file and altitude structure are exceptionally clean (zero ordering/gap failures >10 km). Almost all 0.244% hard rejects come from unphysical density values above valid range or 1e7 el/cm3."

    # -----------------------------------------------------------------------
    # SLIDE 6: Week 1 — GPS vs GLONASS & April 2022 Anomaly
    # -----------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank)
    add_header_footer(s6, "Week 1  |  Data Integrity", "Invalid Densities Concentrate in GPS & 2022 (Not One Receiver)", "99.99% of density > 1e7 el/cm\u00b3 failures occur on GPS  |  All 6 COSMIC-2 receivers behave uniformly", 6, total_slides)
    fit_image(s6, ch_w1_gnss, 0.48, 1.22, 12.37, 4.18)
    add_rect(s6, 0.48, 5.58, 3.92, 1.20, fill=RED_LT, line_color=CRIMSON, line_pt=0.8, rounded=True)
    add_text(s6, 0.64, 5.69, 3.60, 0.96, "April 2022 Spike: 1.054%\nRises Sep 2021 \u2192 0.67\u20130.76% thru Oct 2022,\nthen collapses to 0.004% in Nov 2022.", size=9.7, color=NAVY, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s6, 4.70, 5.58, 3.92, 1.20, fill=TEAL_LT, line_color=TEAL, line_pt=0.8, rounded=True)
    add_text(s6, 4.86, 5.69, 3.60, 0.96, "100\u00d7 Constellation Contrast\nGPS hard flag = 0.4476% vs. GLONASS\n= 0.0044% (nearly zero > 1e7 defects).", size=9.7, color=NAVY, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s6, 8.92, 5.58, 3.93, 1.20, fill=AMBER_LT, line_color=AMBER, line_pt=0.8, rounded=True)
    add_text(s6, 9.08, 5.69, 3.61, 0.96, "Leading Hypothesis: Processing\nSolar activity kept rising past Nov 2022,\nand C2E1\u2013C2E6 span only 0.18\u20130.27%.", size=9.7, color=NAVY, valign=MSO_ANCHOR.MIDDLE)
    s6.notes_slide.notes_text_frame.text = "Because solar activity continued rising after November 2022 when invalid density abruptly dropped from ~0.7% to 0.004%, and all 6 LEO satellites show near-identical rates, a CDAAC/processing change is the leading hypothesis to query with UCAR."

    # -----------------------------------------------------------------------
    # SLIDE 7: Week 1 — Volume Trend, Orbit Lowering & Edge Peaks
    # -----------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank)
    add_header_footer(s7, "Week 1  |  Data Integrity", "Profile Volume, Edge-Peak Trend & Orbit-Lowering Signature", "Consistent with COSMIC-2 lowering from ~720 km parking orbit to ~550 km (Atmosphere 2022, 13, 1409)", 7, total_slides)
    fit_image(s7, ch_w1_vol, 0.48, 1.22, 12.37, 4.02)
    add_rect(s7, 0.48, 5.44, 6.02, 1.38, fill=WHITE, line_color=TEAL, line_pt=0.9, rounded=True)
    add_text(s7, 0.68, 5.55, 5.62, 0.28, "Bimodal Top Altitude (alt_max)", size=11, color=TEAL, bold=True)
    add_text(s7, 0.68, 5.86, 5.62, 0.85,
             "\u2022  Jan\u2013Mar 2020 median top altitude: 703, 702, and 699 km.\n"
             "\u2022  Drops sharply to 551 km in Apr 2020; steady 524\u2013553 km afterward (median 537 km).\n"
             "\u2022  Matches satellite lowering from 720 km; per-LEO test pending (monthly-alt-max-by-leo.csv).",
             size=9.5, color=TEXT_DARK, line_spacing=1.22)
    add_rect(s7, 6.83, 5.44, 6.02, 1.38, fill=WHITE, line_color=AMBER, line_pt=0.9, rounded=True)
    add_text(s7, 7.03, 5.55, 5.62, 0.28, "Implications for Downstream QC", size=11, color=AMBER, bold=True)
    add_text(s7, 7.03, 5.86, 5.62, 0.85,
             "\u2022  57 of 72 low-volume days occur in Jan\u2013Mar 2020 (payload outages during lowering).\n"
             "\u2022  Edge-peak rate jumps 1.05% (2021) \u2192 4.28% (2024) as solar-max hmF2 rises.\n"
             "\u2022  Lowest valid altitude clusters near 0, 60, and 105 km (non-normal; use medians).",
             size=9.5, color=TEXT_DARK, line_spacing=1.22)
    s7.notes_slide.notes_text_frame.text = "Two non-normal populations appear in alt_max (~540 km and ~700 km). Meanwhile, peak-at-window-edge rises to 4.28% in 2024 because solar maximum pushes hmF2 higher relative to retrieval bounds."

    # -----------------------------------------------------------------------
    # SLIDE 8: Week 2 Section Divider
    # -----------------------------------------------------------------------
    add_section_slide(
        prs, blank, "Week 2  |  Smoothness & Fluctuations",
        "Roughness, Gradients, Spikes &\nAnomalous Fluctuations",
        "Quantifying noise vs. genuine structure across 6,707,227 cascade-clean profiles (>90 km).",
        ["Savitzky\u2013Golay (11-pt,\n~16 km) separation",
         "GLONASS high-noise mode\n(1\u20133% \u2192 47\u201354%)",
         "10 elevated GPS PRNs\n(7\u201323% vs. 3.8% baseline)",
         "25.6% neg F lobes;\n5.3% near peak"],
        BLUE,
        "Week 2 separates small-scale noise from broad ionospheric structure using an 11-point cubic Savitzky-Golay filter (~16 km) and robust second-difference sigma."
    )

    # -----------------------------------------------------------------------
    # SLIDE 9: Week 2 — Noise Level & GLONASS High-Noise Population
    # -----------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank)
    add_header_footer(s9, "Week 2  |  Smoothness & Fluctuations", "Constant GPS Noise Floor vs. Growing GLONASS High-Noise Mode", "Roughness index: \u03c3 = 1.4826 \u00d7 MAD(d\u00b2) / \u221a6  (~14% above true SD under mild anti-correlation)", 9, total_slides)
    fit_image(s9, ch_w2_noise, 0.48, 1.22, 12.37, 4.18)
    add_rect(s9, 0.48, 5.56, 3.92, 1.22, fill=WHITE, line_color=BLUE, line_pt=0.9, rounded=True)
    add_text(s9, 0.64, 5.66, 3.60, 1.0, "GPS Noise is Additive\nMedian \u03c3 = 340\u2013394 el/cm\u00b3 across 15\u00d7\nNmF2 & 318\u2013410 across altitude slabs.\nNight rel. noise 4\u20136\u00d7 higher than day.", size=9.4, color=TEXT_DARK, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s9, 4.70, 5.56, 3.92, 1.22, fill=AMBER_LT, line_color=AMBER, line_pt=0.9, rounded=True)
    add_text(s9, 4.86, 5.66, 3.60, 1.0, "GLONASS Second Mode (~3,000 el/cm\u00b3)\nShare >1,800 el/cm\u00b3: 1\u20133% (to Jul 2020) \u2192\n25.5% (Sep 2020) \u2192 38% (May 2021) \u2192\n47\u201354% (2023\u20132024).", size=9.4, color=NAVY, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s9, 8.92, 5.56, 3.93, 1.22, fill=TEAL_LT, line_color=TEAL, line_pt=0.9, rounded=True)
    add_text(s9, 9.08, 5.66, 3.61, 1.0, "Not a Receiver Defect\nAll 6 COSMIC-2 satellites carry 48.7\u201350.9%\nGLONASS high-noise in 2023\u20132024;\n>5% rel. noise: GPS 0.03\u20130.55%, GLO 0.57\u20131.79%.", size=9.4, color=NAVY, valign=MSO_ANCHOR.MIDDLE)
    s9.notes_slide.notes_text_frame.text = "Two crucial discoveries: (1) GPS absolute noise is flat around 332-405 el/cm3, so relative noise falls automatically with rising solar-cycle NmF2. (2) GLONASS exhibits a second ~10x noisier mode (~3,000 el/cm3) stepping up sharply in Sep 2020, spring 2021, and spring 2022."

    # -----------------------------------------------------------------------
    # SLIDE 10: Week 2 — GPS PRNs & Signal Hypothesis
    # -----------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank)
    add_header_footer(s10, "Week 2  |  Smoothness & Fluctuations", "Source Attribution: Transmitting GNSS PRNs Drive High Noise", "High-noise share = profiles with \u03c3_F > 1,800 el/cm\u00b3  |  Unverified hypotheses flagged explicitly", 10, total_slides)
    fit_image(s10, ch_w2_prn, 0.48, 1.24, 7.65, 5.45)
    add_rect(s10, 8.38, 1.24, 4.47, 2.55, fill=WHITE, line_color=AMBER, line_pt=0.9, rounded=True)
    add_rect(s10, 8.38, 1.24, 4.47, 0.38, fill=AMBER)
    add_text(s10, 8.56, 1.29, 4.10, 0.28, "GPS Hypothesis: L2P vs. Civil L2C", size=10.5, color=WHITE, bold=True)
    add_text(s10, 8.56, 1.74, 4.10, 1.90,
             "\u2022  10 GPS PRNs show 6.9\u201323.2% high-noise profiles (median \u03c3 up to 903 el/cm\u00b3).\n"
             "\u2022  Remaining 22 GPS PRNs span just 2.5\u20135.2% (median 3.8%, \u03c3 = 304 el/cm\u00b3).\n"
             "\u2022  Matches NOAA link between scatter and semi-codeless L2P on older satellites.\n"
             "\u2022  Next check: verify against PRN-by-date signal table.",
             size=9.7, color=TEXT_DARK, line_spacing=1.24)
    add_rect(s10, 8.38, 4.02, 4.47, 2.67, fill=WHITE, line_color=NAVY, line_pt=0.9, rounded=True)
    add_rect(s10, 8.38, 4.02, 4.47, 0.38, fill=NAVY)
    add_text(s10, 8.56, 4.07, 4.10, 0.28, "GLONASS & Gradient Diagnostics", size=10.5, color=WHITE, bold=True)
    add_text(s10, 8.56, 4.52, 4.10, 2.02,
             "\u2022  22 GLONASS slots (\u2265500 profiles): nearly all carry 40\u201346% high-noise (slot 23 = 20%).\n"
             "\u2022  Step jumps (Sep 2020, spring 2021/2022) likely tied to receiver GLONASS scheduling updates (dates unverified).\n"
             "\u2022  Med. gradients realistic: bottom +0.0389 km\u207b\u00b9 (~26 km), top \u22120.0140 km\u207b\u00b9 (~72 km).\n"
             "\u2022  Unphysical tail: 1% topside < \u22120.21 km\u207b\u00b9 (<5 km e-fold).",
             size=9.5, color=TEXT_DARK, line_spacing=1.23)
    s10.notes_slide.notes_text_frame.text = "Because the 10 elevated GPS PRNs are isolated by transmitter while all 6 COSMIC-2 receivers show identical GLONASS rates, noise originates on the transmitting/tracking side rather than a single LEO spacecraft."

    # -----------------------------------------------------------------------
    # SLIDE 11: Week 2 — Spikes, Negative Lobes & Structure Filtering
    # -----------------------------------------------------------------------
    s11 = prs.slides.add_slide(blank)
    add_header_footer(s11, "Week 2  |  Smoothness & Fluctuations", "Spikes, Negative F-Region Lobes & Structure-Flag Refinement", "Two-pass 5\u03c3 spike test (floor 0.05% NmF2)  |  Lag-1 residual autocorr ac1 = \u22120.30 (white-noise sim: \u22120.27)", 11, total_slides)
    fit_image(s11, ch_w2_spikes, 0.48, 1.22, 12.37, 4.10)
    add_bullets(s11, 0.48, 5.48, 6.05, 1.40, [
        ("Mixed spike origins:", "13\u201322% GPS & 30\u201341% GLO carry core >5\u03c3 spikes (~1/3 true isolated spikes; rest top clusters or wavy profiles)."),
        ("Extreme >10\u03c3 core:", "2.4\u20134.0% GPS and 5.3\u20136.9% GLONASS; end spikes jumped 5.4% \u2192 14.3% (GPS) by 2024."),
        ("Why initial structure flag failed:", "23.0% rate fell with density (GPS 26.5% \u2192 14.0%), proving noise bursts leaked in \u2192 capped at rel_F \u2264 1%."),
    ], size=9.6, space_after=5.0)
    add_bullets(s11, 6.80, 5.48, 6.05, 1.40, [
        ("Negative F densities (25.6%):", "Mostly smooth bottomside valley lobes (\u2018plasma cave\u2019 inversion artefact), not random noise."),
        ("Near-peak danger (5.3%):", "Within 60 km below hmF2; drops sharply with density (GPS 10.4% \u2192 1.1%; GLO 18.2% \u2192 2.0%)."),
        ("Nighttime inflation:", "At night |lat|<15\u00b0, neg F reaches 47.0% and >30\u00b0 reaches 54.2%, motivating Week 4 threshold tuning."),
    ], size=9.6, space_after=5.0)
    s11.notes_slide.notes_text_frame.text = "Visual inspection of SPIKE_STRONG and NEG_NEAR_PEAK confirms about half of near-peak negative profiles oscillate comparably to NmF2. Also, naive relative noise/structure flags bias heavily against low-density nighttime profiles."

    # -----------------------------------------------------------------------
    # SLIDE 12: Week 3 Section Divider
    # -----------------------------------------------------------------------
    add_section_slide(
        prs, blank, "Week 3  |  Peaks & Integrated TEC",
        "NmF2, hmF2, Prominence,\nMulti-Peak & TEC Diagnostics",
        "Evaluating physical peak quality and internal profile-integrated / partial TEC consistency.",
        ["NmF2, hmF2 & foF2\nfit + attribute checks",
         "Prominence, double &\nmulti-peak flags",
         "Partial & band TEC\n(90\u2013500 / 150\u2013500 km)",
         "Slab thickness & topside\nfraction consistency"],
        AMBER,
        "Week 3 generates ionPrf_peaks, ionPrf_peakflags, and peak_tec across all 1,827 days, summarized in peaks_summary/."
    )

    # -----------------------------------------------------------------------
    # SLIDE 13: Week 3 — Peak Characteristics (Live Data!)
    # -----------------------------------------------------------------------
    s13 = prs.slides.add_slide(blank)
    add_header_footer(s13, "Week 3  |  Peaks & Integrated TEC", "NmF2, hmF2, Peak Prominence & Multi-Peak Characteristics", f"Source: {w3_dir if w3_dir else 'peaks_summary/ (not found in root)'}  |  Live table integration", 13, total_slides, accent=AMBER)
    if not w3_desc.empty:
        # Filter key peak rows if metric column exists
        w3_dshow = w3_desc
        if "metric" in w3_desc.columns:
            pref = ["nmf2", "hmf2", "fof2_mhz", "prom_main_rel", "fwhm_km", "n_peaks_F", "n_extra_peaks", "peak2_prom_rel"]
            m = w3_desc["metric"].astype(str).isin(pref)
            if m.any():
                w3_dshow = w3_desc[m]
        hdr, rws = df_to_table_data(w3_dshow, max_rows=9, max_cols=7)
        add_table(s13, 0.48, 1.24, 6.20, 3.60, hdr, rws, font_size=8.1, header_fill=AMBER)
    else:
        add_rect(s13, 0.48, 1.24, 6.20, 3.60, fill=WHITE, line_color=BORDER, rounded=True)
        add_text(s13, 0.72, 2.35, 5.72, 1.3, "descriptive.csv not found in peaks_summary/.\nRe-run once 03_Week3_Peaks_and_TEC\\peaks_summary\\ is present.", size=11, color=TEXT_MUT, align=PP_ALIGN.CENTER)

    if ch_w3_flags and ch_w3_flags.exists():
        fit_image(s13, ch_w3_flags, 6.95, 1.24, 5.90, 3.60)
    elif pngs["w3"]:
        fit_image(s13, pngs["w3"][0], 6.95, 1.24, 5.90, 3.60)
    else:
        add_rect(s13, 6.95, 1.24, 5.90, 3.60, fill=WHITE, line_color=BORDER, rounded=True)
        add_text(s13, 7.20, 2.40, 5.40, 1.1, "flag_rates.csv not found for live plotting.\nWeek 4 confirms 13.75% MULTI_PEAK_STRUCTURE\nand 10.90% PTEC_MAJOR_DOUBLE_PEAK.", size=10.5, color=TEXT_MUT, align=PP_ALIGN.CENTER)

    if ch_w3_disag and ch_w3_disag.exists():
        fit_image(s13, ch_w3_disag, 0.48, 5.02, 5.85, 1.80)
        add_bullets(s13, 6.55, 5.08, 6.30, 1.72, [
            ("Two independent peak tables:", "ionPrf_peaks (fitted peak/prominence) + peak_tec (spacing & double peaks) cross-validate NmF2/hmF2."),
            ("Physical structure kept:", "MULTI_PEAK_STRUCTURE (13.75%, 263k unique) & PTEC_MAJOR_DOUBLE_PEAK (10.90%, 169k unique) route to REVIEW_STRUCTURE."),
            ("Disagreement checks:", "ATTR_NM_DISAGREE (1.89%) & ATTR_HM_DISAGREE (2.25%) flag mismatches against embedded NetCDF attributes."),
        ], size=9.4, space_after=4.5)
    else:
        add_rect(s13, 0.48, 5.06, 12.37, 1.66, fill=AMBER_LT, line_color=AMBER, line_pt=0.8, rounded=True)
        add_bullets(s13, 0.72, 5.20, 11.88, 1.38, [
            ("Multi-peak diagnostics:", "Tracks primary_prom_rel, n_peaks_F, n_extra_peaks, valley_rel, flag_multi_peak, and flag_major_double_peak across 1,827 days."),
            ("Edge & fit checks (W4 v2.1):", "PEAK_FIT_FAIL triggers on 2.12% (41,713 unique rejects), PEAK_AT_TOP on 1.10%, and PEAK_AT_BOTTOM on 0.26%."),
            ("Attribute cross-checks:", "ATTR_NM_DISAGREE (1.89%) and ATTR_HM_DISAGREE (2.25%) catch retrieval-vs-metadata inconsistencies."),
        ], size=10.0, space_after=5.0)
    s13.notes_slide.notes_text_frame.text = "Slide 13 automatically renders live Week 3 descriptive statistics, flag rates, and annual attribute disagreement from peaks_summary/."

    # -----------------------------------------------------------------------
    # SLIDE 14: Week 3 — Integrated & Partial TEC Diagnostics (Live Data!)
    # -----------------------------------------------------------------------
    s14 = prs.slides.add_slide(blank)
    add_header_footer(s14, "Week 3  |  Peaks & Integrated TEC", "Profile-Integrated & Partial TEC as Internal Quality Diagnostics", "Band TEC (100\u2013200, 200\u2013300, 300\u2013400, 400\u2013500, 150\u2013500 km), tec_90_500, slab_km & topside_frac", 14, total_slides, accent=AMBER)
    # Left top: TEC consistency table or descriptive TEC rows
    if not w3_tec.empty:
        hdr, rws = df_to_table_data(w3_tec, max_rows=8, max_cols=7)
        add_table(s14, 0.48, 1.24, 6.20, 2.75, hdr, rws, font_size=8.0, header_fill=TEAL)
        add_text(s14, 0.48, 4.02, 6.20, 0.24, "Live: tec_consistency_by_year_con.csv", size=7.8, color=TEXT_MUT)
    elif not w3_desc.empty and "metric" in w3_desc.columns:
        tec_rows = w3_desc[w3_desc["metric"].astype(str).str.contains("tec|slab|topside|cov", case=False, na=False)]
        hdr, rws = df_to_table_data(tec_rows if not tec_rows.empty else w3_desc, max_rows=8, max_cols=7)
        add_table(s14, 0.48, 1.24, 6.20, 2.75, hdr, rws, font_size=8.0, header_fill=TEAL)
        add_text(s14, 0.48, 4.02, 6.20, 0.24, "Live: TEC metrics from descriptive.csv", size=7.8, color=TEXT_MUT)
    else:
        add_rect(s14, 0.48, 1.24, 6.20, 2.75, fill=WHITE, line_color=BORDER, rounded=True)
        add_text(s14, 0.72, 2.18, 5.72, 0.9, "TEC tables live in peaks_summary/.\nKey diagnostics fed to Week 4: tec_90_500, cov_90_500,\ntec_neg_frac, tec_rms_rel, ptec_max_dh_km, slab_km.", size=10.0, color=TEXT_MUT, align=PP_ALIGN.CENTER)

    # Right top: chart or reliability table
    if ch_w3_tec and ch_w3_tec.exists():
        fit_image(s14, ch_w3_tec, 6.95, 1.24, 5.90, 2.95)
    elif not w3_rel.empty:
        hdr, rws = df_to_table_data(w3_rel, max_rows=8, max_cols=6)
        add_table(s14, 6.95, 1.24, 5.90, 2.75, hdr, rws, font_size=8.0, header_fill=NAVY)
        add_text(s14, 6.95, 4.02, 5.90, 0.24, "Live: reliability_by_year_con.csv", size=7.8, color=TEXT_MUT)
    elif not w3_lat.empty:
        hdr, rws = df_to_table_data(w3_lat, max_rows=8, max_cols=6)
        add_table(s14, 6.95, 1.24, 5.90, 2.75, hdr, rws, font_size=8.0, header_fill=NAVY)
        add_text(s14, 6.95, 4.02, 5.90, 0.24, "Live: by_lat_lt.csv", size=7.8, color=TEXT_MUT)
    else:
        add_rect(s14, 6.95, 1.24, 5.90, 2.75, fill=WHITE, line_color=BORDER, rounded=True)
        add_text(s14, 7.20, 2.15, 5.40, 0.9, "No TEC plot table found; Week 4 summary below\nshows exact integrated TEC rule trigger rates.", size=10.0, color=TEXT_MUT, align=PP_ALIGN.CENTER)

    # Bottom row: topgap mini-table or Week 3 -> Week 4 bridge cards
    if not w3_tgap.empty:
        hdr, rws = df_to_table_data(w3_tgap, max_rows=6, max_cols=6)
        add_table(s14, 0.48, 4.44, 5.65, 2.28, hdr, rws, font_size=8.0, header_fill=NAVY)
        bx, bw = 6.40, 6.45
    else:
        bx, bw = 0.48, 12.37
    add_rect(s14, bx, 4.44, bw, 2.28, fill=WHITE, line_color=TEAL, line_pt=0.9, rounded=True)
    add_rect(s14, bx, 4.44, bw, 0.36, fill=TEAL)
    add_text(s14, bx + 0.16, 4.49, bw - 0.32, 0.26, "How Week 3 TEC Diagnostics Strengthen Week 4 QC (v2.1.0 Live Rates)", size=10.0, color=WHITE, bold=True)
    add_bullets(s14, bx + 0.16, 4.92, bw - 0.32, 1.65, [
        ("Negative TEC balance:", "TEC_NEG_HIGH triggers 0.63%; TEC_NEG_ELEVATED triggers 7.98% (46,846 unique rejects via stacking)."),
        ("Forward-model consistency:", "TEC_FWD_MISFIT catches 0.42% (10,972 unique triggers); PTEC_SLAB_OUTLIER catches 1.37%."),
        ("True vertical spacing:", "ptec_max_dh_km fixed gap checks in v2.1: >3 km = 0.096% (SOFT); >10 km = 0.005% (HARD)."),
        ("Coverage guardrails:", "LOW_TEC_COV_90_500 (<0.85) & PTEC_NO_IONO_PTS = 0.000% (retained as defensive safety nets)."),
    ], size=9.4, space_after=4.8)
    s14.notes_slide.notes_text_frame.text = "Profile-integrated and partial TEC act as internal self-consistency checks without requiring external GNSS TEC stations. In v2.1, ptec_max_dh_km also replaced the capped qc1 gap metric so >3 km and >10 km gaps are actively detected."

    # -----------------------------------------------------------------------
    # SLIDE 15: Week 4 Section Divider
    # -----------------------------------------------------------------------
    add_section_slide(
        prs, blank, "Week 4  |  QC Classification & Tool",
        "Transparent 31-Rule Screening,\nValidation & Reusable Python CLI",
        "Combining Weeks 1\u20133 metrics into qc_classifier.py + qc_thresholds.json (v2.1.0).",
        ["6,724,338 profiles in\n430.2 s (1.29 GiB RAM)",
         "31 rules: 0 skipped,\n0 disabled (bitmask)",
         "D_REJECT \u2192 PASS_CLEAN\nleakage: only 0.17%",
         "0 bias warnings (>+15 pp)\nacross LT, lat, year, LEO"],
        NAVY if False else GREEN,
        "Week 4 turns all 3 weeks of metrics into an operational, configurable, low-memory CLI tool with full ablation, sensitivity, conditional overlap, bias audit, and upstream comparison."
    )

    # -----------------------------------------------------------------------
    # SLIDE 16: Week 4 — Architecture & v2.0 -> v2.1.0 Calibration
    # -----------------------------------------------------------------------
    s16 = prs.slides.add_slide(blank)
    add_header_footer(s16, "Week 4  |  QC Classification & Tool", "4-Tier Classification Logic & v2.0 \u2192 v2.1.0 Calibration Shift", f"{'Live from ' + str(w4_res) if w4_live else 'Verified v2.1.0 output'}  |  {w4_tot:,} profiles across {w4_days:,} days", 16, total_slides, accent=GREEN)
    fit_image(s16, ch_w4_shift, 0.48, 1.24, 7.20, 4.18)

    add_rect(s16, 7.95, 1.24, 4.90, 4.18, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
    add_rect(s16, 7.95, 1.24, 4.90, 0.38, fill=NAVY)
    add_text(s16, 8.13, 1.29, 4.54, 0.28, "Decision Hierarchy & Quality Score", size=10.5, color=WHITE, bold=True)
    tiers_info = [
        ("REJECT", "\u22651 HARD flag OR \u22653 SOFT flags (is_usable=False)", CRIMSON, RED_LT, f"{w4_v21_data['REJECT'][0]:,} ({w4_v21_data['REJECT'][1]:.2f}%)"),
        ("REVIEW_STRUCTURE", "Non-reject + \u22651 INFO flag (structure candidate)", BLUE, RGBColor(0xDB, 0xEA, 0xFE), f"{w4_v21_data['REVIEW_STRUCTURE'][0]:,} ({w4_v21_data['REVIEW_STRUCTURE'][1]:.2f}%)"),
        ("PASS_CAUTION", "Non-reject, non-struct + 1\u20132 SOFT flags", AMBER, AMBER_LT, f"{w4_v21_data['PASS_CAUTION'][0]:,} ({w4_v21_data['PASS_CAUTION'][1]:.2f}%)"),
        ("PASS_CLEAN", "0 HARD, 0 SOFT, 0 INFO flags", GREEN, GREEN_LT, f"{w4_v21_data['PASS_CLEAN'][0]:,} ({w4_v21_data['PASS_CLEAN'][1]:.2f}%)"),
    ]
    yt = 1.76
    for tname, tdesc, tc, tbg, tval in tiers_info:
        add_rect(s16, 8.13, yt, 4.54, 0.68, fill=tbg, line_color=tc, line_pt=0.8, rounded=True)
        add_text(s16, 8.26, yt + 0.06, 2.55, 0.26, tname, size=9.6, color=tc, bold=True)
        add_text(s16, 10.60, yt + 0.06, 1.95, 0.26, tval, size=8.6, color=NAVY, bold=True, align=PP_ALIGN.RIGHT)
        add_text(s16, 8.26, yt + 0.34, 4.30, 0.28, tdesc, size=8.3, color=TEXT_DARK)
        yt += 0.78
    add_text(s16, 8.13, 4.92, 4.54, 0.40, "Score = clip(100 \u2212 50\u00b7n_HARD \u2212 15\u00b7n_SOFT \u2212 0\u00b7n_INFO, 0, 100)", size=8.8, color=NAVY, bold=True, align=PP_ALIGN.CENTER)

    add_rect(s16, 0.48, 5.62, 12.37, 1.18, fill=WHITE, line_color=GREEN, line_pt=0.9, rounded=True)
    add_bullets(s16, 0.68, 5.73, 12.0, 0.96, [
        ("Key v2.1.0 calibrations (9 rules):", "SPIKE_CORE_DETECTED moved to max_spike_z_core > 10 (27.8% \u2192 4.2%); NEG_DEPTH_F_HIGH 0.25 \u2192 0.375; NEG_DEPTH_F_ELEVATED 0.10 \u2192 0.15."),
        ("4 newly activated empirical rules:", "MAX_SPIKE_Z_CORE_HIGH (>15\u03c3, 0.81%), ROUGH_REL_F_HIGH (>0.05, 0.51%), JUMP_F_REL_HIGH (>1.0, 0.49%), DRIFT_KM_HIGH (>4,000 km SOFT, 4.41%)."),
        ("Big win:", "PASS_CLEAN gained +1.00M profiles (+14.92 pp) and REVIEW_STRUCTURE gained +65k genuine multi-peak candidates; REJECT fell \u22122.91 pp."),
    ], size=9.2, space_after=3.5)
    s16.notes_slide.notes_text_frame.text = "v2.1.0 replaced noisy single-point spike counts with a core z-score threshold, recalibrated nightside negative-depth ratios from sensitivity sweeps, moved gap rules to ptec_max_dh_km, and enabled 4 empirical tail/geometry rules."

    # -----------------------------------------------------------------------
    # SLIDE 17: Week 4 — Rule Ablation & Upstream Agreement Matrix
    # -----------------------------------------------------------------------
    s17 = prs.slides.add_slide(blank)
    add_header_footer(s17, "Week 4  |  QC Classification & Tool", "Rule Ablation & Agreement Against Upstream Week 1 Labels", "Binary pass agreement vs. Week 1 assimilation/peak_f2/full_tec = 75.4% (F1 \u2248 0.848)  |  0.17% D_REJECT leakage", 17, total_slides, accent=GREEN)
    fit_image(s17, ch_w4_abl, 0.48, 1.24, 6.72, 4.35)

    add_text(s17, 7.45, 1.24, 5.40, 0.30, "UPSTREAM LABEL CROSS-TABULATION (v2.1.0)", size=10.0, color=NAVY, bold=True)
    up_hdr = ["Upstream", "CLEAN", "CAUTION", "REVIEW", "REJECT", "Total"]
    up_tbl = [[r[0], f"{r[1]:,}", f"{r[2]:,}", f"{r[3]:,}", f"{r[4]:,}", f"{r[5]:,}"] for r in w4_up_rows]
    add_table(s17, 7.45, 1.56, 5.40, 2.22, up_hdr, up_tbl, col_widths=[1.12, 0.90, 0.88, 0.86, 0.84, 0.92], font_size=7.9, header_fill=NAVY)

    # Row-percent retention mini-table
    pct_tbl = []
    for lbl, pc, ca, rv, rj, tot in w4_up_rows:
        d = max(tot, 1)
        pct_tbl.append([lbl, f"{100*pc/d:.2f}%", f"{100*ca/d:.1f}%", f"{100*rv/d:.1f}%", f"{100*rj/d:.2f}%"])
    add_text(s17, 7.45, 3.92, 5.40, 0.28, "ROW-WISE DISTRIBUTION (%)", size=9.2, color=TEAL, bold=True)
    add_table(s17, 7.45, 4.20, 5.40, 1.65, ["Upstream", "CLEAN %", "CAUTION %", "REVIEW %", "REJECT %"], pct_tbl, font_size=8.0, header_fill=TEAL)

    add_rect(s17, 0.48, 5.75, 12.37, 1.05, fill=GREEN_LT, line_color=GREEN, line_pt=0.8, rounded=True)
    add_bullets(s17, 0.68, 5.84, 11.97, 0.86, [
        ("High clean retention & tiny leakage:", "91.47% of upstream A_PRIME land in PASS_CLEAN (was 76.2% in v2.0); only 276 / 158,703 D_REJECT (0.17%) slip into PASS_CLEAN."),
        ("Conditional overlap check:", "ROUGH_REL_F_HIGH (14,030 unique rejects) co-occurs 90% with PTEC_MAJOR_DOUBLE_PEAK (document as spread-F spot-check caveat); JUMP_F_REL_HIGH strongly tracks NEG_DEPTH & ATTR_NM_DISAGREE (0.75\u20130.77)."),
    ], size=9.2, space_after=4.0)
    s17.notes_slide.notes_text_frame.text = "A_PRIME retention jumped to 91.47% while D_REJECT leakage stayed at 0.17% (276 profiles). Modest A_PRIME->REJECT increase (+9.3k) comes from newly caught >15-sigma core spikes, roughness >0.05, and jumps >1.0."

    # -----------------------------------------------------------------------
    # SLIDE 18: Week 4 — Stratified Bias Audit & Solar-Cycle Stability
    # -----------------------------------------------------------------------
    s18 = prs.slides.add_slide(blank)
    add_header_footer(s18, "Week 4  |  QC Classification & Tool", "Stratified Bias Audit: Local Time, Latitude & Solar-Cycle Stability", "Zero [BIAS WARNING] flags across all strata (threshold: > +15 pp above global 8.88% reject rate)", 18, total_slides, accent=GREEN)
    fit_image(s18, ch_w4_bias, 0.48, 1.24, 12.37, 4.22)
    add_rect(s18, 0.48, 5.64, 3.92, 1.16, fill=WHITE, line_color=BLUE, line_pt=0.85, rounded=True)
    add_text(s18, 0.64, 5.73, 3.60, 0.96, "Nightside Bias Slashed\n20\u201324 LT reject fell 24.3% \u2192 16.9%;\n00\u201304 LT fell 20.9% \u2192 13.4%.\nREVIEW_STRUCTURE holds 26.5\u201328.7%.", size=9.3, color=TEXT_DARK, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s18, 4.70, 5.64, 3.92, 1.16, fill=WHITE, line_color=TEAL, line_pt=0.85, rounded=True)
    add_text(s18, 4.86, 5.73, 3.60, 0.96, "Balanced Across Latitude\nEvery bin within \u22122.18 to +2.07 pp of\nglobal 8.88%; modest equatorial peak\n(10.94%) reflects EIA / bubble activity.", size=9.3, color=TEXT_DARK, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s18, 8.92, 5.64, 3.93, 1.16, fill=WHITE, line_color=GREEN, line_pt=0.85, rounded=True)
    add_text(s18, 9.08, 5.73, 3.61, 0.96, "Flat Solar-Cycle Response (2020\u201324)\nPASS_CAUTION spread just 0.55 pp\n(10.26\u201310.81%; was 8.36 pp in v2.0).\nREJECT holds 7.79\u201310.25%.", size=9.3, color=TEXT_DARK, valign=MSO_ANCHOR.MIDDLE)
    s18.notes_slide.notes_text_frame.text = "v2.1 drastically reduced solar-cycle drift and nighttime penalty. All 6 LT bins, 5 latitude bins, and 5 years remain well inside the +15 pp bias guardrail."

    # -----------------------------------------------------------------------
    # BONUS SLIDES: Embedded Original Week 4 Validation Plots (if present)
    # -----------------------------------------------------------------------
    next_num = 19
    for bi in range(bonus_slides):
        chunk = orig_w4_pngs[bi * 3:(bi + 1) * 3]
        sb = prs.slides.add_slide(blank)
        add_header_footer(sb, f"Appendix  |  Pipeline Validation Figures ({bi + 1}/{bonus_slides})",
                          "Original Generated Week 4 Validation Plots",
                          "Embedded directly from qc_out_v21_final\\validation\\ at native aspect ratio",
                          next_num, total_slides, accent=TEAL)
        if len(chunk) == 1:
            fit_image(sb, chunk[0], 1.10, 1.24, 11.13, 5.20)
            add_text(sb, 1.10, 6.50, 11.13, 0.30, chunk[0].name, size=9.0, color=TEXT_MUT, align=PP_ALIGN.CENTER)
        elif len(chunk) == 2:
            for ci, p in enumerate(chunk):
                cx = 0.48 + ci * 6.32
                fit_image(sb, p, cx, 1.38, 6.05, 4.95)
                add_text(sb, cx, 6.42, 6.05, 0.30, p.name, size=8.8, color=TEXT_MUT, align=PP_ALIGN.CENTER)
        else:
            fit_image(sb, chunk[0], 0.48, 1.22, 6.05, 2.75)
            add_text(sb, 0.48, 3.99, 6.05, 0.24, chunk[0].name, size=8.0, color=TEXT_MUT, align=PP_ALIGN.CENTER)
            fit_image(sb, chunk[1], 6.80, 1.22, 6.05, 2.75)
            add_text(sb, 6.80, 3.99, 6.05, 0.24, chunk[1].name, size=8.0, color=TEXT_MUT, align=PP_ALIGN.CENTER)
            fit_image(sb, chunk[2], 2.95, 4.26, 7.43, 2.48)
            add_text(sb, 2.95, 6.76, 7.43, 0.22, chunk[2].name, size=8.0, color=TEXT_MUT, align=PP_ALIGN.CENTER)
        sb.notes_slide.notes_text_frame.text = "Original PNG validation outputs embedded automatically without distortion."
        next_num += 1

    # -----------------------------------------------------------------------
    # FINAL SLIDE: Conclusions, Limitations & Reusable Tool
    # -----------------------------------------------------------------------
    sf = prs.slides.add_slide(blank)
    set_slide_bg(sf, NAVY)
    add_rect(sf, 0, 0, 0.26, SLIDE_H, fill=AMBER)
    add_text(sf, 0.68, 0.52, 11.8, 0.35, "CONCLUSIONS, LIMITATIONS & REPRODUCIBILITY", size=11, color=AMBER, bold=True)
    add_text(sf, 0.68, 0.88, 11.8, 0.55, "Final Summary & Reusable Python QC Tool", size=28, color=WHITE, bold=True)
    add_rect(sf, 0.68, 1.54, 11.97, 0.03, fill=TEAL)

    # Left card: Key Achievements
    add_rect(sf, 0.68, 1.82, 5.75, 2.95, fill=NAVY_MID, line_color=TEAL, line_pt=1.0, rounded=True)
    add_text(sf, 0.90, 1.98, 5.30, 0.32, "CORE ACHIEVEMENTS", size=11, color=RGBColor(0x5E, 0xEA, 0xD4), bold=True)
    add_bullets(sf, 0.90, 2.36, 5.30, 2.25, [
        ("Complete 5-year audit:", "1,827 days, 6.72M profiles verified; 99.76% W1 validity, 0 altitude-order/gap failures >10 km."),
        ("Root-cause discovery:", "100\u00d7 GPS vs GLONASS W1 error gap, growing GLONASS high-noise mode (to 54%), 10 noisy GPS PRNs."),
        ("Balanced v2.1.0 classifier:", "66.8% clean, 10.5% caution, 13.9% structure retained, 8.9% reject; 0.17% D_REJECT leakage; 0 bias warnings."),
        ("Fast, reusable tool:", "qc_classifier.py + qc_thresholds.json runs 5 years in 430 s (~1.29 GiB RAM)."),
    ], size=10.0, color=TEXT_LT, lead_color=WHITE, space_after=6.5)

    # Right card: Honest Limitations & Next Steps
    add_rect(sf, 6.90, 1.82, 5.75, 2.95, fill=NAVY_MID, line_color=AMBER, line_pt=1.0, rounded=True)
    add_text(sf, 7.12, 1.98, 5.30, 0.32, "LIMITATIONS & NEXT STEPS", size=11, color=RGBColor(0xFD, 0xBA, 0x74), bold=True)
    manual_note = (
        f"Manual labels scored (n={w4_manual.get('labeled_rows', 0)})."
        if w4_manual else "Complete manual_labels_template.csv (200+ stratified + edge rows)."
    )
    add_bullets(sf, 7.12, 2.36, 5.30, 2.25, [
        ("Provisional data only:", "ionPrf_prov1 stream; compare against post-processed data when released."),
        ("External validation:", "Benchmark foF2/hmF2 errors against co-located ionosondes."),
        ("Open provider queries:", "Apr\u2013Oct 2022 GPS invalid surge, 2022 neg altitudes, PRN L2C dates & GLONASS receiver logs."),
        ("Manual audit & caveat:", f"{manual_note} Spot-check standalone ROUGH_REL_F_HIGH vs. spread-F."),
    ], size=10.0, color=TEXT_LT, lead_color=WHITE, space_after=6.5)

    # Bottom CLI command box
    add_rect(sf, 0.68, 5.05, 11.97, 1.45, fill=RGBColor(0x06, 0x13, 0x26), line_color=BORDER, line_pt=0.6, rounded=True)
    add_text(sf, 0.90, 5.18, 11.5, 0.28, "REUSABLE CLI & CODE REPOSITORIES", size=9.8, color=RGBColor(0x5E, 0xEA, 0xD4), bold=True)
    add_text(sf, 0.90, 5.50, 11.5, 0.88,
             "python -u \"qc_classifier.py\" run --root \"C:\\ionprf_data\" --start 2020-01-01 --end 2024-12-31 --workers 6 --split-by-year --outdir \"C:\\ionprf_data\\qc_out_v21_final\"\n"
             "W1 Repo: github.com/devendra025bsc/quality-assessment-and-screening-of-COSMIC-2-ionPrf-electron-density-profiles\n"
             "W2 Repo: github.com/devendra025bsc/Smoothness-and-Fluctuations-of-COSMIC-2-ionPrf-Electron-Density-Profiles-2020-2024",
             size=9.1, color=TEXT_LT, font="Consolas", line_spacing=1.35)

    add_text(sf, 0.68, 6.72, 9.0, 0.35, "Thank you  |  Questions & Discussion", size=14, color=WHITE, bold=True)
    add_text(sf, 10.2, 6.75, 2.45, 0.30, f"{total_slides} / {total_slides}", size=10, color=TEXT_LT, bold=True, align=PP_ALIGN.RIGHT)
    sf.notes_slide.notes_text_frame.text = "Closing slide highlighting key findings, scientific caveats, next steps (ionosonde comparison and manual labeling), and exact CLI reproducibility commands."

    prs.save(str(out_pptx))
    return out_pptx


def main() -> int:
    ap = argparse.ArgumentParser(description="Build COSMIC-2 4-week final PowerPoint presentation.")
    ap.add_argument("--root", default=r"C:\ionprf_data")
    ap.add_argument("--out", default=r"C:\ionprf_data\IITK_Internship_Submission\COSMIC2_IonPrf_QC_Final_Presentation.pptx")
    ap.add_argument("--assets", default=r"C:\ionprf_data\IITK_Internship_Submission\presentation_assets")
    ap.add_argument("--author", default="Devendra")
    ap.add_argument("--supervisor", default="IIT Kanpur Internship Supervisor")
    ap.add_argument("--institution", default="Indian Institute of Technology Kanpur")
    args = ap.parse_args()

    out_path = build_deck(args)
    sz_mb = out_path.stat().st_size / (1024 ** 2)
    prs_check = Presentation(str(out_path))
    print(f"\nSUCCESS! Created PowerPoint: {out_path}")
    print(f"  Slides   : {len(prs_check.slides)}")
    print(f"  File size: {sz_mb:.2f} MB")
    print(f"  Assets   : {args.assets}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())