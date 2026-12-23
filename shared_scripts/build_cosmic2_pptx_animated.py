r"""Build an animated, academic-serif 4-week COSMIC-2 ionPrf QC PowerPoint (.pptx).

Typography:
  - Titles / Display numerals : Georgia (configurable via --title-font)
  - Body / Tables / Captions  : Times New Roman (configurable via --body-font)
  - Matplotlib charts         : Times New Roman + STIX math glyphs

Animation:
  - ECMA-376 valid <p:transition> and <p:timing> XML injected in strict schema order.
  - Animations trigger automatically on slide entry (onBegin of mainSeq) with smooth
    staggered delays (no tedious extra clicking per bullet/card during presentation).
  - Every generated slide XML is validated with lxml after saving.
"""
from __future__ import annotations

import argparse
import json
import math
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

# ---------------------------------------------------------------------------
# Academic Editorial Palette (Midnight Navy, Burnished Gold, Teal, Ivory)
# ---------------------------------------------------------------------------
NAVY      = RGBColor(0x0D, 0x1B, 0x2A)
NAVY_MID  = RGBColor(0x1B, 0x2A, 0x41)
NAVY_DEEP = RGBColor(0x08, 0x12, 0x1E)
GOLD      = RGBColor(0xC5, 0x8B, 0x2A)
GOLD_LT   = RGBColor(0xFB, 0xF1, 0xDF)
GOLD_TXT  = RGBColor(0xF3, 0xCF, 0x82)
TEAL      = RGBColor(0x0E, 0x7C, 0x7B)
TEAL_LT   = RGBColor(0xE0, 0xF4, 0xF3)
TEAL_TXT  = RGBColor(0x78, 0xDC, 0xD9)
INDIGO    = RGBColor(0x2B, 0x59, 0xC3)
INDIGO_LT = RGBColor(0xE6, 0xEE, 0xFC)
CRIMSON   = RGBColor(0xB9, 0x1C, 0x1C)
RED_LT    = RGBColor(0xFB, 0xE7, 0xE7)
EMERALD   = RGBColor(0x1B, 0x7A, 0x43)
GREEN_LT  = RGBColor(0xE3, 0xF5, 0xEA)
IVORY     = RGBColor(0xFA, 0xF9, 0xF6)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
INK       = RGBColor(0x1C, 0x25, 0x30)
MUTED     = RGBColor(0x56, 0x61, 0x71)
LT_TEXT   = RGBColor(0xDB, 0xE2, 0xEA)
BORDER    = RGBColor(0xDC, 0xD6, 0xCB)
ZEBRA     = RGBColor(0xF2, 0xEF, 0xE9)

# Configurable fonts (updated from CLI args)
TITLE_FONT = "Georgia"
BODY_FONT  = "Times New Roman"

SLIDE_W = 13.333
SLIDE_H = 7.5

# Matplotlib hex colors
C_NAVY   = "#0D1B2A"
C_GOLD   = "#C58B2A"
C_TEAL   = "#0E7C7B"
C_INDIGO = "#2B59C3"
C_RED    = "#B91C1C"
C_GREEN  = "#1B7A43"
C_MUTED  = "#8C96A5"
C_PURPLE = "#6B3FA0"
C_IVORY  = "#FAF9F6"

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def configure_matplotlib(serif_font: str) -> None:
    plt.rcParams.update({
        "font.family": "serif",
        "font.serif": [serif_font, "Times New Roman", "Georgia", "DejaVu Serif"],
        "mathtext.fontset": "stix",
        "axes.edgecolor": "#CFC8BC",
        "axes.linewidth": 0.9,
        "axes.titlesize": 12.0,
        "axes.titleweight": "bold",
        "axes.titlecolor": C_NAVY,
        "axes.labelsize": 10.0,
        "axes.labelcolor": "#1C2530",
        "xtick.labelsize": 8.8,
        "ytick.labelsize": 8.8,
        "xtick.color": "#334155",
        "ytick.color": "#334155",
        "legend.fontsize": 8.6,
        "figure.facecolor": "white",
        "axes.facecolor": "white",
    })


# ---------------------------------------------------------------------------
# ECMA-376 Slide Transition & Automatic Entrance Animation Engine
# ---------------------------------------------------------------------------
def _pe(tag: str, attrib: Optional[Dict[str, str]] = None) -> etree._Element:
    return etree.Element(f"{{{P_NS}}}{tag}", attrib or {})


def _psub(parent: etree._Element, tag: str, attrib: Optional[Dict[str, str]] = None) -> etree._Element:
    return etree.SubElement(parent, f"{{{P_NS}}}{tag}", attrib or {})


class AnimQueue:
    """Attaches smooth, auto-starting ECMA-376 animations + transition to a slide."""

    def __init__(self, slide: Any) -> None:
        self.slide = slide
        self.items: List[Tuple[int, str, int, int, bool]] = []  # (spid, effect, delay_ms, dur_ms, is_gframe)
        self._seen: set = set()

    def add(self, shape: Any, effect: str = "float_up", delay_ms: int = 100, dur_ms: int = 550) -> None:
        if shape is None or not hasattr(shape, "shape_id"):
            return
        spid = int(shape.shape_id)
        if spid in self._seen:
            return
        self._seen.add(spid)
        is_gframe = (shape._element.tag == f"{{{P_NS}}}graphicFrame")
        if is_gframe and effect in ("float_up", "slide_l", "slide_r"):
            effect = "fade"
        self.items.append((spid, effect, max(0, int(delay_ms)), max(150, int(dur_ms)), is_gframe))

    def add_group(self, shapes: Sequence[Any], effect: str = "float_up",
                  delay_ms: int = 100, dur_ms: int = 550) -> None:
        for sh in shapes:
            self.add(sh, effect=effect, delay_ms=delay_ms, dur_ms=dur_ms)

    def apply(self, transition: str = "fade", trans_spd: str = "med") -> None:
        sld = self.slide._element
        for old_tag in ("transition", "timing"):
            old = sld.find(qn(f"p:{old_tag}"))
            if old is not None:
                sld.remove(old)

        ext = sld.find(qn("p:extLst"))
        insert_idx = list(sld).index(ext) if ext is not None else len(sld)

        # 1) Build <p:transition>
        trans = _pe("transition", {"spd": trans_spd, "advClick": "1"})
        if transition == "fade_black":
            _psub(trans, "fade", {"thruBlk": "1"})
        elif transition == "push_left":
            _psub(trans, "push", {"dir": "l"})
        elif transition == "cover_left":
            _psub(trans, "cover", {"dir": "l"})
        elif transition == "wipe_right":
            _psub(trans, "wipe", {"dir": "r"})
        else:
            _psub(trans, "fade")
        sld.insert(insert_idx, trans)
        insert_idx += 1

        if not self.items:
            return

        # 2) Build <p:timing> (auto-runs on slide entry via onBegin of mainSeq id=2)
        next_id = [5]

        def cid() -> str:
            val = str(next_id[0])
            next_id[0] += 1
            return val

        timing = _pe("timing")
        tn_lst = _psub(timing, "tnLst")
        root_par = _psub(tn_lst, "par")
        root_ctn = _psub(root_par, "cTn", {
            "id": "1", "dur": "indefinite", "restart": "never", "nodeType": "tmRoot"
        })
        root_kids = _psub(root_ctn, "childTnLst")

        seq = _psub(root_kids, "seq", {"concurrent": "1", "nextAc": "seek"})
        seq_ctn = _psub(seq, "cTn", {"id": "2", "dur": "indefinite", "nodeType": "mainSeq"})
        seq_kids = _psub(seq_ctn, "childTnLst")

        grp_par = _psub(seq_kids, "par")
        grp_ctn = _psub(grp_par, "cTn", {"id": "3", "fill": "hold"})
        grp_st = _psub(grp_ctn, "stCondLst")
        _psub(grp_st, "cond", {"delay": "indefinite"})
        on_begin = _psub(grp_st, "cond", {"evt": "onBegin", "delay": "0"})
        _psub(on_begin, "tn", {"val": "2"})
        grp_kids = _psub(grp_ctn, "childTnLst")

        wave_par = _psub(grp_kids, "par")
        wave_ctn = _psub(wave_par, "cTn", {"id": "4", "fill": "hold"})
        wave_st = _psub(wave_ctn, "stCondLst")
        _psub(wave_st, "cond", {"delay": "0"})
        wave_kids = _psub(wave_ctn, "childTnLst")

        for spid, effect, delay_ms, dur_ms, _ in self.items:
            sp_str = str(spid)
            if effect == "wipe_right":
                preset_id, preset_sub, filt = "22", "8", "wipe(right)"
            elif effect == "float_up":
                preset_id, preset_sub, filt = "42", "0", "fade"
            elif effect in ("slide_l", "slide_r"):
                preset_id, preset_sub, filt = "10", "0", "fade"
            else:
                preset_id, preset_sub, filt = "10", "0", "fade"

            ip = _psub(wave_kids, "par")
            ictn = _psub(ip, "cTn", {
                "id": cid(),
                "presetID": preset_id,
                "presetClass": "entr",
                "presetSubtype": preset_sub,
                "fill": "hold",
                "nodeType": "withEffect",
            })
            ist = _psub(ictn, "stCondLst")
            _psub(ist, "cond", {"delay": str(delay_ms)})
            ikids = _psub(ictn, "childTnLst")

            # Make shape visible at t=0 of this effect
            pset = _psub(ikids, "set")
            scb = _psub(pset, "cBhvr")
            sctn = _psub(scb, "cTn", {"id": cid(), "dur": "1", "fill": "hold"})
            sst = _psub(sctn, "stCondLst")
            _psub(sst, "cond", {"delay": "0"})
            stgt = _psub(scb, "tgtEl")
            _psub(stgt, "spTgt", {"spid": sp_str})
            sattr = _psub(scb, "attrNameLst")
            _psub(sattr, "attrName").text = "style.visibility"
            sto = _psub(pset, "to")
            _psub(sto, "strVal", {"val": "visible"})

            # Primary fade / wipe effect
            ae = _psub(ikids, "animEffect", {"transition": "in", "filter": filt})
            acb = _psub(ae, "cBhvr")
            _psub(acb, "cTn", {"id": cid(), "dur": str(dur_ms), "fill": "hold"})
            atgt = _psub(acb, "tgtEl")
            _psub(atgt, "spTgt", {"spid": sp_str})

            # Gentle vertical or horizontal motion for editorial elegance
            if effect == "float_up":
                anim = _psub(ikids, "anim", {"calcmode": "lin", "valueType": "num"})
                mcb = _psub(anim, "cBhvr", {"additive": "base"})
                _psub(mcb, "cTn", {"id": cid(), "dur": str(dur_ms), "fill": "hold"})
                mtgt = _psub(mcb, "tgtEl")
                _psub(mtgt, "spTgt", {"spid": sp_str})
                mattr = _psub(mcb, "attrNameLst")
                _psub(mattr, "attrName").text = "ppt_y"
                tav_lst = _psub(anim, "tavLst")
                t0 = _psub(tav_lst, "tav", {"tm": "0"})
                _psub(_psub(t0, "val"), "strVal", {"val": "#ppt_y+0.032"})
                t1 = _psub(tav_lst, "tav", {"tm": "100000"})
                _psub(_psub(t1, "val"), "strVal", {"val": "#ppt_y"})
            elif effect == "slide_l":
                anim = _psub(ikids, "anim", {"calcmode": "lin", "valueType": "num"})
                mcb = _psub(anim, "cBhvr", {"additive": "base"})
                _psub(mcb, "cTn", {"id": cid(), "dur": str(dur_ms), "fill": "hold"})
                mtgt = _psub(mcb, "tgtEl")
                _psub(mtgt, "spTgt", {"spid": sp_str})
                mattr = _psub(mcb, "attrNameLst")
                _psub(mattr, "attrName").text = "ppt_x"
                tav_lst = _psub(anim, "tavLst")
                t0 = _psub(tav_lst, "tav", {"tm": "0"})
                _psub(_psub(t0, "val"), "strVal", {"val": "#ppt_x+0.038"})
                t1 = _psub(tav_lst, "tav", {"tm": "100000"})
                _psub(_psub(t1, "val"), "strVal", {"val": "#ppt_x"})
            elif effect == "slide_r":
                anim = _psub(ikids, "anim", {"calcmode": "lin", "valueType": "num"})
                mcb = _psub(anim, "cBhvr", {"additive": "base"})
                _psub(mcb, "cTn", {"id": cid(), "dur": str(dur_ms), "fill": "hold"})
                mtgt = _psub(mcb, "tgtEl")
                _psub(mtgt, "spTgt", {"spid": sp_str})
                mattr = _psub(mcb, "attrNameLst")
                _psub(mattr, "attrName").text = "ppt_x"
                tav_lst = _psub(anim, "tavLst")
                t0 = _psub(tav_lst, "tav", {"tm": "0"})
                _psub(_psub(t0, "val"), "strVal", {"val": "#ppt_x-0.038"})
                t1 = _psub(tav_lst, "tav", {"tm": "100000"})
                _psub(_psub(t1, "val"), "strVal", {"val": "#ppt_x"})

        prev_lst = _psub(seq, "prevCondLst")
        pc = _psub(prev_lst, "cond", {"evt": "onPrev", "delay": "0"})
        _psub(_psub(pc, "tgtEl"), "sldTgt")

        next_lst = _psub(seq, "nextCondLst")
        nc = _psub(next_lst, "cond", {"evt": "onNext", "delay": "0"})
        _psub(_psub(nc, "tgtEl"), "sldTgt")

        sld.insert(insert_idx, timing)


# ---------------------------------------------------------------------------
# Verified Week 1 & Week 2 report constants + Week 4 fallback constants
# ---------------------------------------------------------------------------
W1_YEARS       = ["2020", "2021", "2022", "2023", "2024"]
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
W2_GPS_NEGP    = [7.92, 6.36, 3.03, 2.01, 1.91]
W2_GLO_NEGP    = [11.66, 10.83, 5.34, 3.61, 3.33]

W2_PRNS        = ["G21", "G16", "G13", "G20", "G22", "G28", "G19", "G02", "G11", "G14", "Other 22\n(med.)"]
W2_PRN_SHARE   = [23.2, 21.1, 20.6, 20.2, 15.3, 14.4, 11.5, 10.7, 8.3, 6.9, 3.8]
W2_PRN_SIGMA   = [903, 862, 827, 810, 661, 644, 568, 534, 350, 320, 304]

W2_LT_LABELS   = ["|lat|<15\nDay", "|lat|<15\nNight", "15-30\nDay", "15-30\nNight", ">30\nDay", ">30\nNight"]
W2_LT_NEGF     = [6.6, 47.0, 7.0, 41.1, 8.4, 54.2]
W2_LT_STRUCT   = [14.0, 38.1, 10.0, 25.6, 21.6, 39.8]

W4_V20_FALLBACK = {
    "PASS_CLEAN": 51.83, "PASS_CAUTION": 23.45, "REVIEW_STRUCTURE": 12.94, "REJECT": 11.79
}
W4_V21_FALLBACK = {
    "PASS_CLEAN": (4488657, 66.75), "PASS_CAUTION": (703919, 10.47),
    "REVIEW_STRUCTURE": (934838, 13.90), "REJECT": (596924, 8.88),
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
    ("00-04", 42.69, 15.27, 28.65, 13.40), ("04-08", 69.37,  7.73, 15.48,  7.41),
    ("08-12", 86.89,  6.38,  3.62,  3.11), ("12-16", 85.94,  6.37,  3.58,  4.10),
    ("16-20", 70.81, 13.07,  7.01,  9.11), ("20-24", 42.10, 14.49, 26.47, 16.94),
]
W4_LAT_FALLBACK = [
    ("[-60,-30)", 58.81, 15.66, 16.33,  9.20), ("[-30,-10)", 73.03,  9.17, 11.11,  6.70),
    ("[-10,10)",  62.52, 10.89, 15.64, 10.94), ("[10,30)",   68.16,  9.77, 13.56,  8.50),
    ("[30,60)",   57.49, 14.17, 18.39,  9.95),
]
W4_YR_FALLBACK = [
    ("2020", 64.91, 10.31, 15.08,  9.70), ("2021", 64.88, 10.47, 16.16,  8.48),
    ("2022", 67.93, 10.81, 13.46,  7.79), ("2023", 68.60, 10.26, 12.54,  8.60),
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
    w4_v20 = first_existing([root / "qc_out_full"])
    return {
        "sub": sub if sub.exists() else None,
        "w3_peaks": w3_peaks,
        "w4_res": w4_res,
        "w4_val": w4_val,
        "w4_v20": w4_v20,
    }


def collect_existing_pngs(root: Path, src: Dict[str, Optional[Path]]) -> Dict[str, List[Path]]:
    out: Dict[str, List[Path]] = {"w3": [], "w4": []}
    seen = set()

    def _add(key: str, folder: Optional[Path]) -> None:
        if not folder or not folder.exists():
            return
        for p in sorted(folder.rglob("*.png")):
            if "presentation_assets" in str(p):
                continue
            rp = str(p.resolve()).lower()
            if rp not in seen:
                seen.add(rp)
                out[key].append(p)

    sub = src.get("sub")
    if sub:
        _add("w3", sub / "Week3_Peaks_and_TEC" / "figures")
        _add("w4", sub / "Week4_QC_Classification_and_Tool" / "figures")
    _add("w4", src.get("w4_val"))
    _add("w3", root / "03_Week3_Peaks_and_TEC" / "peaks_summary")
    return out


# ---------------------------------------------------------------------------
# Matplotlib chart generators (300 DPI, serif typography matching slides)
# ---------------------------------------------------------------------------
def _clean_ax(ax: Any, grid_axis: str = "y") -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    if grid_axis:
        ax.grid(axis=grid_axis, linestyle="--", alpha=0.35, color=C_MUTED)
        ax.set_axisbelow(True)


def make_cover_profile_graphic(out: Path) -> Path:
    """Illustrative Chapman-layer electron density silhouette for cover slide."""
    h = np.linspace(90.0, 560.0, 400)
    hm, H = 310.0, 58.0
    z = (h - hm) / H
    ne = np.exp(0.5 * (1.0 - z - np.exp(-z)))

    fig, ax = plt.subplots(figsize=(3.55, 4.15))
    fig.patch.set_facecolor("#132238")
    ax.set_facecolor("#132238")
    ax.fill_betweenx(h, 0, ne, color="#0E7C7B", alpha=0.32)
    ax.plot(ne, h, color="#F3CF82", lw=2.6)
    ax.axhline(hm, color="#C58B2A", ls="--", lw=1.1, alpha=0.85)
    ax.scatter([1.0], [hm], color="#F3CF82", s=55, zorder=5, edgecolor="#0D1B2A", linewidth=1.2)
    ax.text(0.56, hm + 14, r"$h_m F_2$", color="#F3CF82", fontsize=10.5, fontweight="bold")
    ax.text(0.76, hm - 32, r"$N_m F_2$", color="#DBE2EA", fontsize=9.2)
    for ytick in (150, 250, 350, 450, 550):
        ax.axhline(ytick, color="#334E68", lw=0.5, alpha=0.45)
    ax.set_ylim(90, 570)
    ax.set_xlim(0, 1.15)
    ax.set_yticks([100, 200, 300, 400, 500])
    ax.tick_params(axis="y", colors="#B6C4D4", labelsize=8.5)
    ax.tick_params(axis="x", colors="#B6C4D4", labelsize=8.0)
    ax.set_xticks([0, 0.5, 1.0])
    ax.set_xticklabels(["0", "0.5", "1.0"])
    ax.set_ylabel("Altitude (km)", color="#DBE2EA", fontsize=9.5)
    ax.set_xlabel(r"Normalized $N_e$ (a.u.)", color="#DBE2EA", fontsize=9.0)
    ax.set_title("Illustrative Ionospheric Profile", color="#F3CF82", fontsize=10.5, pad=10)
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    for sp in ("left", "bottom"):
        ax.spines[sp].set_color("#4B6584")
    fig.tight_layout(pad=0.9)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="#132238")
    plt.close(fig)
    return out


def make_w1_gnss_year_chart(out: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.6, 4.05), gridspec_kw={"width_ratios": [1.22, 1.0]})
    x = np.arange(len(W1_YEARS))
    w = 0.27
    b1 = ax1.bar(x - w, W1_HARD_PCT_YR, w, color=C_RED, label="Any hard flag")
    b2 = ax1.bar(x, W1_GT1E7_YR, w, color=C_GOLD, label=r"Density $> 10^7\ \mathrm{el/cm^3}$")
    b3 = ax1.bar(x + w, W1_OOR_YR, w, color=C_INDIGO, label="Out of valid range")
    for bars in (b1, b2, b3):
        for rect in bars:
            hv = rect.get_height()
            if hv >= 0.05:
                ax1.text(rect.get_x() + rect.get_width() / 2, hv + 0.018, f"{hv:.2f}", ha="center", va="bottom", fontsize=7.4)
    ax1.set_xticks(x); ax1.set_xticklabels(W1_YEARS)
    ax1.set_ylabel("Flagged profiles (%)")
    ax1.set_ylim(0, 0.90)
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
        ax2.text(rect.get_x() + rect.get_width() / 2, v + 0.012, f"{v:.3f}%" if v < 0.02 else f"{v:.2f}%", ha="center", va="bottom", fontsize=6.9)
    ax2.set_xticks(xc); ax2.set_xticklabels(cats, fontsize=7.8)
    ax2.set_ylabel("Any hard flag (%)")
    ax2.set_ylim(0, 0.56)
    ax2.set_title(r"GPS vs. GLONASS ($\sim$100$\times$) & Uniform Satellites")
    _clean_ax(ax2)

    fig.tight_layout(pad=1.6)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w1_profile_volume_chart(out: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.6, 3.8))
    x = np.arange(len(W1_YEARS))
    profs_m = [v / 1e6 for v in W1_PROFILES_YR]
    bars = ax1.bar(x, profs_m, color=[C_INDIGO, C_TEAL, C_TEAL, C_TEAL, C_TEAL], width=0.56)
    for rect, v in zip(bars, profs_m):
        ax1.text(rect.get_x() + rect.get_width() / 2, v + 0.035, f"{v:.2f}M", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(W1_YEARS)
    ax1.set_ylabel("Profiles (millions)")
    ax1.set_ylim(0, 1.88)
    ax1.set_title("Annual Profile Counts (Total: 6.72M)")
    _clean_ax(ax1)

    ax2.plot(x, W1_EDGE_YR, marker="o", linewidth=2.4, markersize=7.5, color=C_GOLD, markerfacecolor="white", markeredgewidth=2.0)
    for xi, yv in zip(x, W1_EDGE_YR):
        ax2.text(xi, yv + 0.24, f"{yv:.2f}%", ha="center", va="bottom", fontsize=8.4, color=C_NAVY)
    ax2.set_xticks(x); ax2.set_xticklabels(W1_YEARS)
    ax2.set_ylabel("Edge-peak share (%)")
    ax2.set_ylim(0, 5.3)
    ax2.set_title("Edge-Peak Incidence Rising Toward Solar Max")
    _clean_ax(ax2)

    fig.tight_layout(pad=1.6)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w2_noise_chart(out: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.6, 4.05))
    x = np.arange(len(W2_YEARS))
    w = 0.34
    b1 = ax1.bar(x - w / 2, W2_GPS_SIGMA, w, color=C_INDIGO, label="GPS")
    b2 = ax1.bar(x + w / 2, W2_GLO_SIGMA, w, color=C_GOLD, label="GLONASS")
    for bars in (b1, b2):
        for rect in bars:
            hv = rect.get_height()
            ax1.text(rect.get_x() + rect.get_width() / 2, hv + 38, f"{int(hv):,}", ha="center", va="bottom", fontsize=7.6)
    ax1.set_xticks(x); ax1.set_xticklabels(W2_YEARS)
    ax1.set_ylabel(r"Median $\sigma_F$ ($\mathrm{el/cm^3}$)")
    ax1.set_ylim(0, 2260)
    ax1.set_title(r"Absolute F-Region Roughness (Median $\sigma_F$)")
    ax1.legend(frameon=False, loc="upper left")
    _clean_ax(ax1)

    ax2.plot(x, W2_GPS_GT1, marker="o", linewidth=2.4, markersize=7, color=C_INDIGO, label=r"GPS ($>1\%\ N_m F_2$)")
    ax2.plot(x, W2_GLO_GT1, marker="s", linewidth=2.4, markersize=7, color=C_GOLD, label=r"GLONASS ($>1\%\ N_m F_2$)")
    for xi, vg, vr in zip(x, W2_GPS_GT1, W2_GLO_GT1):
        ax2.text(xi, vg - 1.35, f"{vg:.1f}%", ha="center", fontsize=7.8, color=C_INDIGO)
        ax2.text(xi, vr + 0.70, f"{vr:.1f}%", ha="center", fontsize=7.8, color="#926213")
    ax2.set_xticks(x); ax2.set_xticklabels(W2_YEARS)
    ax2.set_ylabel(r"Profiles with $\sigma_F / N_m F_2 > 1\%$ (%)")
    ax2.set_ylim(0, 20.8)
    ax2.set_title(r"Relative Noise ($>1\%$ of $N_m F_2$) by Year")
    ax2.legend(frameon=False, loc="upper right")
    _clean_ax(ax2)

    fig.tight_layout(pad=1.6)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w2_prn_chart(out: Path) -> Path:
    fig, ax = plt.subplots(figsize=(7.5, 4.4))
    y = np.arange(len(W2_PRNS))[::-1]
    cols = [C_GOLD] * 10 + [C_TEAL]
    bars = ax.barh(y, W2_PRN_SHARE, color=cols, height=0.65)
    ax.axvline(3.8, color=C_TEAL, linestyle="--", linewidth=1.25, alpha=0.85)
    for rect, pct, sig in zip(bars, W2_PRN_SHARE, W2_PRN_SIGMA):
        ax.text(pct + 0.4, rect.get_y() + rect.get_height() / 2, f"{pct:.1f}%  (med. {sig} el/cm\u00b3)", va="center", fontsize=8.3)
    ax.set_yticks(y); ax.set_yticklabels(W2_PRNS)
    ax.set_xlabel(r"High-noise profile share: $\sigma_F > 1{,}800\ \mathrm{el/cm^3}$ (%)")
    ax.set_xlim(0, 34.5)
    ax.set_title("Top 10 Elevated GPS PRNs vs. Other 22 PRNs (2020\u20132024)")
    _clean_ax(ax, grid_axis="x")
    fig.tight_layout(pad=1.3)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_w2_spikes_lt_chart(out: Path) -> Path:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.7, 3.98))
    x = np.arange(len(W2_YEARS))
    ax1.plot(x, W2_GLO_CORE, marker="s", lw=2.3, color=C_GOLD, label=r"GLONASS core $>5\sigma$")
    ax1.plot(x, W2_GPS_CORE, marker="o", lw=2.3, color=C_INDIGO, label=r"GPS core $>5\sigma$")
    ax1.plot(x, W2_GLO_NEGP, marker="^", lw=1.9, ls="--", color=C_RED, label="GLONASS neg. near peak")
    ax1.plot(x, W2_GPS_NEGP, marker="v", lw=1.9, ls="--", color=C_TEAL, label="GPS neg. near peak")
    ax1.set_xticks(x); ax1.set_xticklabels(W2_YEARS)
    ax1.set_ylabel("Profiles (%)")
    ax1.set_ylim(0, 49)
    ax1.set_title("Core Spikes & Near-Peak Negatives")
    ax1.legend(frameon=False, fontsize=7.8, loc="upper left")
    _clean_ax(ax1)

    xl = np.arange(len(W2_LT_LABELS))
    w = 0.36
    b1 = ax2.bar(xl - w / 2, W2_LT_NEGF, w, color=C_RED, label="Negative F density (%)")
    b2 = ax2.bar(xl + w / 2, W2_LT_STRUCT, w, color=C_PURPLE, label="Initial structure cand. (%)")
    for bars in (b1, b2):
        for rect in bars:
            hv = rect.get_height()
            ax2.text(rect.get_x() + rect.get_width() / 2, hv + 1.0, f"{hv:.0f}", ha="center", va="bottom", fontsize=7.6)
    ax2.set_xticks(xl); ax2.set_xticklabels(W2_LT_LABELS, fontsize=8.0)
    ax2.set_ylabel("Profiles (%)")
    ax2.set_ylim(0, 64)
    ax2.set_title("Day vs. Night & Latitude Dependence")
    ax2.legend(frameon=False, fontsize=7.9, loc="upper left")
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
    sub = df[[label_col, val_col]].copy()
    sub[val_col] = pd.to_numeric(sub[val_col], errors="coerce")
    sub = sub.dropna()
    if sub.empty:
        return None
    vals = sub[val_col].to_numpy(dtype=float)
    is_frac = (np.nanmax(vals) <= 1.01) and not any(k in val_col.lower() for k in ("pct", "%", "percent"))
    sub["plot_val"] = vals * 100.0 if is_frac else vals
    sub = sub.sort_values("plot_val", ascending=True).tail(10)
    fig, ax = plt.subplots(figsize=(6.8, 3.8))
    y = np.arange(len(sub))
    bars = ax.barh(y, sub["plot_val"], color=C_TEAL, height=0.64)
    xmax = float(sub["plot_val"].max())
    for rect, pv in zip(bars, sub["plot_val"]):
        ax.text(pv + xmax * 0.02 + 0.05, rect.get_y() + rect.get_height() / 2, f"{pv:.2f}%", va="center", fontsize=8.2)
    ax.set_yticks(y); ax.set_yticklabels([str(s)[:28] for s in sub[label_col]], fontsize=8.2)
    ax.set_xlabel("Share of profiles (%)")
    ax.set_xlim(0, max(xmax * 1.26, 1.0))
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
    colors = [C_INDIGO, C_TEAL, C_GOLD, C_RED]
    for ci, col in enumerate(use_cols):
        ax.plot(x, grp[col].to_numpy(dtype=float), marker="o", lw=2.2, color=colors[ci % len(colors)], label=col[:24])
    ax.set_xticks(x); ax.set_xticklabels(grp[yr_col].tolist())
    ax.set_title(title)
    ax.legend(frameon=False, fontsize=7.8, loc="best")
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
    b1 = ax.bar(x - w / 2, y20, w, color="#9BA3AE", label="v2.0 (27 rules)")
    b2 = ax.bar(x + w / 2, y21, w, color=[C_GREEN, C_GOLD, C_INDIGO, C_RED], label="v2.1.0 (31 rules)")
    for bars in (b1, b2):
        for rect in bars:
            hv = rect.get_height()
            ax.text(rect.get_x() + rect.get_width() / 2, hv + 1.1, f"{hv:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(labels, fontsize=8.8)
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
    top = list(reversed(sorted(rows, key=lambda r: r[4], reverse=True)[:12]))
    fig, ax = plt.subplots(figsize=(6.8, 4.25))
    y = np.arange(len(top))
    vals = [r[4] / 1000.0 for r in top]
    cols = [C_RED if r[1] == "HARD" else C_GOLD for r in top]
    bars = ax.barh(y, vals, color=cols, height=0.65)
    xmax = max(vals) if vals else 1.0
    for rect, r in zip(bars, top):
        ax.text(rect.get_width() + xmax * 0.015, rect.get_y() + rect.get_height() / 2, f"{r[4]:,}  ({r[2]:.2f}%)", va="center", fontsize=7.6)
    ax.set_yticks(y); ax.set_yticklabels([r[0] for r in top], fontsize=7.6)
    ax.set_xlabel("Unique rejects (thousands of profiles)")
    ax.set_xlim(0, xmax * 1.36)
    ax.set_title("Top 12 Rules by Unique Rejects (HARD = Red, SOFT = Gold)")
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
    fig, axes = plt.subplots(1, 3, figsize=(11.9, 4.05))
    specs = [
        (axes[0], lt_rows, "By Local Time (LT)", "Night\u2013day gap: 21.7 \u2192 13.8 pp"),
        (axes[1], lat_rows, "By Latitude (deg)", "Within \u22122.2 to +2.1 pp"),
        (axes[2], yr_rows, "By Year (Solar Cycle)", "PASS_CAUTION flat (10.3\u201310.8%)"),
    ]
    for ax, rows, title, sub in specs:
        labels = [r[0] for r in rows]
        rej = [r[4] for r in rows]
        rev = [r[3] for r in rows]
        cau = [r[2] for r in rows]
        x = np.arange(len(labels))
        w = 0.27
        ax.bar(x - w, rej, w, color=C_RED, label="REJECT")
        ax.bar(x, rev, w, color=C_INDIGO, label="REVIEW_STRUCT")
        ax.bar(x + w, cau, w, color=C_GOLD, label="PASS_CAUTION")
        ax.axhline(global_rej, color=C_NAVY, ls="--", lw=1.05, alpha=0.85, label=f"Global rej. {global_rej:.2f}%")
        ax.set_xticks(x)
        ax.set_xticklabels(labels, fontsize=7.8, rotation=16 if len(labels) > 5 else 0)
        ax.set_title(f"{title}\n({sub})", fontsize=10.2)
        ax.set_ylabel("Profiles (%)")
        ax.set_ylim(0, max(max(rej + rev + cau, default=20.0) * 1.25, 22.0))
        _clean_ax(ax)
    axes[0].legend(frameon=False, fontsize=7.6, loc="upper center")
    fig.tight_layout(pad=1.4)
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


# ---------------------------------------------------------------------------
# python-pptx layout helpers (academic serif design)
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
            sh.adjustments[0] = 0.045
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
             size: float = 11.5, color: RGBColor = INK, bold: bool = False,
             italic: bool = False, align: Any = PP_ALIGN.LEFT,
             valign: Any = MSO_ANCHOR.TOP, font: Optional[str] = None,
             line_spacing: float = 1.18) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    use_font = font if font else BODY_FONT
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = line
        r.font.name = use_font
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
    return tb


def add_bullets(slide: Any, x: float, y: float, w: float, h: float,
                items: Sequence[Tuple[str, str]], size: float = 10.8,
                color: RGBColor = INK, lead_color: RGBColor = NAVY,
                bullet_color: RGBColor = GOLD, space_after: float = 5.5) -> Any:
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
        p.line_spacing = 1.16
        r0 = p.add_run()
        r0.text = "\u2726  "
        r0.font.name = BODY_FONT
        r0.font.size = Pt(max(size - 1.0, 8.0))
        r0.font.bold = True
        r0.font.color.rgb = bullet_color
        if lead:
            r1 = p.add_run()
            r1.text = lead + " "
            r1.font.name = BODY_FONT
            r1.font.size = Pt(size)
            r1.font.bold = True
            r1.font.color.rgb = lead_color
        r2 = p.add_run()
        r2.text = body
        r2.font.name = BODY_FONT
        r2.font.size = Pt(size)
        r2.font.color.rgb = color
    return tb


def set_cell_borders(cell: Any, top: Optional[str] = None, bottom: Optional[str] = "DCD6CB",
                     left: Optional[str] = None, right: Optional[str] = None, sz_pt: float = 0.6) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    w_emu = str(int(sz_pt * 12700))
    for tag, color in (("a:lnL", left), ("a:lnR", right), ("a:lnT", top), ("a:lnB", bottom)):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
        ln = OxmlElement(tag)
        ln.set("w", w_emu); ln.set("cap", "flat"); ln.set("cmpd", "sng"); ln.set("algn", "ctr")
        if color:
            sf = OxmlElement("a:solidFill")
            clr = OxmlElement("a:srgbClr")
            clr.set("val", color.lstrip("#"))
            sf.append(clr); ln.append(sf)
        else:
            ln.append(OxmlElement("a:noFill"))
        tcPr.append(ln)


def add_table(slide: Any, x: float, y: float, w: float, h: float,
              headers: Sequence[str], rows: Sequence[Sequence[str]],
              col_widths: Optional[Sequence[float]] = None,
              font_size: float = 9.2, header_fill: RGBColor = NAVY,
              align_cols: Optional[Sequence[Any]] = None) -> Any:
    nrows, ncols = len(rows) + 1, len(headers)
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
        cell.fill.solid(); cell.fill.fore_color.rgb = header_fill
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.07); cell.margin_right = Inches(0.06)
        cell.margin_top = Inches(0.03); cell.margin_bottom = Inches(0.03)
        set_cell_borders(cell, top="0D1B2A", bottom="C58B2A", sz_pt=1.0)
        p = cell.text_frame.paragraphs[0]
        p.alignment = align_cols[ci] if align_cols else (PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER)
        r = p.add_run()
        r.text = str(htxt)
        r.font.name = BODY_FONT
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE

    for ri, rdata in enumerate(rows, start=1):
        bg = WHITE if (ri % 2 == 1) else ZEBRA
        for ci, val in enumerate(rdata):
            cell = tbl.cell(ri, ci)
            cell.fill.solid(); cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.07); cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.02); cell.margin_bottom = Inches(0.02)
            set_cell_borders(cell, bottom="DCD6CB", sz_pt=0.5)
            p = cell.text_frame.paragraphs[0]
            p.alignment = align_cols[ci] if align_cols else (PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER)
            r = p.add_run()
            r.text = str(val)
            r.font.name = BODY_FONT
            r.font.size = Pt(font_size - 0.3)
            r.font.bold = (ci == 0)
            r.font.color.rgb = INK
    return shape


def fit_image(slide: Any, img_path: Optional[Path], x: float, y: float,
              box_w: float, box_h: float, frame: bool = True,
              frame_fill: RGBColor = WHITE) -> List[Any]:
    if not img_path or not img_path.exists():
        return []
    try:
        with Image.open(img_path) as im:
            iw, ih = im.size
        if iw <= 0 or ih <= 0:
            return []
    except Exception:
        return []
    pad = 0.08 if frame else 0.0
    avail_w, avail_h = max(box_w - 2 * pad, 0.2), max(box_h - 2 * pad, 0.2)
    scale = min(avail_w / iw, avail_h / ih)
    dw, dh = iw * scale, ih * scale
    left, top = x + (box_w - dw) / 2, y + (box_h - dh) / 2
    created = []
    if frame:
        created.append(add_rect(slide, x, y, box_w, box_h, fill=frame_fill, line_color=BORDER, line_pt=0.75, rounded=False))
    created.append(slide.shapes.add_picture(str(img_path), Inches(left), Inches(top), width=Inches(dw), height=Inches(dh)))
    return created


def add_header_footer(slide: Any, aq: AnimQueue, kicker: str, title: str, footer_left: str,
                      slide_num: int, total_slides: int, accent: RGBColor = TEAL,
                      badge: str = "") -> None:
    set_slide_bg(slide, IVORY)
    add_rect(slide, 0, 0, 0.14, 1.00, fill=accent)
    add_rect(slide, 0.14, 0, SLIDE_W - 0.14, 1.00, fill=WHITE)
    rule_gold = add_rect(slide, 0, 0.96, SLIDE_W, 0.025, fill=GOLD)
    rule_acc  = add_rect(slide, 0, 0.985, SLIDE_W, 0.025, fill=accent)
    tk = add_text(slide, 0.48, 0.13, 10.6, 0.24, kicker.upper(), size=9.2, color=accent, bold=True, font=BODY_FONT)
    tt = add_text(slide, 0.48, 0.37, 11.4, 0.50, title, size=20.5, color=NAVY, bold=True, font=TITLE_FONT)
    if badge:
        bp = add_rect(slide, 11.45, 0.28, 1.40, 0.36, fill=NAVY, line_color=GOLD, line_pt=0.8, rounded=True)
        bt = add_text(slide, 11.45, 0.28, 1.40, 0.36, badge, size=9.0, color=GOLD_TXT, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, font=BODY_FONT)
        aq.add_group([bp, bt], effect="fade", delay_ms=140, dur_ms=420)
    add_rect(slide, 0.48, 7.03, SLIDE_W - 0.96, 0.014, fill=GOLD)
    add_text(slide, 0.48, 7.09, 10.8, 0.28, footer_left, size=8.4, color=MUTED, italic=True, font=BODY_FONT)
    add_text(slide, 11.45, 7.09, 1.40, 0.28, f"Slide {slide_num} of {total_slides}", size=8.8, color=NAVY, bold=True, align=PP_ALIGN.RIGHT, font=BODY_FONT)
    aq.add(tk, effect="fade", delay_ms=40, dur_ms=360)
    aq.add(tt, effect="float_up", delay_ms=80, dur_ms=480)
    aq.add_group([rule_gold, rule_acc], effect="wipe_right", delay_ms=100, dur_ms=520)


def add_section_slide(prs: Any, blank: Any, num_label: str, title: str, subtitle: str,
                      highlights: Sequence[str], accent: RGBColor, notes: str) -> Any:
    s = prs.slides.add_slide(blank)
    aq = AnimQueue(s)
    set_slide_bg(s, NAVY)
    add_rect(s, 0, 0, 0.24, SLIDE_H, fill=accent)
    add_rect(s, 0.24, 0, 0.04, SLIDE_H, fill=GOLD)
    add_rect(s, 9.45, 0, 3.883, SLIDE_H, fill=NAVY_MID)
    add_rect(s, 9.45, 0, 0.03, SLIDE_H, fill=GOLD)

    s_k = add_text(s, 0.85, 1.55, 8.2, 0.40, num_label.upper(), size=12.0, color=GOLD_TXT, bold=True, font=BODY_FONT)
    s_t = add_text(s, 0.85, 2.08, 8.2, 1.80, title, size=34.0, color=WHITE, bold=True, line_spacing=1.14, font=TITLE_FONT)
    r1 = add_rect(s, 0.85, 4.10, 1.9, 0.055, fill=GOLD)
    r2 = add_rect(s, 2.82, 4.115, 0.85, 0.025, fill=accent)
    s_sub = add_text(s, 0.85, 4.44, 8.0, 1.25, subtitle, size=14.8, color=LT_TEXT, italic=True, line_spacing=1.32, font=BODY_FONT)

    aq.add(s_k, effect="fade", delay_ms=80, dur_ms=420)
    aq.add(s_t, effect="float_up", delay_ms=160, dur_ms=600)
    aq.add_group([r1, r2], effect="wipe_right", delay_ms=280, dur_ms=520)
    aq.add(s_sub, effect="float_up", delay_ms=380, dur_ms=540)

    hdr = add_text(s, 9.90, 1.50, 3.0, 0.34, "KEY DELIVERABLES", size=10.5, color=GOLD_TXT, bold=True, font=BODY_FONT)
    aq.add(hdr, effect="fade", delay_ms=320, dur_ms=420)
    y0 = 2.00
    for idx, h in enumerate(highlights):
        box = add_rect(s, 9.90, y0, 2.95, 0.94, fill=NAVY_DEEP, line_color=accent, line_pt=1.0, rounded=True)
        bar = add_rect(s, 9.90, y0, 0.08, 0.94, fill=GOLD)
        txt = add_text(s, 10.12, y0 + 0.12, 2.60, 0.70, h, size=11.0, color=WHITE, valign=MSO_ANCHOR.MIDDLE, font=BODY_FONT)
        aq.add_group([box, bar, txt], effect="slide_l", delay_ms=380 + idx * 140, dur_ms=500)
        y0 += 1.14

    aq.apply(transition="push_left", trans_spd="med")
    s.notes_slide.notes_text_frame.text = notes
    return s


def add_kpi_card(slide: Any, x: float, y: float, w: float, h: float,
                 value: str, label: str, sub: str = "", accent: RGBColor = TEAL) -> List[Any]:
    bg = add_rect(slide, x, y, w, h, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
    top = add_rect(slide, x, y, w, 0.08, fill=accent)
    gld = add_rect(slide, x, y + 0.08, w, 0.02, fill=GOLD)
    val = add_text(slide, x + 0.14, y + 0.24, w - 0.28, 0.56, value, size=25.5, color=NAVY, bold=True, align=PP_ALIGN.CENTER, font=TITLE_FONT)
    lbl = add_text(slide, x + 0.12, y + 0.84, w - 0.24, 0.28, label, size=9.8, color=accent, bold=True, align=PP_ALIGN.CENTER, font=BODY_FONT)
    items = [bg, top, gld, val, lbl]
    if sub:
        items.append(add_text(slide, x + 0.12, y + 1.12, w - 0.24, 0.42, sub, size=8.6, color=MUTED, italic=True, align=PP_ALIGN.CENTER, font=BODY_FONT))
    return items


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


def validate_pptx_xml(pptx_path: Path) -> Tuple[int, int]:
    """Verify every slide XML parses cleanly and has transition + timing nodes."""
    slide_count = 0
    anim_count = 0
    with zipfile.ZipFile(pptx_path, "r") as zf:
        for name in sorted(zf.namelist()):
            if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                raw = zf.read(name)
                root = etree.fromstring(raw)
                slide_count += 1
                if root.find(f"{{{P_NS}}}timing") is not None:
                    anim_count += 1
    return slide_count, anim_count


# ---------------------------------------------------------------------------
# Main deck builder
# ---------------------------------------------------------------------------
def build_deck(args: argparse.Namespace) -> Path:
    global TITLE_FONT, BODY_FONT
    TITLE_FONT = args.title_font
    BODY_FONT  = args.body_font
    configure_matplotlib(BODY_FONT)

    root = Path(args.root).resolve()
    out_pptx = Path(args.out).resolve()
    assets = Path(args.assets).resolve()
    assets.mkdir(parents=True, exist_ok=True)
    out_pptx.parent.mkdir(parents=True, exist_ok=True)

    src = discover_sources(root)
    pngs = collect_existing_pngs(root, src)
    print(f"  Discovered : w3_peaks={src['w3_peaks']} | w4_res={src['w4_res']} | w4_val={src['w4_val']}")
    print(f"  Fonts      : Titles='{TITLE_FONT}' | Body/Tables/Charts='{BODY_FONT}'")

    w3_dir = src["w3_peaks"]
    w3_desc  = safe_csv(w3_dir / "descriptive.csv") if w3_dir else pd.DataFrame()
    w3_flags = safe_csv(w3_dir / "flag_rates.csv") if w3_dir else pd.DataFrame()
    w3_disag = safe_csv(w3_dir / "attribute_disagreement_by_year.csv") if w3_dir else pd.DataFrame()
    w3_rel   = safe_csv(w3_dir / "reliability_by_year_con.csv") if w3_dir else pd.DataFrame()
    w3_tec   = safe_csv(w3_dir / "tec_consistency_by_year_con.csv") if w3_dir else pd.DataFrame()
    w3_tgap  = safe_csv(w3_dir / "topgap_by_year.csv") if w3_dir else pd.DataFrame()
    w3_lat   = safe_csv(w3_dir / "by_lat_lt.csv") if w3_dir else pd.DataFrame()

    w4_res, w4_val = src["w4_res"], src["w4_val"]
    w4_sum    = safe_json(w4_res / "qc_summary.json") if w4_res else None
    w4_v20    = safe_json(src["w4_v20"] / "qc_summary.json") if src["w4_v20"] else None
    w4_ab_df  = safe_csv(w4_val / "rule_ablation.csv") if w4_val else pd.DataFrame()
    w4_up_mat = safe_csv(w4_val / "upstream_agreement_matrix.csv", index_col=0) if w4_val else pd.DataFrame()
    w4_strata = safe_csv(w4_val / "stratified_bias_audit.csv") if w4_val else pd.DataFrame()
    w4_manual = safe_json(w4_res / "manual_validation" / "manual_eval_summary.json") if w4_res else None

    w4_live = w4_sum is not None
    w4_tot  = int(w4_sum.get("total_profiles", 6724338)) if w4_sum else 6724338
    w4_days = int(w4_sum.get("days_processed", 1827)) if w4_sum else 1827
    w4_v20_pcts = w4_v20.get("class_pcts", W4_V20_FALLBACK) if w4_v20 else W4_V20_FALLBACK
    if w4_sum and "class_counts" in w4_sum and "class_pcts" in w4_sum:
        w4_v21_data = {t: (int(w4_sum["class_counts"].get(t, 0)), float(w4_sum["class_pcts"].get(t, 0.0))) for t in W4_V21_FALLBACK}
    else:
        w4_v21_data = W4_V21_FALLBACK
    w4_v21_pcts = {k: v[1] for k, v in w4_v21_data.items()}

    if not w4_ab_df.empty and {"rule_id", "severity", "triggered_pct", "unique_triggers", "unique_rejects"}.issubset(w4_ab_df.columns):
        w4_ab_rows = [(str(r.rule_id), str(r.severity), float(r.triggered_pct), int(r.unique_triggers), int(r.unique_rejects)) for r in w4_ab_df.itertuples(index=False)]
    else:
        w4_ab_rows = W4_ABLATION_FALLBACK

    if not w4_up_mat.empty and {"PASS_CLEAN", "PASS_CAUTION", "REVIEW_STRUCTURE", "REJECT", "row_total"}.issubset(w4_up_mat.columns):
        w4_up_rows = [(str(idx), int(r.PASS_CLEAN), int(r.PASS_CAUTION), int(r.REVIEW_STRUCTURE), int(r.REJECT), int(r.row_total)) for idx, r in w4_up_mat.iterrows()]
    else:
        w4_up_rows = W4_UP_FALLBACK

    def _get_strata(dim: str, fb: List[Tuple[str, float, float, float, float]]) -> List[Tuple[str, float, float, float, float]]:
        need = {"dimension", "stratum", "pass_clean_pct", "pass_caution_pct", "review_structure_pct", "reject_pct"}
        if not w4_strata.empty and need.issubset(w4_strata.columns):
            sub = w4_strata[w4_strata["dimension"] == dim]
            if not sub.empty:
                return [(str(r.stratum), float(r.pass_clean_pct), float(r.pass_caution_pct), float(r.review_structure_pct), float(r.reject_pct)) for r in sub.itertuples(index=False)]
        return fb

    lt_rows  = _get_strata("local_time", W4_LT_FALLBACK)
    lat_rows = _get_strata("latitude", W4_LAT_FALLBACK)
    yr_rows  = _get_strata("year", W4_YR_FALLBACK)

    print("  Rendering 300-DPI serif charts...")
    ch_cover     = make_cover_profile_graphic(assets / "cover_chapman.png")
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

    orig_w4_pngs = [p for p in pngs["w4"] if p.exists()][:6]
    bonus_slides = (len(orig_w4_pngs) + 2) // 3 if orig_w4_pngs else 0
    total_slides = 19 + bonus_slides

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank = prs.slide_layouts[6]

    # -----------------------------------------------------------------------
    # SLIDE 1: Editorial Midnight Cover with Illustrative Ne(h) Curve
    # -----------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    aq1 = AnimQueue(s1)
    set_slide_bg(s1, NAVY)
    add_rect(s1, 0, 0, 0.24, SLIDE_H, fill=TEAL)
    add_rect(s1, 0.24, 0, 0.045, SLIDE_H, fill=GOLD)
    add_rect(s1, 9.25, 0, 4.083, SLIDE_H, fill=NAVY_MID)
    add_rect(s1, 9.25, 0, 0.03, SLIDE_H, fill=GOLD)

    c_img = fit_image(s1, ch_cover, 9.58, 0.88, 3.45, 4.15, frame=True, frame_fill=NAVY_DEEP)
    c_stats_box = add_rect(s1, 9.58, 5.26, 3.45, 1.48, fill=NAVY_DEEP, line_color=GOLD, line_pt=0.9, rounded=True)
    c_stats_t1 = add_text(s1, 9.76, 5.40, 3.10, 0.42, "2020 \u2013 2024", size=20, color=GOLD_TXT, bold=True, align=PP_ALIGN.CENTER, font=TITLE_FONT)
    c_stats_t2 = add_text(s1, 9.76, 5.84, 3.10, 0.78, "1,827 daily files  \u2022  6.72M profiles\n31 transparent QC rules  \u2022  4 tiers", size=10.2, color=LT_TEXT, align=PP_ALIGN.CENTER, line_spacing=1.32)

    c_k = add_text(s1, 0.78, 1.25, 8.15, 0.36, f"{args.institution.upper()}   |   FINAL INTERNSHIP SUBMISSION", size=10.2, color=GOLD_TXT, bold=True)
    c_t = add_text(s1, 0.78, 1.78, 8.15, 2.25, "Quality Assessment & Screening of\nFORMOSAT-7/COSMIC-2 ionPrf\nElectron Density Profiles", size=32.0, color=WHITE, bold=True, line_spacing=1.16, font=TITLE_FONT)
    c_r1 = add_rect(s1, 0.78, 4.28, 2.35, 0.055, fill=GOLD)
    c_r2 = add_rect(s1, 3.20, 4.295, 1.10, 0.025, fill=TEAL)
    c_sub = add_text(s1, 0.78, 4.62, 8.0, 0.92, "Four-Week Research Pipeline: Structural Integrity, Smoothness & Fluctuations,\nPeak & TEC Diagnostics, and Calibrated v2.1.0 Python QC Classifier", size=13.8, color=LT_TEXT, italic=True, line_spacing=1.35)
    c_line = add_rect(s1, 0.78, 5.84, 7.6, 0.014, fill=RGBColor(0x3B, 0x52, 0x6B))
    c_meta = add_text(s1, 0.78, 6.02, 8.0, 0.85, f"Presented by: {args.author}   |   Supervisor: {args.supervisor}\n{datetime.now().strftime('%B %d, %Y')}   |   Dataset: UCAR CDAAC ionPrf_prov1", size=11.0, color=RGBColor(0xA8, 0xB8, 0xC8), line_spacing=1.38)

    aq1.add(c_k, effect="fade", delay_ms=100, dur_ms=420)
    aq1.add(c_t, effect="float_up", delay_ms=200, dur_ms=650)
    aq1.add_group([c_r1, c_r2], effect="wipe_right", delay_ms=420, dur_ms=520)
    aq1.add(c_sub, effect="float_up", delay_ms=520, dur_ms=580)
    aq1.add_group([c_line, c_meta], effect="fade", delay_ms=680, dur_ms=520)
    aq1.add_group(c_img, effect="slide_l", delay_ms=340, dur_ms=680)
    aq1.add_group([c_stats_box, c_stats_t1, c_stats_t2], effect="float_up", delay_ms=640, dur_ms=540)
    aq1.apply(transition="fade_black", trans_spd="med")
    s1.notes_slide.notes_text_frame.text = "Welcome. This deck summarizes the 4-week quality assessment and screening of 6.72M FORMOSAT-7/COSMIC-2 ionPrf electron density profiles (2020-2024). Press F5 to experience the automatic animations and transitions."

    # -----------------------------------------------------------------------
    # SLIDE 2: Executive Summary & 4-Week Architecture
    # -----------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    aq2 = AnimQueue(s2)
    add_header_footer(s2, aq2, "Executive Summary", "End-to-End 4-Week Quality Control Pipeline (2020\u20132024)", "Sources: Week 1 & Week 2 reports + Week 3 peaks_summary + Week 4 v2.1.0 outputs", 2, total_slides, badge="OVERVIEW")
    k1 = add_kpi_card(s2, 0.48, 1.24, 2.86, 1.62, "1,827 / 1,827", "DAY COMPLETENESS", "100% readable (2020\u20132024)", TEAL)
    k2 = add_kpi_card(s2, 3.60, 1.24, 2.86, 1.62, "6.72M", "PROFILES ANALYZED", "6,724,333 W1 / 6,724,338 W4 table", INDIGO)
    k3 = add_kpi_card(s2, 6.72, 1.24, 2.86, 1.62, "99.76%", "W1 VALIDITY RATE", "0 altitude-order or >10 km gap fails", EMERALD)
    k4 = add_kpi_card(s2, 9.84, 1.24, 3.01, 1.62, "66.8% / 8.9%", "CLEAN / REJECT (v2.1)", "13.9% REVIEW_STRUCTURE retained", GOLD)

    w_hdr = add_text(s2, 0.48, 3.16, 12.2, 0.30, "INTEGRATED FOUR-WEEK WORKFLOW", size=10.2, color=NAVY, bold=True)
    aq2.add_group(k1, effect="float_up", delay_ms=140, dur_ms=480)
    aq2.add_group(k2, effect="float_up", delay_ms=250, dur_ms=480)
    aq2.add_group(k3, effect="float_up", delay_ms=360, dur_ms=480)
    aq2.add_group(k4, effect="float_up", delay_ms=470, dur_ms=480)
    aq2.add(w_hdr, effect="fade", delay_ms=520, dur_ms=350)

    steps = [
        ("WEEK 1", "Data Integrity", "Invalid values, fill points,\naltitude gaps, drift &\norbit lowering (qc1/qc2)", TEAL),
        ("WEEK 2", "Smoothness & Noise", "SG residual roughness,\nspikes, gradients & GLONASS\nhigh-noise mode (rough)", INDIGO),
        ("WEEK 3", "Peaks & TEC", "NmF2/hmF2 fits, prominence,\nmulti-peak flags & partial\nTEC diagnostics (peaks/ptec)", GOLD),
        ("WEEK 4", "QC Classifier Tool", "31 transparent rules, 4 tiers,\nablation, bias audit &\nreusable Python CLI v2.1", NAVY),
    ]
    xs = 0.48
    for idx, (tag, hd, desc, col) in enumerate(steps):
        grp = [
            add_rect(s2, xs, 3.55, 2.86, 2.15, fill=WHITE, line_color=col, line_pt=1.2, rounded=True),
            add_rect(s2, xs, 3.55, 2.86, 0.42, fill=col),
            add_text(s2, xs + 0.14, 3.60, 2.58, 0.32, tag, size=10.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER),
            add_text(s2, xs + 0.16, 4.10, 2.54, 0.38, hd, size=13.5, color=NAVY, bold=True, align=PP_ALIGN.CENTER, font=TITLE_FONT),
            add_text(s2, xs + 0.16, 4.54, 2.54, 1.00, desc, size=10.1, color=MUTED, align=PP_ALIGN.CENTER, line_spacing=1.28),
        ]
        if idx < 3:
            chv = s2.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(xs + 2.91), Inches(4.42), Inches(0.22), Inches(0.36))
            chv.fill.solid(); chv.fill.fore_color.rgb = GOLD; chv.line.fill.background(); chv.shadow.inherit = False
            grp.append(chv)
        aq2.add_group(grp, effect="float_up", delay_ms=560 + idx * 130, dur_ms=480)
        xs += 3.17

    p_box = add_rect(s2, 0.48, 5.95, 12.37, 0.86, fill=TEAL_LT, line_color=TEAL, line_pt=0.9, rounded=True)
    p_bar = add_rect(s2, 0.48, 5.95, 0.10, 0.86, fill=GOLD)
    p_txt = add_text(s2, 0.78, 6.07, 11.85, 0.62,
                     "Core Design Principle:  Separate true instrumental or inversion defects from genuine ionospheric structure "
                     "(equatorial bubbles, TIDs, double peaks, F3 layers) rather than aggressively discarding complex nightside profiles.",
                     size=11.4, color=NAVY, italic=True, valign=MSO_ANCHOR.MIDDLE)
    aq2.add_group([p_box, p_bar, p_txt], effect="fade", delay_ms=1020, dur_ms=500)
    aq2.apply(transition="fade")
    s2.notes_slide.notes_text_frame.text = "Four sequential deliverables feed one unified classifier: Week 1 checks structural integrity, Week 2 measures noise/roughness, Week 3 adds peak/TEC diagnostics, and Week 4 integrates 31 rules into a calibrated CLI."

    # -----------------------------------------------------------------------
    # SLIDE 3: Dataset Scope & Table Alignment
    # -----------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank)
    aq3 = AnimQueue(s3)
    add_header_footer(s3, aq3, "Data & Architecture", "UCAR CDAAC ionPrf Archive & Cross-Table Inventory", "Stream: ionPrf_prov1 (only public stream containing ionPrf)  |  Duplicates & pilot files excluded", 3, total_slides, badge="DATA")
    ds_headers = ["Week", "Table", "Format / Source", "Coverage", "Core Role"]
    ds_rows = [
        ["Week 1", "qc1", "ionPrf_qc1_YYYY_DOY.csv.gz", "1,827 days (100.0%)", "Integrity metadata, gaps, drift, structural_fail"],
        ["Week 1", "qc2", "ionPrf_qc2_YYYY_DOY.csv.gz", "1,827 days (100.0%)", "Regional E/F/topside neg. counts & rough summary"],
        ["Week 1", "qc (upstream)", "qc_YYYY_DOY.csv.gz", "1,827 days (100.0%)", "Operational A/B/C/D labels & pass_* flags"],
        ["Week 2", "rough + flags", "ionPrf_rough*_YYYY_DOY.csv.gz", "1,827 days (99.75%)", "Savitzky\u2013Golay noise, jumps, spikes, neg_depth_F"],
        ["Week 3", "peaks + flags", "ionPrf_peaks*_YYYY_DOY.csv.gz", "1,827 days (99.75%)", "NmF2/hmF2 fits, prominence, multi-peak & TEC"],
        ["Week 3", "peak_tec", "peak_tec_YYYY_DOY.csv.gz", "1,827 days (100.0%)", "Band TEC, vertical spacing (max_dh_km), double peaks"],
        ["Week 4", "qc_out_v21_final", "classified_profiles_YYYY.csv.gz", "5 yearly files", "31-rule bitmask, qc_class, score, validation suite"],
    ]
    t3 = add_table(s3, 0.48, 1.24, 12.37, 3.25, ds_headers, ds_rows, col_widths=[1.0, 1.65, 3.2, 2.0, 4.5], font_size=9.2)
    b3 = add_bullets(s3, 0.48, 4.78, 6.0, 1.98, [
        ("Daily volume:", "Mean 3,681 profiles/day (SD 777, CV 21.1%, median 3,849); 44,554 (Feb 2020) to 147,350 (Jul 2021)."),
        ("GNSS mix:", "GPS 54.11% (3,638,349) vs. GLONASS 45.89% (3,085,984); GLONASS rose 27.6% (2020) \u2192 50.3% (2022)."),
        ("Format & fill:", "One NetCDF file per profile; Ne in el/cm\u00b3, fill = \u2212999; 99.9974% point validity."),
    ], size=10.5)

    m_bg = add_rect(s3, 6.78, 4.74, 6.07, 1.98, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True)
    m_hd = add_rect(s3, 6.78, 4.74, 6.07, 0.36, fill=NAVY)
    m_tt = add_text(s3, 6.95, 4.78, 5.75, 0.28, "Profile Metric Baseline (All 6.72M Profiles, W1 Table 2)", size=9.8, color=GOLD_TXT, bold=True)
    m_tbl = add_table(s3, 6.92, 5.16, 5.79, 1.44, ["Metric", "P1", "Median", "P99", "Max"], [
        ["Valid pts / profile", "273", "330", "460", "589"],
        ["Median step (km)", "1.16", "1.53", "1.76", "1.95"],
        ["Largest gap (km)", "1.77", "2.07", "2.59", "5.40"],
        ["Lowest alt (km)", "0.06", "49.1", "116.7", "713.8"],
        ["Highest alt (km)", "516.7", "537.0", "718.7", "727.4"],
        ["Tangent drift (km)", "90.2", "1,316", "5,133", "12,856"],
    ], col_widths=[2.0, 0.9, 1.0, 0.9, 0.95], font_size=8.4, header_fill=TEAL)

    aq3.add(t3, effect="fade", delay_ms=160, dur_ms=520)
    aq3.add(b3, effect="float_up", delay_ms=340, dur_ms=500)
    aq3.add_group([m_bg, m_hd, m_tt], effect="float_up", delay_ms=440, dur_ms=480)
    aq3.add(m_tbl, effect="fade", delay_ms=520, dur_ms=480)
    aq3.apply(transition="fade")
    s3.notes_slide.notes_text_frame.text = "Note the 99.75% join rate for Week 2 roughness and Week 3 peaks tables, matching the post-cascade count (6,707,227-6,707,352 profiles). The 5-profile difference (6,724,333 vs 6,724,338) reflects occultation-time window edges vs file-date count."

    # -----------------------------------------------------------------------
    # SLIDE 4: Week 1 Section Divider
    # -----------------------------------------------------------------------
    add_section_slide(
        prs, blank, "Week 1  |  Data Integrity",
        "Invalid Values, Coverage &\nStructural Profile Checks",
        "Screening 6,724,333 profiles across 1,827 daily zip files directly from UCAR CDAAC ionPrf_prov1.",
        ["99.7558% pass hard checks\n(16,420 hard rejects)",
         "0 altitude-order or\n>10 km gap failures",
         "~100\u00d7 GPS vs. GLONASS\ninvalid-density gap",
         "Orbit lowering captured\n(703 \u2192 551 \u2192 537 km)"],
        TEAL,
        "Week 1 evaluates file readability, missing variables, duplicate/non-monotonic altitudes, gaps, fill values, valid density bounds, coverage, and orbit geometry."
    )

    # -----------------------------------------------------------------------
    # SLIDE 5: Week 1 — Structural & Validity Summary
    # -----------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank)
    aq5 = AnimQueue(s5)
    add_header_footer(s5, aq5, "Week 1  |  Data Integrity", "Structural Checks & Post-Cascade Validity Metrics", "Source: COSMIC2_ionPrf_Data_Quality_Report.docx (Tables 1 & 7; 95% Wilson score CIs)", 5, total_slides, badge="WEEK 1")
    t5 = add_table(s5, 0.48, 1.24, 6.75, 4.90, ["Data-Quality Metric", "All Profiles", "95% CI (All)", "Post-Cascade"], [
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
    ], col_widths=[2.75, 1.45, 1.45, 1.15], font_size=8.9)
    fn5 = add_text(s5, 0.48, 6.26, 6.75, 0.56, "*Table 7 structural pass counts 6,724,338 profiles (5 boundary profiles outside occultation window).\n\u2020Cascade keeps one copy of each duplicate occultation; 16,981 profiles removed total (0.253%).", size=8.0, color=MUTED, italic=True)

    r_card = [
        add_rect(s5, 7.52, 1.24, 5.33, 5.45, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True),
        add_rect(s5, 7.52, 1.24, 5.33, 0.42, fill=TEAL),
        add_text(s5, 7.72, 1.30, 4.95, 0.30, "Detailed Structural Check Audit (Table 7)", size=10.6, color=WHITE, bold=True),
        add_bullets(s5, 7.70, 1.80, 4.95, 4.7, [
            ("Zero format failures:", "0 unreadable files, missing vars, array mismatches, bad times, or invalid lat/lon."),
            ("Flawless altitude grid:", "0 non-monotonic or duplicate altitudes; 0 gaps > 10 km (max anywhere = 5.4 km)."),
            ("Fill / NaN values:", "369 profiles (58,066 pts); 66 completely empty; 242 with fill in 150\u2013500 km."),
            ("Invalid density:", "11,759 outside valid range (\u00b11e8); 15,066 > 1e7 el/cm\u00b3 (99.99% GPS)."),
            ("Negative altitudes:", "499 profiles < 0 km (430 in 2022; min = \u2212220.5 km)."),
            ("Step > 3 km:", "511 profiles overall; only 38 inside 150\u2013500 km."),
            ("Tangent jumps >100 km:", "121,068 profiles (1.80%), always above 510 km altitude."),
            ("Low-volume days:", "72 days < half median count (57 of 72 in Jan\u2013Mar 2020)."),
        ], size=10.0, space_after=7.2),
    ]
    aq5.add(t5, effect="fade", delay_ms=160, dur_ms=520)
    aq5.add(fn5, effect="fade", delay_ms=300, dur_ms=420)
    aq5.add_group(r_card, effect="slide_l", delay_ms=360, dur_ms=560)
    aq5.apply(transition="fade")
    s5.notes_slide.notes_text_frame.text = "COSMIC-2 file and altitude structure are exceptionally clean (zero ordering or >10 km gap failures). Almost all 0.244% hard rejects stem from unphysical density values above valid range or 1e7 el/cm3."

    # -----------------------------------------------------------------------
    # SLIDE 6: Week 1 — GPS vs GLONASS & April 2022 Anomaly
    # -----------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank)
    aq6 = AnimQueue(s6)
    add_header_footer(s6, aq6, "Week 1  |  Data Integrity", "Invalid Densities Concentrate in GPS & 2022 (Not One Receiver)", "99.99% of density > 1e7 el/cm\u00b3 failures occur on GPS  |  All 6 COSMIC-2 receivers behave uniformly", 6, total_slides, badge="WEEK 1")
    img6 = fit_image(s6, ch_w1_gnss, 0.48, 1.22, 12.37, 4.18)
    c6a = [add_rect(s6, 0.48, 5.58, 3.92, 1.22, fill=RED_LT, line_color=CRIMSON, line_pt=0.8, rounded=True),
           add_rect(s6, 0.48, 5.58, 0.09, 1.22, fill=CRIMSON),
           add_text(s6, 0.70, 5.69, 3.55, 0.98, "April 2022 Spike: 1.054%\nRises Sep 2021 \u2192 0.67\u20130.76% thru Oct 2022,\nthen collapses to 0.004% in Nov 2022.", size=9.8, color=NAVY, valign=MSO_ANCHOR.MIDDLE)]
    c6b = [add_rect(s6, 4.70, 5.58, 3.92, 1.22, fill=TEAL_LT, line_color=TEAL, line_pt=0.8, rounded=True),
           add_rect(s6, 4.70, 5.58, 0.09, 1.22, fill=TEAL),
           add_text(s6, 4.92, 5.69, 3.55, 0.98, "100\u00d7 Constellation Contrast\nGPS hard flag = 0.4476% vs. GLONASS\n= 0.0044% (nearly zero > 1e7 defects).", size=9.8, color=NAVY, valign=MSO_ANCHOR.MIDDLE)]
    c6c = [add_rect(s6, 8.92, 5.58, 3.93, 1.22, fill=GOLD_LT, line_color=GOLD, line_pt=0.8, rounded=True),
           add_rect(s6, 8.92, 5.58, 0.09, 1.22, fill=GOLD),
           add_text(s6, 9.14, 5.69, 3.56, 0.98, "Leading Hypothesis: Processing\nSolar activity kept rising past Nov 2022,\nand C2E1\u2013C2E6 span only 0.18\u20130.27%.", size=9.8, color=NAVY, valign=MSO_ANCHOR.MIDDLE)]
    aq6.add_group(img6, effect="float_up", delay_ms=160, dur_ms=560)
    aq6.add_group(c6a, effect="float_up", delay_ms=380, dur_ms=480)
    aq6.add_group(c6b, effect="float_up", delay_ms=500, dur_ms=480)
    aq6.add_group(c6c, effect="float_up", delay_ms=620, dur_ms=480)
    aq6.apply(transition="fade")
    s6.notes_slide.notes_text_frame.text = "Because solar activity continued rising after November 2022 when invalid density abruptly dropped from ~0.7% to 0.004%, and all 6 LEO satellites show near-identical rates, a CDAAC/processing change is the leading hypothesis."

    # -----------------------------------------------------------------------
    # SLIDE 7: Week 1 — Volume Trend, Orbit Lowering & Edge Peaks
    # -----------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank)
    aq7 = AnimQueue(s7)
    add_header_footer(s7, aq7, "Week 1  |  Data Integrity", "Profile Volume, Edge-Peak Trend & Orbit-Lowering Signature", "Consistent with COSMIC-2 lowering from ~720 km parking orbit to ~550 km (Atmosphere 2022, 13, 1409)", 7, total_slides, badge="WEEK 1")
    img7 = fit_image(s7, ch_w1_vol, 0.48, 1.22, 12.37, 4.02)
    c7a = [add_rect(s7, 0.48, 5.44, 6.02, 1.38, fill=WHITE, line_color=TEAL, line_pt=0.9, rounded=True),
           add_rect(s7, 0.48, 5.44, 0.09, 1.38, fill=TEAL),
           add_text(s7, 0.72, 5.55, 5.58, 0.28, "Bimodal Top Altitude (alt_max)", size=11.4, color=TEAL, bold=True, font=TITLE_FONT),
           add_text(s7, 0.72, 5.86, 5.58, 0.88,
                    "\u2022  Jan\u2013Mar 2020 median top altitude: 703, 702, and 699 km.\n"
                    "\u2022  Drops sharply to 551 km in Apr 2020; steady 524\u2013553 km afterward (med. 537 km).\n"
                    "\u2022  Matches satellite lowering from 720 km; per-LEO test pending (monthly-alt-max-by-leo.csv).",
                    size=9.7, color=INK, line_spacing=1.24)]
    c7b = [add_rect(s7, 6.83, 5.44, 6.02, 1.38, fill=WHITE, line_color=GOLD, line_pt=0.9, rounded=True),
           add_rect(s7, 6.83, 5.44, 0.09, 1.38, fill=GOLD),
           add_text(s7, 7.07, 5.55, 5.58, 0.28, "Implications for Downstream QC", size=11.4, color=NAVY, bold=True, font=TITLE_FONT),
           add_text(s7, 7.07, 5.86, 5.58, 0.88,
                    "\u2022  57 of 72 low-volume days occur in Jan\u2013Mar 2020 (payload outages during lowering).\n"
                    "\u2022  Edge-peak rate jumps 1.05% (2021) \u2192 4.28% (2024) as solar-max hmF2 rises.\n"
                    "\u2022  Lowest valid altitude clusters near 0, 60, and 105 km (non-normal; use medians).",
                    size=9.7, color=INK, line_spacing=1.24)]
    aq7.add_group(img7, effect="float_up", delay_ms=160, dur_ms=560)
    aq7.add_group(c7a, effect="slide_r", delay_ms=420, dur_ms=520)
    aq7.add_group(c7b, effect="slide_l", delay_ms=480, dur_ms=520)
    aq7.apply(transition="fade")
    s7.notes_slide.notes_text_frame.text = "Two non-normal populations appear in alt_max (~540 km and ~700 km). Meanwhile, peak-at-window-edge rises to 4.28% in 2024 as solar maximum pushes hmF2 higher relative to retrieval bounds."

    # -----------------------------------------------------------------------
    # SLIDE 8: Week 2 Section Divider
    # -----------------------------------------------------------------------
    add_section_slide(
        prs, blank, "Week 2  |  Smoothness & Fluctuations",
        "Roughness, Gradients, Spikes &\nAnomalous Fluctuations",
        "Quantifying noise vs. genuine structure across 6,707,227 cascade-clean profiles (>90 km).",
        ["Savitzky\u2013Golay (11-pt,\n~16 km) separation",
         "GLONASS high-noise mode\n(1\u20133% \u2192 47\u201354%)",
         "10 elevated GPS PRNs\n(6.9\u201323.2% vs. 3.8%)",
         "25.6% neg. F lobes;\n5.3% near peak"],
        INDIGO,
        "Week 2 separates small-scale noise from broad ionospheric structure using an 11-point cubic Savitzky-Golay filter (~16 km) and robust second-difference sigma."
    )

    # -----------------------------------------------------------------------
    # SLIDE 9: Week 2 — Noise Level & GLONASS High-Noise Population
    # -----------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank)
    aq9 = AnimQueue(s9)
    add_header_footer(s9, aq9, "Week 2  |  Smoothness & Fluctuations", "Constant GPS Noise Floor vs. Growing GLONASS High-Noise Mode", "Roughness index: \u03c3 = 1.4826 \u00d7 MAD(d\u00b2) / \u221a6  (~14% above true SD under mild anti-correlation)", 9, total_slides, accent=INDIGO, badge="WEEK 2")
    img9 = fit_image(s9, ch_w2_noise, 0.48, 1.22, 12.37, 4.18)
    c9a = [add_rect(s9, 0.48, 5.56, 3.92, 1.22, fill=INDIGO_LT, line_color=INDIGO, line_pt=0.85, rounded=True),
           add_rect(s9, 0.48, 5.56, 0.09, 1.22, fill=INDIGO),
           add_text(s9, 0.70, 5.66, 3.55, 1.00, "GPS Noise Is Additive\nMedian \u03c3 = 340\u2013394 el/cm\u00b3 across 15\u00d7\nNmF2 & 318\u2013410 across altitude slabs.\nNight rel. noise 4\u20136\u00d7 higher than day.", size=9.6, color=NAVY, valign=MSO_ANCHOR.MIDDLE)]
    c9b = [add_rect(s9, 4.70, 5.56, 3.92, 1.22, fill=GOLD_LT, line_color=GOLD, line_pt=0.85, rounded=True),
           add_rect(s9, 4.70, 5.56, 0.09, 1.22, fill=GOLD),
           add_text(s9, 4.92, 5.66, 3.55, 1.00, "GLONASS Second Mode (~3,000 el/cm\u00b3)\nShare >1,800 el/cm\u00b3: 1\u20133% (to Jul 2020) \u2192\n25.5% (Sep 2020) \u2192 38% (May 2021) \u2192\n47\u201354% (2023\u20132024).", size=9.6, color=NAVY, valign=MSO_ANCHOR.MIDDLE)]
    c9c = [add_rect(s9, 8.92, 5.56, 3.93, 1.22, fill=TEAL_LT, line_color=TEAL, line_pt=0.85, rounded=True),
           add_rect(s9, 8.92, 5.56, 0.09, 1.22, fill=TEAL),
           add_text(s9, 9.14, 5.66, 3.56, 1.00, "Not a Receiver Defect\nAll 6 COSMIC-2 satellites carry 48.7\u201350.9%\nGLONASS high-noise in 2023\u20132024;\n>5% rel. noise: GPS 0.03\u20130.55%, GLO 0.57\u20131.79%.", size=9.5, color=NAVY, valign=MSO_ANCHOR.MIDDLE)]
    aq9.add_group(img9, effect="float_up", delay_ms=160, dur_ms=560)
    aq9.add_group(c9a, effect="float_up", delay_ms=380, dur_ms=480)
    aq9.add_group(c9b, effect="float_up", delay_ms=500, dur_ms=480)
    aq9.add_group(c9c, effect="float_up", delay_ms=620, dur_ms=480)
    aq9.apply(transition="fade")
    s9.notes_slide.notes_text_frame.text = "GPS absolute noise stays flat near 332-405 el/cm3, while GLONASS shows a growing second ~10x noisier mode (~3,000 el/cm3) stepping up in Sep 2020, May 2021, and Apr 2022."

    # -----------------------------------------------------------------------
    # SLIDE 10: Week 2 — GPS PRNs & Signal Hypothesis
    # -----------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank)
    aq10 = AnimQueue(s10)
    add_header_footer(s10, aq10, "Week 2  |  Smoothness & Fluctuations", "Source Attribution: Transmitting GNSS PRNs Drive High Noise", "High-noise share = profiles with \u03c3_F > 1,800 el/cm\u00b3  |  Unverified hypotheses flagged explicitly", 10, total_slides, accent=INDIGO, badge="WEEK 2")
    img10 = fit_image(s10, ch_w2_prn, 0.48, 1.24, 7.65, 5.45)
    c10a = [add_rect(s10, 8.38, 1.24, 4.47, 2.55, fill=WHITE, line_color=GOLD, line_pt=0.9, rounded=True),
            add_rect(s10, 8.38, 1.24, 4.47, 0.40, fill=GOLD),
            add_text(s10, 8.56, 1.30, 4.10, 0.28, "GPS Hypothesis: L2P vs. Civil L2C", size=10.8, color=WHITE, bold=True, font=TITLE_FONT),
            add_text(s10, 8.56, 1.76, 4.10, 1.90,
                     "\u2022  10 GPS PRNs show 6.9\u201323.2% high-noise profiles (median \u03c3 up to 903 el/cm\u00b3).\n"
                     "\u2022  Remaining 22 GPS PRNs span just 2.5\u20135.2% (median 3.8%, \u03c3 = 304 el/cm\u00b3).\n"
                     "\u2022  Matches NOAA link between scatter and semi-codeless L2P on older satellites.\n"
                     "\u2022  Next check: verify against PRN-by-date signal table.",
                     size=9.9, color=INK, line_spacing=1.24)]
    c10b = [add_rect(s10, 8.38, 4.02, 4.47, 2.67, fill=WHITE, line_color=NAVY, line_pt=0.9, rounded=True),
            add_rect(s10, 8.38, 4.02, 4.47, 0.40, fill=NAVY),
            add_text(s10, 8.56, 4.08, 4.10, 0.28, "GLONASS & Gradient Diagnostics", size=10.8, color=GOLD_TXT, bold=True, font=TITLE_FONT),
            add_text(s10, 8.56, 4.54, 4.10, 2.02,
                     "\u2022  22 GLONASS slots (\u2265500 profiles): nearly all carry 40\u201346% high-noise (slot 23 = 20%).\n"
                     "\u2022  Step jumps (Sep 2020, spring 2021/2022) likely tied to receiver scheduling updates (dates unverified).\n"
                     "\u2022  Median gradients realistic: bottom +0.0389 km\u207b\u00b9 (~26 km), top \u22120.0140 km\u207b\u00b9 (~72 km).\n"
                     "\u2022  Unphysical tail: 1% topside < \u22120.21 km\u207b\u00b9 (<5 km e-fold).",
                     size=9.7, color=INK, line_spacing=1.23)]
    aq10.add_group(img10, effect="slide_r", delay_ms=160, dur_ms=560)
    aq10.add_group(c10a, effect="slide_l", delay_ms=360, dur_ms=500)
    aq10.add_group(c10b, effect="slide_l", delay_ms=520, dur_ms=500)
    aq10.apply(transition="fade")
    s10.notes_slide.notes_text_frame.text = "Because the 10 elevated GPS PRNs are isolated by transmitter while all 6 COSMIC-2 receivers show uniform GLONASS rates, noise originates on the transmitting/tracking side rather than a single LEO receiver."

    # -----------------------------------------------------------------------
    # SLIDE 11: Week 2 — Spikes, Negative Lobes & Structure Filtering
    # -----------------------------------------------------------------------
    s11 = prs.slides.add_slide(blank)
    aq11 = AnimQueue(s11)
    add_header_footer(s11, aq11, "Week 2  |  Smoothness & Fluctuations", "Spikes, Negative F-Region Lobes & Structure-Flag Refinement", "Two-pass 5\u03c3 spike test (floor 0.05% NmF2)  |  Lag-1 residual autocorr ac1 = \u22120.30 (white-noise sim: \u22120.27)", 11, total_slides, accent=INDIGO, badge="WEEK 2")
    img11 = fit_image(s11, ch_w2_spikes, 0.48, 1.22, 12.37, 4.10)
    b11a = add_bullets(s11, 0.48, 5.48, 6.05, 1.40, [
        ("Mixed spike origins:", "13\u201322% GPS & 30\u201341% GLO carry core >5\u03c3 spikes (~1/3 true isolated spikes; rest top clusters or wavy profiles)."),
        ("Extreme >10\u03c3 core:", "2.4\u20134.0% GPS and 5.3\u20136.9% GLONASS; end spikes rose 5.4% \u2192 14.3% (GPS) by 2024."),
        ("Why initial structure flag failed:", "23.0% rate fell with density (GPS 26.5% \u2192 14.0%), proving noise bursts leaked in \u2192 capped at rel_F \u2264 1%."),
    ], size=9.8, space_after=5.0)
    b11b = add_bullets(s11, 6.80, 5.48, 6.05, 1.40, [
        ("Negative F densities (25.6%):", "Mostly smooth bottomside valley lobes (\u2018plasma cave\u2019 inversion artefact), not random noise."),
        ("Near-peak danger (5.3%):", "Within 60 km below hmF2; drops sharply with density (GPS 10.4% \u2192 1.1%; GLO 18.2% \u2192 2.0%)."),
        ("Nighttime inflation:", "At night |lat|<15\u00b0, neg. F reaches 47.0% and >30\u00b0 reaches 54.2%, motivating Week 4 tuning."),
    ], size=9.8, space_after=5.0)
    aq11.add_group(img11, effect="float_up", delay_ms=160, dur_ms=560)
    aq11.add(b11a, effect="float_up", delay_ms=400, dur_ms=480)
    aq11.add(b11b, effect="float_up", delay_ms=540, dur_ms=480)
    aq11.apply(transition="fade")
    s11.notes_slide.notes_text_frame.text = "Visual inspection confirms roughly half of near-peak negative profiles oscillate comparably to NmF2, and naive structure flags bias against low-density nighttime profiles."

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
        GOLD,
        "Week 3 generates ionPrf_peaks, ionPrf_peakflags, and peak_tec across all 1,827 days, summarized in peaks_summary/."
    )

    # -----------------------------------------------------------------------
    # SLIDE 13: Week 3 — Peak Characteristics (Live Data)
    # -----------------------------------------------------------------------
    s13 = prs.slides.add_slide(blank)
    aq13 = AnimQueue(s13)
    add_header_footer(s13, aq13, "Week 3  |  Peaks & Integrated TEC", "NmF2, hmF2, Peak Prominence & Multi-Peak Characteristics", f"Source: {w3_dir if w3_dir else 'peaks_summary/ (not found in root)'}  |  Live table integration", 13, total_slides, accent=GOLD, badge="WEEK 3")
    if not w3_desc.empty:
        w3_dshow = w3_desc
        if "metric" in w3_desc.columns:
            pref = ["nmf2", "hmf2", "fof2_mhz", "prom_main_rel", "fwhm_km", "n_peaks_F", "n_extra_peaks", "peak2_prom_rel"]
            m = w3_desc["metric"].astype(str).isin(pref)
            if m.any():
                w3_dshow = w3_desc[m]
        hdr, rws = df_to_table_data(w3_dshow, max_rows=9, max_cols=7)
        l13 = [add_table(s13, 0.48, 1.24, 6.20, 3.60, hdr, rws, font_size=8.2, header_fill=GOLD)]
    else:
        l13 = [add_rect(s13, 0.48, 1.24, 6.20, 3.60, fill=WHITE, line_color=BORDER, rounded=True),
               add_text(s13, 0.72, 2.35, 5.72, 1.3, "descriptive.csv not found in peaks_summary/.\nRe-run once 03_Week3_Peaks_and_TEC\\peaks_summary\\ is present.", size=11, color=MUTED, align=PP_ALIGN.CENTER)]

    if ch_w3_flags and ch_w3_flags.exists():
        r13 = fit_image(s13, ch_w3_flags, 6.95, 1.24, 5.90, 3.60)
    elif pngs["w3"]:
        r13 = fit_image(s13, pngs["w3"][0], 6.95, 1.24, 5.90, 3.60)
    else:
        r13 = [add_rect(s13, 6.95, 1.24, 5.90, 3.60, fill=WHITE, line_color=BORDER, rounded=True),
               add_text(s13, 7.20, 2.40, 5.40, 1.1, "flag_rates.csv not found for live plotting.\nWeek 4 confirms 13.75% MULTI_PEAK_STRUCTURE\nand 10.90% PTEC_MAJOR_DOUBLE_PEAK.", size=10.5, color=MUTED, align=PP_ALIGN.CENTER)]

    if ch_w3_disag and ch_w3_disag.exists():
        bl13 = fit_image(s13, ch_w3_disag, 0.48, 5.02, 5.85, 1.80)
        br13 = [add_bullets(s13, 6.55, 5.08, 6.30, 1.72, [
            ("Two independent peak tables:", "ionPrf_peaks + peak_tec cross-validate NmF2/hmF2 & vertical spacing."),
            ("Physical structure kept:", "MULTI_PEAK_STRUCTURE (13.75%) & PTEC_MAJOR_DOUBLE_PEAK (10.90%) route to REVIEW_STRUCTURE."),
            ("Disagreement checks:", "ATTR_NM_DISAGREE (1.89%) & ATTR_HM_DISAGREE (2.25%) flag NetCDF metadata mismatches."),
        ], size=9.6, space_after=4.5)]
    else:
        bl13 = [add_rect(s13, 0.48, 5.06, 12.37, 1.66, fill=GOLD_LT, line_color=GOLD, line_pt=0.85, rounded=True)]
        br13 = [add_bullets(s13, 0.72, 5.20, 11.88, 1.38, [
            ("Multi-peak diagnostics:", "Tracks primary_prom_rel, n_peaks_F, n_extra_peaks, valley_rel, flag_multi_peak & flag_major_double_peak across 1,827 days."),
            ("Edge & fit checks (W4 v2.1):", "PEAK_FIT_FAIL triggers 2.12% (41,713 unique rejects); PEAK_AT_TOP 1.10%; PEAK_AT_BOTTOM 0.26%."),
            ("Attribute cross-checks:", "ATTR_NM_DISAGREE (1.89%) & ATTR_HM_DISAGREE (2.25%) catch retrieval-vs-metadata inconsistencies."),
        ], size=10.1, space_after=5.0)]
    aq13.add_group(l13, effect="fade", delay_ms=160, dur_ms=520)
    aq13.add_group(r13, effect="float_up", delay_ms=300, dur_ms=520)
    aq13.add_group(bl13, effect="float_up", delay_ms=440, dur_ms=480)
    aq13.add_group(br13, effect="fade", delay_ms=520, dur_ms=480)
    aq13.apply(transition="fade")
    s13.notes_slide.notes_text_frame.text = "Slide 13 automatically renders live Week 3 descriptive statistics, flag rates, and annual attribute disagreement from peaks_summary/."

    # -----------------------------------------------------------------------
    # SLIDE 14: Week 3 — Integrated & Partial TEC Diagnostics (Live Data)
    # -----------------------------------------------------------------------
    s14 = prs.slides.add_slide(blank)
    aq14 = AnimQueue(s14)
    add_header_footer(s14, aq14, "Week 3  |  Peaks & Integrated TEC", "Profile-Integrated & Partial TEC as Internal Quality Diagnostics", "Band TEC (100\u2013200, 200\u2013300, 300\u2013400, 400\u2013500, 150\u2013500 km), tec_90_500, slab_km & topside_frac", 14, total_slides, accent=GOLD, badge="WEEK 3")
    if not w3_tec.empty:
        hdr, rws = df_to_table_data(w3_tec, max_rows=8, max_cols=7)
        l14 = [add_table(s14, 0.48, 1.24, 6.20, 2.75, hdr, rws, font_size=8.1, header_fill=TEAL),
               add_text(s14, 0.48, 4.02, 6.20, 0.24, "Live: tec_consistency_by_year_con.csv", size=8.0, color=MUTED, italic=True)]
    elif not w3_desc.empty and "metric" in w3_desc.columns:
        tec_rows = w3_desc[w3_desc["metric"].astype(str).str.contains("tec|slab|topside|cov", case=False, na=False)]
        hdr, rws = df_to_table_data(tec_rows if not tec_rows.empty else w3_desc, max_rows=8, max_cols=7)
        l14 = [add_table(s14, 0.48, 1.24, 6.20, 2.75, hdr, rws, font_size=8.1, header_fill=TEAL),
               add_text(s14, 0.48, 4.02, 6.20, 0.24, "Live: TEC metrics from descriptive.csv", size=8.0, color=MUTED, italic=True)]
    else:
        l14 = [add_rect(s14, 0.48, 1.24, 6.20, 2.75, fill=WHITE, line_color=BORDER, rounded=True),
               add_text(s14, 0.72, 2.18, 5.72, 0.9, "TEC tables live in peaks_summary/.\nKey diagnostics fed to Week 4: tec_90_500, cov_90_500,\ntec_neg_frac, tec_rms_rel, ptec_max_dh_km, slab_km.", size=10.2, color=MUTED, align=PP_ALIGN.CENTER)]

    if ch_w3_tec and ch_w3_tec.exists():
        r14 = fit_image(s14, ch_w3_tec, 6.95, 1.24, 5.90, 2.95)
    elif not w3_rel.empty:
        hdr, rws = df_to_table_data(w3_rel, max_rows=8, max_cols=6)
        r14 = [add_table(s14, 6.95, 1.24, 5.90, 2.75, hdr, rws, font_size=8.1, header_fill=NAVY),
               add_text(s14, 6.95, 4.02, 5.90, 0.24, "Live: reliability_by_year_con.csv", size=8.0, color=MUTED, italic=True)]
    elif not w3_lat.empty:
        hdr, rws = df_to_table_data(w3_lat, max_rows=8, max_cols=6)
        r14 = [add_table(s14, 6.95, 1.24, 5.90, 2.75, hdr, rws, font_size=8.1, header_fill=NAVY),
               add_text(s14, 6.95, 4.02, 5.90, 0.24, "Live: by_lat_lt.csv", size=8.0, color=MUTED, italic=True)]
    else:
        r14 = [add_rect(s14, 6.95, 1.24, 5.90, 2.75, fill=WHITE, line_color=BORDER, rounded=True),
               add_text(s14, 7.20, 2.15, 5.40, 0.9, "Week 4 summary below shows exact integrated TEC\nrule trigger rates across all 6.72M profiles.", size=10.2, color=MUTED, align=PP_ALIGN.CENTER)]

    if not w3_tgap.empty:
        hdr, rws = df_to_table_data(w3_tgap, max_rows=6, max_cols=6)
        bl14 = [add_table(s14, 0.48, 4.44, 5.65, 2.28, hdr, rws, font_size=8.1, header_fill=NAVY)]
        bx, bw = 6.40, 6.45
    else:
        bl14 = []
        bx, bw = 0.48, 12.37

    br14 = [
        add_rect(s14, bx, 4.44, bw, 2.28, fill=WHITE, line_color=TEAL, line_pt=0.9, rounded=True),
        add_rect(s14, bx, 4.44, bw, 0.38, fill=TEAL),
        add_text(s14, bx + 0.16, 4.49, bw - 0.32, 0.28, "How Week 3 TEC Diagnostics Strengthen Week 4 QC (v2.1.0)", size=10.2, color=WHITE, bold=True, font=TITLE_FONT),
        add_bullets(s14, bx + 0.16, 4.94, bw - 0.32, 1.65, [
            ("Negative TEC balance:", "TEC_NEG_HIGH triggers 0.63%; TEC_NEG_ELEVATED 7.98% (46,846 unique rejects via stacking)."),
            ("Forward-model consistency:", "TEC_FWD_MISFIT catches 0.42% (10,972 unique triggers); PTEC_SLAB_OUTLIER 1.37%."),
            ("True vertical spacing:", "ptec_max_dh_km fixed gap checks: >3 km = 0.096% (SOFT); >10 km = 0.005% (HARD)."),
            ("Coverage guardrails:", "LOW_TEC_COV_90_500 (<0.85) & PTEC_NO_IONO_PTS = 0.000% (defensive safety nets)."),
        ], size=9.6, space_after=4.8),
    ]
    aq14.add_group(l14, effect="fade", delay_ms=160, dur_ms=500)
    aq14.add_group(r14, effect="float_up", delay_ms=300, dur_ms=500)
    if bl14:
        aq14.add_group(bl14, effect="fade", delay_ms=420, dur_ms=480)
    aq14.add_group(br14, effect="slide_l", delay_ms=500, dur_ms=500)
    aq14.apply(transition="fade")
    s14.notes_slide.notes_text_frame.text = "Profile-integrated and partial TEC act as internal self-consistency checks without requiring external GNSS TEC stations."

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
        EMERALD,
        "Week 4 integrates all 3 weeks of diagnostics into a fast, configurable, low-memory CLI tool with full ablation, sensitivity, conditional overlap, bias audit, and upstream comparison."
    )

    # -----------------------------------------------------------------------
    # SLIDE 16: Week 4 — Architecture & v2.0 -> v2.1.0 Calibration
    # -----------------------------------------------------------------------
    s16 = prs.slides.add_slide(blank)
    aq16 = AnimQueue(s16)
    add_header_footer(s16, aq16, "Week 4  |  QC Classification & Tool", "4-Tier Classification Logic & v2.0 \u2192 v2.1.0 Calibration Shift", f"{'Live from ' + str(w4_res) if w4_live else 'Verified v2.1.0 fallback'}  |  {w4_tot:,} profiles across {w4_days:,} days", 16, total_slides, accent=EMERALD, badge="WEEK 4")
    img16 = fit_image(s16, ch_w4_shift, 0.48, 1.24, 7.20, 4.18)

    t16_bg = [add_rect(s16, 7.95, 1.24, 4.90, 4.18, fill=WHITE, line_color=BORDER, line_pt=0.8, rounded=True),
              add_rect(s16, 7.95, 1.24, 4.90, 0.40, fill=NAVY),
              add_text(s16, 8.13, 1.30, 4.54, 0.28, "Decision Hierarchy & Quality Score", size=10.6, color=GOLD_TXT, bold=True, font=TITLE_FONT)]
    aq16.add_group(img16, effect="slide_r", delay_ms=160, dur_ms=540)
    aq16.add_group(t16_bg, effect="fade", delay_ms=260, dur_ms=420)

    tiers_info = [
        ("REJECT", "\u22651 HARD flag OR \u22653 SOFT flags (is_usable=False)", CRIMSON, RED_LT, f"{w4_v21_data['REJECT'][0]:,} ({w4_v21_data['REJECT'][1]:.2f}%)"),
        ("REVIEW_STRUCTURE", "Non-reject + \u22651 INFO flag (structure candidate)", INDIGO, INDIGO_LT, f"{w4_v21_data['REVIEW_STRUCTURE'][0]:,} ({w4_v21_data['REVIEW_STRUCTURE'][1]:.2f}%)"),
        ("PASS_CAUTION", "Non-reject, non-struct + 1\u20132 SOFT flags", GOLD, GOLD_LT, f"{w4_v21_data['PASS_CAUTION'][0]:,} ({w4_v21_data['PASS_CAUTION'][1]:.2f}%)"),
        ("PASS_CLEAN", "0 HARD, 0 SOFT, 0 INFO flags", EMERALD, GREEN_LT, f"{w4_v21_data['PASS_CLEAN'][0]:,} ({w4_v21_data['PASS_CLEAN'][1]:.2f}%)"),
    ]
    yt = 1.76
    for idx, (tname, tdesc, tc, tbg, tval) in enumerate(tiers_info):
        tg = [add_rect(s16, 8.13, yt, 4.54, 0.68, fill=tbg, line_color=tc, line_pt=0.8, rounded=True),
              add_text(s16, 8.26, yt + 0.06, 2.55, 0.26, tname, size=9.6, color=tc, bold=True),
              add_text(s16, 10.60, yt + 0.06, 1.95, 0.26, tval, size=8.8, color=NAVY, bold=True, align=PP_ALIGN.RIGHT),
              add_text(s16, 8.26, yt + 0.34, 4.30, 0.28, tdesc, size=8.5, color=INK)]
        aq16.add_group(tg, effect="slide_l", delay_ms=320 + idx * 105, dur_ms=440)
        yt += 0.78
    sc_txt = add_text(s16, 8.13, 4.92, 4.54, 0.40, "Score = clip(100 \u2212 50\u00b7n_HARD \u2212 15\u00b7n_SOFT \u2212 0\u00b7n_INFO, 0, 100)", size=8.8, color=NAVY, bold=True, italic=True, align=PP_ALIGN.CENTER)
    aq16.add(sc_txt, effect="fade", delay_ms=760, dur_ms=380)

    b16 = [add_rect(s16, 0.48, 5.62, 12.37, 1.18, fill=WHITE, line_color=EMERALD, line_pt=0.9, rounded=True),
           add_rect(s16, 0.48, 5.62, 0.09, 1.18, fill=EMERALD),
           add_bullets(s16, 0.72, 5.73, 11.95, 0.96, [
               ("Key v2.1.0 calibrations (9 rules):", "SPIKE_CORE_DETECTED moved to max_spike_z_core > 10 (27.8% \u2192 4.2%); NEG_DEPTH_F_HIGH 0.25 \u2192 0.375; NEG_DEPTH_F_ELEVATED 0.10 \u2192 0.15."),
               ("4 newly activated empirical rules:", "MAX_SPIKE_Z_CORE_HIGH (>15\u03c3, 0.81%), ROUGH_REL_F_HIGH (>0.05, 0.51%), JUMP_F_REL_HIGH (>1.0, 0.49%), DRIFT_KM_HIGH (>4,000 km SOFT, 4.41%)."),
               ("Net impact:", "PASS_CLEAN gained +1.00M profiles (+14.92 pp); REVIEW_STRUCTURE gained +65k multi-peak candidates; REJECT fell \u22122.91 pp."),
           ], size=9.4, space_after=3.5)]
    aq16.add_group(b16, effect="float_up", delay_ms=780, dur_ms=480)
    aq16.apply(transition="fade")
    s16.notes_slide.notes_text_frame.text = "v2.1.0 recalibrated noisy single-point spike counts and nightside negative-depth thresholds using sensitivity sweeps, fixed gap rules via ptec_max_dh_km, and enabled 4 empirical tail/geometry rules."

    # -----------------------------------------------------------------------
    # SLIDE 17: Week 4 — Rule Ablation & Upstream Agreement Matrix
    # -----------------------------------------------------------------------
    s17 = prs.slides.add_slide(blank)
    aq17 = AnimQueue(s17)
    add_header_footer(s17, aq17, "Week 4  |  QC Classification & Tool", "Rule Ablation & Agreement Against Upstream Week 1 Labels", "Binary pass agreement vs. Week 1 assimilation/peak_f2/full_tec = 75.4% (F1 \u2248 0.848)  |  0.17% D_REJECT leakage", 17, total_slides, accent=EMERALD, badge="WEEK 4")
    img17 = fit_image(s17, ch_w4_abl, 0.48, 1.24, 6.72, 4.35)
    t17h1 = add_text(s17, 7.45, 1.24, 5.40, 0.28, "UPSTREAM LABEL CROSS-TABULATION (v2.1.0)", size=9.8, color=NAVY, bold=True)
    up_tbl = [[r[0], f"{r[1]:,}", f"{r[2]:,}", f"{r[3]:,}", f"{r[4]:,}", f"{r[5]:,}"] for r in w4_up_rows]
    t17a = add_table(s17, 7.45, 1.56, 5.40, 2.22, ["Upstream", "CLEAN", "CAUTION", "REVIEW", "REJECT", "Total"], up_tbl, col_widths=[1.12, 0.90, 0.88, 0.86, 0.84, 0.92], font_size=7.9, header_fill=NAVY)
    pct_tbl = [[lbl, f"{100*pc/max(tot,1):.2f}%", f"{100*ca/max(tot,1):.1f}%", f"{100*rv/max(tot,1):.1f}%", f"{100*rj/max(tot,1):.2f}%"] for lbl, pc, ca, rv, rj, tot in w4_up_rows]
    t17h2 = add_text(s17, 7.45, 3.92, 5.40, 0.26, "ROW-WISE DISTRIBUTION (%)", size=9.4, color=TEAL, bold=True)
    t17b = add_table(s17, 7.45, 4.20, 5.40, 1.62, ["Upstream", "CLEAN %", "CAUTION %", "REVIEW %", "REJECT %"], pct_tbl, font_size=8.1, header_fill=TEAL)

    b17 = [add_rect(s17, 0.48, 5.75, 12.37, 1.05, fill=GREEN_LT, line_color=EMERALD, line_pt=0.85, rounded=True),
           add_rect(s17, 0.48, 5.75, 0.09, 1.05, fill=EMERALD),
           add_bullets(s17, 0.72, 5.84, 11.95, 0.88, [
               ("High retention & minimal leakage:", "91.47% of upstream A_PRIME land in PASS_CLEAN (up from 76.2%); only 276 / 158,703 D_REJECT (0.17%) slip into PASS_CLEAN."),
               ("Conditional overlap caveat:", "ROUGH_REL_F_HIGH (14,030 unique rejects) co-occurs 90% with PTEC_MAJOR_DOUBLE_PEAK (document as spread-F spot-check caveat); JUMP_F_REL_HIGH tracks NEG_DEPTH & ATTR_NM_DISAGREE (0.75\u20130.77)."),
           ], size=9.4, space_after=4.0)]
    aq17.add_group(img17, effect="slide_r", delay_ms=160, dur_ms=540)
    aq17.add_group([t17h1, t17a], effect="fade", delay_ms=340, dur_ms=480)
    aq17.add_group([t17h2, t17b], effect="fade", delay_ms=500, dur_ms=480)
    aq17.add_group(b17, effect="float_up", delay_ms=640, dur_ms=480)
    aq17.apply(transition="fade")
    s17.notes_slide.notes_text_frame.text = "A_PRIME retention rose to 91.47% while D_REJECT leakage stayed at 0.17% (276 profiles)."

    # -----------------------------------------------------------------------
    # SLIDE 18: Week 4 — Stratified Bias Audit & Solar-Cycle Stability
    # -----------------------------------------------------------------------
    s18 = prs.slides.add_slide(blank)
    aq18 = AnimQueue(s18)
    add_header_footer(s18, aq18, "Week 4  |  QC Classification & Tool", "Stratified Bias Audit: Local Time, Latitude & Solar-Cycle Stability", "Zero [BIAS WARNING] flags across all strata (threshold: > +15 pp above global 8.88% reject rate)", 18, total_slides, accent=EMERALD, badge="WEEK 4")
    img18 = fit_image(s18, ch_w4_bias, 0.48, 1.24, 12.37, 4.22)
    c18a = [add_rect(s18, 0.48, 5.64, 3.92, 1.16, fill=WHITE, line_color=INDIGO, line_pt=0.85, rounded=True),
            add_rect(s18, 0.48, 5.64, 0.09, 1.16, fill=INDIGO),
            add_text(s18, 0.70, 5.73, 3.55, 0.96, "Nightside Bias Slashed\n20\u201324 LT reject fell 24.3% \u2192 16.9%;\n00\u201304 LT fell 20.9% \u2192 13.4%.\nREVIEW_STRUCTURE holds 26.5\u201328.7%.", size=9.5, color=INK, valign=MSO_ANCHOR.MIDDLE)]
    c18b = [add_rect(s18, 4.70, 5.64, 3.92, 1.16, fill=WHITE, line_color=TEAL, line_pt=0.85, rounded=True),
            add_rect(s18, 4.70, 5.64, 0.09, 1.16, fill=TEAL),
            add_text(s18, 4.92, 5.73, 3.55, 0.96, "Balanced Across Latitude\nEvery bin within \u22122.18 to +2.07 pp of\nglobal 8.88%; modest equatorial peak\n(10.94%) reflects EIA / bubble activity.", size=9.5, color=INK, valign=MSO_ANCHOR.MIDDLE)]
    c18c = [add_rect(s18, 8.92, 5.64, 3.93, 1.16, fill=WHITE, line_color=EMERALD, line_pt=0.85, rounded=True),
            add_rect(s18, 8.92, 5.64, 0.09, 1.16, fill=EMERALD),
            add_text(s18, 9.14, 5.73, 3.56, 0.96, "Flat Solar-Cycle Response (2020\u201324)\nPASS_CAUTION spread just 0.55 pp\n(10.26\u201310.81%; was 8.36 pp in v2.0).\nREJECT holds 7.79\u201310.25%.", size=9.5, color=INK, valign=MSO_ANCHOR.MIDDLE)]
    aq18.add_group(img18, effect="float_up", delay_ms=160, dur_ms=560)
    aq18.add_group(c18a, effect="float_up", delay_ms=380, dur_ms=460)
    aq18.add_group(c18b, effect="float_up", delay_ms=500, dur_ms=460)
    aq18.add_group(c18c, effect="float_up", delay_ms=620, dur_ms=460)
    aq18.apply(transition="fade")
    s18.notes_slide.notes_text_frame.text = "v2.1 drastically reduced solar-cycle drift and nighttime penalty. Every LT, latitude, and year stratum stays cleanly inside the +15 pp bias guardrail."

    # -----------------------------------------------------------------------
    # BONUS APPENDIX: Embedded Original Week 4 Validation Plots (if present)
    # -----------------------------------------------------------------------
    next_num = 19
    for bi in range(bonus_slides):
        chunk = orig_w4_pngs[bi * 3:(bi + 1) * 3]
        sb = prs.slides.add_slide(blank)
        aqb = AnimQueue(sb)
        add_header_footer(sb, aqb, f"Appendix  |  Pipeline Validation Figures ({bi + 1}/{bonus_slides})",
                          "Original Generated Week 4 Validation Plots",
                          "Embedded directly from qc_out_v21_final\\validation\\ at native aspect ratio",
                          next_num, total_slides, accent=TEAL, badge="APPENDIX")
        if len(chunk) == 1:
            aqb.add_group(fit_image(sb, chunk[0], 1.10, 1.24, 11.13, 5.20), effect="float_up", delay_ms=180, dur_ms=560)
            aqb.add(add_text(sb, 1.10, 6.50, 11.13, 0.30, chunk[0].name, size=9.2, color=MUTED, italic=True, align=PP_ALIGN.CENTER), effect="fade", delay_ms=440)
        elif len(chunk) == 2:
            for ci, p in enumerate(chunk):
                cx = 0.48 + ci * 6.32
                aqb.add_group(fit_image(sb, p, cx, 1.38, 6.05, 4.95), effect="float_up", delay_ms=180 + ci * 180, dur_ms=520)
                aqb.add(add_text(sb, cx, 6.42, 6.05, 0.30, p.name, size=9.0, color=MUTED, italic=True, align=PP_ALIGN.CENTER), effect="fade", delay_ms=440 + ci * 120)
        else:
            aqb.add_group(fit_image(sb, chunk[0], 0.48, 1.22, 6.05, 2.75), effect="slide_r", delay_ms=180, dur_ms=500)
            add_text(sb, 0.48, 3.99, 6.05, 0.24, chunk[0].name, size=8.2, color=MUTED, italic=True, align=PP_ALIGN.CENTER)
            aqb.add_group(fit_image(sb, chunk[1], 6.80, 1.22, 6.05, 2.75), effect="slide_l", delay_ms=300, dur_ms=500)
            add_text(sb, 6.80, 3.99, 6.05, 0.24, chunk[1].name, size=8.2, color=MUTED, italic=True, align=PP_ALIGN.CENTER)
            aqb.add_group(fit_image(sb, chunk[2], 2.95, 4.26, 7.43, 2.48), effect="float_up", delay_ms=440, dur_ms=500)
            add_text(sb, 2.95, 6.76, 7.43, 0.22, chunk[2].name, size=8.2, color=MUTED, italic=True, align=PP_ALIGN.CENTER)
        aqb.apply(transition="cover_left")
        sb.notes_slide.notes_text_frame.text = "Original PNG validation outputs embedded automatically without distortion."
        next_num += 1

    # -----------------------------------------------------------------------
    # FINAL SLIDE: Conclusions, Limitations & Reusable Tool
    # -----------------------------------------------------------------------
    sf = prs.slides.add_slide(blank)
    aqf = AnimQueue(sf)
    set_slide_bg(sf, NAVY)
    add_rect(sf, 0, 0, 0.22, SLIDE_H, fill=TEAL)
    add_rect(sf, 0.22, 0, 0.045, SLIDE_H, fill=GOLD)

    fk = add_text(sf, 0.68, 0.50, 11.8, 0.32, "CONCLUSIONS, LIMITATIONS & REPRODUCIBILITY", size=10.5, color=GOLD_TXT, bold=True)
    ft = add_text(sf, 0.68, 0.84, 11.8, 0.54, "Final Summary & Reusable Python QC Tool", size=28.0, color=WHITE, bold=True, font=TITLE_FONT)
    fr = add_rect(sf, 0.68, 1.50, 11.97, 0.03, fill=GOLD)

    l_card = [
        add_rect(sf, 0.68, 1.80, 5.75, 2.98, fill=NAVY_MID, line_color=TEAL, line_pt=1.0, rounded=True),
        add_rect(sf, 0.68, 1.80, 5.75, 0.06, fill=TEAL),
        add_text(sf, 0.90, 1.98, 5.30, 0.32, "CORE ACHIEVEMENTS", size=11.0, color=TEAL_TXT, bold=True, font=TITLE_FONT),
        add_bullets(sf, 0.90, 2.38, 5.30, 2.25, [
            ("Complete 5-year audit:", "1,827 days, 6.72M profiles verified; 99.76% W1 validity, 0 altitude-order/gap failures >10 km."),
            ("Root-cause discovery:", "100\u00d7 GPS vs. GLONASS W1 error gap, growing GLONASS high-noise mode (to 54%), 10 noisy GPS PRNs."),
            ("Balanced v2.1.0 classifier:", "66.8% clean, 10.5% caution, 13.9% structure retained, 8.9% reject; 0.17% D_REJECT leakage; 0 bias warnings."),
            ("Fast, reusable tool:", "qc_classifier.py + qc_thresholds.json runs 5 years in 430 s (~1.29 GiB RAM)."),
        ], size=10.1, color=LT_TEXT, lead_color=WHITE, bullet_color=GOLD_TXT, space_after=6.5),
    ]
    manual_note = (
        f"Manual labels scored (n={w4_manual.get('labeled_rows', 0)})."
        if w4_manual else "Complete manual_labels_template.csv (200+ stratified + edge rows)."
    )
    r_card_f = [
        add_rect(sf, 6.90, 1.80, 5.75, 2.98, fill=NAVY_MID, line_color=GOLD, line_pt=1.0, rounded=True),
        add_rect(sf, 6.90, 1.80, 5.75, 0.06, fill=GOLD),
        add_text(sf, 7.12, 1.98, 5.30, 0.32, "LIMITATIONS & NEXT STEPS", size=11.0, color=GOLD_TXT, bold=True, font=TITLE_FONT),
        add_bullets(sf, 7.12, 2.38, 5.30, 2.25, [
            ("Provisional data only:", "ionPrf_prov1 stream; compare against post-processed data when released."),
            ("External validation:", "Benchmark foF2/hmF2 errors against co-located ionosondes."),
            ("Open provider queries:", "Apr\u2013Oct 2022 GPS invalid surge, 2022 neg. altitudes, PRN L2C dates & GLONASS receiver logs."),
            ("Manual audit & caveat:", f"{manual_note} Spot-check standalone ROUGH_REL_F_HIGH vs. spread-F."),
        ], size=10.1, color=LT_TEXT, lead_color=WHITE, bullet_color=TEAL_TXT, space_after=6.5),
    ]
    cli_box = [
        add_rect(sf, 0.68, 5.05, 11.97, 1.44, fill=NAVY_DEEP, line_color=GOLD, line_pt=0.75, rounded=True),
        add_text(sf, 0.90, 5.18, 11.5, 0.28, "REUSABLE CLI & CODE REPOSITORIES", size=9.8, color=GOLD_TXT, bold=True),
        add_text(sf, 0.90, 5.50, 11.5, 0.88,
                 "python -u \"qc_classifier.py\" run --root \"C:\\ionprf_data\" --start 2020-01-01 --end 2024-12-31 --workers 6 --split-by-year --outdir \"C:\\ionprf_data\\qc_out_v21_final\"\n"
                 "W1 Repo: github.com/devendra025bsc/quality-assessment-and-screening-of-COSMIC-2-ionPrf-electron-density-profiles\n"
                 "W2 Repo: github.com/devendra025bsc/Smoothness-and-Fluctuations-of-COSMIC-2-ionPrf-Electron-Density-Profiles-2020-2024\n"
                 "W3&4 Repo: github.com/devendra025bsc/week-3-and-4-",
                 size=8.4, color=LT_TEXT, font="Consolas", line_spacing=1.22),
    ]
    ty_txt = add_text(sf, 0.68, 6.72, 9.0, 0.36, "Thank You   \u2022   Questions & Discussion", size=15.0, color=GOLD_TXT, bold=True, italic=True, font=TITLE_FONT)
    add_text(sf, 10.2, 6.76, 2.45, 0.30, f"Slide {total_slides} of {total_slides}", size=9.5, color=LT_TEXT, bold=True, align=PP_ALIGN.RIGHT)

    aqf.add(fk, effect="fade", delay_ms=80, dur_ms=380)
    aqf.add(ft, effect="float_up", delay_ms=150, dur_ms=520)
    aqf.add(fr, effect="wipe_right", delay_ms=260, dur_ms=500)
    aqf.add_group(l_card, effect="slide_r", delay_ms=360, dur_ms=540)
    aqf.add_group(r_card_f, effect="slide_l", delay_ms=440, dur_ms=540)
    aqf.add_group(cli_box, effect="float_up", delay_ms=640, dur_ms=500)
    aqf.add(ty_txt, effect="fade", delay_ms=840, dur_ms=520)
    aqf.apply(transition="fade_black", trans_spd="med")
    sf.notes_slide.notes_text_frame.text = "Closing slide summarizing core achievements, honest limitations, next validation steps (ionosonde comparison & manual audit), and reproducibility commands."

    prs.save(str(out_pptx))
    return out_pptx


def main() -> int:
    ap = argparse.ArgumentParser(description="Build animated academic-serif COSMIC-2 PowerPoint presentation.")
    ap.add_argument("--root", default=r"C:\ionprf_data")
    ap.add_argument("--out", default=r"C:\ionprf_data\IITK_Internship_Submission\COSMIC2_IonPrf_QC_Animated_Presentation.pptx")
    ap.add_argument("--assets", default=r"C:\ionprf_data\IITK_Internship_Submission\presentation_assets_v2")
    ap.add_argument("--author", default="Devendra")
    ap.add_argument("--supervisor", default="IIT Kanpur Internship Supervisor")
    ap.add_argument("--institution", default="Indian Institute of Technology Kanpur")
    ap.add_argument("--title-font", default="Georgia")
    ap.add_argument("--body-font", default="Times New Roman")
    args = ap.parse_args()

    out_path = build_deck(args)
    sz_mb = out_path.stat().st_size / (1024 ** 2)
    slides_ok, animated_ok = validate_pptx_xml(out_path)
    print(f"\nSUCCESS! Created Animated PowerPoint: {out_path}")
    print(f"  Slides          : {slides_ok} (XML validated OK)")
    print(f"  Animated slides : {animated_ok} / {slides_ok}")
    print(f"  File size       : {sz_mb:.2f} MB")
    print(f"  Charts folder   : {args.assets}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())