r"""Day-aligned, low-memory QC classification & threshold validation tool (v2.0).

Built for the exact Formosat-7/COSMIC-2 ionPrf daily directory layout:
    qc1, qc2, qc (upstream), rough, roughflags, peaks, peakflags, peak_tec

Usage:
    python qc_classifier.py inspect  --root C:\ionprf_data
    python qc_classifier.py classify --root C:\ionprf_data --start 2022-01-01 --end 2022-01-03
    python qc_classifier.py validate --root C:\ionprf_data --start 2022-01-01 --end 2022-01-03
    python qc_classifier.py run      --root C:\ionprf_data --start 2020-01-01 --end 2024-12-30 --workers 6 --split-by-year
"""
from __future__ import annotations

import argparse
import gc
import gzip
import json
import math
import operator
import os
import re
import time
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd

TRUE_STRINGS = {"true", "1", "yes", "y", "t", "reject", "rejected", "fail", "failed"}
PRIORITY_ORDER = {"HARD": 0, "SOFT": 1, "INFO": 2}
CLASS_NAMES = ["PASS_CLEAN", "PASS_CAUTION", "REVIEW_STRUCTURE", "REJECT"]
ACTION_NAMES = ["ACCEPT", "ACCEPT_WITH_CAUTION", "RETAIN_REVIEW", "REJECT"]
CLASS_TO_CODE = {name: i for i, name in enumerate(CLASS_NAMES)}
CON_NAMES = ["OTHER", "G", "R", "E", "C", "J"]
CON_TO_CODE = {name: i for i, name in enumerate(CON_NAMES)}
LEO_RE = re.compile(r"C2E([1-6])", re.IGNORECASE)
CON_RE = re.compile(r"\.([GRECJ])\d{2}_", re.IGNORECASE)

OPS = {
    ">": operator.gt,
    ">=": operator.ge,
    "<": operator.lt,
    "<=": operator.le,
    "==": operator.eq,
    "!=": operator.ne,
}
DEFAULT_MULTIPLIERS = [0.5, 0.75, 0.9, 1.0, 1.1, 1.25, 1.5, 2.0]
DEFAULT_WORKERS = min(6, max(1, os.cpu_count() or 1))
WINDOWS_MAX_PROC_WORKERS = 61

OUTPUT_COLUMNS_BASE = [
    "tar_day", "file", "_src_date", "leo", "con", "sat_id",
    "edmaxlat", "edmaxlon", "edmaxlct",
    "qc_class", "qc_action", "qc_quality_score", "qc_bitmask",
    "qc_flags", "primary_reason", "n_hard_flags", "n_soft_flags", "n_info_flags",
    "is_usable_for_stats", "is_structure_candidate", "n_tables_matched",
    "in_qc1", "in_qc2", "in_rough", "in_peaks", "in_peak_tec",
    "up_qc_class", "up_qc_label", "up_qc_flags", "up_ext_peak_flags",
    "up_pass_strict", "up_pass_assimilation", "up_pass_peak_f2", "up_pass_full_tec",
    "n_valid", "valid_frac_win", "max_gap_km", "alt_min", "alt_max", "drift_km",
    "structural_fail", "qc1_flags", "qc2_flags", "rough_flags", "peak_flags",
    "nmf2", "hmf2", "fof2_mhz", "fit_ok", "peak_at_top", "peak_at_bottom",
    "prom_main_rel", "peaks_n_extra_peaks", "extra_above", "extra_below",
    "tec_90_500", "cov_90_500", "tec_total", "cov_total", "tec_neg_frac",
    "slab_km", "topside_frac", "tec_rms_rel", "nm_vs_edmax_rel", "hm_vs_edmaxalt_km",
    "neg_depth_F", "n_neg_F", "rel_F", "rms_rel_F", "mrd_F",
    "jump_F_rel", "jump_F_sig", "n_spike_F", "n_spike_core",
    "max_spike_z_F", "max_spike_z_core",
    "ptec_nmf2_cm3", "ptec_hmf2_km", "ptec_max_dh_km", "ptec_neg_frac", "ptec_slab_thick_km",
    "flag_no_iono_pts", "flag_low_alt_spike", "flag_neg_nmf2", "flag_hmf2_oob",
    "flag_major_double_peak", "flag_high_neg_tec", "flag_slab_outlier",
]

NO_FLOAT_DOWNCAST = {"qc_bitmask", "qc1_flags", "qc2_flags", "rough_flags", "peak_flags", "up_qc_flags", "up_ext_peak_flags"}


def positive_int(value: str) -> int:
    ival = int(value)
    if ival < 1:
        raise argparse.ArgumentTypeError(f"Expected positive integer (>= 1), got {value}")
    return ival


def tar_day_to_date(tar_day: str) -> Optional[datetime]:
    try:
        yr_s, doy_s = tar_day.split("_")
        yr, doy = int(yr_s), int(doy_s)
        if not (1 <= doy <= 366):
            return None
        return datetime(yr, 1, 1) + timedelta(days=doy - 1)
    except Exception:
        return None


def load_config(path: str | Path) -> Dict[str, Any]:
    with open(path, "r", encoding="utf-8") as fh:
        cfg = json.load(fh)
    if "datasets" not in cfg or not cfg["datasets"]:
        raise ValueError("Config missing 'datasets' registry (expected v2.0 qc_thresholds.json).")
    seen_bits, seen_ids = set(), set()
    for r in cfg.get("rules", []):
        if r["id"] in seen_ids:
            raise ValueError(f"Duplicate rule id: {r['id']}")
        if r["bit"] in seen_bits:
            raise ValueError(f"Duplicate rule bit: {r['bit']}")
        if not (0 <= int(r["bit"]) <= 63):
            raise ValueError(f"Rule bit out of uint64 range (0..63): {r['bit']}")
        if r["severity"] not in PRIORITY_ORDER:
            raise ValueError(f"Invalid severity '{r['severity']}' on rule {r['id']}")
        seen_ids.add(r["id"])
        seen_bits.add(int(r["bit"]))
    return cfg


def discover_day_index(
    root: Path,
    cfg: Dict[str, Any],
    start: Optional[str] = None,
    end: Optional[str] = None,
    datasets_filter: Optional[List[str]] = None,
) -> Tuple[Dict[str, Dict[str, Path]], Dict[str, Dict[str, Any]]]:
    """Scan only the exact configured dataset folders and align files by YYYY_DOY."""
    d0 = datetime.strptime(start, "%Y-%m-%d") if start else None
    d1 = datetime.strptime(end, "%Y-%m-%d") if end else None
    ds_cfg = cfg["datasets"]
    if datasets_filter:
        wanted = {d.lower() for d in datasets_filter}
        primary = cfg.get("primary_dataset", "qc1").lower()
        ds_cfg = {k: v for k, v in ds_cfg.items() if k.lower() in wanted or k.lower() == primary}

    day_index: Dict[str, Dict[str, Path]] = {}
    ds_stats: Dict[str, Dict[str, Any]] = {}

    for ds_name, spec in ds_cfg.items():
        base_dir = root / spec["dir"]
        pat = re.compile(spec["filename_regex"], re.IGNORECASE)
        matched = 0
        ignored = 0
        dates_seen: List[str] = []

        if not base_dir.exists():
            ds_stats[ds_name] = {"dir": str(base_dir), "exists": False, "matched_files": 0, "ignored_files": 0}
            continue

        for p in sorted(base_dir.rglob("*")):
            if not p.is_file():
                continue
            m = pat.match(p.name)
            if not m:
                if p.name.lower().endswith((".csv", ".csv.gz", ".parquet")):
                    ignored += 1
                continue
            tar_day = f"{m.group(1)}_{m.group(2)}"
            dt = tar_day_to_date(tar_day)
            if dt is None:
                ignored += 1
                continue
            if d0 and dt < d0:
                continue
            if d1 and dt > d1:
                continue
            day_index.setdefault(tar_day, {})[ds_name] = p
            matched += 1
            dates_seen.append(tar_day)

        ds_stats[ds_name] = {
            "dir": str(base_dir),
            "exists": True,
            "matched_files": matched,
            "ignored_files": ignored,
            "first_day": min(dates_seen) if dates_seen else None,
            "last_day": max(dates_seen) if dates_seen else None,
        }

    return dict(sorted(day_index.items())), ds_stats


def normalize_key(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.replace(r"^.*[\\/]", "", regex=True)


def clean_numeric_array(series: pd.Series, fill_values: List[float]) -> np.ndarray:
    arr = pd.to_numeric(series, errors="coerce").to_numpy(dtype=np.float64, na_value=np.nan, copy=True)
    bad = ~np.isfinite(arr)
    is_f32 = series.dtype == np.float32
    atol = 1e-2 if is_f32 else 1e-6
    for fv in fill_values:
        bad |= np.isclose(arr, fv, rtol=0.0, atol=atol)
    arr[bad] = np.nan
    return arr


def to_clean_bool_array(series: pd.Series) -> np.ndarray:
    if pd.api.types.is_bool_dtype(series):
        return series.fillna(False).to_numpy(dtype=bool)
    if pd.api.types.is_numeric_dtype(series):
        return (pd.to_numeric(series, errors="coerce").fillna(0).to_numpy() != 0)
    return series.astype(str).str.strip().str.lower().isin(TRUE_STRINGS).to_numpy(dtype=bool)


def parse_leo_code(series: pd.Series) -> np.ndarray:
    ext = series.astype(str).str.extract(LEO_RE, expand=False)
    vals = pd.to_numeric(ext, errors="coerce").fillna(0).to_numpy(dtype=np.int8)
    return vals


def parse_con_code(series: pd.Series) -> np.ndarray:
    ext = series.astype(str).str.extract(CON_RE, expand=False).str.upper().fillna("OTHER")
    return ext.map(CON_TO_CODE).fillna(0).to_numpy(dtype=np.int8)


def _read_dataset_file(path: Path, spec: Dict[str, Any], fill_values: List[float]) -> Optional[pd.DataFrame]:
    wanted = set(spec.get("usecols", []))
    join_key = spec.get("join_key", "file")
    wanted.add(join_key)

    df = pd.read_csv(path, usecols=lambda c: c in wanted, low_memory=False)
    if df.empty or join_key not in df.columns:
        return None

    df["_qc_key"] = normalize_key(df[join_key])
    df = df.drop_duplicates(subset=["_qc_key"], keep="first").reset_index(drop=True)

    rename_map = spec.get("rename", {})
    if rename_map:
        df = df.rename(columns={k: v for k, v in rename_map.items() if k in df.columns})

    # Clean fill values in float64 BEFORE downcasting to float32
    for col in df.columns:
        if col in ("_qc_key", join_key, "tar_day", "time", "up_qc_label", "rough_status", "peaks_status"):
            continue
        if col in NO_FLOAT_DOWNCAST:
            continue
        if pd.api.types.is_float_dtype(df[col]):
            arr = clean_numeric_array(df[col], fill_values)
            fin = np.isfinite(arr)
            if not fin.any() or float(np.max(np.abs(arr[fin]))) < 3.0e38:
                df[col] = arr.astype(np.float32)
            else:
                df[col] = arr
    return df


# ---------------------------------------------------------------------------
# Rule Evaluation & Classification (reusable on any merged DataFrame)
# ---------------------------------------------------------------------------

def evaluate_rule(
    df: pd.DataFrame,
    rule: Dict[str, Any],
    fill_values: List[float],
) -> Tuple[Optional[np.ndarray], str, str]:
    if not rule.get("enabled", True):
        return None, "DISABLED", ""

    rtype = rule["type"]
    n = len(df)

    if rtype == "missing_any":
        cols = [c for c in rule.get("columns", []) if c in df.columns]
        if not cols:
            return None, "SKIPPED_MISSING_COL", f"none of {rule.get('columns', [])}"
        mask = np.zeros(n, dtype=bool)
        for c in cols:
            mask |= np.isnan(clean_numeric_array(df[c], fill_values))
        return mask, "EVALUATED", ",".join(cols)

    col = rule.get("metric", "")
    if col not in df.columns:
        return None, "SKIPPED_MISSING_COL", f"missing '{col}'"

    if rtype == "threshold":
        thr = rule.get("threshold")
        op_name = rule.get("op", ">")
        if thr is None or op_name not in OPS:
            return None, "SKIPPED_NO_THRESHOLD", col
        arr = clean_numeric_array(df[col], fill_values)
        with np.errstate(invalid="ignore"):
            mask = OPS[op_name](arr, float(thr)) & np.isfinite(arr)
        return mask, "EVALUATED", col

    if rtype == "abs_threshold":
        thr = rule.get("threshold")
        op_name = rule.get("op", ">")
        if thr is None or op_name not in OPS:
            return None, "SKIPPED_NO_THRESHOLD", col
        arr = clean_numeric_array(df[col], fill_values)
        with np.errstate(invalid="ignore"):
            mask = OPS[op_name](np.abs(arr), float(thr)) & np.isfinite(arr)
        return mask, "EVALUATED", f"|{col}|"

    if rtype == "outside":
        low, high = rule.get("low"), rule.get("high")
        if low is None and high is None:
            return None, "SKIPPED_NO_THRESHOLD", col
        arr = clean_numeric_array(df[col], fill_values)
        mask = np.zeros(n, dtype=bool)
        with np.errstate(invalid="ignore"):
            if low is not None:
                mask |= (arr < float(low)) & np.isfinite(arr)
            if high is not None:
                mask |= (arr > float(high)) & np.isfinite(arr)
        return mask, "EVALUATED", col

    if rtype == "in_set":
        targets = {str(v).strip().upper() for v in rule.get("values", [])}
        vals = df[col].fillna("").astype(str).str.strip().str.upper()
        return vals.isin(targets).to_numpy(dtype=bool), "EVALUATED", col

    if rtype == "is_true":
        return to_clean_bool_array(df[col]), "EVALUATED", col

    if rtype == "is_zero":
        arr = clean_numeric_array(df[col], fill_values)
        with np.errstate(invalid="ignore"):
            mask = np.isfinite(arr) & (arr == 0.0)
        return mask, "EVALUATED", col

    raise ValueError(f"Unknown rule type '{rtype}' in rule {rule['id']}")


def classify_dataframe(
    df: pd.DataFrame,
    cfg: Dict[str, Any],
    build_strings: bool = True,
) -> Tuple[pd.DataFrame, List[Dict[str, Any]], Dict[str, Any]]:
    fill_values = cfg.get("fill_values", [-999.0, -999.9, -9999.0])
    scoring = cfg.get("scoring", {"start": 100, "penalty_hard": 50, "penalty_soft": 15, "penalty_info": 0})
    soft_k = int(cfg.get("classification", {}).get("soft_reject_count", 3))

    n = len(df)
    bitmask = np.zeros(n, dtype=np.uint64)
    n_hard = np.zeros(n, dtype=np.int16)
    n_soft = np.zeros(n, dtype=np.int16)
    n_info = np.zeros(n, dtype=np.int16)

    rule_meta: List[Dict[str, Any]] = []
    masks: Dict[str, np.ndarray] = {}

    for r in cfg.get("rules", []):
        mask, status, note = evaluate_rule(df, r, fill_values)
        entry = {
            "id": r["id"],
            "bit": int(r["bit"]),
            "severity": r["severity"],
            "type": r["type"],
            "status": status,
            "resolved": note,
            "triggered_count": 0,
            "triggered_pct": 0.0,
            "rationale": r.get("rationale", ""),
        }
        if mask is not None:
            cnt = int(mask.sum())
            entry["triggered_count"] = cnt
            entry["triggered_pct"] = round(100.0 * cnt / max(n, 1), 3)
            if build_strings:
                masks[r["id"]] = mask
            bitmask |= mask.astype(np.uint64) * (np.uint64(1) << np.uint64(r["bit"]))
            if r["severity"] == "HARD":
                n_hard += mask.astype(np.int16)
            elif r["severity"] == "SOFT":
                n_soft += mask.astype(np.int16)
            else:
                n_info += mask.astype(np.int16)
        rule_meta.append(entry)

    is_reject = (n_hard >= 1) | (n_soft >= soft_k)
    is_struct = (~is_reject) & (n_info >= 1)
    is_caution = (~is_reject) & (~is_struct) & (n_soft >= 1)

    cls_code = np.zeros(n, dtype=np.int8)
    cls_code[is_caution] = 1
    cls_code[is_struct] = 2
    cls_code[is_reject] = 3

    score = (
        float(scoring.get("start", 100))
        - n_hard * float(scoring.get("penalty_hard", 50))
        - n_soft * float(scoring.get("penalty_soft", 15))
        - n_info * float(scoring.get("penalty_info", 0))
    )
    score = np.clip(score, 0.0, 100.0).astype(np.float32)

    out = df.copy()
    out["qc_bitmask"] = bitmask
    out["n_hard_flags"] = n_hard
    out["n_soft_flags"] = n_soft
    out["n_info_flags"] = n_info
    out["qc_class_code"] = cls_code
    out["qc_quality_score"] = score
    out["is_usable_for_stats"] = ~is_reject
    out["is_structure_candidate"] = (n_info >= 1)

    if build_strings:
        flags_arr = np.full(n, "", dtype=object)
        primary_arr = np.full(n, "NONE", dtype=object)
        ordered = sorted(
            [m for m in rule_meta if m["status"] == "EVALUATED"],
            key=lambda m: (PRIORITY_ORDER[m["severity"]], m["bit"]),
        )
        for m in ordered:
            rid = m["id"]
            mk = masks[rid]
            if mk.any():
                set_p = (primary_arr == "NONE") & mk
                primary_arr[set_p] = rid
                idx = np.flatnonzero(mk)
                cur = flags_arr[idx]
                flags_arr[idx] = np.where(cur == "", rid, cur + "|" + rid)
        flags_arr[flags_arr == ""] = "CLEAN"
        out["qc_flags"] = flags_arr
        out["primary_reason"] = primary_arr
        out["qc_class"] = np.array(CLASS_NAMES, dtype=object)[cls_code]
        out["qc_action"] = np.array(ACTION_NAMES, dtype=object)[cls_code]

    counts = {CLASS_NAMES[i]: int((cls_code == i).sum()) for i in range(4)}
    summary = {
        "total_profiles": int(n),
        "class_counts": counts,
        "class_pcts": {k: round(100.0 * v / max(n, 1), 3) for k, v in counts.items()},
        "rules_evaluated": sum(1 for m in rule_meta if m["status"] == "EVALUATED"),
        "rules_skipped_missing_col": sum(1 for m in rule_meta if m["status"] == "SKIPPED_MISSING_COL"),
        "rules_disabled": sum(1 for m in rule_meta if m["status"] == "DISABLED"),
        "soft_reject_count": soft_k,
    }
    return out, rule_meta, summary


# ---------------------------------------------------------------------------
# Per-Day Streaming Loader & Worker (Low RAM + Deterministic Ordering)
# ---------------------------------------------------------------------------

def _get_compact_columns(cfg: Dict[str, Any]) -> List[str]:
    cols = set(cfg.get("distribution_metrics", []))
    for r in cfg.get("rules", []):
        if r.get("metric"):
            cols.add(r["metric"])
        for c in r.get("columns", []):
            cols.add(c)
    cols.update([
        "qc_bitmask", "n_hard_flags", "n_soft_flags", "n_info_flags",
        "qc_class_code", "qc_quality_score", "is_usable_for_stats", "is_structure_candidate",
        "edmaxlat", "edmaxlct", "leo_code", "con_code", "year_num",
        "n_tables_matched", "in_qc1", "in_qc2", "in_rough", "in_peaks", "in_peak_tec",
        "up_qc_label_code", "up_pass_strict", "up_pass_assimilation", "up_pass_peak_f2", "up_pass_full_tec",
        "nmf2", "hmf2",
    ])
    return sorted(cols)


def _process_single_day(
    day_idx: int,
    tar_day: str,
    file_map: Dict[str, str],
    cfg: Dict[str, Any],
    compact_cols: List[str],
    out_cols: List[str],
    write_profiles: bool,
    labels_dict: Optional[Dict[str, bool]] = None,
) -> Tuple[int, str, Optional[pd.DataFrame], Optional[pd.DataFrame], Optional[pd.DataFrame], List[Dict[str, Any]], int, List[str]]:
    """Load, merge, and classify one YYYY_DOY day."""
    warnings: List[str] = []
    fill_values = cfg.get("fill_values", [-999.0, -999.9, -9999.0])
    ds_cfg = cfg["datasets"]
    primary_name = cfg.get("primary_dataset", "qc1")

    loaded: Dict[str, pd.DataFrame] = {}
    for ds_name, p_str in file_map.items():
        try:
            df_d = _read_dataset_file(Path(p_str), ds_cfg[ds_name], fill_values)
            if df_d is not None and not df_d.empty:
                loaded[ds_name] = df_d
        except Exception as exc:
            warnings.append(f"{tar_day} [{ds_name}] {Path(p_str).name}: {exc}")

    if not loaded:
        return day_idx, tar_day, None, None, None, [], 0, warnings

    if primary_name in loaded:
        p_name = primary_name
    else:
        p_name = max(loaded.keys(), key=lambda k: len(loaded[k]))

    merged = loaded[p_name].copy()
    if "file" not in merged.columns:
        merged["file"] = merged["_qc_key"]
    merged["tar_day"] = tar_day
    dt = tar_day_to_date(tar_day)
    date_str = dt.strftime("%Y-%m-%d") if dt else ""
    year_num = np.int16(dt.year if dt else 0)
    merged["_src_date"] = date_str

    presence_cols = {"qc1": "in_qc1", "qc2": "in_qc2", "rough": "in_rough", "peaks": "in_peaks", "peak_tec": "in_peak_tec"}
    for ds_name, pcol in presence_cols.items():
        merged[pcol] = np.uint8(1 if ds_name == p_name else 0)

    for ds_name, df_r in loaded.items():
        if ds_name == p_name:
            continue
        drop_cols = [c for c in (ds_cfg[ds_name].get("join_key", "file"), "tar_day") if c in df_r.columns]
        overlap_cols = [c for c in df_r.columns if c in merged.columns and c != "_qc_key" and c not in drop_cols]
        df_sub = df_r.drop(columns=drop_cols + overlap_cols, errors="ignore").copy()
        marker = f"__m_{ds_name}"
        df_sub[marker] = np.uint8(1)
        merged = merged.merge(df_sub, on="_qc_key", how="left")
        matched = merged[marker].fillna(0).to_numpy(dtype=np.uint8)
        merged.drop(columns=[marker], inplace=True)
        if ds_name in presence_cols:
            merged[presence_cols[ds_name]] = matched

    merged["n_tables_matched"] = (
        merged["in_qc1"].to_numpy(dtype=np.uint8)
        + merged["in_qc2"].to_numpy(dtype=np.uint8)
        + merged["in_rough"].to_numpy(dtype=np.uint8)
        + merged["in_peaks"].to_numpy(dtype=np.uint8)
        + merged["in_peak_tec"].to_numpy(dtype=np.uint8)
    )

    classified, rule_meta, _sum = classify_dataframe(merged, cfg, build_strings=write_profiles)
    n_rows = len(classified)

    # Compact numeric DataFrame for exact full-archive validation (<120 bytes/row)
    comp_data: Dict[str, Any] = {}
    comp_data["leo_code"] = parse_leo_code(classified["file"])
    comp_data["con_code"] = parse_con_code(classified["file"])
    comp_data["year_num"] = np.full(n_rows, year_num, dtype=np.int16)

    for col in compact_cols:
        if col in comp_data:
            continue
        if col == "up_qc_label_code":
            if "up_qc_label" in classified.columns:
                lbls = classified["up_qc_label"].fillna("MISSING").astype(str).str.strip().to_numpy()
                comp_data[col] = pd.Categorical(lbls)
            continue
        if col not in classified.columns:
            continue
        s = classified[col]
        if col == "qc_bitmask":
            comp_data[col] = s.to_numpy(dtype=np.uint64)
        elif col in ("n_hard_flags", "n_soft_flags", "n_info_flags"):
            comp_data[col] = s.to_numpy(dtype=np.int8)
        elif col in ("qc_class_code", "n_tables_matched", "in_qc1", "in_qc2", "in_rough", "in_peaks", "in_peak_tec"):
            comp_data[col] = s.to_numpy(dtype=np.int8 if col == "qc_class_code" else np.uint8)
        elif col in ("is_usable_for_stats", "is_structure_candidate", "up_pass_strict", "up_pass_assimilation", "up_pass_peak_f2", "up_pass_full_tec"):
            comp_data[col] = to_clean_bool_array(s)
        else:
            arr = clean_numeric_array(s, fill_values)
            fin = np.isfinite(arr)
            comp_data[col] = arr.astype(np.float32) if (not fin.any() or float(np.max(np.abs(arr[fin]))) < 3.0e38) else arr

    compact_df = pd.DataFrame(comp_data)

    # Optional labeled-subset match (keeps only matched ground-truth rows)
    gt_df = None
    if labels_dict:
        keys = classified["_qc_key"].to_numpy()
        hit_idx = [i for i, k in enumerate(keys) if k in labels_dict]
        if hit_idx:
            gt_df = pd.DataFrame({
                "_qc_key": keys[hit_idx],
                "n_hard_flags": classified["n_hard_flags"].to_numpy(dtype=np.int16)[hit_idx],
                "n_soft_flags": classified["n_soft_flags"].to_numpy(dtype=np.int16)[hit_idx],
                "qc_class_code": classified["qc_class_code"].to_numpy(dtype=np.int8)[hit_idx],
                "_truth_bad": np.array([labels_dict[keys[i]] for i in hit_idx], dtype=bool),
            })

    export_df = None
    if write_profiles:
        leo_num = comp_data["leo_code"]
        con_num = comp_data["con_code"]
        classified["leo"] = np.where(leo_num > 0, np.char.add("C2E", leo_num.astype(str)), "UNKNOWN")
        classified["con"] = np.array(CON_NAMES, dtype=object)[con_num]
        export_df = classified.reindex(columns=out_cols)

    return day_idx, tar_day, compact_df, export_df, gt_df, rule_meta, n_rows, warnings


def _run_day_pipeline(
    root: Path,
    cfg: Dict[str, Any],
    outdir: Path,
    start: Optional[str],
    end: Optional[str],
    datasets_filter: Optional[List[str]],
    max_days: int,
    workers: int,
    executor: str,
    write_profiles: bool,
    split_by_year: bool,
    labels_path: str = "",
    label_col: str = "is_bad",
) -> Tuple[pd.DataFrame, List[Dict[str, Any]], Dict[str, Any], Optional[pd.DataFrame]]:
    t0 = time.perf_counter()
    day_index, ds_stats = discover_day_index(root, cfg, start=start, end=end, datasets_filter=datasets_filter)
    days = list(day_index.keys())
    if max_days > 0:
        days = days[:max_days]
    if not days:
        raise FileNotFoundError(f"No matching daily datasets found under {root} for date range {start}..{end}.")

    print(f"Matched {len(days)} day(s): {days[0]} to {days[-1]}")
    for dname, st in ds_stats.items():
        if st.get("exists"):
            print(f"  [{dname:<11}] {st['matched_files']:>4} file(s) ({st['first_day']}..{st['last_day']}, ignored={st['ignored_files']})")
        else:
            print(f"  [{dname:<11}] MISSING DIR: {st['dir']}")

    labels_dict: Optional[Dict[str, bool]] = None
    if labels_path:
        ldf = pd.read_csv(labels_path, low_memory=False)
        lk = next((c for c in ["file", "fname", "filename", "profile_id"] if c in ldf.columns), None)
        if lk is None or label_col not in ldf.columns:
            raise ValueError(f"Labels file must contain a profile key column and '{label_col}'.")
        lkeys = normalize_key(ldf[lk]).to_numpy()
        lvals = to_clean_bool_array(ldf[label_col])
        labels_dict = dict(zip(lkeys, lvals))
        print(f"Loaded {len(labels_dict):,} ground-truth label keys from {labels_path}")

    outdir.mkdir(parents=True, exist_ok=True)
    compact_cols = _get_compact_columns(cfg)
    out_cols = list(OUTPUT_COLUMNS_BASE)

    # Open streaming gzip writers if saving classified profiles
    writers: Dict[str, Tuple[Any, bool]] = {}

    def write_day_export(tar_day: str, export_df: pd.DataFrame) -> None:
        if split_by_year:
            yr = tar_day.split("_")[0]
            out_path = outdir / f"classified_profiles_{yr}.csv.gz"
            wkey = yr
        else:
            out_path = outdir / "classified_profiles.csv.gz"
            wkey = "_all"
        if wkey not in writers:
            fh = gzip.open(out_path, "wt", encoding="utf-8", compresslevel=3, newline="")
            writers[wkey] = (fh, False)
        fh, header_done = writers[wkey]
        export_df.to_csv(fh, index=False, header=not header_done)
        if not header_done:
            writers[wkey] = (fh, True)

    total_days = len(days)
    eff_workers = min(workers, total_days)
    if executor == "process" and os.name == "nt":
        eff_workers = min(eff_workers, WINDOWS_MAX_PROC_WORKERS)
    if eff_workers > 12:
        print(f"  [TIP] High --workers ({eff_workers}) can increase RAM; 4-8 is usually fastest on Windows SSD.")

    # Aggregated rule counts across all days
    rule_agg: Dict[str, Dict[str, Any]] = {}
    for r in cfg.get("rules", []):
        rule_agg[r["id"]] = {
            "id": r["id"],
            "bit": int(r["bit"]),
            "severity": r["severity"],
            "type": r["type"],
            "status": "PENDING",
            "resolved": "",
            "triggered_count": 0,
            "triggered_pct": 0.0,
            "rationale": r.get("rationale", ""),
        }

    compact_blocks: List[pd.DataFrame] = []
    block_buf: List[pd.DataFrame] = []
    gt_parts: List[pd.DataFrame] = []
    next_write_idx = 0
    pending_exports: Dict[int, Tuple[str, Optional[pd.DataFrame]]] = {}
    done_days = 0
    total_rows = 0
    warn_count = 0
    report_step = max(1, min(100, math.ceil(total_days / 10)))
    next_report = report_step

    def flush_exports() -> None:
        nonlocal next_write_idx
        while next_write_idx in pending_exports:
            td, edf = pending_exports.pop(next_write_idx)
            if write_profiles and edf is not None:
                write_day_export(td, edf)
            next_write_idx += 1

    def consume_result(res) -> None:
        nonlocal done_days, total_rows, warn_count, next_report
        d_idx, td, c_df, e_df, g_df, r_meta, n_r, warns = res
        done_days += 1
        total_rows += n_r
        for w in warns:
            warn_count += 1
            if warn_count <= 20:
                print(f"  [WARN] {w}")
        if c_df is not None:
            block_buf.append(c_df)
            if len(block_buf) >= 100:
                compact_blocks.append(pd.concat(block_buf, ignore_index=True, sort=False))
                block_buf.clear()
                gc.collect()
        if g_df is not None:
            gt_parts.append(g_df)
        for m in r_meta:
            agg = rule_agg[m["id"]]
            agg["triggered_count"] += m["triggered_count"]
            if m["status"] == "EVALUATED":
                agg["status"] = "EVALUATED"
                agg["resolved"] = m["resolved"]
            elif agg["status"] == "PENDING":
                agg["status"] = m["status"]
                agg["resolved"] = m["resolved"]

        pending_exports[d_idx] = (td, e_df)
        flush_exports()

        if done_days >= next_report or done_days == total_days:
            el = time.perf_counter() - t0
            rate = done_days / max(el, 1e-6)
            print(f"  Progress: {done_days}/{total_days} day(s) | {total_rows:,} profiles | {rate:.2f} days/s | elapsed {el:.1f}s")
            while next_report <= done_days:
                next_report += report_step

    try:
        if eff_workers == 1 or total_days == 1:
            for i, td in enumerate(days):
                fmap = {k: str(v) for k, v in day_index[td].items()}
                consume_result(_process_single_day(i, td, fmap, cfg, compact_cols, out_cols, write_profiles, labels_dict))
        else:
            pool_cls = ProcessPoolExecutor if executor == "process" else ThreadPoolExecutor
            print(f"Processing {total_days} day(s) with {executor} pool (workers={eff_workers})...")
            max_in_flight = eff_workers * 3
            with pool_cls(max_workers=eff_workers) as pool:
                in_flight = {}
                submit_i = 0
                while submit_i < total_days or in_flight:
                    while submit_i < total_days and len(in_flight) < max_in_flight:
                        td = days[submit_i]
                        fmap = {k: str(v) for k, v in day_index[td].items()}
                        fut = pool.submit(_process_single_day, submit_i, td, fmap, cfg, compact_cols, out_cols, write_profiles, labels_dict)
                        in_flight[fut] = submit_i
                        submit_i += 1
                    # Wait for the next completed future without buffering the whole archive
                    done_futs = next(iter(as_completed(list(in_flight.keys()))))
                    in_flight.pop(done_futs)
                    consume_result(done_futs.result())
    finally:
        for fh, _ in writers.values():
            try:
                fh.close()
            except Exception:
                pass

    if block_buf:
        compact_blocks.append(pd.concat(block_buf, ignore_index=True, sort=False))
        block_buf.clear()

    if not compact_blocks:
        raise RuntimeError("No profile rows were loaded from any matched day.")

    # Pairwise compact concat to avoid spiking RAM
    while len(compact_blocks) > 1:
        nxt = []
        while compact_blocks:
            pair = compact_blocks[:2]
            del compact_blocks[:2]
            nxt.append(pair[0] if len(pair) == 1 else pd.concat(pair, ignore_index=True, sort=False))
            gc.collect()
        compact_blocks = nxt
    compact_df = compact_blocks[0]

    n_tot = len(compact_df)
    rule_meta_out = []
    for r in cfg.get("rules", []):
        agg = rule_agg[r["id"]]
        if agg["status"] == "PENDING":
            agg["status"] = "DISABLED" if not r.get("enabled", True) else "SKIPPED_MISSING_COL"
        agg["triggered_pct"] = round(100.0 * agg["triggered_count"] / max(n_tot, 1), 3)
        rule_meta_out.append(agg)

    cls_code = compact_df["qc_class_code"].to_numpy()
    counts = {CLASS_NAMES[i]: int((cls_code == i).sum()) for i in range(4)}
    warnings_out: List[str] = []
    if "nmf2" in compact_df.columns:
        nm_v = compact_df["nmf2"].to_numpy()
        fin = nm_v[np.isfinite(nm_v)]
        if fin.size > 0 and float(np.median(fin)) > 1.0e8:
            warnings_out.append(f"Median nmf2={np.median(fin):.3e} (>1e8). Data may be in m^-3 rather than cm^-3!")

    elapsed = time.perf_counter() - t0
    ram_mb = compact_df.memory_usage(deep=False).sum() / (1024 ** 2)
    print(f"Compact validation table: {n_tot:,} profiles (~{ram_mb:.1f} MiB RAM) processed in {elapsed:.1f}s")

    match_rates = {}
    for col in ["in_qc1", "in_qc2", "in_rough", "in_peaks", "in_peak_tec"]:
        if col in compact_df.columns:
            match_rates[col] = round(100.0 * float(compact_df[col].sum()) / max(n_tot, 1), 3)

    summary = {
        "total_profiles": int(n_tot),
        "days_processed": int(total_days),
        "first_day": days[0],
        "last_day": days[-1],
        "elapsed_sec": round(elapsed, 2),
        "compact_ram_mib": round(ram_mb, 1),
        "workers": eff_workers,
        "executor": executor,
        "split_by_year": split_by_year,
        "wrote_profiles": write_profiles,
        "table_match_pct": match_rates,
        "class_counts": counts,
        "class_pcts": {k: round(100.0 * v / max(n_tot, 1), 3) for k, v in counts.items()},
        "rules_evaluated": sum(1 for m in rule_meta_out if m["status"] == "EVALUATED"),
        "rules_skipped_missing_col": sum(1 for m in rule_meta_out if m["status"] == "SKIPPED_MISSING_COL"),
        "rules_disabled": sum(1 for m in rule_meta_out if m["status"] == "DISABLED"),
        "soft_reject_count": int(cfg.get("classification", {}).get("soft_reject_count", 3)),
        "file_warnings": warn_count,
        "warnings": warnings_out,
        "datasets": ds_stats,
    }

    gt_all = pd.concat(gt_parts, ignore_index=True) if gt_parts else None
    return compact_df, rule_meta_out, summary, gt_all


# ---------------------------------------------------------------------------
# Fast Validation Suite (Bitmask & Vectorized — Runs Smoothly on 6.7M Rows)
# ---------------------------------------------------------------------------

def compute_metric_distributions(compact: pd.DataFrame, cfg: Dict[str, Any]) -> pd.DataFrame:
    active_thr: Dict[str, str] = {}
    for r in cfg.get("rules", []):
        if not r.get("enabled", True) or not r.get("metric"):
            continue
        m = r["metric"]
        if r["type"] in ("threshold", "abs_threshold") and r.get("threshold") is not None:
            tag = f"|{m}|" if r["type"] == "abs_threshold" else m
            active_thr[m] = f"{r['id']}: {tag} {r['op']} {r['threshold']}"
        elif r["type"] == "outside":
            active_thr[m] = f"{r['id']}: [{r.get('low')}, {r.get('high')}]"

    rows = []
    n_tot = len(compact)
    for col in cfg.get("distribution_metrics", []):
        if col not in compact.columns:
            continue
        arr = compact[col].to_numpy()
        if not np.issubdtype(arr.dtype, np.number):
            continue
        fin = arr[np.isfinite(arr)]
        if fin.size == 0:
            continue
        pcts = np.percentile(fin, [1, 5, 25, 50, 75, 95, 99, 99.5, 99.9])
        med = float(pcts[3])
        mad_sigma = float(1.4826 * np.median(np.abs(fin - med)))
        iqr = float(pcts[4] - pcts[2])
        rows.append({
            "metric": col,
            "count": int(fin.size),
            "nan_pct": round(100.0 * (n_tot - fin.size) / max(n_tot, 1), 2),
            "min": float(np.min(fin)),
            "p01": float(pcts[0]),
            "p05": float(pcts[1]),
            "p25": float(pcts[2]),
            "p50": med,
            "p75": float(pcts[4]),
            "p95": float(pcts[5]),
            "p99": float(pcts[6]),
            "p99_5": float(pcts[7]),
            "p99_9": float(pcts[8]),
            "max": float(np.max(fin)),
            "mean": float(np.mean(fin, dtype=np.float64)),
            "std": float(np.std(fin, dtype=np.float64)),
            "mad_sigma": mad_sigma,
            "iqr_upper_fence": float(pcts[4] + 1.5 * iqr),
            "iqr_outer_fence": float(pcts[4] + 3.0 * iqr),
            "robust_med_plus_5mad": float(med + 5.0 * mad_sigma),
            "active_rule": active_thr.get(col, ""),
        })
    return pd.DataFrame(rows)


def compute_rule_ablation(
    compact: pd.DataFrame,
    rule_meta: List[Dict[str, Any]],
    soft_k: int,
) -> pd.DataFrame:
    bm = compact["qc_bitmask"].to_numpy(dtype=np.uint64)
    n_hard = compact["n_hard_flags"].to_numpy()
    n_soft = compact["n_soft_flags"].to_numpy()
    n_tot_flags = n_hard + n_soft + compact["n_info_flags"].to_numpy()
    is_rej = compact["qc_class_code"].to_numpy() == 3

    rows = []
    for m in rule_meta:
        if m["status"] != "EVALUATED":
            rows.append({
                "rule_id": m["id"], "severity": m["severity"], "status": m["status"],
                "triggered_count": 0, "triggered_pct": 0.0, "unique_triggers": 0, "unique_rejects": 0,
            })
            continue
        bit_val = np.uint64(1) << np.uint64(m["bit"])
        mk = (bm & bit_val) != 0
        u_trig = int(np.count_nonzero((n_tot_flags == 1) & mk))
        if m["severity"] == "HARD":
            u_rej = int(np.count_nonzero(is_rej & mk & (n_hard == 1) & (n_soft < soft_k)))
        elif m["severity"] == "SOFT":
            u_rej = int(np.count_nonzero(is_rej & mk & (n_hard == 0) & (n_soft == soft_k)))
        else:
            u_rej = 0
        rows.append({
            "rule_id": m["id"], "severity": m["severity"], "status": m["status"],
            "triggered_count": m["triggered_count"], "triggered_pct": m["triggered_pct"],
            "unique_triggers": u_trig, "unique_rejects": u_rej,
        })
    return pd.DataFrame(rows)


def compute_sensitivity_sweep(
    compact: pd.DataFrame,
    cfg: Dict[str, Any],
    multipliers: List[float] = DEFAULT_MULTIPLIERS,
) -> pd.DataFrame:
    bm = compact["qc_bitmask"].to_numpy(dtype=np.uint64)
    n_hard = compact["n_hard_flags"].to_numpy()
    n_soft = compact["n_soft_flags"].to_numpy()
    soft_k = int(cfg.get("classification", {}).get("soft_reject_count", 3))
    n = len(compact)
    base_rej_pct = 100.0 * float(np.count_nonzero(compact["qc_class_code"].to_numpy() == 3)) / max(n, 1)

    rows = []
    for r in cfg.get("rules", []):
        if not r.get("enabled", True) or r["type"] not in ("threshold", "abs_threshold", "outside"):
            continue
        col = r.get("metric", "")
        if col not in compact.columns:
            continue
        vals = compact[col].to_numpy()
        bit_val = np.uint64(1) << np.uint64(r["bit"])
        cur_mask = (bm & bit_val) != 0
        sev = r["severity"]
        other_hard = n_hard - (cur_mask.astype(np.int8) if sev == "HARD" else 0)
        other_soft = n_soft - (cur_mask.astype(np.int8) if sev == "SOFT" else 0)

        def eval_cand(cm: np.ndarray) -> Tuple[float, float]:
            fp = 100.0 * float(np.count_nonzero(cm)) / max(n, 1)
            if sev == "HARD":
                rej = (other_hard >= 1) | cm | (n_soft >= soft_k)
            elif sev == "SOFT":
                rej = (n_hard >= 1) | ((other_soft + cm.astype(np.int8)) >= soft_k)
            else:
                rej = (n_hard >= 1) | (n_soft >= soft_k)
            rp = 100.0 * float(np.count_nonzero(rej)) / max(n, 1)
            return fp, rp

        with np.errstate(invalid="ignore"):
            if r["type"] in ("threshold", "abs_threshold"):
                base_thr = float(r["threshold"])
                if base_thr == 0.0:
                    continue
                op_fn = OPS[r["op"]]
                probe = np.abs(vals) if r["type"] == "abs_threshold" else vals
                for mult in multipliers:
                    cand = base_thr * mult
                    cm = op_fn(probe, cand) & np.isfinite(vals)
                    fp, rp = eval_cand(cm)
                    rows.append({
                        "rule_id": r["id"], "param": "threshold", "multiplier": mult, "value": cand,
                        "flag_rate_pct": round(fp, 3), "overall_reject_pct": round(rp, 3),
                        "delta_reject_pct": round(rp - base_rej_pct, 3),
                    })
            else:
                for param in ("low", "high"):
                    if r.get(param) is None:
                        continue
                    base_p = float(r[param])
                    other_p = r.get("high" if param == "low" else "low")
                    for mult in multipliers:
                        cand = base_p * mult
                        if param == "low":
                            cm = (vals < cand) & np.isfinite(vals)
                            if other_p is not None:
                                cm |= (vals > float(other_p)) & np.isfinite(vals)
                        else:
                            cm = (vals > cand) & np.isfinite(vals)
                            if other_p is not None:
                                cm |= (vals < float(other_p)) & np.isfinite(vals)
                        fp, rp = eval_cand(cm)
                        rows.append({
                            "rule_id": r["id"], "param": param, "multiplier": mult, "value": cand,
                            "flag_rate_pct": round(fp, 3), "overall_reject_pct": round(rp, 3),
                            "delta_reject_pct": round(rp - base_rej_pct, 3),
                        })
    return pd.DataFrame(rows)


def compute_cooccurrence(compact: pd.DataFrame, rule_meta: List[Dict[str, Any]]) -> Tuple[pd.DataFrame, pd.DataFrame]:
    bm = compact["qc_bitmask"].to_numpy(dtype=np.uint64)
    active = [m for m in rule_meta if m["status"] == "EVALUATED" and m["triggered_count"] > 0]
    if len(active) < 2:
        return pd.DataFrame(), pd.DataFrame()
    k = len(active)
    names = [m["id"] for m in active]
    bits = [np.uint64(1) << np.uint64(m["bit"]) for m in active]
    counts = [m["triggered_count"] for m in active]
    jac = np.eye(k, dtype=float)
    cond = np.eye(k, dtype=float)
    for i in range(k):
        for j in range(i + 1, k):
            both = bits[i] | bits[j]
            inter = int(np.count_nonzero((bm & both) == both))
            union = counts[i] + counts[j] - inter
            jv = inter / union if union > 0 else 0.0
            jac[i, j] = jac[j, i] = jv
            cond[i, j] = inter / counts[i] if counts[i] > 0 else 0.0
            cond[j, i] = inter / counts[j] if counts[j] > 0 else 0.0
    return (
        pd.DataFrame(jac, index=names, columns=names).round(4),
        pd.DataFrame(cond, index=names, columns=names).round(4),
    )


def compute_stratified_audit(compact: pd.DataFrame, bias_delta_pp: float = 15.0) -> pd.DataFrame:
    cls_code = compact["qc_class_code"].to_numpy(dtype=np.int64)
    n_tot = len(cls_code)
    global_rej = 100.0 * float(np.count_nonzero(cls_code == 3)) / max(n_tot, 1)
    rows: List[Dict[str, Any]] = []

    def add_binned(dim: str, labels: List[str], bin_idx: np.ndarray) -> None:
        valid = (bin_idx >= 0) & (bin_idx < len(labels))
        if not valid.any():
            return
        flat = np.bincount(bin_idx[valid] * 4 + cls_code[valid], minlength=len(labels) * 4).reshape(len(labels), 4)
        for i, lbl in enumerate(labels):
            c0, c1, c2, c3 = [int(v) for v in flat[i]]
            tot = c0 + c1 + c2 + c3
            if tot == 0:
                continue
            rp = 100.0 * c3 / tot
            delta = rp - global_rej
            rows.append({
                "dimension": dim, "stratum": lbl, "total": tot,
                "PASS_CLEAN": c0, "PASS_CAUTION": c1, "REVIEW_STRUCTURE": c2, "REJECT": c3,
                "pass_clean_pct": round(100.0 * c0 / tot, 2),
                "pass_caution_pct": round(100.0 * c1 / tot, 2),
                "review_structure_pct": round(100.0 * c2 / tot, 2),
                "reject_pct": round(rp, 2),
                "delta_vs_global_reject_pp": round(delta, 2),
                "bias_warning": bool(tot >= 50 and delta > bias_delta_pp),
            })

    if "edmaxlat" in compact.columns:
        lats = compact["edmaxlat"].to_numpy()
        edges = np.array([-90, -60, -30, -10, 10, 30, 60, 90], dtype=float)
        lbls = ["[-90,-60)", "[-60,-30)", "[-30,-10)", "[-10,10)", "[10,30)", "[30,60)", "[60,90]"]
        b = np.where(np.isfinite(lats), np.clip(np.digitize(lats, edges) - 1, 0, len(lbls) - 1), -1)
        add_binned("latitude", lbls, b)

    if "edmaxlct" in compact.columns:
        lts = np.mod(compact["edmaxlct"].to_numpy(), 24.0)
        edges = np.array([0, 4, 8, 12, 16, 20, 24], dtype=float)
        lbls = ["00-04", "04-08", "08-12", "12-16", "16-20", "20-24"]
        b = np.where(np.isfinite(lts), np.clip(np.digitize(lts, edges) - 1, 0, len(lbls) - 1), -1)
        add_binned("local_time", lbls, b)

    if "leo_code" in compact.columns:
        lc = compact["leo_code"].to_numpy(dtype=np.int64)
        lbls = ["UNKNOWN", "C2E1", "C2E2", "C2E3", "C2E4", "C2E5", "C2E6"]
        add_binned("leo", lbls, np.clip(lc, 0, 6))

    if "con_code" in compact.columns:
        cc = compact["con_code"].to_numpy(dtype=np.int64)
        add_binned("constellation", CON_NAMES, np.clip(cc, 0, len(CON_NAMES) - 1))

    if "year_num" in compact.columns:
        yrs = compact["year_num"].to_numpy(dtype=np.int64)
        uniq = sorted([int(y) for y in np.unique(yrs) if y > 0])
        if uniq:
            ymap = {y: i for i, y in enumerate(uniq)}
            b = np.array([ymap.get(int(y), -1) for y in yrs], dtype=np.int64)
            add_binned("year", [str(y) for y in uniq], b)

    return pd.DataFrame(rows)


def compute_upstream_agreement(compact: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    cls_code = compact["qc_class_code"].to_numpy()
    our_keep = compact["is_usable_for_stats"].to_numpy(dtype=bool)

    matrix_df = pd.DataFrame()
    if "up_qc_label_code" in compact.columns:
        up_lbl = compact["up_qc_label_code"].astype(str)
        ct = pd.crosstab(up_lbl, pd.Series(np.array(CLASS_NAMES, dtype=object)[cls_code], name="new_qc_class"))
        for c in CLASS_NAMES:
            if c not in ct.columns:
                ct[c] = 0
        matrix_df = ct[CLASS_NAMES].copy()
        matrix_df["row_total"] = matrix_df.sum(axis=1)

    pass_rows = []
    for pcol in ["up_pass_strict", "up_pass_assimilation", "up_pass_peak_f2", "up_pass_full_tec"]:
        if pcol not in compact.columns:
            continue
        up_keep = compact[pcol].to_numpy(dtype=bool)
        tp = int(np.count_nonzero(our_keep & up_keep))
        tn = int(np.count_nonzero(~our_keep & ~up_keep))
        fp = int(np.count_nonzero(our_keep & ~up_keep))
        fn = int(np.count_nonzero(~our_keep & up_keep))
        tot = tp + tn + fp + fn
        prec = tp / (tp + fp) if (tp + fp) > 0 else 0.0
        rec = tp / (tp + fn) if (tp + fn) > 0 else 0.0
        f1 = 2 * prec * rec / (prec + rec) if (prec + rec) > 0 else 0.0
        pass_rows.append({
            "upstream_flag": pcol,
            "total": tot,
            "new_keep_pct": round(100.0 * (tp + fp) / max(tot, 1), 2),
            "upstream_pass_pct": round(100.0 * (tp + fn) / max(tot, 1), 2),
            "agreement_pct": round(100.0 * (tp + tn) / max(tot, 1), 2),
            "both_keep_TP": tp, "both_reject_TN": tn,
            "new_keep_up_rej_FP": fp, "new_rej_up_keep_FN": fn,
            "precision_vs_upstream": round(prec, 4),
            "recall_vs_upstream": round(rec, 4),
            "f1_vs_upstream": round(f1, 4),
        })
    return matrix_df, pd.DataFrame(pass_rows)


def evaluate_ground_truth(gt_df: pd.DataFrame, labels_path: str) -> Dict[str, Any]:
    truth = gt_df["_truth_bad"].to_numpy(dtype=bool)
    cur_pred = (gt_df["qc_class_code"].to_numpy() == 3)

    def calc(pred: np.ndarray) -> Dict[str, Any]:
        tp = int(np.count_nonzero(pred & truth))
        fp = int(np.count_nonzero(pred & ~truth))
        tn = int(np.count_nonzero(~pred & ~truth))
        fn = int(np.count_nonzero(~pred & truth))
        prec = tp / (tp + fp) if (tp + fp) > 0 else 0.0
        rec = tp / (tp + fn) if (tp + fn) > 0 else 0.0
        spec = tn / (tn + fp) if (tn + fp) > 0 else 0.0
        f1 = 2 * prec * rec / (prec + rec) if (prec + rec) > 0 else 0.0
        return {
            "TP": tp, "FP": fp, "TN": tn, "FN": fn,
            "precision": round(prec, 4), "recall": round(rec, 4),
            "specificity": round(spec, 4), "f1": round(f1, 4),
            "balanced_accuracy": round(0.5 * (rec + spec), 4),
        }

    sweep = {}
    for k in [1, 2, 3, 4, 5]:
        pk = (gt_df["n_hard_flags"].to_numpy() >= 1) | (gt_df["n_soft_flags"].to_numpy() >= k)
        sweep[f"soft_reject_count={k}"] = calc(pk)

    return {
        "labels_file": labels_path,
        "matched_profiles": int(len(gt_df)),
        "current_operating_point": calc(cur_pred),
        "soft_reject_count_sweep": sweep,
    }


def save_validation_plots(
    compact: pd.DataFrame,
    ablation_df: pd.DataFrame,
    sweep_df: pd.DataFrame,
    jac_df: pd.DataFrame,
    strata_df: pd.DataFrame,
    up_matrix_df: pd.DataFrame,
    plot_dir: Path,
) -> List[str]:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    plot_dir.mkdir(parents=True, exist_ok=True)
    saved: List[str] = []

    cls_code = compact["qc_class_code"].to_numpy()
    tot = max(len(cls_code), 1)

    # 1. Class breakdown
    counts = [int(np.count_nonzero(cls_code == i)) for i in range(4)]
    colors = ["#2ca02c", "#ffbf00", "#1f77b4", "#d62728"]
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    bars = ax.bar(CLASS_NAMES, counts, color=colors)
    for b, cnt in zip(bars, counts):
        ax.text(b.get_x() + b.get_width() / 2, cnt, f"{cnt:,}\n({100*cnt/tot:.1f}%)", ha="center", va="bottom", fontsize=9)
    ax.set_ylabel("Profiles")
    ax.set_title(f"QC Classification Breakdown (n={len(cls_code):,})")
    fig.tight_layout()
    p1 = plot_dir / "01_class_breakdown.png"
    fig.savefig(p1, dpi=150)
    plt.close(fig)
    saved.append(str(p1))

    # 2. Rule ablation
    ev = ablation_df[ablation_df["status"] == "EVALUATED"].sort_values("triggered_count", ascending=True)
    if not ev.empty:
        fig, ax = plt.subplots(figsize=(10, max(5, 0.34 * len(ev) + 1.5)))
        y = np.arange(len(ev))
        ax.barh(y - 0.18, ev["triggered_count"], height=0.35, label="Total triggered", color="#4c78a8")
        ax.barh(y + 0.18, ev["unique_triggers"], height=0.35, label="Unique only", color="#f58518")
        ax.set_yticks(y)
        ax.set_yticklabels([f"{r} ({s})" for r, s in zip(ev["rule_id"], ev["severity"])], fontsize=7.5)
        ax.set_xlabel("Profile Count")
        ax.set_title("Rule Triggers vs. Unique Triggers (Ablation)")
        ax.legend()
        fig.tight_layout()
        p2 = plot_dir / "02_rule_trigger_counts.png"
        fig.savefig(p2, dpi=150)
        plt.close(fig)
        saved.append(str(p2))

    # 3. Sensitivity curves
    if not sweep_df.empty:
        keys = list(sweep_df.groupby(["rule_id", "param"]).groups.keys())
        cols = min(3, len(keys))
        rows = int(np.ceil(len(keys) / cols))
        fig, axes = plt.subplots(rows, cols, figsize=(4.6 * cols, 3.2 * rows), squeeze=False)
        for ax, (rid, param) in zip(axes.flat, keys):
            sub = sweep_df[(sweep_df["rule_id"] == rid) & (sweep_df["param"] == param)].sort_values("multiplier")
            ax.plot(sub["multiplier"], sub["flag_rate_pct"], marker="o", label="Flag rate %")
            ax.plot(sub["multiplier"], sub["overall_reject_pct"], marker="s", label="Overall reject %")
            ax.axvline(1.0, linestyle="--", color="gray", linewidth=1)
            ax.set_title(f"{rid} ({param})", fontsize=8.5)
            ax.set_xlabel("Multiplier")
            ax.set_ylabel("% of profiles")
            ax.grid(True, alpha=0.3)
            ax.legend(fontsize=6.5)
        for ax in axes.flat[len(keys):]:
            ax.axis("off")
        fig.suptitle("Threshold Sensitivity Sweep", fontsize=11)
        fig.tight_layout()
        p3 = plot_dir / "03_sensitivity_curves.png"
        fig.savefig(p3, dpi=150)
        plt.close(fig)
        saved.append(str(p3))

    # 4. Co-occurrence Jaccard heatmap
    if not jac_df.empty and len(jac_df) >= 2:
        sz = max(7, 0.42 * len(jac_df) + 2.5)
        fig, ax = plt.subplots(figsize=(sz, sz * 0.88))
        im = ax.imshow(jac_df.to_numpy(), vmin=0.0, vmax=1.0, cmap="YlOrRd")
        ax.set_xticks(np.arange(len(jac_df.columns)))
        ax.set_yticks(np.arange(len(jac_df.index)))
        ax.set_xticklabels(jac_df.columns, rotation=55, ha="right", fontsize=6.5)
        ax.set_yticklabels(jac_df.index, fontsize=6.5)
        fig.colorbar(im, ax=ax, label="Jaccard overlap")
        ax.set_title("Flag Co-Occurrence (Jaccard Similarity)")
        fig.tight_layout()
        p4 = plot_dir / "04_cooccurrence_heatmap.png"
        fig.savefig(p4, dpi=150)
        plt.close(fig)
        saved.append(str(p4))

    # 5. Stratified retention
    if not strata_df.empty:
        dims = [d for d in ["latitude", "local_time", "leo", "constellation", "year"] if d in strata_df["dimension"].values]
        if dims:
            ncols = min(3, len(dims))
            nrows = int(np.ceil(len(dims) / ncols))
            fig, axes = plt.subplots(nrows, ncols, figsize=(5.5 * ncols, 4.0 * nrows), squeeze=False)
            for ax, d in zip(axes.flat, dims):
                sub = strata_df[strata_df["dimension"] == d]
                x = np.arange(len(sub))
                bottom = np.zeros(len(sub))
                for col, lbl, clr in [
                    ("pass_clean_pct", "PASS_CLEAN", "#2ca02c"),
                    ("pass_caution_pct", "PASS_CAUTION", "#ffbf00"),
                    ("review_structure_pct", "REVIEW_STRUCTURE", "#1f77b4"),
                    ("reject_pct", "REJECT", "#d62728"),
                ]:
                    v = sub[col].to_numpy()
                    ax.bar(x, v, bottom=bottom, label=lbl, color=clr)
                    bottom += v
                ax.set_xticks(x)
                ax.set_xticklabels(sub["stratum"], rotation=30, ha="right", fontsize=7.5)
                ax.set_ylim(0, 105)
                ax.set_ylabel("% of profiles")
                ax.set_title(f"QC Retention by {d}")
                ax.legend(fontsize=6.5, loc="upper right")
            for ax in axes.flat[len(dims):]:
                ax.axis("off")
            fig.tight_layout()
            p5 = plot_dir / "05_stratified_retention.png"
            fig.savefig(p5, dpi=150)
            plt.close(fig)
            saved.append(str(p5))

    # 6. Before vs After NmF2 & hmF2 (subsample up to 1M for plotting speed)
    panels = []
    if "nmf2" in compact.columns:
        panels.append(("NmF2 (el/cm3)", "nmf2", True))
    if "hmf2" in compact.columns:
        panels.append(("hmF2 (km)", "hmf2", False))
    if panels:
        n_c = len(compact)
        if n_c > 1_000_000:
            rng = np.random.default_rng(42)
            idx = rng.choice(n_c, size=1_000_000, replace=False)
        else:
            idx = np.arange(n_c)
        keep_sub = compact["is_usable_for_stats"].to_numpy(dtype=bool)[idx]
        fig, axes = plt.subplots(1, len(panels), figsize=(6.2 * len(panels), 4.2), squeeze=False)
        for ax, (title, col, is_log) in zip(axes[0], panels):
            raw = compact[col].to_numpy()[idx]
            kept = raw[keep_sub]
            raw_v = raw[np.isfinite(raw)]
            kept_v = kept[np.isfinite(kept)]
            if is_log and (raw_v > 0).any():
                raw_v = np.log10(raw_v[raw_v > 0])
                kept_v = np.log10(kept_v[kept_v > 0])
                xlabel = f"log10({col})"
            else:
                xlabel = col
            if raw_v.size > 0:
                lo, hi = np.percentile(raw_v, [0.5, 99.5])
                if lo == hi:
                    lo, hi = lo - 1, hi + 1
                bins = np.linspace(lo, hi, 45)
                ax.hist(raw_v, bins=bins, alpha=0.45, label="All", color="gray")
                ax.hist(kept_v, bins=bins, alpha=0.65, label="Non-REJECT", color="#2ca02c")
                ax.set_xlabel(xlabel)
                ax.set_ylabel("Profiles")
                ax.set_title(f"{title}: Before vs After QC")
                ax.legend(fontsize=8)
        fig.tight_layout()
        p6 = plot_dir / "06_before_after_nmf2_hmf2.png"
        fig.savefig(p6, dpi=150)
        plt.close(fig)
        saved.append(str(p6))

    # 7. Agreement vs upstream qc_label (row-normalized %)
    if not up_matrix_df.empty:
        mat = up_matrix_df[CLASS_NAMES].copy()
        row_sums = mat.sum(axis=1).replace(0, 1)
        norm = 100.0 * mat.div(row_sums, axis=0)
        fig, ax = plt.subplots(figsize=(7.5, max(3.6, 0.55 * len(norm) + 1.8)))
        im = ax.imshow(norm.to_numpy(), vmin=0.0, vmax=100.0, cmap="Blues")
        ax.set_xticks(np.arange(len(CLASS_NAMES)))
        ax.set_yticks(np.arange(len(norm.index)))
        ax.set_xticklabels(CLASS_NAMES, rotation=20, ha="right", fontsize=8.5)
        ax.set_yticklabels([f"{lbl} (n={int(s):,})" for lbl, s in zip(norm.index, up_matrix_df["row_total"])], fontsize=8)
        arr = norm.to_numpy()
        for i in range(arr.shape[0]):
            for j in range(arr.shape[1]):
                ax.text(j, i, f"{arr[i, j]:.1f}%", ha="center", va="center", fontsize=8,
                        color="white" if arr[i, j] > 55 else "black")
        fig.colorbar(im, ax=ax, label="% of upstream class")
        ax.set_title("New QC Tiers vs. Upstream Week 1 qc_label")
        fig.tight_layout()
        p7 = plot_dir / "07_upstream_agreement.png"
        fig.savefig(p7, dpi=150)
        plt.close(fig)
        saved.append(str(p7))

    return saved


# ---------------------------------------------------------------------------
# CLI Commands
# ---------------------------------------------------------------------------

def cmd_inspect(args: argparse.Namespace) -> int:
    cfg = load_config(args.config)
    day_index, ds_stats = discover_day_index(
        Path(args.root), cfg, start=args.start, end=args.end, datasets_filter=args.datasets
    )
    print(f"=== Day-Aligned Dataset Registry ({len(day_index)} unique days) ===")
    for dname, st in ds_stats.items():
        if st["exists"]:
            print(f"  [{dname:<11}] matched={st['matched_files']:>4} | ignored={st['ignored_files']:>4} | {st['first_day']}..{st['last_day']}")
        else:
            print(f"  [{dname:<11}] MISSING DIR: {st['dir']}")
    if day_index:
        sample_day = next(iter(day_index))
        print(f"\nSample day: {sample_day} ({len(day_index[sample_day])} datasets matched)")
        for ds_name, p in day_index[sample_day].items():
            wanted = cfg["datasets"][ds_name].get("usecols", [])
            hdr = pd.read_csv(p, nrows=0).columns.tolist()
            missing = [c for c in wanted if c not in hdr]
            status = "OK" if not missing else f"MISSING COLS: {missing}"
            print(f"  [{ds_name:<11}] {p.name} -> {status}")
    return 0


def _write_summary_outputs(outdir: Path, cfg: Dict[str, Any], rule_meta: List[Dict[str, Any]], summary: Dict[str, Any]) -> None:
    pd.DataFrame(rule_meta).to_csv(outdir / "qc_flag_counts.csv", index=False)
    with open(outdir / "qc_summary.json", "w", encoding="utf-8") as fh:
        json.dump(summary, fh, indent=2, default=str)
    with open(outdir / "qc_config_snapshot.json", "w", encoding="utf-8") as fh:
        json.dump(cfg, fh, indent=2)


def _print_classification_summary(summary: Dict[str, Any], outdir: Path) -> None:
    print(f"\n=== QC Complete: {summary['total_profiles']:,} profiles ({summary['days_processed']} days) ===")
    print(f"  Rules evaluated: {summary['rules_evaluated']} | skipped (missing col): {summary['rules_skipped_missing_col']} | disabled: {summary['rules_disabled']}")
    print(f"  Table match %  : {summary['table_match_pct']}")
    for k, cnt in summary["class_counts"].items():
        print(f"  {k:<18}: {cnt:>10,}  ({summary['class_pcts'][k]:.2f}%)")
    for w in summary["warnings"]:
        print(f"  [WARNING] {w}")
    print(f"  Saved to       : {outdir}")


def _run_validation_outputs(
    compact: pd.DataFrame,
    cfg: Dict[str, Any],
    rule_meta: List[Dict[str, Any]],
    gt_df: Optional[pd.DataFrame],
    labels_path: str,
    val_dir: Path,
    no_plots: bool,
) -> None:
    val_dir.mkdir(parents=True, exist_ok=True)
    soft_k = int(cfg.get("classification", {}).get("soft_reject_count", 3))

    dist_df = compute_metric_distributions(compact, cfg)
    ablation_df = compute_rule_ablation(compact, rule_meta, soft_k)
    sweep_df = compute_sensitivity_sweep(compact, cfg)
    jac_df, cond_df = compute_cooccurrence(compact, rule_meta)
    strata_df = compute_stratified_audit(compact)
    up_mat_df, up_pass_df = compute_upstream_agreement(compact)

    dist_df.to_csv(val_dir / "metric_distributions.csv", index=False)
    ablation_df.to_csv(val_dir / "rule_ablation.csv", index=False)
    if not sweep_df.empty:
        sweep_df.to_csv(val_dir / "threshold_sensitivity.csv", index=False)
    if not jac_df.empty:
        jac_df.to_csv(val_dir / "flag_cooccurrence_jaccard.csv")
        cond_df.to_csv(val_dir / "flag_conditional_prob.csv")
    if not strata_df.empty:
        strata_df.to_csv(val_dir / "stratified_bias_audit.csv", index=False)
    if not up_mat_df.empty:
        up_mat_df.to_csv(val_dir / "upstream_agreement_matrix.csv")
    if not up_pass_df.empty:
        up_pass_df.to_csv(val_dir / "upstream_pass_comparison.csv", index=False)

    if gt_df is not None and not gt_df.empty:
        gt_rep = evaluate_ground_truth(gt_df, labels_path)
        with open(val_dir / "ground_truth_eval.json", "w", encoding="utf-8") as fh:
            json.dump(gt_rep, fh, indent=2)
        print("\n--- Ground Truth Evaluation ---")
        print(json.dumps(gt_rep, indent=2))

    plots = [] if no_plots else save_validation_plots(
        compact, ablation_df, sweep_df, jac_df, strata_df, up_mat_df, val_dir
    )

    print("\n--- Rule Ablation Summary ---")
    print(ablation_df[["rule_id", "severity", "status", "triggered_pct", "unique_triggers", "unique_rejects"]].to_string(index=False))

    if not up_pass_df.empty:
        print("\n--- Agreement vs. Upstream Week 1 Flags ---")
        print(up_pass_df[["upstream_flag", "new_keep_pct", "upstream_pass_pct", "agreement_pct", "f1_vs_upstream"]].to_string(index=False))

    if not strata_df.empty:
        warns = strata_df[strata_df["bias_warning"]]
        if not warns.empty:
            print("\n[BIAS WARNING] Strata with reject_pct > +15 pp above global average:")
            print(warns[["dimension", "stratum", "total", "reject_pct", "delta_vs_global_reject_pp"]].to_string(index=False))

    print(f"  Validation dir : {val_dir} ({len(plots)} plot(s))")


def cmd_classify(args: argparse.Namespace) -> int:
    cfg = load_config(args.config)
    outdir = Path(args.outdir) if args.outdir else (Path(args.root) / "qc_out")
    max_days = args.max_days if args.max_days > 0 else args.max_files
    _compact, rule_meta, summary, _gt = _run_day_pipeline(
        root=Path(args.root), cfg=cfg, outdir=outdir,
        start=args.start, end=args.end, datasets_filter=args.datasets,
        max_days=max_days, workers=args.workers, executor=args.executor,
        write_profiles=not args.no_write_profiles, split_by_year=args.split_by_year,
    )
    _write_summary_outputs(outdir, cfg, rule_meta, summary)
    _print_classification_summary(summary, outdir)
    return 0


def cmd_validate(args: argparse.Namespace) -> int:
    cfg = load_config(args.config)
    outdir = Path(args.outdir) if args.outdir else (Path(args.root) / "qc_out")
    max_days = args.max_days if args.max_days > 0 else args.max_files
    compact, rule_meta, summary, gt_df = _run_day_pipeline(
        root=Path(args.root), cfg=cfg, outdir=outdir,
        start=args.start, end=args.end, datasets_filter=args.datasets,
        max_days=max_days, workers=args.workers, executor=args.executor,
        write_profiles=False, split_by_year=False,
        labels_path=args.labels, label_col=args.label_col,
    )
    _write_summary_outputs(outdir, cfg, rule_meta, summary)
    _print_classification_summary(summary, outdir)
    _run_validation_outputs(compact, cfg, rule_meta, gt_df, args.labels, outdir / "validation", args.no_plots)
    return 0


def cmd_run(args: argparse.Namespace) -> int:
    cfg = load_config(args.config)
    outdir = Path(args.outdir) if args.outdir else (Path(args.root) / "qc_out")
    max_days = args.max_days if args.max_days > 0 else args.max_files
    compact, rule_meta, summary, gt_df = _run_day_pipeline(
        root=Path(args.root), cfg=cfg, outdir=outdir,
        start=args.start, end=args.end, datasets_filter=args.datasets,
        max_days=max_days, workers=args.workers, executor=args.executor,
        write_profiles=not args.no_write_profiles, split_by_year=args.split_by_year,
        labels_path=args.labels, label_col=args.label_col,
    )
    _write_summary_outputs(outdir, cfg, rule_meta, summary)
    _print_classification_summary(summary, outdir)
    _run_validation_outputs(compact, cfg, rule_meta, gt_df, args.labels, outdir / "validation", args.no_plots)
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Day-aligned COSMIC-2 QC classification & threshold validation (v2.0).")
    sub = p.add_subparsers(dest="cmd", required=True)

    def add_common(sp: argparse.ArgumentParser, is_run: bool = True):
        sp.add_argument("--root", default=r"C:\ionprf_data")
        sp.add_argument("--start", default=None, help="YYYY-MM-DD")
        sp.add_argument("--end", default=None, help="YYYY-MM-DD")
        sp.add_argument("--datasets", nargs="+", default=None, help="Subset of datasets (e.g. qc1 rough peaks)")
        sp.add_argument("--config", default=str(Path(__file__).resolve().parent / "qc_thresholds.json"))
        if is_run:
            sp.add_argument("--max-days", type=int, default=0, help="Limit number of days (quick testing)")
            sp.add_argument("--max-files", type=int, default=0, help="Alias for --max-days")
            sp.add_argument("--workers", type=positive_int, default=DEFAULT_WORKERS, help=f"Parallel day workers (default: {DEFAULT_WORKERS})")
            sp.add_argument("--executor", choices=["thread", "process"], default="thread")
            sp.add_argument("--outdir", default="", help="Default: <root>/qc_out")
            sp.add_argument("--split-by-year", action="store_true", help="Write classified_profiles_YYYY.csv.gz per year")
            sp.add_argument("--no-write-profiles", action="store_true", help="Skip writing full classified CSV (fast threshold tuning)")

    p_ins = sub.add_parser("inspect", help="Verify exact day-aligned file counts and column headers")
    add_common(p_ins, is_run=False)
    p_ins.set_defaults(func=cmd_inspect)

    p_cls = sub.add_parser("classify", help="Classify profiles and stream classified_profiles.csv.gz")
    add_common(p_cls)
    p_cls.set_defaults(func=cmd_classify)

    p_val = sub.add_parser("validate", help="Run exact validation suite without rewriting full CSV")
    add_common(p_val)
    p_val.add_argument("--labels", default="", help="Optional labeled ground-truth CSV")
    p_val.add_argument("--label-col", default="is_bad")
    p_val.add_argument("--no-plots", action="store_true")
    p_val.set_defaults(func=cmd_validate)

    p_run = sub.add_parser("run", help="Classify + write profiles + full validation in one pass")
    add_common(p_run)
    p_run.add_argument("--labels", default="", help="Optional labeled ground-truth CSV")
    p_run.add_argument("--label-col", default="is_bad")
    p_run.add_argument("--no-plots", action="store_true")
    p_run.set_defaults(func=cmd_run)

    return p


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())