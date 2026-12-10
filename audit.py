"""Exact flag counts, coverage quantiles and low-volume days, computed from the Stage 1 output only."""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

from .common import date_range, qc1_path
from .screen import FLAGS, HARD_FLAGS, HARD_MASK, INFORMATIONAL

COLS = ["tar_day", "file", "time", "flags", "n_total", "n_valid", "max_gap_km", "median_dz_km",
        "alt_min", "alt_max", "valid_frac_win"]
NUMC = ["n_total", "n_valid", "max_gap_km", "median_dz_km", "alt_min", "alt_max", "valid_frac_win"]


def run_audit(a):
    root = Path(a.root)
    cnt = {k: 0 for k in FLAGS}
    num = {c: [] for c in NUMC}
    n_prof = n_days = n_hard = time_missing = fill_prof = fill_pts = 0
    daily = []
    for d in date_range(a.start, a.end):
        p = qc1_path(root, d)
        if not p.exists():
            print("MISSING QC1 FILE:", d)
            continue
        x = pd.read_csv(p).reindex(columns=COLS)
        n_days += 1
        n_prof += len(x)
        daily.append((d.isoformat(), len(x)))
        fl = x["flags"].fillna(0).astype("int64")
        for k, v in FLAGS.items():
            cnt[k] += int(((fl & v) > 0).sum())
        n_hard += int(((fl & HARD_MASK) > 0).sum())
        miss = (x["n_total"] - x["n_valid"]).fillna(0)
        fill_prof += int((miss > 0).sum())
        fill_pts += int(miss.sum())
        time_missing += int(x["time"].isna().sum())
        for c in NUMC:
            num[c].append(x[c].to_numpy(dtype="float32"))
    if not n_prof:
        print("No QC1 files found.")
        return
    print(f"QC1 days read: {n_days}   Profiles: {n_prof:,}")
    print("\nExact flag counts:")
    for k, v in sorted(cnt.items(), key=lambda kv: -kv[1]):
        print(f"  {k:20s} {v:>10,}  {100 * v / n_prof:8.4f}%   {'info' if k in INFORMATIONAL else 'HARD'}")
    print(f"\nProfiles with at least one HARD flag: {n_hard:,} ({100 * n_hard / n_prof:.3f}%)")
    print(f"Profiles with fill/NaN points: {fill_prof:,}   total points: {fill_pts:,}")
    print(f"Profiles with missing time attribute: {time_missing:,}")
    qs = [0, 0.001, 0.01, 0.5, 0.99, 0.999, 1]
    print("\nQuantiles (min, 0.1%, 1%, 50%, 99%, 99.9%, max):")
    for c in NUMC:
        arr = np.concatenate(num[c])
        print(f"  {c:15s}", "  ".join(f"{np.nanquantile(arr, q):.4g}" for q in qs))
    g = np.concatenate(num["max_gap_km"])
    print("\nProfiles with max altitude gap above:", {t: int(np.nansum(g > t)) for t in (3, 5, 10, 20)}, "km")
    dd = pd.DataFrame(daily, columns=["date", "n"])
    med = dd["n"].median()
    low = dd[dd["n"] < 0.5 * med]
    print(f"\nMedian profiles/day: {med:.0f}   Days below 50% of median: {len(low)}")
    print("Low days by month:", low["date"].str[:7].value_counts().sort_index().to_dict())
