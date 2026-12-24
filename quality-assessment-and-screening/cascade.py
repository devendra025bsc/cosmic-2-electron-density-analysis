"""Sequential integrity cascade: how many profiles each rule removes, applied in order.

Needs the Stage 1 output (`screen`) and `integrity_detail.csv.gz` (`detail`) for the same date range.
Writes the REJECT list (<root>/integrity_rejects.csv); a later stage loads all profiles and drops
these (tar_day, file) pairs. Rules and thresholds are the analyst's proposal, not literature values.
"""
from __future__ import annotations

from collections import Counter
from pathlib import Path

import pandas as pd

from .common import NAME_RE, date_range, parse_date, qc1_path
from .screen import FLAGS

RULES = [
    ("STRUCTURAL", ("UNREADABLE", "MISSING_VARS", "ALT_NONMONO", "ALT_DUP", "ALT_GAP", "BAD_LATLON")),
    ("EMPTY_OR_TOO_FEW", ("EMPTY", "TOO_FEW")),
    ("COVERAGE", ("LOW_BOT", "LOW_TOP", "LOW_VALID_FRAC")),
    ("INVALID_DENSITY", ("OUT_OF_VALID_RANGE", "IMPLAUSIBLE_HIGH")),
]
ORDER = ["OUTSIDE_WINDOW"] + [r[0] for r in RULES] + ["FILL_IN_FREGION", "DUPLICATE"]
COVARIATES = ("PEAK_AT_EDGE", "HAS_NEG", "LARGE_DRIFT")
CATS = ("cat_fill", "cat_negalt", "cat_step3", "cat_jump")


def run_cascade(a):
    root = Path(a.root)
    w0 = pd.Timestamp(parse_date(a.start))
    w1 = pd.Timestamp(parse_date(a.end)) + pd.Timedelta(days=1)     # window = [start, end + 1 day)
    masks = [(n, sum(FLAGS[k] for k in ks)) for n, ks in RULES]

    D = pd.read_csv(root / "integrity_detail.csv.gz")
    for c in CATS:
        D[c] = D[c].astype(str).eq("True") if c in D else False
    if "fill_in_F" not in D:
        D["fill_in_F"] = 0
    groups = {k: g for k, g in D.groupby("tar_day")}

    rejects, cnt, ycnt, cov, neg_outcome = [], Counter(), Counter(), Counter(), Counter()
    n_all = n_kept = 0
    for d in date_range(a.start, a.end):
        p = qc1_path(root, d)
        if not p.exists():
            print("MISSING QC1 FILE:", d)
            continue
        x = pd.read_csv(p, usecols=["tar_day", "file", "time", "flags", "n_valid"])
        n_all += len(x)
        fl = x["flags"].fillna(0).astype("int64")
        t = pd.to_datetime(x["time"], errors="coerce")
        reason = pd.Series("", index=x.index, dtype=object)
        reason.loc[t.isna() | (t < w0) | (t >= w1)] = "OUTSIDE_WINDOW"
        for name, mask in masks:
            reason.loc[(reason == "") & ((fl & mask) > 0)] = name

        g = groups.get(f"{d.year}_{d.timetuple().tm_yday:03d}")
        sets = {c: (set(g.loc[g[c], "file"]) if g is not None else set()) for c in CATS}
        fill_f = set(g.loc[g["fill_in_F"].fillna(0) > 0, "file"]) if g is not None else set()
        reason.loc[(reason == "") & x["file"].isin(fill_f)] = "FILL_IN_FREGION"

        m = x["file"].str.extract(NAME_RE)
        key = t.astype(str) + "|" + m[0].fillna("?") + "|" + m[1].fillna("?") + m[2].fillna("?")
        live = x[reason == ""].assign(key=key[reason == ""])
        live = live.sort_values(["key", "n_valid", "file"], ascending=[True, False, True])
        dup = live.duplicated("key", keep="first")      # keep the copy with more valid points
        reason.loc[dup[dup].index] = "DUPLICATE"

        rej = reason != ""
        for r, k in reason[rej].value_counts().items():
            cnt[r] += int(k)
            ycnt[(r, d.year)] += int(k)
        if rej.any():
            rejects.append(x.loc[rej, ["tar_day", "file"]].assign(reason=reason[rej]))
        kept = ~rej
        n_kept += int(kept.sum())
        for k in COVARIATES:
            cov[k] += int(((fl & FLAGS[k]) > 0)[kept].sum())
        for c in CATS:
            cov[c] += int(x.loc[kept, "file"].isin(sets[c]).sum())
        for r in reason[x["file"].isin(sets["cat_negalt"])]:
            neg_outcome[r or "KEPT"] += 1

    print(f"Profiles read: {n_all:,}\n")
    print(f"{'step':20s}{'removed':>10s}{'remaining':>13s}")
    left = n_all
    for r in ORDER:
        left -= cnt[r]
        print(f"{r:20s}{cnt[r]:>10,}{left:>13,}")
    print(f"TOTAL removed: {n_all - left:,} ({100 * (n_all - left) / max(n_all, 1):.3f}%)   "
          f"Kept: {n_kept:,}   Consistent: {left == n_kept}")
    if ycnt:
        Y = pd.DataFrame([{"reason": r, "year": y, "n": v} for (r, y), v in ycnt.items()])
        print("\nRemoved by year:\n", Y.pivot_table(index="reason", columns="year", values="n", aggfunc="sum",
                                                    fill_value=0).reindex(ORDER).fillna(0).astype(int).to_string())
    print("\nKept profiles that carry a covariate / detail flag (kept, not rejected):")
    for k, v in sorted(cov.items(), key=lambda kv: -kv[1]):
        print(f"  {k:12s} {v:>10,}  {100 * v / max(n_kept, 1):7.3f}%")
    print("\nNegative-altitude profiles by outcome:", dict(neg_outcome))
    R = pd.concat(rejects, ignore_index=True) if rejects else pd.DataFrame(columns=["tar_day", "file", "reason"])
    out = root / "integrity_rejects.csv"
    R.to_csv(out, index=False)
    print("\nReject list:", out, f"({len(R):,} rows)")
