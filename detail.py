"""Detail table for four problem types: fill values, negative altitude, steps > 3 km, tangent jumps > 100 km.

Writes <root>/integrity_detail.csv.gz with one row per affected profile (where in altitude the problem
sits, how large it is), so you can decide whether it touches the F region.
"""
from __future__ import annotations

import time
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import numpy as np
import pandas as pd

from .common import bad, date_range, haversine_km, iter_profiles, open_profile, tar_day_label, tar_path

CATS = ["cat_fill", "cat_negalt", "cat_step3", "cat_jump"]


def analyze(name: str, buf: bytes, tar_day: str):
    try:
        ds = open_profile(buf)
    except Exception:
        return None
    try:
        V = ds.variables
        alt, ne, lat, lon = (np.asarray(V[v][:], dtype="float64") for v in ("MSL_alt", "ELEC_dens", "GEO_lat", "GEO_lon"))
        rec = {"tar_day": tar_day, "file": name, "n_total": int(alt.size)}
        nf = bad(ne)
        rec["cat_fill"] = bool(nf.any())
        rec["n_fill"] = int(nf.sum())
        fa = alt[nf & ~bad(alt)]
        if fa.size:
            rec["fill_alt_min"], rec["fill_alt_max"] = float(fa.min()), float(fa.max())
            rec["fill_in_F"] = int(((fa >= 150) & (fa <= 500)).sum())
        ok = ~bad(alt) & ~bad(ne)
        rec["cat_negalt"] = rec["cat_step3"] = rec["cat_jump"] = False
        if ok.any():
            al, la, lo = alt[ok], lat[ok], lon[ok]
            rec["min_alt"] = float(al.min())
            rec["n_negalt"] = int((al < 0).sum())
            rec["cat_negalt"] = bool(rec["n_negalt"] > 0 or (al > 9999).any())
            if al.size > 1:
                d = np.abs(np.diff(al))
                k = int(np.argmax(d))
                rec["gap_max_km"], rec["gap_alt_km"] = float(d[k]), float(min(al[k], al[k + 1]))
                rec["cat_step3"] = bool(d[k] > 3.0)
                good = ~bad(la) & ~bad(lo)
                lg, og, ag = la[good], lo[good], al[good]
                if lg.size > 1:
                    j = haversine_km(lg[:-1], og[:-1], lg[1:], og[1:])
                    kj = int(np.argmax(j))
                    rec["jump_max_km"], rec["jump_alt_km"] = float(j[kj]), float(ag[kj + 1])
                    rec["n_jumps"] = int((j > 100).sum())
                    rec["cat_jump"] = bool(j[kj] > 100)
        return rec if any(rec[c] for c in CATS) else None
    except Exception:
        return None
    finally:
        ds.close()


def do_day(tar):
    tday = tar_day_label(tar)
    recs, n = [], 0
    for name, buf in iter_profiles(tar):
        n += 1
        r = analyze(name, buf, tday)
        if r:
            recs.append(r)
    return tday, n, recs


def _q(s):
    s = s.dropna()
    return "n=0" if s.empty else "  ".join(f"p{p}={s.quantile(p / 100):.4g}" for p in (0, 10, 50, 90, 99, 100))


def run_detail(a):
    root = Path(a.root)
    jobs = [tar_path(root, d) for d in date_range(a.start, a.end) if tar_path(root, d).exists()]
    recs, tot, t0 = [], Counter(), time.time()
    with ProcessPoolExecutor(max_workers=a.workers) as ex:
        for tday, n, r in ex.map(do_day, jobs):
            tot[tday[:4]] += n
            recs.extend(r)
    df = pd.DataFrame(recs)
    for c in CATS:                      # guarantee the columns exist even if nothing was found
        if c not in df:
            df[c] = False
    out = root / "integrity_detail.csv.gz"
    df.to_csv(out, index=False, compression="gzip", float_format="%.6g")
    N = sum(tot.values())
    print(f"Days: {len(jobs)}  Profiles: {N:,}  Affected profiles: {len(df):,}  {(time.time() - t0) / 60:.1f} min")
    for c in CATS:
        print(f"  {c:12s} {int(df[c].sum()):>9,}  {100 * df[c].sum() / max(N, 1):.4f}%")
    if len(df):
        print("Overlaps:\n", df.groupby(CATS).size().to_string())
        f = df[df["cat_fill"]]
        if len(f):
            print(f"\nFILL profiles: {len(f)}  n_fill: {_q(f['n_fill'])}")
            print(f"  with fill points inside 150-500 km: {int((f['fill_in_F'].fillna(0) > 0).sum())}")
            print("  fill_alt_min:", _q(f["fill_alt_min"]), "\n  fill_alt_max:", _q(f["fill_alt_max"]))
        n_ = df[df["cat_negalt"]]
        if len(n_):
            print(f"\nNEGATIVE-ALTITUDE profiles: {len(n_)}  min_alt: {_q(n_['min_alt'])}")
            print("  by year:", n_["tar_day"].str[:4].value_counts().sort_index().to_dict())
        s = df[df["cat_step3"]]
        if len(s):
            print(f"\nSTEP > 3 km profiles: {len(s)}  gap_max_km: {_q(s['gap_max_km'])}")
            print(f"  gaps located in 150-500 km: {int(s['gap_alt_km'].between(150, 500).sum())}")
        j = df[df["cat_jump"]]
        if len(j):
            print(f"\nTANGENT-JUMP profiles: {len(j)}  jump_max_km: {_q(j['jump_max_km'])}")
            print(f"  altitude of the largest jump: {_q(j['jump_alt_km'])}")
            print("  rate by year (%):", {y: round(100 * (j['tar_day'].str[:4] == y).sum() / tot[y], 3) for y in sorted(tot)})
    print("Saved:", out)
