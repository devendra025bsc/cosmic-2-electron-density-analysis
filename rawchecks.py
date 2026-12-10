"""Raw-array checks that Stage 1 does not cover (fill values, attribute ranges, array lengths, ...).

Prints, for every check, how many profiles hit it and an example file; checks with zero hits are
listed as "not found". Thresholds (3 km step, 100 km tangent jump, 10 exact zeros) are starting values.
"""
from __future__ import annotations

import json
import os
import tarfile
import time
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from datetime import datetime
from pathlib import Path

import numpy as np

from .common import FILL, bad, date_range, haversine_km, iter_profiles, open_profile, tar_path

ALL_CHECKS = ["UNREADABLE", "MISSING_VARS", "LENGTH_MISMATCH", "NMAX_MISMATCH", "NMAX_MISSING",
              "FILLATTR_UNEXPECTED", "NE_FILL_OR_NAN", "ALT_FILL_OR_NAN", "LATLON_FILL_AT_VALID_PTS",
              "NO_VALID_POINTS", "ALT_OUTSIDE_ATTR_RANGE", "LATLON_OUTSIDE_ATTR_RANGE", "CONSTANT_PROFILE",
              "ALL_NONPOSITIVE", "MORE_THAN_10_EXACT_ZEROS", "ALT_STEP_GT_3KM", "TANGENT_JUMP_GT_100KM",
              "TIME_ATTR_BAD", "CHECK_ERROR"]


def check_profile(buf: bytes) -> set:
    try:
        ds = open_profile(buf)
    except Exception:
        return {"UNREADABLE"}
    h = set()
    try:
        V = ds.variables
        names = ("MSL_alt", "ELEC_dens", "GEO_lat", "GEO_lon")
        if any(v not in V for v in names):
            return {"MISSING_VARS"}
        arr = {v: np.asarray(V[v][:], dtype="float64") for v in names}
        if len({x.size for x in arr.values()}) != 1:
            return {"LENGTH_MISMATCH"}
        alt, ne, lat, lon = (arr[v] for v in names)
        g = {k: ds.getncattr(k) for k in ds.ncattrs()}
        try:
            if int(g["nmax"]) != alt.size:
                h.add("NMAX_MISMATCH")
        except Exception:
            h.add("NMAX_MISSING")
        fv = getattr(V["ELEC_dens"], "_FillValue", None)
        if fv is None or float(fv) != FILL:
            h.add("FILLATTR_UNEXPECTED")
        if bad(ne).any():
            h.add("NE_FILL_OR_NAN")
        if bad(alt).any():
            h.add("ALT_FILL_OR_NAN")
        ok = ~bad(alt) & ~bad(ne)
        if (bad(lat[ok]) | bad(lon[ok])).any():
            h.add("LATLON_FILL_AT_VALID_PTS")
        if ok.sum() == 0:
            h.add("NO_VALID_POINTS")
            return h
        al, n, la, lo = alt[ok], ne[ok], lat[ok], lon[ok]
        if (al < 0).any() or (al > 9999).any():
            h.add("ALT_OUTSIDE_ATTR_RANGE")           # the file's valid_range for MSL_alt is 0..9999 km
        good = ~bad(la) & ~bad(lo)
        if (np.abs(la[good]) > 90).any() or (np.abs(lo[good]) > 180).any():
            h.add("LATLON_OUTSIDE_ATTR_RANGE")
        if np.ptp(n) == 0:
            h.add("CONSTANT_PROFILE")
        if n.max() <= 0:
            h.add("ALL_NONPOSITIVE")
        if (n == 0).sum() > 10:
            h.add("MORE_THAN_10_EXACT_ZEROS")
        if al.size > 1 and np.abs(np.diff(al)).max() > 3.0:
            h.add("ALT_STEP_GT_3KM")
        if good.sum() > 1:
            lg, og = la[good], lo[good]
            if haversine_km(lg[:-1], og[:-1], lg[1:], og[1:]).max() > 100.0:
                h.add("TANGENT_JUMP_GT_100KM")
        try:
            datetime(int(g["year"]), int(g["month"]), int(g["day"]), int(g["hour"]), int(g["minute"]))
        except Exception:
            h.add("TIME_ATTR_BAD")
    except Exception:
        h.add("CHECK_ERROR")
    finally:
        ds.close()
    return h


def do_day(tar):
    c, ex, n = Counter(), {}, 0
    try:
        for name, buf in iter_profiles(tar):
            n += 1
            for k in check_profile(buf):
                c[k] += 1
                ex.setdefault(k, [])
                if len(ex[k]) < 3:
                    ex[k].append(name)
    except Exception as e:
        return str(tar), n, c, ex, f"{type(e).__name__}: {e}"[:120]
    return str(tar), n, c, ex, ""


def run_rawchecks(a):
    root = Path(a.root)
    jobs, missing = [], []
    for d in date_range(a.start, a.end):
        t = tar_path(root, d)
        (jobs if t.exists() else missing).append(t)
    tot, nprof, ex_all, errs, t0 = Counter(), 0, {}, [], time.time()
    with ProcessPoolExecutor(max_workers=a.workers) as ex:
        for p, n, c, ex_, err in ex.map(do_day, jobs):
            nprof += n
            tot.update(c)
            for k, v in ex_.items():
                ex_all.setdefault(k, [])
                ex_all[k].extend([f"{Path(p).parent.parent.name}/{Path(p).parent.name}: {f}" for f in v][:max(0, 5 - len(ex_all[k]))])
            if err:
                errs.append((p, err))
    print(f"Days read: {len(jobs)}   Missing tarballs: {len(missing)}   Profiles: {nprof:,}   "
          f"{(time.time() - t0) / 60:.1f} min   Tarball errors: {len(errs)}")
    print("\nChecks WITH hits:")
    for k, v in sorted(tot.items(), key=lambda kv: -kv[1]):
        print(f"  {k:28s} {v:>10,}  {100 * v / max(nprof, 1):8.4f}%   e.g. {ex_all.get(k, [''])[0]}")
    print("\nChecks with ZERO hits (not found in this dataset):", [k for k in ALL_CHECKS if k not in tot] or "none")
    if errs:
        print("Tarball errors:", errs[:5])
    out = root / "integrity_extra.json"
    out.write_text(json.dumps({"profiles": nprof, "counts": dict(tot), "examples": ex_all}, indent=2))
    print("Saved:", out)
