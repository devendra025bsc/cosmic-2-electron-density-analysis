"""Stage 1: per-profile structural screen with bit flags (streamed from tarballs, nothing extracted).

Writes one gzipped CSV per day: <root>/qc1/YYYY/ionPrf_qc1_YYYY_DDD.csv.gz  (resumable).
Thresholds below are STARTING VALUES chosen by the analyst, not published literature values,
except OUT_OF_VALID_RANGE, which uses the file's own `valid_range` attribute. Tune them on your
own distributions.
"""
from __future__ import annotations

import logging
import os
import time
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import numpy as np
import pandas as pd

from .common import (bad, date_range, fnum, haversine_km, iter_profiles, open_profile, profile_time,
                     qc1_path, tar_day_label, tar_path)

log = logging.getLogger("screen")

FLAGS = dict(UNREADABLE=1, MISSING_VARS=2, EMPTY=4, TOO_FEW=8, ALT_NONMONO=16, ALT_DUP=32, ALT_GAP=64,
             LOW_BOT=128, LOW_TOP=256, LOW_VALID_FRAC=512, PEAK_AT_EDGE=1024, OUT_OF_VALID_RANGE=2048,
             IMPLAUSIBLE_HIGH=4096, BAD_LATLON=8192, LARGE_DRIFT=16384, HAS_NEG=32768, PEAK_MISMATCH=65536)
# Covariates / context only. They are NOT structural defects and do not trigger a reject.
INFORMATIONAL = ("HAS_NEG", "LARGE_DRIFT", "PEAK_AT_EDGE", "PEAK_MISMATCH")
HARD_FLAGS = tuple(k for k in FLAGS if k not in INFORMATIONAL)
HARD_MASK = sum(FLAGS[k] for k in HARD_FLAGS)

MIN_POINTS = 50           # valid points per profile
MAX_GAP_KM = 10.0         # largest allowed altitude step
MIN_BOTTOM_KM = 150.0     # lowest valid altitude must be <= this
MIN_TOP_KM = 400.0        # highest valid altitude must be >= this
WINDOW_KM = (100.0, 500.0)
MIN_VALID_FRAC = 0.9      # valid fraction inside WINDOW_KM
EDGE_N = 3                # peak within N samples of a window edge
MAX_NE_CM3 = 1e7          # density sanity bound, el/cm3
MAX_DRIFT_KM = 1500.0     # tangent-point drift (informational)
PEAK_REL_TOL = 0.2        # |sampled peak - reported edmax| / edmax (informational)


def screen_profile(name: str, buf: bytes) -> dict:
    rec = {"file": name, "flags": 0}
    try:
        ds = open_profile(buf)
    except Exception:
        rec["flags"] |= FLAGS["UNREADABLE"]
        rec["structural_fail"] = True
        return rec
    try:
        need = ("MSL_alt", "ELEC_dens", "GEO_lat", "GEO_lon")
        if any(v not in ds.variables for v in need):
            rec["flags"] |= FLAGS["MISSING_VARS"]
            return rec

        def get(v):
            a = np.asarray(ds.variables[v][:], dtype="float64")
            a[bad(a)] = np.nan
            return a

        alt, ne, lat, lon = (get(v) for v in need)
        g = {k: ds.getncattr(k) for k in ds.ncattrs()}
        ev = ds.variables["ELEC_dens"]
        rec["units"] = str(getattr(ev, "units", ""))
        vr = getattr(ev, "valid_range", None)
        t = profile_time(g)
        rec["time"] = t.isoformat() if t is not None else ""
        for k in ("occulting_sat_id", "setting", "edmax", "edmaxalt", "edmaxlat", "edmaxlon", "edmaxlct",
                  "critfreq", "topfit", "tec0", "tec1", "smear"):
            rec[k] = fnum(g.get(k))

        ok = np.isfinite(alt) & np.isfinite(ne)
        rec["n_total"], rec["n_valid"] = int(alt.size), int(ok.sum())
        if rec["n_valid"] == 0:
            rec["flags"] |= FLAGS["EMPTY"]
            return rec
        if rec["n_valid"] < MIN_POINTS:
            rec["flags"] |= FLAGS["TOO_FEW"]
        a, n, la, lo = alt[ok], ne[ok], lat[ok], lon[ok]

        d = np.diff(a)
        if d.size:
            if np.any(d == 0):
                rec["flags"] |= FLAGS["ALT_DUP"]
            if not (np.all(d >= 0) or np.all(d <= 0)):
                rec["flags"] |= FLAGS["ALT_NONMONO"]
            rec["max_gap_km"], rec["median_dz_km"] = float(np.max(np.abs(d))), float(np.median(np.abs(d)))
            if rec["max_gap_km"] > MAX_GAP_KM:
                rec["flags"] |= FLAGS["ALT_GAP"]
        o = np.argsort(a)
        a, n, la, lo = a[o], n[o], la[o], lo[o]
        rec["alt_min"], rec["alt_max"] = float(a[0]), float(a[-1])
        if a[0] > MIN_BOTTOM_KM:
            rec["flags"] |= FLAGS["LOW_BOT"]
        if a[-1] < MIN_TOP_KM:
            rec["flags"] |= FLAGS["LOW_TOP"]

        tot = np.isfinite(alt) & (alt >= WINDOW_KM[0]) & (alt <= WINDOW_KM[1])
        rec["valid_frac_win"] = float((tot & np.isfinite(ne)).sum() / tot.sum()) if tot.sum() else 0.0
        if rec["valid_frac_win"] < MIN_VALID_FRAC:
            rec["flags"] |= FLAGS["LOW_VALID_FRAC"]

        w = (a >= WINDOW_KM[0]) & (a <= WINDOW_KM[1])
        if w.sum() >= 2:
            idx = np.flatnonzero(w)
            k = idx[np.argmax(n[w])]
            rec["peak_alt_km"], rec["peak_ne_cm3"] = float(a[k]), float(n[k])
            if k - idx[0] < EDGE_N or idx[-1] - k < EDGE_N:
                rec["flags"] |= FLAGS["PEAK_AT_EDGE"]
            e = rec["edmax"]
            if np.isfinite(e) and e > 0:
                rec["peak_rel_diff"] = abs(n[k] - e) / e
                if rec["peak_rel_diff"] > PEAK_REL_TOL:
                    rec["flags"] |= FLAGS["PEAK_MISMATCH"]

        if vr is not None and len(vr) == 2 and (np.any(n < vr[0]) or np.any(n > vr[1])):
            rec["flags"] |= FLAGS["OUT_OF_VALID_RANGE"]
        if np.max(n) > MAX_NE_CM3:
            rec["flags"] |= FLAGS["IMPLAUSIBLE_HIGH"]
        rec["n_neg"], rec["min_ne_cm3"] = int((n < 0).sum()), float(np.min(n))
        if rec["n_neg"]:
            rec["flags"] |= FLAGS["HAS_NEG"]

        if np.nanmax(np.abs(la)) > 90 or np.nanmin(lo) < -180 or np.nanmax(lo) > 360:
            rec["flags"] |= FLAGS["BAD_LATLON"]
        else:
            rec["drift_km"] = float(haversine_km(la[0], lo[0], la[-1], lo[-1]))
            if rec["drift_km"] > MAX_DRIFT_KM:
                rec["flags"] |= FLAGS["LARGE_DRIFT"]
    except Exception as e:
        rec["flags"] |= FLAGS["UNREADABLE"]
        rec["note"] = f"{type(e).__name__}: {e}"[:100]
    finally:
        ds.close()
        rec["structural_fail"] = bool(rec["flags"] & HARD_MASK)
    return rec


def screen_day(job):
    tar, out, max_profiles = job
    rows = []
    try:
        for name, buf in iter_profiles(tar):
            rows.append(screen_profile(name, buf))
            if max_profiles and len(rows) >= max_profiles:
                break
    except Exception as e:
        return str(tar), "ERROR", f"{type(e).__name__}: {e}"[:150], len(rows)
    df = pd.DataFrame(rows)
    df.insert(0, "tar_day", tar_day_label(tar))
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.parent / (out.name + ".tmp")
    df.to_csv(tmp, index=False, compression="gzip", float_format="%.6g")
    os.replace(tmp, out)
    return str(tar), "OK", "", len(df)


def run_screen(a):
    root, jobs, missing = Path(a.root), [], []
    for d in date_range(a.start, a.end):
        tar, out = tar_path(root, d), qc1_path(root, d)
        if out.exists():
            continue
        (jobs if tar.exists() else missing).append((tar, out, a.max_profiles) if tar.exists() else str(tar))
    if a.max_days:
        jobs = jobs[:a.max_days]
    log.info("%d day(s) to process, %d tarball(s) missing", len(jobs), len(missing))
    errs, t0 = [], time.time()
    with ProcessPoolExecutor(max_workers=a.workers) as ex:
        for i, (p, st, msg, n) in enumerate(ex.map(screen_day, jobs), 1):
            log.info("[%d/%d] %s %s %d profiles %s", i, len(jobs), Path(p).name, st, n, msg)
            if st != "OK":
                errs.append((p, msg))
    log.info("Done in %.1f min. Errors: %d", (time.time() - t0) / 60, len(errs))
    if errs or missing:
        (root / "qc1_errors.txt").write_text(
            "\n".join([f"ERROR {p} {m}" for p, m in errs] + [f"MISSING {p}" for p in missing]))
        log.warning("See %s", root / "qc1_errors.txt")


def run_summary(a):
    root, parts = Path(a.root), []
    for d in date_range(a.start, a.end):
        p = qc1_path(root, d)
        if p.exists():
            parts.append(pd.read_csv(p))
    if not parts:
        print("No QC1 files found.")
        return
    df = pd.concat(parts, ignore_index=True)
    df["time"] = pd.to_datetime(df["time"], errors="coerce")
    fl = df["flags"].fillna(0).astype("int64")
    print(f"Profiles: {len(df):,}   Days: {len(parts)}   Occultation time: {df['time'].min()} .. {df['time'].max()}")
    print("Units seen:", df["units"].value_counts(dropna=False).to_dict())
    print(f"Profiles with a hard flag: {((fl & HARD_MASK) > 0).mean() * 100:.3f}%")
    print("\nFlag rates (%):")
    for k, v in FLAGS.items():
        print(f"  {k:20s} {((fl & v) > 0).mean() * 100:8.4f}   {'info' if k in INFORMATIONAL else 'HARD'}")
