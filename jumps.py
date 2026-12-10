"""Count EVERY tangent-point jump > 100 km (not just the largest per profile) by altitude band.

Answers: do jumps occur only at the top of the profile, or also inside the F region (150-500 km)?
"""
from __future__ import annotations

import time
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import numpy as np

from .common import bad, date_range, haversine_km, iter_profiles, open_profile, tar_path

EDGES = [0, 100, 150, 500, 600, 1e9]
LABS = ["<100", "100-150", "150-500", "500-600", ">600"]


def do_day(tar):
    c, nprof, with_jump, with_jump_f, ex = Counter(), 0, 0, 0, []
    for name, buf in iter_profiles(tar):
        nprof += 1
        try:
            ds = open_profile(buf)
        except Exception:
            continue
        try:
            V = ds.variables
            alt, ne, lat, lon = (np.asarray(V[v][:], dtype="float64") for v in ("MSL_alt", "ELEC_dens", "GEO_lat", "GEO_lon"))
            ok = ~bad(alt) & ~bad(ne)
            al, la, lo = alt[ok], lat[ok], lon[ok]
            good = ~bad(la) & ~bad(lo)
            lg, og, ag = la[good], lo[good], al[good]
            if lg.size > 1:
                h = haversine_km(lg[:-1], og[:-1], lg[1:], og[1:]) > 100
                if h.any():
                    with_jump += 1
                    aj = ag[1:][h]
                    for lab, a0, a1 in zip(LABS, EDGES[:-1], EDGES[1:]):
                        c[lab] += int(((aj >= a0) & (aj < a1)).sum())
                    if ((aj >= 150) & (aj <= 500)).any():
                        with_jump_f += 1
                        if len(ex) < 5:
                            ex.append(name)
        except Exception:
            pass
        finally:
            ds.close()
    return nprof, with_jump, with_jump_f, c, ex


def run_jumps(a):
    root = Path(a.root)
    jobs = [tar_path(root, d) for d in date_range(a.start, a.end) if tar_path(root, d).exists()]
    N = WJ = WJF = 0
    tot, exs, t0 = Counter(), [], time.time()
    with ProcessPoolExecutor(max_workers=a.workers) as ex:
        for n, wj, wjf, c, e in ex.map(do_day, jobs):
            N += n
            WJ += wj
            WJF += wjf
            tot.update(c)
            exs.extend(e[:max(0, 5 - len(exs))])
    print(f"Days: {len(jobs)}  Profiles: {N:,}  {(time.time() - t0) / 60:.1f} min")
    print(f"Profiles with at least one >100 km jump anywhere : {WJ:,}")
    print(f"Profiles with at least one >100 km jump at 150-500 km: {WJF:,}")
    print("All individual jumps by altitude of the later sample:", {k: tot[k] for k in LABS})
    print("Examples with an F-region jump:", exs or "none")
