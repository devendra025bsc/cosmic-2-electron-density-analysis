"""Shared constants and helpers."""
from __future__ import annotations

import os
import re
import tarfile
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Iterator, List, Tuple

import numpy as np

FILL = -999.0            # _FillValue used by CDAAC ionPrf files
STREAM = "provisional"   # the only public stream that contains ionPrf (checked 2026-12)
# File names look like ionPrf_C2E1.2022.001.00.00.G07_0001.0001_nc  -> (LEO, constellation, PRN)
NAME_RE = re.compile(r"^ionPrf_([A-Z0-9]+)\.\d{4}\.\d{3}\.\d{2}\.\d{2}\.([A-Z])(\d+)_")


def default_root() -> Path:
    """Data root: $IONPRF_ROOT if set, otherwise ./data."""
    return Path(os.environ.get("IONPRF_ROOT", "data"))


def parse_date(s: str) -> date:
    return datetime.strptime(s, "%Y-%m-%d").date()


def date_range(start: str, end: str) -> List[date]:
    d0, d1 = parse_date(start), parse_date(end)
    return [d0 + timedelta(days=i) for i in range((d1 - d0).days + 1)]


def tar_path(root: Path, d: date, stream: str = STREAM) -> Path:
    doy = d.timetuple().tm_yday
    return Path(root) / "tarballs" / stream / str(d.year) / f"{doy:03d}" / f"ionPrf_prov1_{d.year}_{doy:03d}.tar.gz"


def qc1_path(root: Path, d: date) -> Path:
    return Path(root) / "qc1" / str(d.year) / f"ionPrf_qc1_{d.year}_{d.timetuple().tm_yday:03d}.csv.gz"


def tar_day_label(path) -> str:
    """'.../ionPrf_prov1_2022_001.tar.gz' -> '2022_001'."""
    return Path(path).name.split("prov1_")[-1].replace(".tar.gz", "")


def bad(x: np.ndarray) -> np.ndarray:
    """True where a value is NaN/Inf or equals the fill value."""
    return ~np.isfinite(x) | np.isclose(x, FILL)


def haversine_km(lat1, lon1, lat2, lon2):
    p1, p2 = np.radians(lat1), np.radians(lat2)
    a = np.sin((p2 - p1) / 2) ** 2 + np.cos(p1) * np.cos(p2) * np.sin(np.radians(lon2 - lon1) / 2) ** 2
    return 2 * 6371.0 * np.arcsin(np.sqrt(np.clip(a, 0, 1)))


def open_profile(buf: bytes):
    """Open a NetCDF profile held in memory. Raw values are kept (no auto masking)."""
    import netCDF4 as nc
    ds = nc.Dataset("mem.nc", mode="r", memory=buf)
    ds.set_auto_maskandscale(False)
    return ds


def iter_profiles(tar_file) -> Iterator[Tuple[str, bytes]]:
    """Yield (file name, bytes) for each profile in a tarball, without extracting to disk."""
    with tarfile.open(tar_file, "r:gz") as tf:
        for m in tf:
            if m.isfile():
                yield os.path.basename(m.name), tf.extractfile(m).read()


def fnum(x) -> float:
    try:
        return float(x)
    except Exception:
        return float("nan")


def profile_time(g: dict):
    """Occultation time from global attributes (the day folder is NOT the occultation date)."""
    import pandas as pd
    try:
        return (pd.Timestamp(int(g["year"]), int(g["month"]), int(g["day"]), int(g["hour"]), int(g["minute"]))
                + pd.Timedelta(seconds=fnum(g.get("second", 0))))
    except Exception:
        return None
