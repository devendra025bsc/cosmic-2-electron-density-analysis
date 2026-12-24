"""Inventory the CDAAC server and download ionPrf tarballs (resumable, verified)."""
from __future__ import annotations

import csv
import hashlib
import json
import logging
import os
import re
import shutil
import tarfile
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta, timezone
from html import unescape
from pathlib import Path

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from .common import date_range, tar_path

log = logging.getLogger("download")
BASES = {
    "provisional": "https://data.cosmic.ucar.edu/gnss-ro/cosmic2/provisional/spaceWeather/level2",
    "postProc": "https://data.cosmic.ucar.edu/gnss-ro/cosmic2/postProc/level2",
    "rapid": "https://data.cosmic.ucar.edu/gnss-ro/cosmic2/rapid/level2",
}
HREF = re.compile(r'href="([^"?][^"]*)"', re.I)
SIZE = re.compile(r"\d{2}-\w{3}-\d{4}\s+\d{2}:\d{2}\s+([\d.]+[KMGT]?)\s*$")
UNIT = {"K": 1e3, "M": 1e6, "G": 1e9, "T": 1e12}


def make_session() -> requests.Session:
    s = requests.Session()
    retry = Retry(total=5, backoff_factor=2, status_forcelist=(429, 500, 502, 503, 504))
    s.mount("https://", HTTPAdapter(max_retries=retry))
    s.headers["User-Agent"] = "ionprf-integrity/1.0 (academic use)"
    return s


def list_dir(s, url):
    """[(name, approx_bytes|None)] for a directory index page; None on 404."""
    r = s.get(url, timeout=60)
    if r.status_code == 404:
        return None
    r.raise_for_status()
    out = []
    for line in r.text.splitlines():
        m = HREF.search(line)
        if not m:
            continue
        name = unescape(m.group(1))
        if name.startswith(("/", "..", "http")):
            continue
        tail = re.sub(r"<[^>]+>", " ", line).strip()
        sz = None
        m2 = SIZE.search(tail)
        if m2:
            t = m2.group(1)
            sz = float(t[:-1]) * UNIT[t[-1]] if t[-1] in UNIT else float(t)
        out.append((name, sz))
    return out


def day_files(s, stream: str, d: date):
    doy = d.timetuple().tm_yday
    url = f"{BASES[stream]}/{d.year}/{doy:03d}/"
    ls = list_dir(s, url)
    if not ls:
        return []
    return [(url + n, sz) for n, sz in ls if n.startswith("ionPrf") and n.endswith((".tar.gz", ".tgz"))]


# ------------------------------------------------------------------ inventory
def run_inventory(a):
    s = make_session()
    rows = []
    for y in range(a.start_year, a.end_year + 1):
        ls = list_dir(s, f"{BASES[a.stream]}/{y}/")
        if ls is None:
            log.warning("Year %d not on server", y)
            continue
        doys = sorted(int(n[:3]) for n, _ in ls if re.fullmatch(r"\d{3}/", n))
        log.info("Year %d: %d day folders, scanning...", y, len(doys))

        def scan(doy, y=y):
            d = date(y, 1, 1) + timedelta(days=doy - 1)
            try:
                fl = day_files(make_session(), a.stream, d)
            except Exception as e:
                return [(d, None, None, f"error: {e}")]
            return [(d, u.rsplit("/", 1)[-1], sz, "") for u, sz in fl] or [(d, None, None, "no ionPrf")]

        with ThreadPoolExecutor(max_workers=a.workers) as ex:
            for res in ex.map(scan, doys):
                rows.extend(res)

    path = Path(a.out_csv)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["stream", "date", "year", "doy", "file", "approx_bytes", "note"])
        for d, fn, sz, note in rows:
            w.writerow([a.stream, d.isoformat(), d.year, d.timetuple().tm_yday, fn or "", sz or "", note])
    have = sorted({d for d, fn, _, _ in rows if fn})
    print(f"Stream: {a.stream}")
    if not have:
        print("No ionPrf files found in the scanned range.")
        return
    gaps = sorted({have[0] + timedelta(days=i) for i in range((have[-1] - have[0]).days + 1)} - set(have))
    print(f"First day: {have[0]}  Last: {have[-1]}  Days: {len(have)}  Gaps inside range: {len(gaps)}")
    print("Days per year:", dict(sorted(Counter(d.year for d in have).items())))
    print("CSV:", path.resolve())


# ------------------------------------------------------------------- download
def remote_size(s, url) -> int:
    try:
        h = s.head(url, timeout=60, allow_redirects=True)
        if h.ok:
            return int(h.headers.get("Content-Length", -1))
    except requests.RequestException:
        pass
    return -1


def download_file(s, url: str, dest: Path, chunk: int = 1 << 20) -> dict:
    """Resumable download with size check. Returns a manifest record."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    expected = remote_size(s, url)
    if not (dest.exists() and expected > 0 and dest.stat().st_size == expected):
        part = dest.with_name(dest.name + ".part")
        pos = part.stat().st_size if part.exists() else 0
        if expected > 0 and pos == expected:
            os.replace(part, dest)
        else:
            hdr = {"Range": f"bytes={pos}-"} if pos else {}
            with s.get(url, headers=hdr, stream=True, timeout=120) as r:
                if r.status_code == 416:
                    os.replace(part, dest)
                else:
                    r.raise_for_status()
                    if "html" in r.headers.get("Content-Type", "").lower():
                        raise IOError("Server returned HTML, not a tarball")
                    if r.status_code == 200:
                        pos = 0
                    with open(part, "ab" if pos else "wb") as f:
                        for blk in r.iter_content(chunk):
                            f.write(blk)
                    if expected > 0 and part.stat().st_size != expected:
                        raise IOError("Size mismatch after download")
                    os.replace(part, dest)
    sha = hashlib.sha256()
    with open(dest, "rb") as f:
        for blk in iter(lambda: f.read(chunk), b""):
            sha.update(blk)
    return {"url": url, "file": str(dest), "bytes": dest.stat().st_size, "sha256": sha.hexdigest(),
            "downloaded_utc": datetime.now(timezone.utc).isoformat()}


def verify_tar(path: Path) -> int:
    """Read the whole archive; raises if corrupt. Returns member count."""
    with tarfile.open(path, "r:gz") as tf:
        return sum(1 for _ in tf)


def process_day(stream: str, d: date, root: Path) -> list:
    s = make_session()
    try:
        fl = day_files(s, stream, d)
    except Exception as e:
        return [{"date": d.isoformat(), "error": f"listing failed: {e}"}]
    if not fl:
        return [{"date": d.isoformat(), "error": "no file listed"}]
    recs = []
    for u, _ in fl:
        dest = tar_path(root, d, stream)
        try:
            rec = download_file(s, u, dest)
            rec["members"] = verify_tar(dest)
            rec["date"] = d.isoformat()
            log.info("OK %s %.1f MB", dest.name, rec["bytes"] / 1e6)
            recs.append(rec)
        except Exception as e:
            log.error("FAILED %s: %s", u, e)
            recs.append({"url": u, "date": d.isoformat(), "error": str(e)})
    return recs


def run_download(a):
    root = Path(a.root)
    root.mkdir(parents=True, exist_ok=True)
    days = date_range(a.start, a.end)
    log.info("Free disk: %.1f GB", shutil.disk_usage(root).free / 1e9)
    t0 = time.time()
    results = []
    with ThreadPoolExecutor(max_workers=max(1, min(a.workers, 3))) as ex:  # be polite to the server
        for recs in ex.map(lambda d: process_day(a.stream, d, root), days):
            results.extend(recs)
    failed = sorted({r["date"] for r in results if "error" in r and r["error"] != "no file listed"})
    if failed:
        log.info("Retrying %d failed day(s)", len(failed))
        results = [r for r in results if r["date"] not in failed]
        for ds in failed:
            results.extend(process_day(a.stream, date.fromisoformat(ds), root))
    ok = [r for r in results if "error" not in r]
    missing = sorted(r["date"] for r in results if r.get("error") == "no file listed")
    bad = sorted(r["date"] for r in results if "error" in r and r["error"] != "no file listed")
    mpath = root / f"manifest_{a.stream}_{a.start}_{a.end}.json"
    mpath.write_text(json.dumps(sorted(results, key=lambda r: r["date"]), indent=2), encoding="utf-8")
    print(f"{a.start}..{a.end}: {len(ok)}/{len(days)} days OK, {sum(r['bytes'] for r in ok)/1e9:.2f} GB, "
          f"{(time.time()-t0)/60:.1f} min")
    print("Not listed on server:", missing or "none")
    print("Failed after retry  :", bad or "none")
    print("Manifest:", mpath)


def run_verify(a):
    """Check that every expected tarball exists and is non-empty (add --deep to read each archive)."""
    root, missing, empty, corrupt, total, nbytes = Path(a.root), [], [], [], 0, 0
    for d in date_range(a.start, a.end):
        p = tar_path(root, d, a.stream)
        if not p.exists():
            missing.append(d.isoformat())
        elif p.stat().st_size == 0:
            empty.append(d.isoformat())
        else:
            total += 1
            nbytes += p.stat().st_size
            if a.deep:
                try:
                    if verify_tar(p) == 0:
                        corrupt.append((d.isoformat(), "no members"))
                except Exception as e:
                    corrupt.append((d.isoformat(), str(e)[:80]))
    print(f"Present: {total}/{len(date_range(a.start, a.end))}   Size: {nbytes/1e9:.2f} GB")
    print("Missing:", missing or "none")
    print("Empty  :", empty or "none")
    if a.deep:
        print("Unreadable/corrupt:", corrupt or "none")
