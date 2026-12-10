"""Command line interface:  python -m ionprf_integrity <command> [options]"""
from __future__ import annotations

import argparse
import logging
from datetime import datetime

from .common import default_root


def main(argv=None):
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(message)s")
    ap = argparse.ArgumentParser(prog="ionprf_integrity", description=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)

    def common(p, dates=True, workers=3):
        p.add_argument("--root", default=str(default_root()), help="data root (default: $IONPRF_ROOT or ./data)")
        if dates:
            p.add_argument("--start", required=True, help="YYYY-MM-DD")
            p.add_argument("--end", required=True, help="YYYY-MM-DD")
        if workers:
            p.add_argument("--workers", type=int, default=workers, help="parallel workers (<= CPU cores)")

    p = sub.add_parser("inventory", help="scan the CDAAC server for available ionPrf days")
    p.add_argument("--stream", default="provisional", choices=["provisional", "postProc", "rapid"])
    p.add_argument("--start-year", type=int, default=2019)
    p.add_argument("--end-year", type=int, default=datetime.now().year)
    p.add_argument("--workers", type=int, default=4)
    p.add_argument("--out-csv", default="ionprf_inventory.csv")

    p = sub.add_parser("download", help="download daily tarballs (resumable, verified)")
    common(p, workers=2)
    p.add_argument("--stream", default="provisional", choices=["provisional", "postProc", "rapid"])

    p = sub.add_parser("verify", help="check that expected tarballs exist (--deep reads each archive)")
    common(p, workers=0)
    p.add_argument("--stream", default="provisional", choices=["provisional", "postProc", "rapid"])
    p.add_argument("--deep", action="store_true")

    p = sub.add_parser("screen", help="Stage 1: per-profile structural flags")
    common(p)
    p.add_argument("--max-days", type=int, default=0, help="process at most N days (testing)")
    p.add_argument("--max-profiles", type=int, default=0, help="at most N profiles per day (testing)")

    p = sub.add_parser("summary", help="flag rates from Stage 1 output")
    common(p, workers=0)
    p = sub.add_parser("audit", help="exact flag counts, quantiles, low-volume days")
    common(p, workers=0)
    p = sub.add_parser("rawchecks", help="raw-array checks (fill, attribute ranges, lengths, ...)")
    common(p)
    p = sub.add_parser("detail", help="detail table: fill, negative altitude, steps, tangent jumps")
    common(p)
    p = sub.add_parser("jumps", help="tangent-point jumps by altitude band (every jump)")
    common(p)
    p = sub.add_parser("cascade", help="sequential reject cascade + reject list")
    common(p, workers=0)
    p = sub.add_parser("stats", help="descriptive statistics, data-quality metrics, tables and figures")
    common(p, workers=0)
    p.add_argument("--after-cascade", action="store_true", help="also report the profiles kept by `cascade`")

    a = ap.parse_args(argv)
    if a.cmd == "inventory":
        from .download import run_inventory as f
    elif a.cmd == "download":
        from .download import run_download as f
    elif a.cmd == "verify":
        from .download import run_verify as f
    elif a.cmd == "screen":
        from .screen import run_screen as f
    elif a.cmd == "summary":
        from .screen import run_summary as f
    elif a.cmd == "audit":
        from .audit import run_audit as f
    elif a.cmd == "rawchecks":
        from .rawchecks import run_rawchecks as f
    elif a.cmd == "detail":
        from .detail import run_detail as f
    elif a.cmd == "jumps":
        from .jumps import run_jumps as f
    elif a.cmd == "stats":
        from .stats import run_stats as f
    else:
        from .cascade import run_cascade as f
    f(a)


if __name__ == "__main__":
    main()
