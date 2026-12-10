"""Descriptive statistics and data-quality metrics from the Stage 1 output.

Outputs (under <root>/stats/):
  quality_metrics.csv          headline data-quality metrics with definitions and 95% confidence intervals
  descriptive_overall.csv      n, mean, sd, min, percentiles, max, skewness for each profile metric
  descriptive_by_{year,leo,con}.csv   the same per group (long format)
  flag_rates_by_{year,leo,con}.csv    percentage of profiles carrying each flag, per group
  monthly.csv                  profiles per month, share GPS/GLONASS, hard-reject and invalid-density rates
  summary.md                   the main tables as Markdown (paste into the report)
  figures/*.png                monthly counts, monthly rejects, distributions, flag rates by year

Everything is computed from the profile occultation time (not the day folder).
With --after-cascade the statistics are repeated for the profiles that survive `cascade`.
"""
from __future__ import annotations

import math
from pathlib import Path

import numpy as np
import pandas as pd

from .common import NAME_RE, date_range, parse_date, qc1_path
from .screen import FLAGS, HARD_FLAGS, HARD_MASK

USECOLS = ["tar_day", "file", "time", "flags", "n_total", "n_valid", "max_gap_km", "median_dz_km",
           "alt_min", "alt_max", "valid_frac_win", "drift_km", "n_neg"]
METRICS = {  # column -> label
    "n_total": "points per profile",
    "n_valid": "valid points per profile",
    "median_dz_km": "median vertical step (km)",
    "max_gap_km": "largest altitude gap (km)",
    "alt_min": "lowest valid altitude (km)",
    "alt_max": "highest valid altitude (km)",
    "valid_frac_win": "valid fraction in 100-500 km",
    "drift_km": "tangent-point drift, bottom to top (km)",
    "n_neg": "negative-density points per profile",
}
QS = (0.01, 0.05, 0.25, 0.5, 0.75, 0.95, 0.99)
COVERAGE_FLAGS = ("EMPTY", "TOO_FEW", "LOW_BOT", "LOW_TOP", "LOW_VALID_FRAC")
ALTITUDE_FLAGS = ("ALT_NONMONO", "ALT_DUP", "ALT_GAP")
VALUE_FLAGS = ("OUT_OF_VALID_RANGE", "IMPLAUSIBLE_HIGH")
FLAG_COLS = list(HARD_FLAGS) + ["HAS_NEG", "PEAK_AT_EDGE", "LARGE_DRIFT"]


def wilson(k: int, n: int, z: float = 1.96):
    """95% Wilson score interval for a proportion, in percent."""
    if n == 0:
        return (float("nan"), float("nan"))
    p = k / n
    den = 1 + z * z / n
    c = (p + z * z / (2 * n)) / den
    h = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n)) / den
    return (100 * max(0.0, c - h), 100 * min(1.0, c + h))


def describe(s: pd.Series) -> dict:
    s = pd.to_numeric(s, errors="coerce").dropna().astype("float64")
    out = {"n": int(s.size)}
    if s.empty:
        return out
    out.update(mean=s.mean(), sd=s.std(ddof=1) if s.size > 1 else float("nan"), min=s.min())
    for q in QS:
        out[f"p{int(q * 100)}"] = s.quantile(q)
    out.update(max=s.max(), skew=s.skew() if s.size > 2 else float("nan"))
    return out


# ------------------------------------------------------------------ loading
def load(root: Path, start: str, end: str, rejects: bool):
    w0, w1 = pd.Timestamp(parse_date(start)), pd.Timestamp(parse_date(end)) + pd.Timedelta(days=1)
    rej = {}
    if rejects:
        rp = root / "integrity_rejects.csv"
        if not rp.exists():
            raise SystemExit(f"{rp} not found: run `cascade` first or drop --after-cascade")
        rj = pd.read_csv(rp)
        rej = {k: set(g["file"]) for k, g in rj.groupby("tar_day")}
    parts, days_expected, days_present, per_day = [], 0, 0, []
    for d in date_range(start, end):
        days_expected += 1
        p = qc1_path(root, d)
        if not p.exists():
            continue
        days_present += 1
        x = pd.read_csv(p, usecols=lambda c: c in USECOLS)
        per_day.append(len(x))
        m = x["file"].str.extract(NAME_RE)
        x["leo"], x["con"], x["prn"] = m[0].fillna("?"), m[1].fillna("?"), m[2].fillna("?")
        t = pd.to_datetime(x["time"], errors="coerce")
        key = t.astype(str) + "|" + x["leo"] + "|" + x["con"] + x["prn"]
        x["dup"] = key.duplicated(keep="first")           # second and later copies of the same occultation
        x["ts"] = t
        fl = x["flags"].fillna(0).astype("int64")
        x["hard"] = (fl & HARD_MASK) > 0
        for k in FLAG_COLS:
            x[k] = (fl & FLAGS[k]) > 0
        rj_mask = x["file"].isin(rej.get(x["tar_day"].iloc[0], set())) if rejects else pd.Series(False, index=x.index)
        x["rejected"] = rj_mask
        # duplicates among the profiles that survive the cascade (should be 0 by construction)
        x["dup_kept"] = False
        x.loc[~rj_mask, "dup_kept"] = key[~rj_mask].duplicated(keep="first")
        x = x[(t >= w0) & (t < w1)]
        x["year"] = x["ts"].dt.year.astype("int16")
        x["month"] = x["ts"].dt.strftime("%Y-%m")
        for c in ("n_total", "n_valid", "max_gap_km", "median_dz_km", "alt_min", "alt_max",
                  "valid_frac_win", "drift_km", "n_neg"):
            x[c] = x[c].astype("float32") if c in x else np.float32("nan")
        parts.append(x.drop(columns=["flags", "time", "file", "tar_day", "ts"]))
    if not parts:
        raise SystemExit("No Stage 1 (qc1) files found for this range. Run `screen` first.")
    df = pd.concat(parts, ignore_index=True)
    for c in ("leo", "con", "prn", "month"):
        df[c] = df[c].astype("category")
    return df, days_expected, days_present, per_day


# ------------------------------------------------------------------ tables
def quality_metrics(df, days_expected, days_present, per_day) -> pd.DataFrame:
    n = len(df)
    rows = []

    def prop(name, k, definition):
        lo, hi = wilson(int(k), n)
        rows.append({"metric": name, "value": 100 * k / n, "unit": "% of profiles", "ci95_low": lo,
                     "ci95_high": hi, "definition": definition})

    rows.append({"metric": "Day completeness", "value": 100 * days_present / days_expected, "unit": "% of days",
                 "ci95_low": np.nan, "ci95_high": np.nan,
                 "definition": f"days with a Stage 1 table / days in range ({days_present}/{days_expected})"})
    pdv = pd.Series(per_day, dtype="float64")
    rows.append({"metric": "Profiles per day, mean", "value": pdv.mean(), "unit": "profiles",
                 "ci95_low": np.nan, "ci95_high": np.nan, "definition": "per daily tarball"})
    rows.append({"metric": "Profiles per day, standard deviation", "value": pdv.std(ddof=1), "unit": "profiles",
                 "ci95_low": np.nan, "ci95_high": np.nan, "definition": "per daily tarball"})
    rows.append({"metric": "Profiles per day, median", "value": pdv.median(), "unit": "profiles",
                 "ci95_low": np.nan, "ci95_high": np.nan, "definition": "per daily tarball"})
    rows.append({"metric": "Profiles per day, coefficient of variation", "value": 100 * pdv.std(ddof=1) / pdv.mean(),
                 "unit": "%", "ci95_low": np.nan, "ci95_high": np.nan, "definition": "sd / mean x 100"})
    rows.append({"metric": "Profiles analysed", "value": n, "unit": "profiles", "ci95_low": np.nan,
                 "ci95_high": np.nan, "definition": "profiles with occultation time inside the window"})
    prop("Profile validity rate", (~df["hard"]).sum(), "no hard flag (invalid density, empty, coverage, altitude structure)")
    prop("Hard-reject rate", df["hard"].sum(), "at least one hard flag")
    prop("Value-validity failure rate", df[list(VALUE_FLAGS)].any(axis=1).sum(),
         "density outside the file's valid range or above 1e7 el/cm3")
    prop("Coverage failure rate", df[list(COVERAGE_FLAGS)].any(axis=1).sum(),
         "empty, too few points, bottom above 150 km, top below 400 km, or valid fraction below 0.9")
    prop("Altitude-structure failure rate", df[list(ALTITUDE_FLAGS)].any(axis=1).sum(),
         "non-monotonic, duplicate altitudes, or a step above 10 km")
    prop("Duplicate retrieval rate", df["dup"].sum(), "same time, LEO satellite and GNSS PRN as an earlier profile in the same day")
    prop("Negative-density incidence", df["HAS_NEG"].sum(), "at least one negative density point (informational)")
    prop("Peak at window edge", df["PEAK_AT_EDGE"].sum(), "F-region peak within 3 samples of 100 or 500 km (informational)")
    tot, val = float(df["n_total"].sum()), float(df["n_valid"].sum())
    rows.append({"metric": "Point validity rate", "value": 100 * val / tot, "unit": "% of points",
                 "ci95_low": np.nan, "ci95_high": np.nan,
                 "definition": "valid (non-fill, finite) points / all points in all profiles"})
    gps = (df["con"] == "G").sum()
    rows.append({"metric": "GPS share", "value": 100 * gps / n, "unit": "% of profiles", "ci95_low": np.nan,
                 "ci95_high": np.nan, "definition": "constellation G"})
    rows.append({"metric": "GLONASS share", "value": 100 * (df["con"] == "R").sum() / n, "unit": "% of profiles",
                 "ci95_low": np.nan, "ci95_high": np.nan, "definition": "constellation R"})
    return pd.DataFrame(rows)


def descriptive(df, by=None) -> pd.DataFrame:
    rows = []
    groups = [("all", df)] if by is None else [(str(k), g) for k, g in df.groupby(by, observed=True)]
    for gname, g in groups:
        for col, label in METRICS.items():
            rows.append({"group": gname, "metric": col, "label": label, **describe(g[col])})
    return pd.DataFrame(rows)


def flag_rates(df, by) -> pd.DataFrame:
    g = df.groupby(by, observed=True)
    out = g[FLAG_COLS + ["hard", "dup"]].mean() * 100
    out.insert(0, "n_profiles", g.size())
    return out.rename(columns={"hard": "ANY_HARD_FLAG", "dup": "DUPLICATE"}).round(4)


def monthly(df) -> pd.DataFrame:
    d = df.assign(is_gps=(df["con"] == "G"), is_glo=(df["con"] == "R"),
                  invalid_density=df[list(VALUE_FLAGS)].any(axis=1))
    g = d.groupby("month", observed=True)
    out = pd.DataFrame({"n_profiles": g.size(),
                        "n_gps": g["is_gps"].sum().astype(int),
                        "n_glonass": g["is_glo"].sum().astype(int),
                        "hard_reject_pct": g["hard"].mean() * 100,
                        "invalid_density_pct": g["invalid_density"].mean() * 100,
                        "negative_density_pct": g["HAS_NEG"].mean() * 100,
                        "median_alt_max_km": g["alt_max"].median()})
    return out.round(4)


def _fmt(v, floatfmt):
    if isinstance(v, (float, np.floating)):
        if not np.isfinite(v):
            return ""
        if float(v).is_integer() and abs(v) >= 1000:
            return f"{int(v):,}"
        return floatfmt.format(v)
    return str(v)


def md_table(df: pd.DataFrame, floatfmt="{:.4g}") -> str:
    cols = list(df.columns)
    lines = ["| " + " | ".join(map(str, cols)) + " |", "|" + "|".join("---" for _ in cols) + "|"]
    for _, r in df.iterrows():
        cells = [_fmt(v, floatfmt) for v in r]
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines)


# ------------------------------------------------------------------ figures
def figures(df, mon, out_dir: Path, tag: str):
    label = tag.strip("_")
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    out_dir.mkdir(parents=True, exist_ok=True)
    x = np.arange(len(mon))
    ticks = np.arange(0, len(mon), max(1, len(mon) // 12))
    lab = [mon.index[i] for i in ticks]

    fig, ax = plt.subplots(figsize=(10, 4))
    ax.bar(x, mon["n_gps"], label="GPS")
    ax.bar(x, mon["n_glonass"], bottom=mon["n_gps"], label="GLONASS")
    ax.set_xticks(ticks, lab, rotation=45, ha="right")
    ax.set_ylabel("profiles per month")
    ax.set_title(f"Monthly profile counts by GNSS constellation ({label})")
    ax.legend()
    fig.tight_layout()
    fig.savefig(out_dir / f"monthly_counts{tag}.png", dpi=130)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(10, 4))
    ax.plot(x, mon["hard_reject_pct"], marker="o", ms=3, label="any hard flag")
    ax.plot(x, mon["invalid_density_pct"], marker="s", ms=3, label="invalid density")
    ax.set_xticks(ticks, lab, rotation=45, ha="right")
    ax.set_ylabel("% of profiles")
    ax.set_title(f"Monthly hard-reject and invalid-density rates ({label})")
    ax.legend()
    fig.tight_layout()
    fig.savefig(out_dir / f"monthly_reject_rate{tag}.png", dpi=130)
    plt.close(fig)

    fig, axs = plt.subplots(2, 3, figsize=(13, 7))
    for ax, col in zip(axs.ravel(), ["n_valid", "median_dz_km", "alt_min", "alt_max", "n_neg", "drift_km"]):
        v = df[col].dropna().astype("float64")
        if v.empty:
            continue
        lo, hi = v.quantile(0.001), v.quantile(0.999)
        ax.hist(v.clip(lo, hi), bins=80)
        ax.set_yscale("log")
        ax.set_xlabel(METRICS[col])
        ax.set_ylabel("profiles")
        ax.axvline(v.median(), color="r", lw=1)
    fig.suptitle(f"Distributions (clipped at the 0.1% and 99.9% quantiles, red = median) ({label})")
    fig.tight_layout()
    fig.savefig(out_dir / f"distributions{tag}.png", dpi=130)
    plt.close(fig)

    fr = flag_rates(df, "year")[["IMPLAUSIBLE_HIGH", "OUT_OF_VALID_RANGE", "EMPTY", "LOW_BOT", "LOW_VALID_FRAC",
                                  "TOO_FEW", "DUPLICATE"]]
    fig, ax = plt.subplots(figsize=(8, 4))
    fr.plot.bar(ax=ax)
    ax.set_ylabel("% of profiles")
    ax.set_yscale("symlog", linthresh=1e-3)
    ax.set_title(f"Hard-flag rates by year ({label})")
    fig.tight_layout()
    fig.savefig(out_dir / f"flag_rates_by_year{tag}.png", dpi=130)
    plt.close(fig)


# ------------------------------------------------------------------ driver
def run_stats(a):
    root = Path(a.root)
    out = root / "stats"
    out.mkdir(parents=True, exist_ok=True)
    df, d_exp, d_pre, per_day = load(root, a.start, a.end, a.after_cascade)
    print(f"Loaded {len(df):,} profiles from {d_pre}/{d_exp} days")
    sets = [("", df)]
    if a.after_cascade:
        sets = [("_all", df), ("_kept", df[~df["rejected"]])]
    md = []
    for tag, d in sets:
        d = d.copy()
        if tag == "_kept":
            d["dup"] = d["dup_kept"]
        for c in ("leo", "con", "prn", "month"):
            d[c] = d[c].cat.remove_unused_categories()
        qm = quality_metrics(d, d_exp, d_pre, per_day)
        qm.to_csv(out / f"quality_metrics{tag}.csv", index=False)
        desc = descriptive(d)
        desc.to_csv(out / f"descriptive_overall{tag}.csv", index=False)
        for by in ("year", "leo", "con"):
            descriptive(d, by).to_csv(out / f"descriptive_by_{by}{tag}.csv", index=False)
            flag_rates(d, by).to_csv(out / f"flag_rates_by_{by}{tag}.csv")
        mon = monthly(d)
        mon.to_csv(out / f"monthly{tag}.csv")
        d.groupby(["month", "leo"], observed=True)["alt_max"].median().unstack().round(1).to_csv(
            out / f"monthly_alt_max_by_leo{tag}.csv")
        figures(d, mon, out / "figures", tag)

        title = f" ({tag.strip('_')})" if tag else ""
        md.append(f"## Data-quality metrics{title}\n\n" + md_table(qm[["metric", "value", "unit", "ci95_low", "ci95_high"]], "{:.6g}"))
        md.append(f"## Descriptive statistics of profile metrics{title}\n\n" +
                  md_table(desc[["label", "n", "mean", "sd", "min", "p1", "p5", "p50", "p95", "p99", "max"]]))
        md.append(f"## Flag rates by year (% of profiles){title}\n\n" +
                  md_table(flag_rates(d, "year").reset_index()))
        print(f"\n=== Data-quality metrics{title} ===")
        print(qm[["metric", "value", "unit", "ci95_low", "ci95_high"]].to_string(index=False, float_format=lambda v: f"{v:.4g}"))
    (out / "summary.md").write_text("\n\n".join(md) + "\n", encoding="utf-8")
    print("\nSaved tables, figures and summary.md in", out)
