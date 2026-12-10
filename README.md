# ionprf-integrity

Structural integrity screening for **FORMOSAT-7/COSMIC-2 `ionPrf` electron density profiles** from UCAR CDAAC.

It finds invalid values, malformed profiles, altitude discontinuities, insufficient coverage and other
structural problems, **streaming each daily tarball (nothing is extracted to disk)**, and writes small
per-day result tables. It does not apply physics-based quality control (NmF2/hmF2 bounds, noise metrics);
that is a separate stage.

## Data

Only the **provisional space-weather stream** was found to contain `ionPrf` (checked December 2026):

```
https://data.cosmic.ucar.edu/gnss-ro/cosmic2/provisional/spaceWeather/level2/YYYY/DDD/ionPrf_prov1_YYYY_DDD.tar.gz
```

Data are available from 2019-10-01. The `postProc`, `rapid` and `nrt` level-2 folders held no `ionPrf`
in the days and years scanned. Results therefore describe the **provisional (prov1)** processing. Cite the
COSMIC-2 data DOI (10.5065/t353-c093) and the provisional release memo from the CDAAC site.
Each profile is one NetCDF file with variables `MSL_alt`, `ELEC_dens` (el/cm3), `GEO_lat`, `GEO_lon`,
`_FillValue = -999`. The day folder is **not** the occultation date, so all statistics use the time attributes.

## Install

```
pip install -r requirements.txt
```

Python 3.9+. On Windows, run from a normal PowerShell or Anaconda Prompt (the scripts use multiprocessing
with the standard `if __name__ == "__main__"` guard).

## Usage

Set the data folder once (default `./data`), or pass `--root` to every command:

```
# PowerShell
$env:IONPRF_ROOT = "C:\ionprf_data"
# bash
export IONPRF_ROOT=/path/to/ionprf_data
```

```
python -m ionprf_integrity inventory --start-year 2019 --end-year 2026      # what exists on the server
python -m ionprf_integrity download  --start 2022-01-01 --end 2022-01-03    # resumable, size-checked
python -m ionprf_integrity verify    --start 2022-01-01 --end 2022-01-03    # add --deep to read every archive

python -m ionprf_integrity screen    --start 2022-01-01 --end 2022-01-03    # Stage 1 flags per profile
python -m ionprf_integrity summary   --start 2022-01-01 --end 2022-01-03
python -m ionprf_integrity audit     --start 2022-01-01 --end 2022-01-03    # exact counts, quantiles, low-volume days
python -m ionprf_integrity rawchecks --start 2022-01-01 --end 2022-01-03    # 19 raw-array checks
python -m ionprf_integrity detail    --start 2022-01-01 --end 2022-01-03    # fill / negative altitude / steps / jumps
python -m ionprf_integrity jumps     --start 2022-01-01 --end 2022-01-03    # every tangent jump by altitude band
python -m ionprf_integrity cascade   --start 2022-01-01 --end 2022-01-03    # sequential rejects + reject list
python -m ionprf_integrity stats     --start 2022-01-01 --end 2022-01-03 --after-cascade   # statistics, metrics, figures
```

Run a 3-day test first, then the full range. `screen` is resumable (finished days are skipped). Use
`--workers` at or below your CPU core count. Run `cascade` after `screen` and `detail` for the **same** range.

## Outputs (under the data root)

| Path | Content |
|---|---|
| `tarballs/provisional/YYYY/DDD/` | downloaded tarballs |
| `manifest_*.json` | URL, size, SHA-256, UTC time of every download |
| `qc1/YYYY/ionPrf_qc1_YYYY_DDD.csv.gz` | one row per profile: bit flags and diagnostics |
| `integrity_detail.csv.gz` | one row per affected profile (fill, negative altitude, step, jump details) |
| `integrity_extra.json` | hit counts and example files for each raw-array check |
| `integrity_rejects.csv` | profiles rejected by `cascade`, with the reason |
| `stats/quality_metrics*.csv` | headline data-quality metrics with definitions and 95% Wilson confidence intervals |
| `stats/descriptive_overall*.csv`, `descriptive_by_{year,leo,con}*.csv` | n, mean, sd, min, 1/5/25/50/75/95/99th percentiles, max, skewness of each profile metric |
| `stats/flag_rates_by_{year,leo,con}*.csv`, `monthly*.csv` | flag rates (% of profiles) per year, satellite, constellation, and per month |
| `stats/monthly_alt_max_by_leo*.csv` | median highest valid altitude per month and LEO satellite |
| `stats/summary.md`, `stats/figures/*.png` | the main tables as Markdown, and the figures for the report |

## Statistics (`stats.py`)

`stats` reads only the Stage 1 output (about 1 GB of memory for 6.7 million profiles) and works from the
occultation time. With `--after-cascade` it reports both all profiles (`*_all.csv`) and the profiles kept by
`cascade` (`*_kept.csv`). Metric definitions are written next to each value in `quality_metrics*.csv`;
proportions carry a 95% Wilson score interval. Skewness is the sample skewness; standard deviations use n-1.

## Stage 1 flags (`screen.py`)

Hard flags mark structural defects. Informational flags are covariates and are **not** rejected.

| Flag | Meaning | Type |
|---|---|---|
| `UNREADABLE`, `MISSING_VARS` | file cannot be opened / required variable absent | hard |
| `EMPTY`, `TOO_FEW` | no valid points / fewer than 50 | hard |
| `ALT_NONMONO`, `ALT_DUP`, `ALT_GAP` | altitude order, duplicates, step above 10 km | hard |
| `LOW_BOT`, `LOW_TOP`, `LOW_VALID_FRAC` | lowest valid altitude above 150 km, highest below 400 km, valid fraction below 0.9 in 100-500 km | hard |
| `OUT_OF_VALID_RANGE` | density outside the file's own `valid_range` | hard |
| `IMPLAUSIBLE_HIGH` | density above 1e7 el/cm3 | hard |
| `BAD_LATLON` | latitude/longitude outside valid range | hard |
| `PEAK_AT_EDGE`, `PEAK_MISMATCH`, `HAS_NEG`, `LARGE_DRIFT` | peak at window edge, sampled peak differs from `edmax`, any negative density, tangent drift above 1500 km | informational |

**Thresholds are starting values chosen by the analyst, not values from the published literature**
(the one exception is `OUT_OF_VALID_RANGE`, which reads the file attribute). They are constants at the top of
`ionprf_integrity/screen.py`; tune them on your own distributions.

Note: `structural_fail` in the Stage 1 CSV now means "any hard flag". An earlier development version also
counted `PEAK_AT_EDGE` and `PEAK_MISMATCH`, so its rate was higher.

## Cascade rules (`cascade.py`)

Applied in order: occultation time outside the window, structural, empty/too few points, coverage failure,
invalid density, fill points inside 150-500 km, then duplicate retrievals (same time, LEO satellite and GNSS PRN;
the copy with more valid points is kept). Negative altitudes, small bottom steps and tangent jumps are kept and
reported as covariates. These rules are a proposal; edit `RULES` to change them.

## Reference results (2020-01-01 to 2024-12-31, provisional prov1)

6,724,338 profiles in 1,827 tarballs, 0 unreadable. 16,420 profiles (0.244%) carry a hard flag, of which
15,066 are density above 1e7 el/cm3 (99.99% GPS, mainly Dec 2021 to Oct 2022). 369 profiles contain fill points,
499 reach negative altitude, 511 have an altitude step above 3 km (maximum gap 5.4 km), 532 duplicate retrievals,
121,068 profiles have a tangent jump above 100 km (largest jump always above 510 km altitude).
Causes of the temporal changes are not established.

## License

Add a license of your choice before publishing.
