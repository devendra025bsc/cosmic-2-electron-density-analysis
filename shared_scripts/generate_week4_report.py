r"""Generate WEEK4_QC_REPORT.md directly from qc_out_v21_final outputs."""
from __future__ import annotations

import argparse
import json
import math
from datetime import datetime
from pathlib import Path
from typing import List, Optional

import numpy as np
import pandas as pd


def _select_existing(df: pd.DataFrame, cols: List[str]) -> pd.DataFrame:
    keep = [c for c in cols if c in df.columns]
    return df[keep] if keep else df


def df_to_md(df: pd.DataFrame, index: bool = False) -> str:
    if df.empty:
        return "_No data available._"
    work = df.reset_index() if index else df.copy()
    cols = [str(c) for c in work.columns]
    header = "| " + " | ".join(cols) + " |"
    sep = "| " + " | ".join(["---"] * len(cols)) + " |"
    rows = []
    for row in work.itertuples(index=False, name=None):
        vals = []
        for v in row:
            if pd.isna(v):
                vals.append("")
            elif isinstance(v, (bool, np.bool_)):
                vals.append(str(bool(v)))
            elif isinstance(v, (int, np.integer)):
                vals.append(f"{int(v):,}")
            elif isinstance(v, (float, np.floating)):
                fv = float(v)
                if not math.isfinite(fv):
                    vals.append(str(fv))
                elif fv == 0.0:
                    vals.append("0")
                elif abs(fv) < 0.001:
                    vals.append(f"{fv:.3e}")
                elif abs(fv) < 1.0:
                    vals.append(f"{fv:.4f}")
                else:
                    vals.append(f"{fv:,.3f}".rstrip("0").rstrip("."))
            else:
                vals.append(str(v).replace("|", "\\|"))
        rows.append("| " + " | ".join(vals) + " |")
    return "\n".join([header, sep] + rows)


def _load_json(path: Path) -> Optional[dict]:
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else None


def main() -> int:
    ap = argparse.ArgumentParser(description="Build Week 4 methodology & validation Markdown report.")
    ap.add_argument("--final-dir", default=r"C:\ionprf_data\qc_out_v21_final")
    ap.add_argument("--v20-dir", default=r"C:\ionprf_data\qc_out_full")
    ap.add_argument("--out", default="")
    args = ap.parse_args()

    fdir = Path(args.final_dir)
    vdir = fdir / "validation"
    out_path = Path(args.out) if args.out else (fdir / "WEEK4_QC_REPORT.md")
    fence = chr(96) * 3

    summary = _load_json(fdir / "qc_summary.json")
    cfg = _load_json(fdir / "qc_config_snapshot.json")
    if summary is None or cfg is None:
        raise FileNotFoundError(f"Missing qc_summary.json or qc_config_snapshot.json in {fdir}")

    v20_sum = _load_json(Path(args.v20_dir) / "qc_summary.json")
    ablation = pd.read_csv(vdir / "rule_ablation.csv") if (vdir / "rule_ablation.csv").exists() else pd.DataFrame()
    up_mat = pd.read_csv(vdir / "upstream_agreement_matrix.csv", index_col=0) if (vdir / "upstream_agreement_matrix.csv").exists() else pd.DataFrame()
    up_pass = pd.read_csv(vdir / "upstream_pass_comparison.csv") if (vdir / "upstream_pass_comparison.csv").exists() else pd.DataFrame()
    strata = pd.read_csv(vdir / "stratified_bias_audit.csv") if (vdir / "stratified_bias_audit.csv").exists() else pd.DataFrame()
    cond = pd.read_csv(vdir / "flag_conditional_prob.csv", index_col=0) if (vdir / "flag_conditional_prob.csv").exists() else pd.DataFrame()
    dist = pd.read_csv(vdir / "metric_distributions.csv") if (vdir / "metric_distributions.csv").exists() else pd.DataFrame()
    manual_meta = _load_json(fdir / "manual_validation" / "sample_metadata.json")
    manual_eval = _load_json(fdir / "manual_validation" / "manual_eval_summary.json")
    plots = sorted(p.name for p in vdir.glob("*.png")) if vdir.exists() else []

    lines: List[str] = []
    lines.append("# Formosat-7/COSMIC-2 Ionospheric Profile QC Report (Week 4 -- v2.1.0)")
    lines.append("")
    lines.append(f"_Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} from `{fdir}`_")
    lines.append("")

    # 1. Run Overview
    lines.append("## 1. Run Overview")
    lines.append("")
    lines.append(f"- **Config version:** `{cfg.get('version', 'unknown')}`")
    lines.append(f"- **Coverage:** `{summary.get('first_day')}` to `{summary.get('last_day')}` ({summary.get('days_processed', 0):,} days)")
    lines.append(f"- **Total profiles:** **{summary.get('total_profiles', 0):,}**")
    lines.append(f"- **Rules:** {summary.get('rules_evaluated', 0)} evaluated, {summary.get('rules_skipped_missing_col', 0)} skipped, {summary.get('rules_disabled', 0)} disabled")
    lines.append(f"- **Runtime & memory:** {summary.get('elapsed_sec', 0)} s | compact validation table {summary.get('compact_ram_mib', 0)} MiB RAM")
    lines.append(f"- **Table match rates (%):** `{summary.get('table_match_pct', {})}`")
    lines.append(f"- **Soft-reject stacking threshold:** `soft_reject_count = {summary.get('soft_reject_count', 3)}`")
    lines.append("")

    # 2. Classification Breakdown (+ optional v2.0 comparison)
    lines.append("## 2. Classification Breakdown")
    lines.append("")
    cc = summary.get("class_counts", {})
    cp = summary.get("class_pcts", {})
    tiers = ["PASS_CLEAN", "PASS_CAUTION", "REVIEW_STRUCTURE", "REJECT"]
    if v20_sum is not None:
        v20_cc = v20_sum.get("class_counts", {})
        v20_cp = v20_sum.get("class_pcts", {})
        rows = []
        for t in tiers:
            c20 = v20_cc.get(t, 0)
            p20 = float(v20_cp.get(t, 0.0))
            c21 = cc.get(t, 0)
            p21 = float(cp.get(t, 0.0))
            rows.append({
                "Tier": t,
                "v2.0 Count": c20, "v2.0 %": f"{p20:.2f}%",
                "v2.1 Count": c21, "v2.1 %": f"{p21:.2f}%",
                "Delta (pp)": f"{p21 - p20:+.2f}",
            })
        lines.append(df_to_md(pd.DataFrame(rows)))
    else:
        rows = [{"Tier": t, "Count": cc.get(t, 0), "Percent": f"{float(cp.get(t, 0.0)):.2f}%"} for t in tiers]
        lines.append(df_to_md(pd.DataFrame(rows)))
    lines.append("")

    # 3. Rule Ablation
    lines.append("## 3. Rule Ablation Summary (All 31 Rules)")
    lines.append("")
    if not ablation.empty:
        ab_cols = ["rule_id", "severity", "status", "triggered_count", "triggered_pct", "unique_triggers", "unique_rejects"]
        lines.append(df_to_md(_select_existing(ablation, ab_cols)))
    else:
        lines.append("_Missing `rule_ablation.csv`._")
    lines.append("")

    # 4. Upstream Agreement
    lines.append("## 4. Agreement vs. Upstream Week 1 Flags")
    lines.append("")
    if not up_pass.empty:
        lines.append("### Binary Pass Comparison")
        lines.append("")
        up_cols = ["upstream_flag", "new_keep_pct", "upstream_pass_pct", "agreement_pct", "precision_vs_upstream", "recall_vs_upstream", "f1_vs_upstream"]
        lines.append(df_to_md(_select_existing(up_pass, up_cols)))
        lines.append("")
    if not up_mat.empty:
        lines.append("### Cross-Tabulation (`up_qc_label` vs. New QC Tiers)")
        lines.append("")
        lines.append(df_to_md(up_mat, index=True))
        lines.append("")
        if "D_REJECT" in up_mat.index and "PASS_CLEAN" in up_mat.columns and "row_total" in up_mat.columns:
            dr_pc = int(round(float(up_mat.loc["D_REJECT", "PASS_CLEAN"])))
            dr_tot = int(round(float(up_mat.loc["D_REJECT", "row_total"])))
            lines.append(f"- **`D_REJECT` -> `PASS_CLEAN` leakage:** {dr_pc:,} / {dr_tot:,} (**{100.0 * dr_pc / max(dr_tot, 1):.2f}%**)")
        if "A_PRIME" in up_mat.index and "PASS_CLEAN" in up_mat.columns and "row_total" in up_mat.columns:
            ap_pc = int(round(float(up_mat.loc["A_PRIME", "PASS_CLEAN"])))
            ap_tot = int(round(float(up_mat.loc["A_PRIME", "row_total"])))
            lines.append(f"- **`A_PRIME` -> `PASS_CLEAN` retention:** {ap_pc:,} / {ap_tot:,} (**{100.0 * ap_pc / max(ap_tot, 1):.2f}%**)")
        lines.append("")

    # 5. Stratified Bias Audit
    lines.append("## 5. Stratified Bias & Solar-Cycle Stability")
    lines.append("")
    if not strata.empty:
        if "bias_warning" in strata.columns:
            warn_mask = strata["bias_warning"].astype(str).str.strip().str.lower().isin({"true", "1"})
            n_warns = int(warn_mask.sum())
        else:
            n_warns = 0
        lines.append(f"- **Bias warnings (`>+15 pp` vs. global reject rate):** **{n_warns}**")
        lines.append("")
        st_cols = ["stratum", "total", "pass_clean_pct", "pass_caution_pct", "review_structure_pct", "reject_pct", "delta_vs_global_reject_pp"]
        if "dimension" in strata.columns:
            for dim in ["local_time", "latitude", "year", "constellation", "leo"]:
                sub = strata[strata["dimension"] == dim]
                if not sub.empty:
                    lines.append(f"### By `{dim}`")
                    lines.append("")
                    lines.append(df_to_md(_select_existing(sub, st_cols)))
                    lines.append("")

    # 6. Conditional Overlaps for Calibrated v2.1 Rules
    lines.append("## 6. Key Conditional Overlaps (`P(B | A)`)")
    lines.append("")
    if not cond.empty:
        for r in ["ROUGH_REL_F_HIGH", "JUMP_F_REL_HIGH", "MAX_SPIKE_Z_CORE_HIGH", "DRIFT_KM_HIGH", "NEG_DEPTH_F_HIGH"]:
            if r in cond.index:
                top = cond.loc[r].drop(r, errors="ignore").sort_values(ascending=False).head(5)
                items = ", ".join(f"`{k}`={float(v):.2f}" for k, v in top.items() if pd.notna(v) and float(v) >= 0.05)
                lines.append(f"- **Given `{r}`:** {items}")
        lines.append("")

    # 7. Selected Metric Percentiles
    if not dist.empty and "metric" in dist.columns:
        want = [
            "nmf2", "hmf2", "alt_min", "drift_km", "neg_depth_F", "rel_F",
            "jump_F_rel", "max_spike_z_core", "cov_90_500", "tec_neg_frac",
            "ptec_max_dh_km",
        ]
        d_cols = ["metric", "nan_pct", "min", "p50", "p95", "p99", "p99_5", "max"]
        sub_d = _select_existing(dist[dist["metric"].isin(want)], d_cols)
        if not sub_d.empty:
            lines.append("## 7. Selected Metric Distributions")
            lines.append("")
            lines.append(df_to_md(sub_d))
            lines.append("")

    # 8. Manual Validation Status
    lines.append("## 8. Manual Validation & Data Caveats")
    lines.append("")
    if manual_eval is not None:
        lines.append("### Ground-Truth Manual Scoring")
        lines.append(f"{fence}json")
        lines.append(json.dumps(manual_eval, indent=2))
        lines.append(fence)
        lines.append("")
    elif manual_meta is not None:
        lines.append(f"- Stratified template generated (`{manual_meta.get('sample_rows')} profiles`). Pending analyst `is_bad` labels.")
        lines.append(f"- Profiles with `alt_min < 0 km`: **{manual_meta.get('alt_min_lt_0_count', 0):,}** ({manual_meta.get('alt_min_lt_0_pct', 0)}%); `alt_min < -20 km`: **{manual_meta.get('alt_min_lt_neg20_count', 0):,}** ({manual_meta.get('alt_min_lt_neg20_pct', 0)}%).")
        lines.append("")

    lines.append("### Documented Methodological Caveats")
    lines.append("- **Intense nightside/equatorial structure:** `ROUGH_REL_F_HIGH` (`rel_F > 0.05`) co-occurs strongly with `PTEC_MAJOR_DOUBLE_PEAK`; inspect the `EDGE_ROUGH_REL_F_STANDALONE` rows in `manual_labels_template.csv` to verify how often extreme plasma bubbles/spread-F are rejected versus true inversion artifacts.")
    lines.append("- **Nighttime denominator inflation:** Relative fluctuation metrics (`neg_depth_F`, `rel_F`, `jump_F_rel`) naturally increase during `20-04 LT` when background `NmF2` drops; v2.1 cutoffs substantially narrowed the night-vs-day reject gap while keeping `REVIEW_STRUCTURE` open for physical layers.")
    lines.append("- **Zero-trigger safety guardrails:** `LOW_TEC_COV_90_500` (`< 0.85`) and `PTEC_NO_IONO_PTS` triggered `0.000%` on 2020-2024 COSMIC-2 data and are retained as defensive checks for future ingested years.")
    lines.append("")

    # 9. Diagnostic Figures
    lines.append("## 9. Generated Validation Figures")
    lines.append("")
    for pn in plots:
        lines.append(f"- `validation/{pn}`")
    lines.append("")

    out_path.write_text("\n".join(lines), encoding="utf-8")
    print(f"Saved report: {out_path} ({len(lines)} lines)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())