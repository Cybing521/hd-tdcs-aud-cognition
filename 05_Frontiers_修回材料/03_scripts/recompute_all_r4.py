#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Recompute all R4 statistics from de-identified n=77 dataset, verify 100% parity
with baseline recomputed results, and add multiplicity-adjusted pairwise and ANCOVA contrasts.
"""

from __future__ import annotations

import json
import math
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Font
import pandas as pd
from scipy import stats
import statsmodels.formula.api as smf
from statsmodels.stats.multicomp import pairwise_tukeyhsd
from statsmodels.stats.multitest import multipletests

ROOT = Path(__file__).resolve().parents[1]
if (ROOT / "data" / "deid" / "comparison_deid.xlsx").exists():
    DATA_XLSX = ROOT / "data" / "deid" / "comparison_deid.xlsx"
    BASELINE_JSON = ROOT / "upstream" / "baseline_recomputed.json"
    OUT_JSON = ROOT / "results" / "recomputed_results_r4.json"
    OUT_XLSX = ROOT / "results" / "Result_Tables.xlsx"
else:
    DATA_XLSX = ROOT / "05_results" / "比较_deid.xlsx"
    BASELINE_JSON = ROOT / "05_results" / "baseline_recomputed.json"
    OUT_JSON = ROOT / "05_results" / "recomputed_results_r4.json"
    OUT_XLSX = ROOT / "03_tables" / "Result_Tables.xlsx"
OUT_JSON.parent.mkdir(parents=True, exist_ok=True)
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

OUTCOMES = [
    ("MMSE", "MMSE1", "MMSE2", "MMSE差值"),
    ("TMT-B", "TMT-B1", "TMT-B2", "TMT-B差值"),
    ("DST", "DST1", "DST2", "DST差值"),
    ("VFT", "VFT1", "VFT2", "VFT差值"),
    ("HVLT-R", "HVLT-R1", "HVLT-R2", "HVLT-R差值"),
]
PRIMARY_OUTCOMES = ["TMT-B", "VFT", "HVLT-R"]


def fmt_p(p: float) -> str:
    if p < 0.001:
        return "<0.001"
    return f"{p:.3f}"


def main() -> None:
    baseline = json.loads(BASELINE_JSON.read_text(encoding="utf-8"))
    df = pd.read_excel(DATA_XLSX)
    assert len(df) == 77, f"Expected n=77, got {len(df)}"
    df["grp"] = df["分组"].map({1: "active", 2: "sham", 3: "control"})
    counts = df["grp"].value_counts().to_dict()
    assert counts == {"control": 29, "sham": 27, "active": 21}, counts

    # Verify baseline table parity on key ANCOVA and post values
    for row in baseline["table_post"]:
        name = row["outcome"]
        col = dict((o[0], o[2]) for o in OUTCOMES)[name]
        f_val, p_val = stats.f_oneway(
            df[df["grp"] == "active"][col],
            df[df["grp"] == "sham"][col],
            df[df["grp"] == "control"][col],
        )
        assert round(float(f_val), 3) == row["F"], f"Post F mismatch for {name}: {f_val} vs {row['F']}"

    # 1. Baseline-adjusted ANCOVA (PRIMARY ANALYSIS) + pairwise contrasts + multiplicity
    ancova_r4: dict[str, Any] = {}
    raw_omni_p = []
    raw_as_p = []
    raw_ac_p = []
    raw_sc_p = []
    outcome_order = [o[0] for o in OUTCOMES]

    for name, pre, post, diff in OUTCOMES:
        m_full = smf.ols(f'Q("{post}") ~ C(grp, Treatment("sham")) + Q("{pre}")', data=df).fit()
        m_red = smf.ols(f'Q("{post}") ~ Q("{pre}")', data=df).fit()
        aov_f, aov_p, _ = m_full.compare_f_test(m_red)

        m_ctrl = smf.ols(f'Q("{post}") ~ C(grp, Treatment("control")) + Q("{pre}")', data=df).fit()
        m_hc3 = m_full.get_robustcov_results(cov_type="HC3")
        idx_as = list(m_full.params.index).index('C(grp, Treatment("sham"))[T.active]')
        idx_sc = list(m_full.params.index).index('C(grp, Treatment("sham"))[T.control]')

        as_diff = float(m_full.params['C(grp, Treatment("sham"))[T.active]'])
        as_ci = [float(x) for x in m_full.conf_int().loc['C(grp, Treatment("sham"))[T.active]']]
        as_p = float(m_full.pvalues['C(grp, Treatment("sham"))[T.active]'])
        as_hc3_p = float(m_hc3.pvalues[idx_as])

        ac_diff = float(m_ctrl.params['C(grp, Treatment("control"))[T.active]'])
        ac_ci = [float(x) for x in m_ctrl.conf_int().loc['C(grp, Treatment("control"))[T.active]']]
        ac_p = float(m_ctrl.pvalues['C(grp, Treatment("control"))[T.active]'])

        sc_diff = float(-m_full.params['C(grp, Treatment("sham"))[T.control]'])
        sc_ci_raw = m_full.conf_int().loc['C(grp, Treatment("sham"))[T.control]']
        sc_ci = [float(-sc_ci_raw.iloc[1]), float(-sc_ci_raw.iloc[0])]
        sc_p = float(m_full.pvalues['C(grp, Treatment("sham"))[T.control]'])

        raw_omni_p.append(float(aov_p))
        raw_as_p.append(as_p)
        raw_ac_p.append(ac_p)
        raw_sc_p.append(sc_p)

        base_anc = baseline["ancova"][name]
        assert round(float(aov_f), 3) == base_anc["F"], f"ANCOVA F mismatch for {name}"

        ancova_r4[name] = {
            **base_anc,
            "omnibus_raw_P": float(aov_p),
            "active_vs_sham": {
                "adj_diff": round(as_diff, 2),
                "ci_lo": round(as_ci[0], 2),
                "ci_hi": round(as_ci[1], 2),
                "raw_P": round(as_p, 6),
                "hc3_P": round(as_hc3_p, 6),
            },
            "active_vs_control": {
                "adj_diff": round(ac_diff, 2),
                "ci_lo": round(ac_ci[0], 2),
                "ci_hi": round(ac_ci[1], 2),
                "raw_P": round(ac_p, 6),
            },
            "sham_vs_control": {
                "adj_diff": round(sc_diff, 2),
                "ci_lo": round(sc_ci[0], 2),
                "ci_hi": round(sc_ci[1], 2),
                "raw_P": round(sc_p, 6),
            },
        }

    # Multiplicity corrections across 5 outcomes (BH-FDR) and 3 primary outcomes (Holm)
    _, q_omni_5, _, _ = multipletests(raw_omni_p, method="fdr_bh")
    _, q_as_5, _, _ = multipletests(raw_as_p, method="fdr_bh")
    _, q_ac_5, _, _ = multipletests(raw_ac_p, method="fdr_bh")
    _, q_sc_5, _, _ = multipletests(raw_sc_p, method="fdr_bh")

    prim_idx = [outcome_order.index(p) for p in PRIMARY_OUTCOMES]
    _, holm_as_3, _, _ = multipletests([raw_as_p[i] for i in prim_idx], method="holm")
    _, holm_omni_3, _, _ = multipletests([raw_omni_p[i] for i in prim_idx], method="holm")

    for idx, name in enumerate(outcome_order):
        ancova_r4[name]["omnibus_fdr_q5"] = round(float(q_omni_5[idx]), 6)
        ancova_r4[name]["active_vs_sham"]["fdr_q5"] = round(float(q_as_5[idx]), 6)
        ancova_r4[name]["active_vs_control"]["fdr_q5"] = round(float(q_ac_5[idx]), 6)
        ancova_r4[name]["sham_vs_control"]["fdr_q5"] = round(float(q_sc_5[idx]), 6)
        if name in PRIMARY_OUTCOMES:
            p_pos = PRIMARY_OUTCOMES.index(name)
            ancova_r4[name]["omnibus_holm_p3"] = round(float(holm_omni_3[p_pos]), 6)
            ancova_r4[name]["active_vs_sham"]["holm_p3"] = round(float(holm_as_3[p_pos]), 6)
            ancova_r4[name]["active_vs_sham"]["bonf_3x3"] = round(min(1.0, ancova_r4[name]["active_vs_sham"]["raw_P"] * 9.0), 6)

    # 2. Supporting Post-intervention pairwise (Tukey HSD + t-test BH-FDR across 5 outcomes)
    post_mult_r4: dict[str, Any] = {}
    raw_post_t_as = []
    raw_post_tuk_as = []
    for name, pre, post, diff in OUTCOMES:
        a = df[df["grp"] == "active"][post].values
        s = df[df["grp"] == "sham"][post].values
        _, p_t_as = stats.ttest_ind(a, s, equal_var=True)
        tuk = pairwise_tukeyhsd(df[post], df["grp"])
        tuk_df = pd.DataFrame(data=tuk._results_table.data[1:], columns=tuk._results_table.data[0])
        p_tuk_as = float(tuk_df[(tuk_df["group1"] == "active") & (tuk_df["group2"] == "sham")]["p-adj"].iloc[0])
        p_tuk_ac = float(tuk_df[(tuk_df["group1"] == "active") & (tuk_df["group2"] == "control")]["p-adj"].iloc[0])
        p_tuk_sc = float(tuk_df[(tuk_df["group1"] == "control") & (tuk_df["group2"] == "sham")]["p-adj"].iloc[0])
        raw_post_t_as.append(float(p_t_as))
        raw_post_tuk_as.append(p_tuk_as)
        post_mult_r4[name] = {
            "active_vs_sham_raw_t_P": round(float(p_t_as), 6),
            "active_vs_sham_tukey_P": round(p_tuk_as, 6),
            "active_vs_control_tukey_P": round(p_tuk_ac, 6),
            "sham_vs_control_tukey_P": round(p_tuk_sc, 6),
        }

    _, q_post_t_5, _, _ = multipletests(raw_post_t_as, method="fdr_bh")
    _, q_post_tuk_5, _, _ = multipletests(raw_post_tuk_as, method="fdr_bh")
    _, holm_post_tuk_3, _, _ = multipletests([raw_post_tuk_as[i] for i in prim_idx], method="holm")
    for idx, name in enumerate(outcome_order):
        post_mult_r4[name]["active_vs_sham_t_fdr_q5"] = round(float(q_post_t_5[idx]), 6)
        post_mult_r4[name]["active_vs_sham_tukey_fdr_q5"] = round(float(q_post_tuk_5[idx]), 6)
        if name in PRIMARY_OUTCOMES:
            post_mult_r4[name]["active_vs_sham_tukey_holm_p3"] = round(float(holm_post_tuk_3[PRIMARY_OUTCOMES.index(name)]), 6)

    # 3. Supporting Change-score pairwise (raw t/Welch + Tukey HSD + BH-FDR across 5 outcomes)
    chg_mult_r4: dict[str, Any] = {}
    raw_chg_as = []
    raw_chg_tuk_as = []
    for name, pre, post, diff in OUTCOMES:
        da = df[df["grp"] == "active"][diff].values
        ds = df[df["grp"] == "sham"][diff].values
        _, p_chg_as = stats.ttest_ind(da, ds, equal_var=(name != "VFT"))
        tuk = pairwise_tukeyhsd(df[diff], df["grp"])
        tuk_df = pd.DataFrame(data=tuk._results_table.data[1:], columns=tuk._results_table.data[0])
        p_tuk_as = float(tuk_df[(tuk_df["group1"] == "active") & (tuk_df["group2"] == "sham")]["p-adj"].iloc[0])
        p_tuk_ac = float(tuk_df[(tuk_df["group1"] == "active") & (tuk_df["group2"] == "control")]["p-adj"].iloc[0])
        p_tuk_sc = float(tuk_df[(tuk_df["group1"] == "control") & (tuk_df["group2"] == "sham")]["p-adj"].iloc[0])
        raw_chg_as.append(float(p_chg_as))
        raw_chg_tuk_as.append(p_tuk_as)
        chg_mult_r4[name] = {
            "active_vs_sham_raw_P": round(float(p_chg_as), 6),
            "active_vs_sham_tukey_P": round(p_tuk_as, 6),
            "active_vs_control_tukey_P": round(p_tuk_ac, 6),
            "sham_vs_control_tukey_P": round(p_tuk_sc, 6),
        }

    _, q_chg_5, _, _ = multipletests(raw_chg_as, method="fdr_bh")
    _, q_chg_tuk_5, _, _ = multipletests(raw_chg_tuk_as, method="fdr_bh")
    _, holm_chg_3, _, _ = multipletests([raw_chg_as[i] for i in prim_idx], method="holm")
    for idx, name in enumerate(outcome_order):
        chg_mult_r4[name]["active_vs_sham_fdr_q5"] = round(float(q_chg_5[idx]), 6)
        chg_mult_r4[name]["active_vs_sham_tukey_fdr_q5"] = round(float(q_chg_tuk_5[idx]), 6)
        if name in PRIMARY_OUTCOMES:
            chg_mult_r4[name]["active_vs_sham_holm_p3"] = round(float(holm_chg_3[PRIMARY_OUTCOMES.index(name)]), 6)

    # Assemble updated JSON
    out = dict(baseline)
    out["r4_sample_flow_person_level"] = {
        "initial_database_entries": 85,
        "duplicate_active_rows_removed": 5,
        "unique_randomized": 80,
        "unique_allocated": {"control": 29, "active": 22, "sham": 29},
        "discontinued_early_no_week4": {"control": 0, "active": 1, "sham": 2, "total": 3},
        "week4_completers_analyzed": {"control": 29, "active": 21, "sham": 27, "total": 77},
        "week4_records_before_dedup": {"control": 29, "active": 27, "sham": 26, "total": 82},
    }
    out["ancova_r4"] = ancova_r4
    out["post_multiplicity_r4"] = post_mult_r4
    out["change_multiplicity_r4"] = chg_mult_r4

    OUT_JSON.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    print("Saved:", OUT_JSON)

    # Export clean Result_Tables.xlsx
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Table2_Demographics"
    ws1.append(["Variable", "Active (n=21)", "Sham (n=27)", "Control (n=29)", "F", "P"])
    for r in out["table1"]:
        ws1.append([r["variable"], r["active"], r["sham"], r["control"], r["F"], r["P"]])

    ws2 = wb.create_sheet("Table3_Baseline_Post")
    ws2.append(["Measure", "Time", "Active (n=21)", "Sham (n=27)", "Control (n=29)", "F", "P"])
    for b, p in zip(out["table_baseline"], out["table_post"]):
        ws2.append([b["outcome"], "Baseline", b["active"], b["sham"], b["control"], b["F"], b["P"]])
        ws2.append([p["outcome"], "Post", p["active"], p["sham"], p["control"], p["F"], p["P"]])

    ws3 = wb.create_sheet("Table4_ChangeScores")
    ws3.append(["Measure", "Active (n=21)", "Sham (n=27)", "Control (n=29)", "F", "P", "Active_vs_Sham_rawP", "Active_vs_Sham_FDR_q5", "Active_vs_Sham_TukeyP"])
    for r in out["change_score"]:
        m = chg_mult_r4[r["outcome"]]
        ws3.append([r["outcome"], r["active"], r["sham"], r["control"], r["F"], r["P"], m["active_vs_sham_raw_P"], m["active_vs_sham_fdr_q5"], m["active_vs_sham_tukey_P"]])

    ws4 = wb.create_sheet("Table5_ANCOVA_Primary")
    ws4.append(["Measure", "Adj_Active", "Adj_Sham", "Adj_Control", "F(2,73)", "Omnibus_P", "Omnibus_FDR_q5", "Partial_eta2", "Active_vs_Sham_Diff", "CI_95_Lo", "CI_95_Hi", "AS_raw_P", "AS_HC3_P", "AS_FDR_q5", "AS_Holm_P3"])
    for name, _, _, _ in OUTCOMES:
        a = ancova_r4[name]
        av = a["active_vs_sham"]
        ws4.append([
            name,
            a["adjusted_means"]["active"],
            a["adjusted_means"]["sham"],
            a["adjusted_means"]["control"],
            a["F"],
            a["omnibus_raw_P"],
            a["omnibus_fdr_q5"],
            a["partial_eta_sq"],
            av["adj_diff"],
            av["ci_lo"],
            av["ci_hi"],
            av["raw_P"],
            av["hc3_P"],
            av["fdr_q5"],
            av.get("holm_p3", ""),
        ])

    ws5 = wb.create_sheet("TableS8_Multiplicity")
    ws5.append(["Measure", "Analysis", "Active_vs_Sham_raw_P", "Tukey_HSD_P", "BH_FDR_q5", "Holm_P3", "Active_vs_Control_P", "Sham_vs_Control_P"])
    for name, _, _, _ in OUTCOMES:
        a = ancova_r4[name]
        pm = post_mult_r4[name]
        cm = chg_mult_r4[name]
        ws5.append([name, "ANCOVA (Primary)", a["active_vs_sham"]["raw_P"], "N/A", a["active_vs_sham"]["fdr_q5"], a["active_vs_sham"].get("holm_p3", "N/A"), a["active_vs_control"]["raw_P"], a["sham_vs_control"]["raw_P"]])
        ws5.append([name, "Post-intervention ANOVA", pm["active_vs_sham_raw_t_P"], pm["active_vs_sham_tukey_P"], pm["active_vs_sham_t_fdr_q5"], pm.get("active_vs_sham_tukey_holm_p3", "N/A"), pm["active_vs_control_tukey_P"], pm["sham_vs_control_tukey_P"]])
        ws5.append([name, "Change-score ANOVA", cm["active_vs_sham_raw_P"], cm["active_vs_sham_tukey_P"], cm["active_vs_sham_fdr_q5"], cm.get("active_vs_sham_holm_p3", "N/A"), cm["active_vs_control_tukey_P"], cm["sham_vs_control_tukey_P"]])

    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
            c.alignment = Alignment(horizontal="center")

    wb.save(OUT_XLSX)
    print("Saved:", OUT_XLSX)


if __name__ == "__main__":
    main()
