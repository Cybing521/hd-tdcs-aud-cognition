# HD-tDCS and cognition in alcohol dependence

**Effects of High-Definition Transcranial Direct Current Stimulation on Cognitive Function in Male Inpatients with Alcohol Dependence: A Randomized Sham-Controlled Trial**

Single-center, single-blind, three-arm randomized trial (routine care / active HD-tDCS / sham HD-tDCS), Department of Psychiatry, The Second Affiliated Hospital of Henan Medical University (formerly The Second Affiliated Hospital of Xinxiang Medical University; Henan Psychiatric Hospital), Xinxiang, Henan, China, October 2019 – October 2020 (Ethics Approval No. 20190802).

- **Unique randomized participants:** 80 (routine care 29 / active HD-tDCS 22 / sham HD-tDCS 29), reconciled from 85 initial spreadsheet entries after removing 5 duplicate active-arm rows belonging to sham-allocated participants.
- **Discontinued early (no week-4 assessment):** 3 (control 0 / active 1 / sham 2).
- **Analyzed at week 4:** 77 (control 29 / active 21 / sham 27; one record per participant).
- **Journal:** *Frontiers in Psychology* — Major Revision, manuscript ID **1308143**
- **Repository:** <https://github.com/Cybing521/hd-tdcs-aud-cognition>
- **Archived Release (`v1.1.0`):** <https://github.com/Cybing521/hd-tdcs-aud-cognition/releases/tag/v1.1.0>

---

## What is in this repository

| Path | Contents |
|---|---|
| `data/deid/` | De-identified individual-level analysis tables (77 records × 24 variables, one record per participant), per-arm tables, `DEID_REPORT.json`, and hashed codes for the 5 deduplicated records |
| `05_Frontiers_修回材料/01_manuscript/` | Reviewer 4 revised manuscript (clean & tracked changes), response letters (`Response_to_Reviewer4.docx` and earlier rounds), and `Supplementary_Material.docx` (Tables S1–S8 & Figure S1) |
| `05_Frontiers_修回材料/02_tables/` | `Result_Tables.xlsx` (Table 2 demographics through Table 5 primary ANCOVA and Table S8 multiplicity table) |
| `05_Frontiers_修回材料/03_scripts/` | Reproducible Python scripts for recomputation, CONSORT Figure 1 generation, revision building, and verification |
| `05_Frontiers_修回材料/04_results/` | `recomputed_results_r4.json`, `r4_audit_report.json`, and `prepublication_privacy_scan_r4.json` |
| `05_Frontiers_修回材料/05_figures/` | Person-level CONSORT `Figure1_CONSORT_flowchart.png` (600 dpi) and vector `.pdf` |
| `04_data/processed/`, `01_论文正文/`, `02_投稿材料/`, `03_analysis/` | Earlier submission round archives |

## How to reproduce (`v1.1.0`)

Download the standalone `reproducibility_package_v1.1.0.zip` attached to [Release v1.1.0](https://github.com/Cybing521/hd-tdcs-aud-cognition/releases/tag/v1.1.0), unpack it, and run:

```bash
python3 -m venv .venv && . .venv/bin/activate
pip install numpy pandas scipy statsmodels openpyxl matplotlib pillow lxml python-docx
python3 scripts/recompute_all_r4.py
```

## Key statistical results (Primary analysis: Baseline-adjusted ANCOVA)

- **Primary active-vs-sham contrasts** (Benjamini-Hochberg FDR across 5 outcomes; Holm-Bonferroni across 3 primary outcomes):
  - **TMT-B:** adjusted Δ = −30.85 s, 95% CI [−43.47, −18.22], raw P < 0.001, BH-FDR q < 0.001, Holm P < 0.001, partial η² = 0.31
  - **VFT:** adjusted Δ = +3.31 words, 95% CI [1.60, 5.03], raw P < 0.001, BH-FDR q < 0.001, Holm P < 0.001, partial η² = 0.19
  - **HVLT-R:** adjusted Δ = +4.93 words, 95% CI [3.00, 6.87], raw P < 0.001, BH-FDR q < 0.001, Holm P < 0.001, partial η² = 0.28
  - **MMSE / DST:** no statistically significant differences (ANCOVA active-vs-sham FDR q = 0.390 and 0.130); sham vs. routine care showed no statistically significant differences (all P ≥ 0.236).
- Robustness checks (10,000-iteration permutation tests, bootstrap CIs, leave-one-out over all 77 participants, alternative record-assignment sets, and worst-case/tipping-point imputation for the 3 early discharges) all agreed with the primary ANCOVA.

## Data availability and de-identification

Participant names were removed at source and replaced with hashed `study_id` pseudonyms; the name-to-code mapping stays with the originating hospital and is not redistributed. Identifiable records remain at The Second Affiliated Hospital of Henan Medical University.
