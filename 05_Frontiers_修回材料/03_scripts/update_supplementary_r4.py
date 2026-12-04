#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Update Supplementary_Material.docx for Reviewer 4 revision:
  - Update Table S1 into clear Part A (person-level flow: 80 -> 3 -> 77) and Part B
    (separate database deduplication: 85 initial entries / 82 week-4 rows -> 80 / 77)
  - Update Table S7 with simultaneous bilateral current definition, study timeline,
    absence of structured psychotherapy/CBT, and cognitive battery administration details
  - Insert Table S8 (Multiplicity-adjusted active-vs-sham comparisons across primary ANCOVA
    and supporting post-intervention and change-score analyses) right before Figure S1
  - Preserve Tables S2-S6 and de-identified Supplementary Figure S1 intact, pure black text.
"""

from __future__ import annotations

import copy
import json
import sys
from pathlib import Path
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent))
from docx_edit import Docx, qn  # noqa: E402
from docx_helpers import accepted_text, find_unique  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
BASE_SUPP = ROOT / "01_manuscript" / "baseline" / "Supplementary_Material.docx"
BASE_MS = ROOT / "01_manuscript" / "baseline" / "Manuscript_Frontiers_投稿版_1016.docx"
OUT_SUPP = ROOT / "01_manuscript" / "Supplementary_Material.docx"
RESULTS_JSON = ROOT / "05_results" / "recomputed_results_r4.json"

AUTHOR = "Authors"
DATE = "2026-12-03T00:00:00Z"


def fmt_p(v) -> str:
    if v in (None, "", "N/A"):
        return "N/A"
    f = float(v)
    return "<0.001" if f < 0.001 else f"{f:.3f}"


def style_table_black(tbl, font_half_pt: int = 18, first_col_left: bool = True) -> None:
    trs = tbl.findall(qn("tr"))
    for idx, tr in enumerate(trs):
        trPr = tr.find(qn("trPr"))
        if trPr is None:
            trPr = etree.Element(qn("trPr"))
            tr.insert(0, trPr)
        if trPr.find(qn("cantSplit")) is None:
            etree.SubElement(trPr, qn("cantSplit"))
        if idx == 0 and trPr.find(qn("tblHeader")) is None:
            etree.SubElement(trPr, qn("tblHeader"))
        for col_idx, tc in enumerate(tr.findall(qn("tc"))):
            for p in tc.findall(qn("p")):
                pPr = p.find(qn("pPr"))
                if pPr is None:
                    pPr = etree.Element(qn("pPr"))
                    p.insert(0, pPr)
                jc = pPr.find(qn("jc"))
                if jc is None:
                    jc = etree.SubElement(pPr, qn("jc"))
                if idx == 0:
                    jc.set(qn("val"), "left" if (col_idx == 0 and first_col_left) else "center")
                else:
                    jc.set(qn("val"), "left" if (col_idx == 0 and first_col_left) else "center")
            for r in tc.findall(".//" + qn("r")):
                rpr = r.find(qn("rPr"))
                if rpr is None:
                    rpr = etree.Element(qn("rPr"))
                    r.insert(0, rpr)
                for col in list(rpr.findall(qn("color"))):
                    rpr.remove(col)
                etree.SubElement(rpr, qn("color")).set(qn("val"), "000000")
                for sz_tag in ("sz", "szCs"):
                    for old in list(rpr.findall(qn(sz_tag))):
                        rpr.remove(old)
                    etree.SubElement(rpr, qn(sz_tag)).set(qn("val"), str(font_half_pt))
                if idx > 0 and col_idx == 0 and rpr.find(qn("b")) is None:
                    etree.SubElement(rpr, qn("b"))


def style_s7_left_prose(tbl) -> None:
    trs = tbl.findall(qn("tr"))
    for idx, tr in enumerate(trs):
        trPr = tr.find(qn("trPr"))
        if trPr is None:
            trPr = etree.Element(qn("trPr"))
            tr.insert(0, trPr)
        if trPr.find(qn("cantSplit")) is None:
            etree.SubElement(trPr, qn("cantSplit"))
        if idx == 0 and trPr.find(qn("tblHeader")) is None:
            etree.SubElement(trPr, qn("tblHeader"))
        for col_idx, tc in enumerate(tr.findall(qn("tc"))):
            for p in tc.findall(qn("p")):
                pPr = p.find(qn("pPr"))
                if pPr is None:
                    pPr = etree.Element(qn("pPr"))
                    p.insert(0, pPr)
                jc = pPr.find(qn("jc"))
                if jc is None:
                    jc = etree.SubElement(pPr, qn("jc"))
                jc.set(qn("val"), "left" if idx > 0 else ("left" if col_idx == 0 else "center"))
                sp = pPr.find(qn("spacing"))
                if sp is None:
                    sp = etree.SubElement(pPr, qn("spacing"))
                sp.set(qn("before"), "20")
                sp.set(qn("after"), "20")
                sp.set(qn("line"), "220")
                sp.set(qn("lineRule"), "auto")
            for r in tc.findall(".//" + qn("r")):
                rpr = r.find(qn("rPr"))
                if rpr is None:
                    rpr = etree.Element(qn("rPr"))
                    r.insert(0, rpr)
                for col in list(rpr.findall(qn("color"))):
                    rpr.remove(col)
                etree.SubElement(rpr, qn("color")).set(qn("val"), "000000")
                for sz_tag in ("sz", "szCs"):
                    for old in list(rpr.findall(qn(sz_tag))):
                        rpr.remove(old)
                    etree.SubElement(rpr, qn(sz_tag)).set(qn("val"), "17")
                if idx > 0 and col_idx == 0 and rpr.find(qn("b")) is None:
                    etree.SubElement(rpr, qn("b"))


def main() -> None:
    res = json.loads(RESULTS_JSON.read_text(encoding="utf-8"))
    src_ms = Docx(BASE_MS)
    tpl_table = src_ms.tables()[0]

    d = Docx(BASE_SUPP)

    # 1. Update intro paragraph
    intro_p = find_unique(d, "This file contains the supplementary analyses referenced in the main text")
    d.set_paragraph_text(
        intro_p,
        "This file contains the supplementary analyses referenced in the main text (Tables S1–S6 and Table S8) "
        "together with the supplemental protocol, stimulation hardware, inpatient pharmacotherapy, "
        "cognitive battery details, archival documentation, and ethics metadata (Table S7 and Figure S1). "
        "Every statistical value in Tables S1–S6 and Table S8 was recomputed from the de-identified "
        "individual-level dataset (n=77).",
        "clean",
        AUTHOR,
        DATE,
    )

    # 2. Replace Table S1 (index 0)
    s1_cap = find_unique(d, "Table S1. Participant flow and derivation of the primary analysis set.")
    d.set_paragraph_text(
        s1_cap,
        "Table S1. Person-level participant flow (Part A) and separate pre-analysis database deduplication reconciliation (Part B).",
        "clean",
        AUTHOR,
        DATE,
    )
    old_t1 = s1_cap.getnext()
    assert old_t1.tag == qn("tbl")
    s1_rows = [
        ["Part A — Unique participant flow (enrollment to analysis)", "", ""],
        ["Unique participants assessed & randomized (1:1:1 target)", "80", "Control 29, Active 22, Sham 29"],
        ["Discontinued early (early hospital discharge before 14 sessions)", "3", "Control 0, Active 1, Sham 2 (no week-4 data)"],
        ["Unique week-4 completers analyzed (1 record per participant)", "77", "Control 29, Active 21, Sham 27"],
        ["Part B — Separate pre-analysis spreadsheet deduplication", "", ""],
        ["Initial uncleaned spreadsheet entries", "85", "Control 29, Active 28, Sham 28 (included 5 duplicate active-arm rows)"],
        ["Week-4 rows on file prior to deduplication", "82", "Control 29, Active 27, Sham 26"],
        ["Duplicate active-arm rows removed (sham participants P-A–P-D & P-E)", "−5", "Removed double-counted rows; 0 unique participants excluded"],
        ["Retained P-E record moved from active sheet to sham arm", "0", "Active −1, Sham +1 per original randomization log"],
        ["Reconciled primary analysis set", "77", "Control 29, Active 21, Sham 27 (identical to Part A completers)"],
    ]
    new_t1 = d.build_table(tpl_table, ["Stage / Step", "Count", "Group Breakdown / Explanation"], s1_rows, mode="clean", author=AUTHOR, date=DATE, widths=[4.2, 0.9, 4.4])
    style_table_black(new_t1, font_half_pt=18, first_col_left=True)
    # Left align col 2 in Table S1 for readability
    for tr in new_t1.findall(qn("tr"))[1:]:
        tcs = tr.findall(qn("tc"))
        for p in tcs[2].findall(qn("p")):
            p.find(qn("pPr")).find(qn("jc")).set(qn("val"), "left")
    old_t1.addnext(new_t1)
    old_t1.getparent().remove(old_t1)

    s1_note = find_unique(d, "Note: the five removed rows were a data-quality correction")
    d.set_paragraph_text(
        s1_note,
        "Note: Part A traces unique individuals (80 randomized → 3 early discharges → 77 analyzed). "
        "Part B documents database deduplication: the initial count of 85 reflected uncleaned spreadsheet rows "
        "containing five duplicate active-arm entries for five sham-allocated participants (P-A–P-E). Removing "
        "those five duplicate rows reduced the row count from 85 to 80 (and week-4 rows from 82 to 77) without "
        "removing any unique participant or discarding outcome data.",
        "clean",
        AUTHOR,
        DATE,
    )

    # 3. Replace Table S7
    s7_cap = find_unique(d, "Table S7. Supplemental trial protocol, stimulation hardware")
    d.set_paragraph_text(
        s7_cap,
        "Table S7. Supplemental trial protocol, simultaneous bilateral stimulation parameters, study timeline, routine inpatient care, cognitive battery details, and archival metadata.",
        "clean",
        AUTHOR,
        DATE,
    )
    old_s7 = s7_cap.getnext()
    assert old_s7.tag == qn("tbl")
    s7_rows = [
        [
            "Ethics approval and institutional affiliation",
            "Approved by the Institutional Ethics Committee of Henan Psychiatric Hospital, The Second Affiliated Hospital of Xinxiang Medical University (now officially renamed The Second Affiliated Hospital of Henan Medical University), Xinxiang, Henan, China; Ethics Approval No. 20190802. Written informed consent was obtained from all participants and their guardians before enrollment.",
            "Complete; verified against institutional approval record.",
        ],
        [
            "Simultaneous bilateral montage & electrode specifications",
            "Soterix MXN-9 HD-tES (Model 9002A) in DC mode stimulating both hemispheres simultaneously via two independent sets of five 12-mm-diameter Ag/AgCl ring electrodes (SigmaGel conductive gel, Parker Laboratories, Inc.). Left DLPFC 4×1 ring: +1.0 mA anodal center at F3 (returns FP1, F7, C1, C3; nominally ~−0.25 mA each). Right DLPFC 4×1 ring: −1.0 mA cathodal center at F4 (returns FP2, F8, C2, C4; nominally ~+0.25 mA each).",
            "Complete; clarifies simultaneous bilateral delivery and ±1.0 mA definition.",
        ],
        [
            "Current ramp, impedance check & session completion",
            "20 min once daily for 14 consecutive sessions. Target current dialed directly on front-panel controls without manual stepping (active-mode internal ramp governed by default device firmware). Sham mode delivered current only during the first 30 s and final 30 s (undisclosed). Pre-session color-coded impedance check (green/yellow/red) required all active channels green before stimulation. A clinician escorted each inpatient to the room where a dedicated operator delivered the session.",
            "Firmware ramp duration not separately logged; impedance used as visual pass/fail gate without electronic export; complete 2019–2020 paper log & pre-2023 device logs non-retrievable after relocations (surviving notes in Figure S1).",
        ],
        [
            "Study timeline & testing interval",
            "Weeks 1–2 (Days 1–14): Inpatient admission, consent, and acute detoxification. End of Week 2: Baseline cognitive testing after acute withdrawal resolved and benzodiazepines were tapered/discontinued, followed by randomization. Weeks 3–4 (Days 15–28): 14 consecutive daily HD-tDCS or routine-care days. End of Week 4: Post-intervention cognitive testing after completing the 14-day schedule.",
            "Exact interval in hours between the 14th stimulation session and week-4 testing was not logged in the study database.",
        ],
        [
            "Routine care, medications & psychological treatments",
            "All three arms received identical routine inpatient care. Detoxification used predominantly oral oxazepam (15–30 mg TID, individualized), tapered and discontinued prior to week-2 baseline testing. Low-dose oral trazodone was permitted as clinically indicated for comorbid anxiety, depressive symptoms, or sleep disturbance (could continue during weeks 2–4). No arm received structured psychotherapy (including CBT), cognitive training, neurofeedback, or other neuromodulation.",
            "Regimen verified; individual daily doses managed in clinical charts and not abstracted as structured covariates in the de-identified dataset.",
        ],
        [
            "Cognitive test battery & alternate forms",
            "Administered individually in a quiet room using standardized Chinese instructions and fixed scoring rules (same test forms at week 2 and week 4; no alternate forms used): TMT-B (1–13 & A–L alternating, immediate error correction, time in s); VFT (60-s animal category fluency, unique count); HVLT-R (12 nouns × 3 immediate-recall trials, sum 0–36); MMSE (12 items, 0–30, cutoffs ≤17/≤20/≤24); DST (forward 3–13 + backward 2–10, 2-error stop, sum of highest spans).",
            "Complete; practice/retest effects and unblinded assessor limitations discussed in main text.",
        ],
    ]
    new_s7 = d.build_table(tpl_table, ["Domain", "Specification / Clinical Procedure", "Archival / Reporting Status"], s7_rows, mode="clean", author=AUTHOR, date=DATE, widths=[1.85, 5.25, 2.9])
    style_s7_left_prose(new_s7)
    old_s7.addnext(new_s7)
    old_s7.getparent().remove(old_s7)

    # 4. Insert Table S8 right before Supplementary Figure S1 title paragraph
    fig_s1_title = find_unique(d, "Supplementary Figure S1. De-identified surviving partial")
    cap_s8 = d._new_paragraph(
        "Table S8. Multiplicity-adjusted active-versus-sham comparisons across primary (baseline-adjusted ANCOVA) and supporting (unadjusted post-intervention and change-score) analyses.",
        None,
        "clean",
        AUTHOR,
        DATE,
        template=s1_cap,
    )
    pPr_c = cap_s8.find(qn("pPr"))
    if pPr_c is None:
        pPr_c = etree.Element(qn("pPr"))
        cap_s8.insert(0, pPr_c)
    if pPr_c.find(qn("pageBreakBefore")) is None:
        etree.SubElement(pPr_c, qn("pageBreakBefore"))
    fig_s1_title.addprevious(cap_s8)

    anc = res["ancova_r4"]
    pm = res["post_multiplicity_r4"]
    cm = res["change_multiplicity_r4"]
    s8_rows = []
    for name in ["TMT-B", "VFT", "HVLT-R", "MMSE", "DST"]:
        a = anc[name]
        av = a["active_vs_sham"]
        s8_rows.append([
            f"{name} (ANCOVA, Primary)",
            f"{'+' if av['adj_diff']>0 else ''}{av['adj_diff']:.2f} [{av['ci_lo']:.2f}, {av['ci_hi']:.2f}]",
            fmt_p(av["raw_P"]),
            fmt_p(av["hc3_P"]),
            "N/A",
            fmt_p(av["fdr_q5"]),
            fmt_p(av.get("holm_p3")),
            fmt_p(a["sham_vs_control"]["raw_P"]),
        ])
        p_m = pm[name]
        diff_post = res["effect_sizes_post"][name]["active_vs_sham"]["mean_diff"]
        s8_rows.append([
            f"{name} (Week-4 ANOVA, Supporting)",
            f"{'+' if diff_post>0 else ''}{diff_post:.2f}",
            fmt_p(p_m["active_vs_sham_raw_t_P"]),
            "N/A",
            fmt_p(p_m["active_vs_sham_tukey_P"]),
            fmt_p(p_m["active_vs_sham_t_fdr_q5"]),
            fmt_p(p_m.get("active_vs_sham_tukey_holm_p3")),
            fmt_p(p_m["sham_vs_control_tukey_P"]),
        ])
        c_m = cm[name]
        diff_chg = res["effect_sizes_change"][name]["active_vs_sham"]["mean_diff"]
        s8_rows.append([
            f"{name} (Change-score, Supporting)",
            f"{'+' if diff_chg>0 else ''}{diff_chg:.2f}",
            fmt_p(c_m["active_vs_sham_raw_P"]),
            "N/A",
            fmt_p(c_m["active_vs_sham_tukey_P"]),
            fmt_p(c_m["active_vs_sham_fdr_q5"]),
            fmt_p(c_m.get("active_vs_sham_holm_p3")),
            fmt_p(c_m["sham_vs_control_tukey_P"]),
        ])

    s8_header = [
        "Outcome & Analytic Tier",
        "Active − Sham Δ",
        "Raw P",
        "HC3 P",
        "Tukey HSD P",
        "BH-FDR q (5 outcomes)",
        "Holm P (3 primary)",
        "Sham vs. Control P",
    ]
    tbl_s8 = d.build_table(tpl_table, s8_header, s8_rows, mode="clean", author=AUTHOR, date=DATE, widths=[2.3, 1.55, 0.75, 0.75, 0.9, 1.1, 1.0, 1.0])
    style_table_black(tbl_s8, font_half_pt=15, first_col_left=True)
    cap_s8.addnext(tbl_s8)

    s8_note = d._new_paragraph(
        "Note: BH-FDR q values adjust across all five cognitive outcomes within each analytic tier; Holm P values adjust across the three prespecified primary outcomes (TMT-B, VFT, HVLT-R). For Week-4 and Change-score rows, Sham vs. Control P reflects Tukey HSD.",
        None,
        "clean",
        AUTHOR,
        DATE,
        template=s1_note,
    )
    tbl_s8.addnext(s8_note)

    # Ensure zero blue text anywhere in Supplementary
    for rpr in d.root.findall(".//" + qn("rPr")):
        for col in list(rpr.findall(qn("color"))):
            val = (col.get(qn("val")) or "").upper()
            if val not in ("000000", "AUTO", ""):
                col.set(qn("val"), "000000")

    d.save(OUT_SUPP)
    print("Saved:", OUT_SUPP)


if __name__ == "__main__":
    main()
