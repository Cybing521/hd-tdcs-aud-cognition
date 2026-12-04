#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate point-by-point Response_to_Reviewer4.docx and concise Chinese author checklist."""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
RESULTS_JSON = ROOT / "05_results" / "recomputed_results_r4.json"
OUT_RESP = ROOT / "01_manuscript" / "Response_to_Reviewer4.docx"
OUT_CHK = ROOT / "01_manuscript" / "待作者核对清单_R4.docx"

BLACK = RGBColor(0x00, 0x00, 0x00)


def set_cell_margins(cell, top=80, bottom=80, left=110, right=110):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def apply_three_line_table(table):
    tblPr = table._tbl.tblPr
    borders = tblPr.first_child_found_in("w:tblBorders")
    if borders is not None:
        tblPr.remove(borders)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "bottom", "left", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tblPr.append(borders)

    n_rows = len(table.rows)
    for r_idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if r_idx == 0:
            trPr.append(OxmlElement("w:tblHeader"))
        for cell in row.cells:
            set_cell_margins(cell)
            tcPr = cell._tc.get_or_add_tcPr()
            cb = tcPr.first_child_found_in("w:tcBorders")
            if cb is not None:
                tcPr.remove(cb)
            cb = OxmlElement("w:tcBorders")
            for edge in ("top", "bottom", "left", "right"):
                el = OxmlElement(f"w:{edge}")
                el.set(qn("w:val"), "nil")
                cb.append(el)
            if r_idx == 0:
                top = cb.find(qn("w:top"))
                top.set(qn("w:val"), "single")
                top.set(qn("w:sz"), "12")
                top.set(qn("w:color"), "000000")
                bot = cb.find(qn("w:bottom"))
                bot.set(qn("w:val"), "single")
                bot.set(qn("w:sz"), "6")
                bot.set(qn("w:color"), "000000")
            elif r_idx == n_rows - 1:
                bot = cb.find(qn("w:bottom"))
                bot.set(qn("w:val"), "single")
                bot.set(qn("w:sz"), "12")
                bot.set(qn("w:color"), "000000")
            tcPr.append(cb)


def add_run(p, text: str, *, bold=False, italic=False, size=11, font="Times New Roman"):
    r = p.add_run(text)
    r.font.name = font
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    r.font.size = Pt(size)
    r.font.color.rgb = BLACK
    r.bold = bold
    r.italic = italic
    return r


def add_para(doc, text: str = "", *, bold=False, italic=False, size=11, before=0, after=6, line=1.15, left_indent=0.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = line
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    if text:
        add_run(p, text, bold=bold, italic=italic, size=size)
    return p


def build_response(res: dict) -> None:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.9)
        sec.bottom_margin = Inches(0.9)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)

    add_para(doc, "Response to Reviewer 4", bold=True, size=15, before=0, after=4)
    add_para(
        doc,
        "Manuscript: Effects of High-Definition Transcranial Direct Current Stimulation on Cognitive Function in Male Inpatients with Alcohol Dependence: A Randomized Sham-Controlled Trial",
        italic=True,
        size=10.5,
        after=2,
    )
    add_para(doc, "Journal: Frontiers in Psychology — Manuscript ID 1308143", size=10.5, after=10)

    add_para(
        doc,
        "We sincerely thank Reviewer 4 for the thorough, constructive, and fair evaluation of our revised manuscript. "
        "Your six comments identified real gaps in clarity, analytic hierarchy, methodological reporting, and interpretive restraint. "
        "We have revised the manuscript, Figure 1, Tables 1–6, and Supplementary Material (Tables S1, S7, and S8) accordingly, "
        "with all changes tracked in the marked-up copy. Every numerical value reported below was verified directly from the "
        "de-identified individual-level dataset (n=77).",
        after=10,
    )

    anc = res["ancova_r4"]
    pm = res["post_multiplicity_r4"]
    cm = res["change_multiplicity_r4"]

    comments = [
        (
            "Comment 1. The participant numbers need a clearer explanation",
            'Reviewer 4 Comment: "I could not reconcile the number of participants described in the Methods with the number included in the analyses (pp. 8-9; Figure 1; Supplementary Table S1). The manuscript states that 85 people were randomized and three did not have a follow-up assessment, but only 77 people were analyzed. The explanation about removing duplicate or incorrect records is helpful, but I am still unclear whether the original count of 85 refers to different people or includes duplicate records. If five rows were duplicates of people who remained in the study, why does removing those rows reduce the number of participants rather than just the number of records? Please provide a simpler explanation that follows people from enrollment to analysis, with the number originally assigned to each group, the number assessed at follow-up, and the reasons anyone was not included. The data cleaning steps could be described separately. This is particularly important because the final active group is smaller than the other two groups."',
            "We thank the Reviewer for catching this arithmetic ambiguity. You are completely right: the initial count of 85 reflected raw spreadsheet entries rather than 85 unique individuals. Because five rows in the active-arm spreadsheet were duplicate entries for five participants who had actually been randomized to the sham arm (P-A through P-D already had valid records in the sham file, and P-E had two entries in the active file), the true number of unique randomized individuals was 80 (routine care n=29, active HD-tDCS n=22, sham HD-tDCS n=29). Of those 80 unique individuals, 3 discontinued early due to hospital discharge before completing 14 sessions (0 control, 1 active, 2 sham) and had no week-4 cognitive assessment; all remaining 77 unique participants completed week-4 testing and entered the primary analysis (control n=29, active n=21, sham n=27), with one record per participant.\n\n"
            "Thus, removing the five duplicate active-arm rows reduced the spreadsheet row count (from 85 initial entries to 80 unique participants, and from 82 week-4 rows on file to 77 unique week-4 completers) without excluding any unique participant or discarding any outcome data. The smaller sample size in the active arm (n=22 randomized; n=21 analyzed) relative to sham (n=29 randomized; n=27 analyzed) and control (n=29) reflects unrestricted random-number-table allocation without constrained block sizes, together with correcting the six misfiled active-sheet rows prior to analysis.\n\n"
            "To make this completely transparent, we now separate the person-level participant flow (80 randomized → 3 early discharges → 77 analyzed) from the database deduplication step across the Abstract, Methods (Participants vs. a separate Data verification and deduplication paragraph), Results, a redesigned person-level CONSORT Figure 1, and a two-part Supplementary Table S1 (Part A: Unique participant flow; Part B: Database deduplication).",
            "Abstract (Methods); Methods — Participants & Data verification and deduplication; Results (opening); Discussion (paragraph 1); Figure 1 & Figure 1 legend; Supplementary Table S1a/S1b (and Supplementary Material Table S1).",
        ),
        (
            "Comment 2. More information is needed about the intervention and routine care",
            'Reviewer 4 Comment: "The authors explain the electrode locations and session schedule, but there needs to be more detail. Were the left and right sides stimulated at the same time? What does ±1.0 mA mean for the current delivered at each location? Please include the electrode size and material, how the current increased and decreased at the start and end of a session, and how completion of the sessions was checked. Some of these details are referred to in the Author Completion Checklist, but the checklist does not actually provide them. Also, include a clearer account of routine care. Which medications were used? Were participants still receiving them during cognitive testing? Were other psychological treatments provided? The manuscript says the baseline assessment occurred during week 2 and follow-up during week 4, but a short timeline would help explain how detoxification, testing, and the 14 stimulation sessions fit together. Please also state how soon after the final session the follow-up tests were administered."',
            "We have integrated all verified technical, pharmacological, and timeline details directly into the Methods (Procedures and Routine inpatient care) and Supplementary Table S7, and removed all protocol deferrals from the Author Completion Checklist (now strictly an administrative metadata checklist).\n\n"
            "1. Simultaneous bilateral stimulation and definition of ±1.0 mA: Both hemispheres were stimulated simultaneously during each 20-min session via two independent 4×1 rings on a Soterix MXN-9 HD-tES device (Model 9002A, DC mode). Specifically, ±1.0 mA denotes +1.0 mA anodal current delivered through the left DLPFC central electrode at F3 (with −1.0 mA total return current distributed across FP1, F7, C1, and C3, nominally approximately −0.25 mA per return electrode) concurrently with −1.0 mA cathodal current delivered through the right DLPFC central electrode at F4 (with +1.0 mA total return current distributed across FP2, F8, C2, and C4, nominally approximately +0.25 mA per return electrode).\n"
            "2. Electrodes, ramp, impedance, and adherence checks: Stimulation used two sets of five 12-mm-diameter Ag/AgCl ring electrodes with SigmaGel conductive gel. Target current was dialed directly on the MXN-9 front-panel controls without manual stepping; active-mode ramp-up/ramp-down timing was governed by default device firmware and was not separately logged, whereas sham mode delivered current only during the first 30 s and final 30 s of the 20-min session (undisclosed to participants). Pre-session contact quality was verified visually on the device's color-coded impedance display (green = acceptable, yellow = intermediate, red = high), refitting or adding gel until all active channels displayed green (impedance values were not electronically exported). A study clinician escorted each inpatient to the stimulation room where a dedicated operator delivered each session; archival status of pre-2023 logs is disclosed in Methods, Supplementary Table S7, and Supplementary Figure S1.\n"
            "3. Routine care, medications, and psychological interventions: All three arms received identical supportive ward management. Acute detoxification used predominantly oral oxazepam (15–30 mg three times daily, individualized) tapered and discontinued before week-2 baseline testing; low-dose oral trazodone was permitted as clinically indicated for comorbid anxiety, depressive symptoms, or sleep disturbance (which could continue during weeks 2–4; individual daily doses were not abstracted into the de-identified dataset). No arm received structured psychotherapy (including cognitive behavioral therapy), structured cognitive training, neurofeedback, or other neuromodulation.\n"
            "4. Study timeline and testing interval: We added an explicit timeline in Methods — Procedures (Weeks 1–2: admission, consent, acute detoxification; End of Week 2: baseline testing after withdrawal resolution and benzodiazepine taper/discontinuation, followed by randomization; Weeks 3–4: 14 consecutive daily sessions; End of Week 4: post-intervention testing after completing the 14-day schedule) and state transparently that the exact interval in hours between the 14th session and week-4 testing was not logged in the study database.",
            "Introduction (montage paragraph); Methods — Procedures (with Study timeline) & Routine inpatient care; Discussion (Limitations); Pre-Publication Author Metadata Checklist; Supplementary Table S7.",
        ),
        (
            "Comment 3. The cognitive measures are described too briefly",
            'Reviewer 4 Comment: "The Outcome Measures section is only a few sentences long (p. 11). Since cognition is the main outcome, more information about the tests would help readers evaluate the findings. For example, was verbal fluency based on a category or a starting letter, and how long did participants have? Did Digit Span include forward, backward, or both? Which HVLT-R score was used? In general, much more detail about the cognitive tests. Because the same participants were tested twice within a short period, please explain whether alternate forms were used and how possible practice effects were considered. The comparison groups help with this issue, but readers still need to know whether participants saw the same test materials twice. Also, some explanation of what the score differences might mean in practical terms. A statistically significant improvement does not necessarily show that participants would function better in daily life or have better alcohol treatment outcomes."',
            "We have substantially expanded Methods — Outcome measures using the exact protocol details from our study records and added practical-interpretation and retest-effect discussions:\n\n"
            "1. Full test descriptions: Each participant was tested individually in a quiet room using standardized Chinese instructions and fixed scoring criteria: (i) TMT-B (primary): randomly arrayed numbers 1–13 and letters A–L connected alternately in ascending order (1–A–2–B–…–L–13), with errors pointed out immediately for correction while timing continued (score = completion time in seconds); (ii) VFT (primary): 60-s semantic category fluency requiring as many unique animal names as possible in 1 min (repeated names counted once); (iii) HVLT-R (primary): 12 distinct nouns read aloud across three immediate-recall trials, analyzed as the sum of recalled words across all 3 trials (range 0–36; delayed recall and recognition were not separately analyzed); (iv) MMSE (secondary): 12 items, total score 0–30, Chinese education-adjusted screening cutoffs ≤17 illiterate, ≤20 primary school, ≤24 junior high or above; (v) DST (secondary): both forward span (3–13 digits) and backward span (2–10 digits), stopping after two consecutive errors at a span length, analyzed as the sum of highest forward and backward spans.\n"
            "2. Alternate forms and practice effects: We state explicitly in Methods and Discussion that alternate test forms were not used; participants saw the same test materials at weeks 2 and 4 (2 weeks apart). Practice/retest effects therefore likely contributed to score gains across all three arms, and although sham and routine-care arms control for shared retest exposure, active stimulation could have amplified task-specific learning.\n"
            "3. Practical/clinical meaning: In the Discussion, we interpret the ANCOVA-adjusted raw differences (−30.85 s on TMT-B, +3.31 animal names in 60 s on VFT, and +4.93 words across 3 HVLT-R trials) and explicitly note that minimal clinically important differences for these tests are not established in inpatient alcohol dependence, no daily functioning or alcohol treatment outcomes were measured, and statistically significant short-term score differences do not establish better everyday functioning or reduced relapse.",
            "Methods — Outcome measures; Discussion (paragraphs 2, 4, Limitations, and Conclusion); Supplementary Table S7.",
        ),
        (
            "Comment 4. Blinding and group differences in contact time need clarification",
            'Reviewer 4 Comment: "The manuscript states that the outcome assessors were not blinded and that allocation concealment could not be verified (pp. 9 and 12). It\'s good that these limitations were acknowledged. However, I think they need to be connected more directly to the interpretation of the cognitive results. Could knowing a participant\'s treatment group influence instructions, encouragement, timing, or scoring? Please describe any procedures used to keep assessments consistent. It is also unclear whether participants could tell that they were receiving active or sham stimulation. Since this was not assessed, the Discussion should acknowledge that differences in expectations may have contributed to the results. The active vs. sham comparison is useful because both groups had device sessions. The comparison with routine care is harder to interpret because that group did not receive the extra contact time. You should avoid saying that the study completely isolates the effect of the electrical current."',
            "We agree completely and have revised Methods and Discussion to address all three mechanisms directly:\n\n"
            "1. Unblinded assessors, allocation concealment, and standardization procedures: Methods — Integrity of the blind and Outcome measures now specify that assessors used standardized Chinese written instructions and fixed scoring criteria in a quiet room to promote consistency, though no formal inter-rater reliability audit was performed. In Discussion (Limitations), we explicitly connect assessor knowledge of group assignment to concrete test-administration risks: verbal presentation pacing on DST and HVLT-R, error prompting or stopwatch timing on TMT-B, encouragement during the 60-s VFT interval, and borderline scoring decisions, any of which could inflate active-arm performance. We also link undocumented allocation concealment to potential selection bias at enrollment.\n"
            "2. Unassessed participant blinding and expectancy: Methods and Discussion now state explicitly that sham credibility and expectancy ratings were not collected, and that sensory perceptibility between 20 min of continuous active stimulation and 30-s sham ramps could have generated differential participant expectations contributing to the active-versus-sham difference.\n"
            "3. Contact-time confounding and removing overstatements: We removed all statements claiming that the study 'isolates stimulation-specific benefit' or 'isolates the delivered current'. Methods — Routine inpatient care and Discussion explicitly note that comparisons involving routine care are confounded by unmatched daily device-contact time (14 × 20-min operator-attended sessions), and that even the active-versus-sham comparison cannot completely separate physiological current effects from unmeasured expectancy or unblinded assessment.",
            "Methods — Routine inpatient care, Outcome measures, & Integrity of the blind; Discussion (paragraphs 2, 3, Limitations, and Conclusion).",
        ),
        (
            "Comment 5. The analysis section is difficult to follow",
            'Reviewer 4 Comment: "The manuscript reports several approaches, including post-treatment comparisons, change scores, ANCOVA, permutation tests, bootstrap intervals, and analyses of missing outcomes. These may be useful, but it was difficult to identify which analysis readers should treat as the main test of the study question. Authors should state the primary comparison and analysis clearly, and explain the purpose of the other analyses in simpler terms. A short summary table identifying the main analysis and the additional checks could help. Please also clarify which results were corrected for multiple comparisons. The manuscript says that the five post-intervention group tests were corrected, while other analyses use uncorrected p-values. It was unclear how this applies to the active vs. sham comparisons emphasized in the conclusions."',
            "We have reorganized Statistical analysis, Results, and the Tables to establish an unmistakable analytic hierarchy and consistent multiplicity control:\n\n"
            f"1. Primary analysis and simplified hierarchy + new Table 1: We explicitly designate the active-versus-sham contrast from baseline-adjusted ANCOVA (week-4 score ~ group + baseline score) across the three prespecified primary outcomes (TMT-B, VFT, HVLT-R) as the primary test of the study hypothesis. We simplified the description of all supporting parametric analyses (unadjusted week-4 ANOVA, change-score ANOVA, within-group paired t-tests) and sensitivity checks (permutation, bootstrap, leave-one-out, record-assignment sets, and worst-case imputation), and added a concise summary table (new Table 1 in Methods; previous Tables 1–5 renumbered to Tables 2–6). Table 5 (formerly Table 4) now highlights the primary ANCOVA active-versus-sham adjusted differences, 95% CIs, and FDR-adjusted q values.\n"
            f"2. Multiplicity correction across primary and supporting active-vs-sham contrasts: We applied Benjamini-Hochberg FDR correction across all five outcomes (as well as Holm-Bonferroni across the three primary outcomes and Tukey HSD across the three arm pairs) to the emphasized active-versus-sham contrasts (reported in Abstract, Methods, Results, Table 5, and new Supplementary Table S8). All three primary outcomes remained significant after multiplicity correction: ANCOVA active-vs-sham TMT-B (Δ={anc['TMT-B']['active_vs_sham']['adj_diff']:.2f} s, 95% CI [{anc['TMT-B']['active_vs_sham']['ci_lo']:.2f}, {anc['TMT-B']['active_vs_sham']['ci_hi']:.2f}], raw P<0.001, BH-FDR q<0.001, Holm P<0.001), VFT (Δ=+{anc['VFT']['active_vs_sham']['adj_diff']:.2f}, 95% CI [{anc['VFT']['active_vs_sham']['ci_lo']:.2f}, {anc['VFT']['active_vs_sham']['ci_hi']:.2f}], raw P<0.001, q<0.001, Holm P<0.001), and HVLT-R (Δ=+{anc['HVLT-R']['active_vs_sham']['adj_diff']:.2f}, 95% CI [{anc['HVLT-R']['active_vs_sham']['ci_lo']:.2f}, {anc['HVLT-R']['active_vs_sham']['ci_hi']:.2f}], raw P<0.001, q<0.001, Holm P<0.001); unadjusted week-4 Tukey P={pm['TMT-B']['active_vs_sham_tukey_P']:.3f}, {pm['VFT']['active_vs_sham_tukey_P']:.3f}, <0.001 (FDR q≤0.025); change-score FDR q={cm['TMT-B']['active_vs_sham_fdr_q5']:.3f}, {cm['VFT']['active_vs_sham_fdr_q5']:.3f}, <0.001.",
            "Abstract; Methods — Statistical analysis, Outcome hierarchy, sample size, and multiple testing, & new Table 1; Results (Tables 2–6, especially Table 5); Supplementary Table S8.",
        ),
        (
            "Comment 6. The conclusions should be more cautious",
            'Reviewer 4 Comment: "The results are promising, but this is a relatively small, single-center study with only male inpatients and no longer-term follow-up. The authors acknowledge these issues, but phrases such as sham equaled control and statements about isolating stimulation-specific benefit still seem too strong. Not finding a significant difference between sham and routine care does not necessarily show that the two treatments are equivalent. I would also be cautious about describing the effects as domain-specific. Improvement on three tests and nonsignificant results on two others could reflect differences in test sensitivity as well as differences between cognitive domains. The study supports further investigation of short-term cognitive performance. It does not establish lasting cognitive rehabilitation, reduced relapse, or improved daily functioning. The final Discussion paragraph already recognizes some of these limits. The abstract and earlier Discussion should use similarly cautious wording."',
            "We have aligned the tone across the entire manuscript—Abstract, Highlights, Methods, Results, and early/final Discussion—with the cautious framing requested:\n\n"
            "1. Removed equivalence and isolation claims: We deleted 'sham equaled control', 'this equivalence', 'beat sham', 'isolates stimulation-specific benefit', and 'isolates the delivered current'. We now state explicitly that finding no statistically significant difference between sham and routine care does not establish equivalence between the two arms.\n"
            "2. Tempered 'domain-specific' claims: We removed 'domain-specific' and 'domain-selective' from the Abstract and Discussion, and added a clear explanation that significant differences on TMT-B, VFT, and HVLT-R alongside nonsignificant results on MMSE and DST could reflect differences in psychometric sensitivity (e.g., near-ceiling baseline MMSE scores of 26–27/30 and narrow integer range on DST) and limited power for smaller effects (minimum detectable d=0.83) rather than true domain specificity.\n"
            "3. Harmonized cautious conclusions: The Abstract Conclusion, Highlights, and opening/closing Discussion paragraphs now consistently frame the findings as short-term improvements on cognitive test scores in a small single-center male inpatient sample that support further preregistered, double-blind multicenter trials rather than establishing lasting cognitive rehabilitation, improved daily functioning, or reduced relapse.",
            "Abstract (Results & Conclusions); Highlights; Methods — Routine inpatient care; Results; Discussion (all paragraphs including opening, middle interpretation, Limitations, and final Conclusion).",
        ),
    ]

    for title, verbatim, resp, loc in comments:
        add_para(doc, title, bold=True, size=12, before=10, after=4)
        p_v = add_para(doc, verbatim, italic=True, size=10, before=0, after=5, left_indent=0.25)
        add_para(doc, "Response:", bold=True, size=11, before=2, after=2)
        for chunk in resp.split("\n\n"):
            add_para(doc, chunk, size=10.5, before=0, after=4)
        p_loc = add_para(doc, "", size=10.5, before=0, after=8)
        add_run(p_loc, "Changes Made and Location: ", bold=True, size=10.5)
        add_run(p_loc, loc, size=10.5)

    # Coverage matrix table
    add_para(doc, "Summary Coverage Table", bold=True, size=12, before=8, after=4)
    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = tbl.rows[0].cells
    for c, txt in zip(hdr, ["Reviewer 4 Comment", "Manuscript Revisions Applied", "Location"]):
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        add_run(p, txt, bold=True, size=9.5)

    matrix = [
        ("1. Participant numbers (85 vs 82 vs 77) & active n=21", "Separated unique person flow (80→3→77) from pre-analysis deduplication (85→80 rows; 82→77 week-4 rows); explained simple random allocation + misfiled rows; redesigned Figure 1.", "Abstract; Methods; Results; Figure 1; Table S1"),
        ("2. Intervention & routine care details + timeline", "Defined simultaneous bilateral delivery & ±1.0 mA; put electrode/ramp/impedance/adherence in Methods; clarified oxazepam/trazodone, no CBT/training, timeline & unlogged hour-interval.", "Introduction; Methods (Procedures, Routine care); Table S7"),
        ("3. Outcome measures, alternate forms & practical meaning", "Expanded all 5 test protocols; stated no alternate forms & practice effects; added practical-meaning & lack-of-MCID/functioning/relapse caution.", "Methods (Outcome measures); Discussion; Table S7"),
        ("4. Blinding, expectancy & contact-time confounding", "Linked unblinded assessors & unverified concealment to pacing/prompting/scoring; noted standardization & unmeasured expectancy; removed current-isolation claims.", "Methods (Integrity of the blind, Routine care); Discussion"),
        ("5. Analytic hierarchy, Table 1 & multiplicity", "Designated ANCOVA active-vs-sham as primary; simplified supporting/sensitivity checks; added Table 1; applied BH-FDR & Holm to active-vs-sham contrasts.", "Abstract; Methods; Table 1; Table 5; Table S8"),
        ("6. Cautious tone across Abstract & Discussion", "Removed equivalence, beat-sham, isolation, and domain-specific claims; discussed test sensitivity/ceiling/power; harmonized cautious conclusions.", "Abstract; Highlights; Results; Discussion"),
    ]
    for col1, col2, col3 in matrix:
        row = tbl.add_row().cells
        for c, txt, w in zip(row, [col1, col2, col3], [1.9, 3.0, 1.6]):
            c.width = Inches(w)
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            add_run(p, txt, size=9)
    for w, c in zip([1.9, 3.0, 1.6], tbl.rows[0].cells):
        c.width = Inches(w)
    apply_three_line_table(tbl)

    doc.save(str(OUT_RESP))
    print("Saved:", OUT_RESP)


def build_chinese_checklist() -> None:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.9)
        sec.bottom_margin = Inches(0.9)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)

    p0 = add_para(doc, "Reviewer 4 修回稿 — 作者上传前核对清单", bold=True, size=14, after=6)
    p0.runs[0].font.name = "宋体"
    add_para(
        doc,
        "说明：Reviewer 4 提出的所有方法学与统计修稿事项（人数流向 80→3→77 与去重分离、双侧同步 ±1.0 mA 定义、电极与阻抗依从性、时间线、药物与无心理治疗、五项认知测验细则与无平行复本、盲法与接触时间混杂、Table 1 统计层级表与 ANCOVA/多重校正 Table S8、全篇谨慎结论口径）均已直接写入正文与补充材料，不再挂在文末清单中。上传前仅余以下行政/档案核填项：",
        size=10.5,
        after=8,
    )

    items = [
        ("1. 作者姓名、学位、作者顺序与通讯作者联系方式", "正文首页及投稿系统", "沿用此前待补项，按医院正式署名与通讯邮箱填入；单位已更新为 The Second Affiliated Hospital of Henan Medical University。"),
        ("2. 基金资助与 CRediT 作者贡献声明", "正文 Financial Disclosures", "按实际课题编号或明确无基金资助填入。"),
        ("3. 回顾性临床试验注册号、注册库与日期", "正文首页及 Trial registration", "若已完成回顾性注册，请填入注册库名称、编号与日期；如尚未注册，保持正文当前如实声明。"),
        ("4. 第 14 次刺激结束至第 4 周认知测评的具体间隔小时数（可选）", "Methods — Procedures（Study timeline）", "当前正文已如实写明该具体小时数未在数据库记录；若原始病程/治疗单可查到统一时间窗口（如末次刺激后次日清晨），可补充替换该句。"),
        ("5. 公开仓库与 Release（已完成 v1.1.0）", "Data availability", "已同步公开 GitHub 仓库并发布 archived release v1.1.0（https://github.com/Cybing521/hd-tdcs-aud-cognition/releases/tag/v1.1.0）；如需额外 Zenodo DOI 可选补入。"),
    ]
    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, t in zip(tbl.rows[0].cells, ["待作者核填项", "对应位置", "处理说明"]):
        add_run(c.paragraphs[0], t, bold=True, size=10)
    for a, b, c_txt in items:
        row = tbl.add_row().cells
        for cell, txt, w in zip(row, [a, b, c_txt], [2.0, 1.6, 2.9]):
            cell.width = Inches(w)
            add_run(cell.paragraphs[0], txt, size=9.5)
    for w, c in zip([2.0, 1.6, 2.9], tbl.rows[0].cells):
        c.width = Inches(w)
    apply_three_line_table(tbl)

    doc.save(str(OUT_CHK))
    print("Saved:", OUT_CHK)


def main() -> None:
    res = json.loads(RESULTS_JSON.read_text(encoding="utf-8"))
    build_response(res)
    build_chinese_checklist()


if __name__ == "__main__":
    main()
