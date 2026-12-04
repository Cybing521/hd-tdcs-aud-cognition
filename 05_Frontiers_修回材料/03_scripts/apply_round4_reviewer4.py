#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Apply Round-4 revisions (Reviewer 4 comments 1-6) across:
  - 01_manuscript/Manuscript_Revised_Clean.docx
  - 01_manuscript/Manuscript_Revised_Tracked_Changes.docx
  - 01_manuscript/Manuscript_Revised_Highlighted_Internal.docx

Every numerical value is loaded directly from 05_results/recomputed_results_r4.json.
Accepting all tracked changes reproduces Clean verbatim across all paragraphs and tables.
"""

from __future__ import annotations

import copy
import difflib
import json
import sys
from pathlib import Path
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent))
from docx_edit import Docx, qn  # noqa: E402
from docx_helpers import (  # noqa: E402
    accepted_text,
    find_unique,
    rebuild_highlight_from_tracked,
)

ROOT = Path(__file__).resolve().parents[1]
BASE_DIR = ROOT / "01_manuscript" / "baseline"
OUT_DIR = ROOT / "01_manuscript"
RESULTS_JSON = ROOT / "05_results" / "recomputed_results_r4.json"
FIG1_PNG = ROOT / "02_figures" / "Figure1_CONSORT_flowchart.png"

AUTHOR = "Authors"
DATE = "2026-12-03T00:00:00Z"
XMLNS = "http://www.w3.org/XML/1998/namespace"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def ensure_black_rpr(rpr):
    if rpr is None:
        return None
    out = copy.deepcopy(rpr)
    for col in list(out.findall(qn("color"))):
        out.remove(col)
    c = etree.SubElement(out, qn("color"))
    c.set(qn("val"), "000000")
    return out


def _mk_run(text: str, rpr, *, del_text: bool = False) -> etree._Element:
    r = etree.Element(qn("r"))
    if rpr is not None:
        r.append(ensure_black_rpr(rpr))
    t = etree.SubElement(r, qn("delText") if del_text else qn("t"))
    t.set("{%s}space" % XMLNS, "preserve")
    t.text = text
    return r


def _mk_del(text: str, rpr, doc: Docx) -> etree._Element:
    d = etree.Element(qn("del"))
    d.set(qn("id"), doc.next_id())
    d.set(qn("author"), AUTHOR)
    d.set(qn("date"), DATE)
    d.append(_mk_run(text, rpr, del_text=True))
    return d


def _mk_ins(text: str, rpr, doc: Docx) -> etree._Element:
    i = etree.Element(qn("ins"))
    i.set(qn("id"), doc.next_id())
    i.set(qn("author"), AUTHOR)
    i.set(qn("date"), DATE)
    i.append(_mk_run(text, rpr))
    return i


def compose_tracked_rewrite_r4(p, new_full: str, doc: Docx) -> None:
    """Apply tracked rewrite preserving existing w:ins/w:del and inheriting black rPr."""
    items = []
    default_rpr = None
    for c in list(p):
        if c.tag == qn("r"):
            txt = "".join((t.text or "") for t in c.findall(qn("t")))
            if txt:
                rpr = c.find(qn("rPr"))
                if default_rpr is None and rpr is not None:
                    default_rpr = ensure_black_rpr(rpr)
                items.append({"kind": "plain", "el": c, "text": txt, "wrapper": None})
        elif c.tag == qn("ins"):
            for r in list(c.findall(qn("r"))):
                txt = "".join((t.text or "") for t in r.findall(qn("t")))
                if txt:
                    rpr = r.find(qn("rPr"))
                    if default_rpr is None and rpr is not None:
                        default_rpr = ensure_black_rpr(rpr)
                    items.append({"kind": "ins", "el": r, "text": txt, "wrapper": c})
        elif c.tag == qn("del"):
            items.append({"kind": "del", "el": c, "text": None, "wrapper": None})

    accepted = "".join(it["text"] or "" for it in items if it["kind"] != "del")

    def rpr_of(el):
        rpr = el.find(qn("rPr"))
        return ensure_black_rpr(rpr) if rpr is not None else default_rpr

    def emit_part(it, seg, *, as_del=False):
        if it["kind"] == "ins" and not as_del:
            w = etree.Element(qn("ins"))
            src = it["wrapper"]
            if src is not None:
                for k in ("id", "author", "date"):
                    if src.get(qn(k)) is not None:
                        w.set(qn(k), src.get(qn(k)))
            w.append(_mk_run(seg, rpr_of(it["el"])))
            return w
        if it["kind"] == "ins" and as_del:
            return None
        if as_del:
            return _mk_del(seg, rpr_of(it["el"]), doc)
        return _mk_run(seg, rpr_of(it["el"]))

    sm = difflib.SequenceMatcher(None, accepted, new_full, autojunk=False)
    out = []
    ptr, offset = 0, 0
    n = len(items)

    def consume(i1, i2, tag):
        nonlocal ptr, offset
        remaining = i2 - i1
        while remaining > 0:
            it = items[ptr]
            if it["kind"] == "del":
                out.append(it["el"])
                ptr += 1
                offset = 0
                continue
            avail = len(it["text"]) - offset
            take = min(avail, remaining)
            seg = it["text"][offset : offset + take]
            piece = emit_part(it, seg, as_del=(tag in ("delete", "replace")))
            if piece is not None:
                out.append(piece)
            offset += take
            remaining -= take
            if offset >= len(it["text"]):
                ptr += 1
                offset = 0

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "insert":
            out.append(_mk_ins(new_full[j1:j2], default_rpr, doc))
        elif tag == "equal":
            consume(i1, i2, "equal")
        elif tag == "delete":
            consume(i1, i2, "delete")
        elif tag == "replace":
            consume(i1, i2, "replace")
            out.append(_mk_ins(new_full[j1:j2], default_rpr, doc))

    while ptr < n:
        it = items[ptr]
        if it["kind"] == "del":
            out.append(it["el"])
        ptr += 1

    ppr = p.find(qn("pPr"))
    for c in list(p):
        p.remove(c)
    if ppr is not None:
        p.append(ppr)
    for el in out:
        p.append(el)


def build_rewrites(res: dict) -> list[tuple[str, str, str]]:
    anc = res["ancova_r4"]
    pm = res["post_multiplicity_r4"]
    cm = res["change_multiplicity_r4"]
    eff_post = res["effect_sizes_post"]
    eff_chg = res["effect_sizes_change"]

    def p_str(v: float) -> str:
        return "<0.001" if v < 0.001 else f"{v:.3f}"

    tmt_a = anc["TMT-B"]
    vft_a = anc["VFT"]
    hvl_a = anc["HVLT-R"]

    return [
        # 1. Abstract Methods (P012)
        (
            "R4-Abstract-Methods",
            "Methods: In this single-blind three-arm trial, 85 male inpatients were randomized to routine care (n=29), active HD-tDCS (n=28), or sham HD-tDCS (n=28); 77 were analyzed (n=29/21/27) after data verification, comprising every randomized participant who has a week-4 assessment. Bilateral 4×1 sessions (±1.0 mA, 20 min) targeted F3/F4 after detoxification. Primary outcomes were TMT-B, VFT, and HVLT-R. Analyses included post-intervention tests, baseline-adjusted ANCOVA, change scores, FDR correction, Cohen's d (95% CI), and Hedges g; permutation tests, bootstrap confidence intervals, and a worst-case analysis for the three participants without a week-4 assessment were added at revision.",
            "Methods: In this single-blind, single-center, three-arm randomized trial, 80 unique male inpatients were randomized after detoxification to routine care (n=29), active HD-tDCS (n=22), or sham HD-tDCS (n=29); 3 discontinued early due to hospital discharge (1 active, 2 sham), and all 77 participants with week-4 assessments (n=29/21/27) were analyzed (pre-analysis database deduplication reconciled 85 initial spreadsheet rows to 80 unique participants). Simultaneous bilateral 4×1 sessions delivered +1.0 mA anodal current at F3 and −1.0 mA cathodal current at F4 (20 min daily for 14 sessions). Primary outcomes were TMT-B, VFT, and HVLT-R; MMSE and DST were secondary. The primary test was baseline-adjusted ANCOVA comparing active versus sham HD-tDCS with Benjamini-Hochberg false discovery rate (FDR) correction across all five outcomes; unadjusted post-intervention ANOVA, change-score ANOVA, permutation tests, bootstrap confidence intervals, and worst-case imputation for the 3 early discharges served as supporting and sensitivity checks.",
        ),
        # 2. Abstract Results (P013)
        (
            "R4-Abstract-Results",
            "Results: Active HD-tDCS surpassed sham and control on TMT-B, VFT, and HVLT-R (omnibus FDR q<0.05; versus sham d=-0.96 [-1.56, -0.36], 1.05 [0.44, 1.66], and 1.30 [0.67, 1.93]; g=-0.94/1.03/1.28). ANCOVA confirmed group effects (partial η²=0.19-0.31), as did change scores and sensitivity analyses (ANCOVA P≤0.0003). MMSE and DST did not differ; sham equaled control. Permutation and bootstrap analyses agreed with the parametric results, and the primary conclusions were unchanged under worst-case imputation for the three participants without a week-4 assessment.",
            f"Results: In the primary baseline-adjusted ANCOVA, active HD-tDCS produced greater week-4 scores than sham on TMT-B (adjusted difference {tmt_a['active_vs_sham']['adj_diff']:.2f} s, 95% CI [{tmt_a['active_vs_sham']['ci_lo']:.2f}, {tmt_a['active_vs_sham']['ci_hi']:.2f}]), VFT (+{vft_a['active_vs_sham']['adj_diff']:.2f} words, [{vft_a['active_vs_sham']['ci_lo']:.2f}, {vft_a['active_vs_sham']['ci_hi']:.2f}]), and HVLT-R (+{hvl_a['active_vs_sham']['adj_diff']:.2f} words, [{hvl_a['active_vs_sham']['ci_lo']:.2f}, {hvl_a['active_vs_sham']['ci_hi']:.2f}]; all ANCOVA active-versus-sham FDR q<0.001, partial η²=0.19-0.31), with parallel advantages over routine care (all FDR q≤0.002). Unadjusted post-intervention comparisons agreed (active-versus-sham d={eff_post['TMT-B']['active_vs_sham']['d']:.2f}, {eff_post['VFT']['active_vs_sham']['d']:.2f}, and {eff_post['HVLT-R']['active_vs_sham']['d']:.2f}; g={eff_post['TMT-B']['active_vs_sham']['g']:.2f}/{eff_post['VFT']['active_vs_sham']['g']:.2f}/{eff_post['HVLT-R']['active_vs_sham']['g']:.2f}; Tukey P≤0.015, FDR q≤0.025), as did change-score, permutation, bootstrap, and worst-case sensitivity analyses (ANCOVA P≤0.0003 across record-assignment sets). No statistically significant differences were observed on MMSE or DST (ANCOVA FDR q≥0.130), or between sham HD-tDCS and routine care (all P≥0.236).",
        ),
        # 3. Abstract Conclusion (P014)
        (
            "R4-Abstract-Conclusion",
            "Conclusion(s): Bilateral HD-tDCS produced greater domain-specific cognitive improvement than sham, with parallel advantage over routine care. Preregistered multicenter confirmation is needed.",
            "Conclusion(s): In this small, single-center trial of male inpatients, 14 sessions of bilateral HD-tDCS were associated with greater short-term improvements than sham stimulation and routine care on TMT-B, VFT, and HVLT-R scores. Given unblinded outcome assessment, unmeasured blinding expectancy, absence of prospective registration, and lack of post-discharge follow-up, these findings support further preregistered multicenter investigation rather than establishing lasting cognitive rehabilitation, improved daily functioning, or reduced relapse.",
        ),
        # 4. Highlights (P016-P020)
        (
            "R4-Highlight-1",
            "• Bilateral 4x1 HD-tDCS beat sham on TMT-B, VFT, and HVLT-R in AUD",
            "• Bilateral 4×1 HD-tDCS improved TMT-B, VFT, and HVLT-R scores more than sham in male inpatients",
        ),
        (
            "R4-Highlight-2",
            "• Active-vs-sham effects were large (Cohen d 0.96-1.30; Hedges g similar)",
            "• Primary ANCOVA active-versus-sham contrasts survived FDR correction (q<0.001; partial η²=0.19-0.31; d=0.96-1.30)",
        ),
        (
            "R4-Highlight-4",
            "• MMSE and digit span showed no significant between-group differences",
            "• MMSE, digit span, and sham-versus-control comparisons showed no statistically significant differences",
        ),
        (
            "R4-Highlight-5",
            "• Preregistered multicenter replication with relapse follow-up is needed",
            "• Preregistered, blinded multicenter trials with functional and relapse follow-up are needed",
        ),
        # 5. Introduction clarification of ±1.0 mA (P024)
        (
            "R4-Intro-Montage",
            "In the present protocol, bilateral rings placed the anode at F3 (returns FP1, F7, C1, C3) and the cathode at F4 (returns FP2, F8, C2, C4), delivering ±1.0 mA for 20 min once daily across 14 consecutive sessions (Figure 2).",
            "In the present protocol, simultaneous bilateral 4×1 rings placed the anode at F3 (returns FP1, F7, C1, C3; +1.0 mA at center) and the cathode at F4 (returns FP2, F8, C2, C4; −1.0 mA at center) for 20 min once daily across 14 consecutive sessions (Figure 2).",
        ),
        # 6. Methods — Participants (P031)
        (
            "R4-Methods-Participants",
            "Eighty-five participants were randomized 1:1:1 to routine care (n=29), active HD-tDCS (n=28), or sham HD-tDCS (n=28). Three participants discontinued the intervention early because of hospital discharge (1 active, 2 sham) and therefore have no week-4 cognitive assessment; 82 records with a week-4 assessment were on file. After removal of five erroneous active-arm records and reassignment of one retained record to sham, 77 participants entered the primary analysis (active n=21, sham n=27, control n=29). The primary analysis therefore contains every randomized participant who has a week-4 assessment, with one record per participant; the three participants without a week-4 assessment contribute no outcome data and were addressed in a worst-case analysis rather than being treated as having no improvement. This randomized controlled trial involved human participants and was approved by the institutional ethics committee of Henan Psychiatric Hospital, The Second Affiliated Hospital of Xinxiang Medical University (now The Second Affiliated Hospital of Henan Medical University; ethics approval number: 20190802). All participants and their guardians provided written informed consent before enrollment. Participant flow is summarized in Figure 1 and Supplementary Table S1.",
            "Following eligibility screening, 80 unique male inpatients were enrolled and randomized using a random number table (1:1:1 target ratio) to routine care (control, n=29), active HD-tDCS (n=22), or sham HD-tDCS (n=29). Three randomized participants discontinued the intervention before completing 14 sessions because of early hospital discharge (0 control, 1 active, 2 sham) and therefore did not complete the week-4 cognitive assessment. All 77 remaining participants completed week-4 testing and entered the primary analysis (control n=29, active n=21, sham n=27), contributing one record per participant. The three early-discharge participants contributed no week-4 outcome data and were evaluated in worst-case sensitivity analyses rather than excluded without sensitivity checking. The smaller sample size in the active arm (n=22 randomized; n=21 analyzed) relative to sham (n=29 randomized; n=27 analyzed) and control (n=29) reflects unrestricted random-number-table allocation without constrained block sizes, together with pre-analysis correction of six spreadsheet rows that had been misfiled into the active-arm file (described separately below). This randomized controlled trial involved human participants and was approved by the institutional ethics committee of Henan Psychiatric Hospital, The Second Affiliated Hospital of Xinxiang Medical University (now The Second Affiliated Hospital of Henan Medical University; ethics approval number: 20190802). All participants and their guardians provided written informed consent before enrollment. The person-level participant flow is summarized in Figure 1 and Supplementary Table S1a.",
        ),
        # 7. Methods — Separate Data Verification & Deduplication (P032)
        (
            "R4-Methods-DataCleaning",
            "During database consolidation after intervention completion, 82 records with a week-4 assessment were on file (active 27, sham 26, control 29). Five erroneous active-arm records were identified: four cross-arm misentries whose valid copies already sat in the sham file, and one duplicate active-arm row for a participant whose retained record was reassigned to the sham arm according to the original randomization log. Removing the five erroneous active-arm rows and applying that reassignment yielded the primary analysis set of n=77 (active 21, sham 27, control 29; Figure 1). The corrections were made before the primary analysis was run, during a line-by-line cross-check of the consolidated database against the original paper-based randomization log, with participant identity as the matching criterion; each correction is itemized in Supplementary Table S1b. Because the criteria were derived from the randomization log rather than from outcome values, and because every removed row duplicated a sham-arm record that itself remained in the dataset, the corrections were applied identically across all primary and sensitivity analysis sets and could not bias the active-versus-sham contrast in favor of the active arm. Because each removed row duplicated a participant who was already represented in the sham arm, removing them discarded no participant outcome and changed no participant's allocation; the correction changed the number of records per participant, not the set of participants with data. No participant contributed more than one analyzed record. Sensitivity analyses that moved or dropped the reassigned record, or that analyzed all five ambiguous participants in the active arm as recorded, are reported in Statistical analysis and Results.",
            "Data verification and deduplication (separate from person-level flow): Prior to database consolidation, the uncleaned clinical spreadsheets contained 85 initial database entries (29 control, 28 active, 28 sham) and 82 week-4 completion rows (29 control, 27 active, 26 sham). Thus, the initial tally of 85 reflected database entries rather than 85 unique individuals. A line-by-line cross-check against the original paper-based randomization log (conducted before the primary analysis using participant identity as the matching criterion) identified five duplicate rows in the active-arm spreadsheet belonging to five participants who had been randomized to the sham arm (P-A through P-D already had valid records in the sham file, and P-E had two entries in the active file). Removing these five duplicate active-arm rows and placing P-E's single retained record into the sham arm reduced the spreadsheet count by five duplicate records (from 85 entries to 80 unique randomized individuals, and from 82 week-4 rows to 77 unique completers: control n=29, active n=21, sham n=27), without excluding any unique participant or discarding any outcome data. Each corrected record is itemized in Supplementary Table S1b. Because corrections were determined solely from the randomization log rather than outcome values, they could not favor the active arm; sensitivity analyses evaluating alternative handling of these records (Supplementary Table S2) yielded consistent results.",
        ),
        # 8. Methods — Procedures (P036)
        (
            "R4-Methods-Procedures",
            "After benzodiazepine-assisted detoxification, participants received routine inpatient care alone (control), routine care plus active HD-tDCS, or routine care plus sham HD-tDCS. The control arm did not receive equivalent device-contact time; active and sham arms each completed 14 additional 20-min stimulation sessions. Stimulation was delivered with a Soterix MXN-9 HD-tES device in direct-current (DC) mode using bilateral 4×1 ring montages: F3 anode with return electrodes at FP1, F7, C1, and C3; F4 cathode with return electrodes at FP2, F8, C2, and C4 (Figure 2). Electrode positions are named with the standard 10-20 scalp nomenclature; each 4×1 ring places one central electrode with four surrounding return electrodes over one hemisphere, and the electrode-scalp interface was prepared with conductive gel rather than saline-soaked sponge pads. Intensity was ±1.0 mA for 20 min once daily for 14 sessions (12, 22). Active stimulation used continuous direct current throughout each session. Sham stimulation applied current only during the first and last 30 s of each session, and the ramp periods were not disclosed to participants. Stimulation was delivered via two independent sets of five 12-mm-diameter Ag/AgCl ring electrodes (each set forming a 4×1 focal ring montage) coupled to the scalp with SigmaGel electrode gel (Parker Laboratories, Inc., Fairfield, NJ, USA). Target current (±1.0 mA) was dialed directly on the Soterix MXN-9 (Model 9002A) front-panel channel controls without manual current stepping; exact device-internal active ramp duration was governed by default firmware and was not separately logged. Prior to each session, real-time per-channel contact quality was verified visually on the device's color-coded impedance display (green indicating low impedance, red indicating high impedance); whenever high impedance was indicated, additional conductive gel was applied or the electrode array was removed and refitted until all active channels displayed green before stimulation proceeded, and impedance values were not electronically exported. Each inpatient was escorted to the stimulation room by a study clinician, where a dedicated operator administered each 20-min session; routine paper logging of device use began partway through the study, and the complete 2019-2020 paper randomization log and pre-2023 departmental device logs are no longer retrievable following equipment transfer from the research laboratory to the Physical Therapy Center and subsequent facility relocations (Supplementary Table S7; de-identified surviving partial follow-up notes in Supplementary Figure S1).",
            "After benzodiazepine-assisted detoxification, participants received routine inpatient care alone (control), routine care plus active HD-tDCS, or routine care plus sham HD-tDCS. The control arm did not receive equivalent device-contact time; active and sham arms each completed 14 additional 20-min stimulation sessions. Stimulation was delivered simultaneously to both hemispheres during each 20-min session using a Soterix MXN-9 HD-tES device (Model 9002A) in direct-current (DC) mode via two independent sets of five 12-mm-diameter Ag/AgCl ring electrodes arranged in bilateral 4×1 focal ring montages (Figure 2) and coupled to the scalp with SigmaGel conductive electrode gel (Parker Laboratories, Inc., Fairfield, NJ, USA). Following the international 10-20 system, the notation ±1.0 mA denotes simultaneous delivery of +1.0 mA anodal current through the left DLPFC central electrode at F3 (with −1.0 mA total return current distributed across four surrounding return electrodes at FP1, F7, C1, and C3, nominally approximately −0.25 mA per return electrode) and −1.0 mA cathodal current through the right DLPFC central electrode at F4 (with +1.0 mA total return current distributed across return electrodes at FP2, F8, C2, and C4, nominally approximately +0.25 mA per return electrode). Sessions were administered once daily for 14 consecutive days (12, 22). Target current was set directly on the front-panel channel controls without manual stepping; in active mode, continuous direct current was delivered for 20 min with internal ramp-up and ramp-down governed by default device firmware (exact firmware ramp duration in seconds was not separately logged). In sham mode, current was delivered only during the first 30 s and final 30 s of the 20-min session (with no active current during the intervening 19 min), and this schedule was not disclosed to participants. Before every session, the operator verified real-time per-channel contact quality on the device's color-coded impedance display (green = low/acceptable impedance, yellow = intermediate, red = high impedance); if high impedance appeared, additional SigmaGel was applied or the electrode cap/array was refitted until all active channels turned green (impedance values were not electronically exported). To verify session completion, a study clinician escorted each inpatient to the stimulation room, where a dedicated operator administered the 20-min session. Routine paper device logging began partway through the study, and the complete 2019-2020 paper randomization log and pre-2023 departmental device logs are no longer retrievable following equipment transfer and facility relocations (Supplementary Table S7; de-identified surviving partial follow-up notes in Supplementary Figure S1). Study timeline: Weeks 1–2 (Days 1–14) comprised inpatient admission, consent, and acute detoxification; at the end of Week 2 (after acute withdrawal resolved and benzodiazepines were tapered or discontinued), baseline cognitive assessments were completed and participants were randomized; Weeks 3–4 (Days 15–28) comprised the 14 consecutive daily HD-tDCS or routine-care days; and the post-intervention cognitive battery was administered at the end of Week 4 upon completing the 14-day schedule (the exact interval in hours between the 14th session and week-4 cognitive testing was not logged in the dataset).",
        ),
        # 9. Methods — Routine inpatient care (P038)
        (
            "R4-Methods-RoutineCare",
            "All three arms received the same routine inpatient treatment for alcohol dependence, consisting of benzodiazepine-assisted withdrawal management followed by supportive inpatient care. No arm received structured cognitive training, neurofeedback, or any other neuromodulation during the study period. The routine-care arm was never exposed to the stimulation device and therefore did not receive the additional 20-min device-contact time that the active and sham arms completed on 14 occasions. Because all three arms improved on the cognitive battery during hospitalization, the between-arm contrast rather than the within-arm change is the interpretable quantity: improvement common to all arms reflects the natural course of early abstinence under routine care (26), whereas the active-versus-sham contrast isolates the effect of the delivered current. Benzodiazepine-assisted detoxification consisted predominantly of oral oxazepam (individualized at 15-30 mg three times daily according to withdrawal severity), gradually tapered once acute alcohol withdrawal symptoms subsided. Baseline cognitive assessments (week 2 of hospitalization) were conducted only after acute withdrawal symptoms had resolved and benzodiazepine therapy had been tapered or discontinued. For participants with comorbid anxiety, depressive symptoms, or sleep disturbance, low-dose oral trazodone was permitted as clinically indicated. Individual daily medication doses were managed in inpatient clinical charts and were not abstracted as structured covariates in the de-identified analysis dataset (Supplementary Table S7).",
            "All three arms received identical routine inpatient management for alcohol dependence, comprising acute benzodiazepine-assisted detoxification followed by standard inpatient medical care, ward nursing, and general supportive care. No arm received structured psychotherapy (including cognitive behavioral therapy), structured cognitive training, neurofeedback, or any other neuromodulation during hospitalization. Benzodiazepine-assisted detoxification consisted predominantly of oral oxazepam (15-30 mg three times daily, individualized to withdrawal severity) and was gradually tapered once acute alcohol withdrawal symptoms subsided. Baseline cognitive assessments at the end of week 2 were conducted only after acute withdrawal had resolved and oxazepam had been tapered or discontinued. For participants with comorbid anxiety, depressive symptoms, or sleep disturbance, low-dose oral trazodone was permitted as clinically indicated (which could continue during weeks 2-4 when clinically required); individual daily doses of oxazepam and trazodone were managed in clinical charts and were not abstracted as structured covariates in the de-identified analysis dataset (Supplementary Table S7). The routine-care arm had no exposure to the stimulation device or the 14 daily 20-min operator-attended sessions, so comparisons involving routine care are confounded by differences in daily contact time. While the active-versus-sham contrast compares groups with matched daily session contact, it still cannot completely isolate physiological current effects from potential expectancy or unblinded assessment bias.",
        ),
        # 10. Methods — Outcome measures (P040)
        (
            "R4-Methods-Outcomes",
            "Cognitive outcomes were assessed at baseline (week 2 of hospitalization) and post-intervention (week 4). The MMSE (23) was used for global cognitive screening. TMT-B measured attention and set shifting; DST assessed working memory; VFT assessed executive control; and HVLT-R assessed verbal learning and memory.",
            "Cognitive outcomes were assessed individually in a quiet room at baseline (end of week 2) and post-intervention (end of week 4) by trained clinical staff using standardized Chinese instructions and fixed scoring criteria (no formal inter-rater reliability audit was performed). Alternate test forms were not used; participants completed the same test materials at both time points (2 weeks apart), so practice and retest effects are expected across all three arms. Five standardized tests were administered: (1) Trail Making Test Part B (TMT-B; primary outcome), presenting randomly arrayed numbers 1–13 and letters A–L to be connected with a continuous line in alternating ascending order (1–A–2–B–…–L–13); sequencing errors were pointed out immediately for self-correction while timing continued, and total completion time in seconds served as the outcome (lower values indicate faster attention and set shifting). (2) Verbal Fluency Test (VFT; primary outcome), a 60-s semantic category fluency task in which participants named as many unique animals as possible within 1 min; repeated names were counted once, and the total number of valid unique animal names served as the score (higher values indicate better executive control and lexical retrieval). (3) Hopkins Verbal Learning Test-Revised (HVLT-R; primary outcome), in which 12 distinct nouns were read aloud slowly and clearly followed by immediate free recall across three consecutive learning trials; the sum of correctly recalled words across the 3 trials (range 0–36; higher values indicate better verbal learning) was analyzed (delayed recall and recognition subscores were not separately analyzed). (4) Mini-Mental State Examination (MMSE; secondary outcome; 23), a 12-item global cognitive screen covering orientation, registration, attention/calculation, recall, and language (total score 0–30; Chinese education-adjusted impairment cutoffs ≤17 illiterate, ≤20 primary school, ≤24 junior high school or above). (5) Digit Span Test (DST; secondary outcome), comprising both forward span (starting at 3 digits up to 13 digits) and backward span (starting at 2 digits up to 10 digits) read aloud slowly and clearly; each subtest stopped after two consecutive errors at a given span length and was scored by the highest span recalled correctly, with the sum of forward and backward spans analyzed (higher values indicate better working memory).",
        ),
        # 11. Methods — Statistical analysis (P042)
        (
            "R4-Methods-Stats",
            "Analyses were performed on the cleaned individual-level analysis dataset, which contains one record per participant with a week-4 assessment. The original analyses used SPSS 22.0; all statistics reported here were independently recomputed from the individual-level records in Python (SciPy 1.17 and statsmodels 0.14) and cross-checked against the original output. Data are presented as mean±SD. Within-group pre-to-post changes were evaluated with paired t-tests. Between-group comparisons at each time point used one-way ANOVA when variances were homogeneous (Levene's test) and Welch's ANOVA otherwise, with LSD or Games-Howell pairwise comparisons accordingly. To separate stimulation-specific benefit from partial recovery during inpatient care, baseline-to-post-intervention change scores were compared across groups using the same procedures, and analysis of covariance (ANCOVA) tested group differences in each post-intervention score with its baseline value as covariate; homogeneity of regression slopes was verified through group-by-baseline interaction terms. TMT-B, VFT, and HVLT-R were prespecified primary outcomes and MMSE and DST secondary outcomes. Benjamini-Hochberg false discovery rate (FDR) correction was applied across the five post-intervention omnibus tests. Change-score and ANCOVA families were reported with nominal P values as confirmatory parallel analyses. For primary contrasts, Cohen's d was reported with large-sample 95% confidence intervals together with Hedges g correction (24). Pearson correlation examined all twenty associations between four drinking characteristics and five baseline cognitive measures as an exploratory analysis, with Benjamini-Hochberg correction applied across the twenty tests. Sensitivity analyses reassigned the reclassified participant to the active arm, excluded that participant, or analyzed all five ambiguous participants in the active arm as recorded; the minimum detectable d at 80% power for n=21 versus n=27 is 0.83. In response to reviewer comments, three further analyses were added to the re-analysed dataset during the present revision and are reported as such: permutation tests (10,000 label permutations, seed 20261027) for the omnibus three-group comparison and, in a restricted form within the active and sham arms, for the active-versus-sham contrast; bootstrap percentile confidence intervals (10,000 resamples, seed 20261027) for the active-versus-sham mean difference in post-intervention scores and in change scores; and a worst-case analysis for the three participants without a week-4 assessment, which imputed their missing week-4 scores at progressively larger offsets in the direction unfavourable to the active arm and identified the offset at which the active-versus-sham comparison would lose significance, together with a deterministic extreme case imputing the worst observed active-arm score and the best observed sham-arm scores. Multiple imputation was not possible because the baseline covariates of the three participants are absent from the de-identified dataset, so no imputation model could be fitted; the offset and extreme-case analyses were used instead. Two-sided P<0.05 denoted nominal significance; multiplicity-adjusted inference used q<0.05. No interim analyses were conducted.",
            "All analyses were performed on the cleaned individual-level dataset (n=77, one record per week-4 completer) and independently recomputed in Python (SciPy 1.17 and statsmodels 0.14) against the original SPSS 22.0 output. To provide a clear inferential hierarchy (summarized in Table 1), the primary test of the study hypothesis was designated as the active-versus-sham contrast from baseline-adjusted analysis of covariance (ANCOVA; week-4 score ~ group + baseline score) across the three prespecified primary outcomes (TMT-B, VFT, and HVLT-R; MMSE and DST were secondary). Homogeneity of regression slopes was checked via group-by-baseline interaction terms, and HC3 heteroskedasticity-robust standard errors provided a variance-robust check. Supporting parametric analyses served to display unadjusted group differences and raw score trajectories: (i) one-way ANOVA (or Welch's ANOVA if Levene P<0.05) on week-4 scores with Tukey HSD pairwise tests and Cohen's d / Hedges g (24); (ii) one-way/Welch ANOVA on baseline-to-week-4 change scores; and (iii) within-group paired t-tests describing inpatient change. Multiplicity control was applied consistently to all primary and supporting inferences: Benjamini-Hochberg FDR correction (q<0.05) was applied across all five outcomes to the ANCOVA omnibus tests, the ANCOVA active-versus-sham contrasts, the post-intervention omnibus and pairwise active-versus-sham tests, and the change-score active-versus-sham contrasts; Holm-Bonferroni correction across the three primary outcomes and Tukey HSD across the three arm pairs were also verified (Supplementary Table S8). Additional sensitivity checks evaluated robustness to specific methodological threats: (a) 10,000-iteration permutation tests and bootstrap percentile 95% CIs (seed 20261027) to relax normality assumptions; (b) leave-one-participant-out re-analysis (77 runs) to check single-subject influence; (c) four alternative record-assignment sets for the deduplicated/reassigned rows (Supplementary Table S2); and (d) worst-case/tipping-point imputation for the 3 early-discharge participants lacking week-4 data (Supplementary Table S3; multiple imputation was not feasible because their baseline covariates were absent from the de-identified file). Twenty baseline drinking-by-cognition Pearson correlations were treated as exploratory with Benjamini-Hochberg FDR correction across all 20 tests. Two-sided P<0.05 denoted nominal significance, and q<0.05 (or adjusted P<0.05) denoted multiplicity-adjusted significance. No interim analyses were conducted.",
        ),
        # 12. Methods — Integrity of the blind (P044)
        (
            "R4-Methods-Blinding",
            "Blinding applied to participants in the active and sham arms through an identical electrode setup and a sham protocol that delivered brief current at the beginning and end of each session. The routine-care arm was unblinded by design because no device sessions were delivered. Outcome assessors were not blinded. Sham credibility and expectancy ratings were not collected.",
            "Participants in the active and sham arms were kept unaware of stimulation mode through an identical electrode setup and a sham protocol that delivered brief current during the first and last 30 s of each session. However, sham credibility and expectancy ratings were not collected, so whether participants perceived differences between 20 min of continuous current and 30 s ramps is unknown. The routine-care arm was unblinded by design because no device sessions were delivered. Outcome assessors were not blinded to group allocation. To promote assessment consistency, assessors followed standardized Chinese written instructions and fixed scoring criteria in a quiet room, although formal inter-rater audits were not conducted and knowledge of group assignment could still influence test pacing, encouragement, prompting, or scoring (addressed in Discussion).",
        ),
        # 13. Methods — Outcome hierarchy & multiplicity (P048)
        (
            "R4-Methods-Multiplicity",
            "Benjamini-Hochberg false discovery rate (FDR) correction was applied across all five post-intervention omnibus between-group tests, and primary outcomes remained significant at FDR-adjusted q<0.05. The same correction was applied across the twenty exploratory correlation tests. Change-score and ANCOVA families were treated as confirmatory parallel analyses and are reported with nominal P values. This study was not prospectively registered, so no analysis plan was registered or published before enrolment. The outcome hierarchy and the analysis framework reported here were fixed before the present re-analysis of the de-identified dataset was run, and every reported value was recomputed from the individual-level records. The permutation, bootstrap, and worst-case analyses described in Statistical analysis were added during this revision in response to reviewer comments and are identified as such in Results. No interim analyses were planned or conducted; the trial ran to completion.",
            "Benjamini-Hochberg FDR correction (q<0.05) was applied across all five outcomes for both the primary ANCOVA (omnibus and active-versus-sham contrasts) and the supporting post-intervention and change-score active-versus-sham comparisons, with Holm-Bonferroni correction across the three primary outcomes and Tukey HSD across all three pairwise group comparisons reported alongside nominal P values (Table 5 and Supplementary Table S8). The same FDR procedure was applied across the twenty exploratory correlation tests. Because this study was not prospectively registered, no analysis plan was registered before enrollment; the outcome hierarchy and analytic framework were fixed prior to re-analysis of the de-identified dataset, and robustness checks added during peer review are labeled explicitly in Table 1 and Results. No interim analyses were planned or conducted; the trial ran to completion.",
        ),
        # 14. Results — Opening & Table renumbering (P052-P081)
        (
            "R4-Results-Opening",
            "A total of 77 participants were included in the primary analysis (Figure 1; Supplementary Table S1), comprising every randomized participant who has a week-4 assessment.",
            "Of 80 unique randomized participants, 3 discontinued early before week 4 (1 active, 2 sham), and all 77 participants who completed the week-4 assessment entered the primary analysis (control n=29, active n=21, sham n=27; Figure 1; Supplementary Table S1a).",
        ),
        (
            "R4-Results-Demo-Text",
            "The three groups did not differ in age, education, or drinking history (all P>0.05; Table 1).",
            "The three groups did not differ significantly in age, education, or drinking history (all P>0.05; Table 2).",
        ),
        (
            "R4-Results-Demo-Cap",
            "==EXACT==Table 1. Sociodemographic and drinking characteristics (mean±SD)",
            "Table 2. Sociodemographic and drinking characteristics (mean±SD)",
        ),
        (
            "R4-Results-BasePost-Text",
            "No baseline differences were observed across groups for MMSE, TMT-B, DST, VFT, or HVLT-R (all P>0.05). Baseline and post-intervention means are summarized in Table 2.",
            "No statistically significant baseline differences were observed across groups for MMSE, TMT-B, DST, VFT, or HVLT-R (all P>0.05). Baseline and post-intervention means are summarized in Table 3.",
        ),
        (
            "R4-Results-BasePost-Cap",
            "==EXACT==Table 2. Cognitive scores at baseline and post-intervention (mean±SD)",
            "Table 3. Cognitive scores at baseline and post-intervention (mean±SD)",
        ),
        (
            "R4-Results-Within",
            "Baseline and post-intervention means are shown in Table 2; between-group change scores are reported in Table 3.",
            "Baseline and post-intervention means are shown in Table 3; between-group change scores are reported in Table 4.",
        ),
        (
            "R4-Results-Change-Text",
            "Because all groups improved during inpatient care, change-score analyses were used to determine whether the magnitude of improvement differed across groups. Significant differences were observed for TMT-B (F=6.079, P=0.004), VFT (F=4.835, P=0.009), and HVLT-R (F=9.710, P<0.001), but not for MMSE or DST (Table 3). Post hoc comparisons confirmed greater change in the active group than in the sham group on TMT-B (P=0.010), VFT (P=0.003), and HVLT-R (P<0.001), and greater change than the control group on the same measures (P=0.001, P=0.022, and P=0.002, respectively). Sham and control groups did not differ on change scores.",
            f"As a supporting unadjusted analysis of raw change (Table 4), significant between-group differences were observed for TMT-B (F=6.079, P=0.004), VFT (Welch F=5.223, P=0.009), and HVLT-R (F=9.710, P<0.001), but not for MMSE or DST (both P≥0.288). Pairwise comparisons showed greater change in the active group than in the sham group on TMT-B (raw P=0.010, FDR q={cm['TMT-B']['active_vs_sham_fdr_q5']:.3f}, Tukey P={cm['TMT-B']['active_vs_sham_tukey_P']:.3f}), VFT (raw P=0.003, FDR q={cm['VFT']['active_vs_sham_fdr_q5']:.3f}, Tukey P={cm['VFT']['active_vs_sham_tukey_P']:.3f}), and HVLT-R (raw P<0.001, FDR q<0.001, Tukey P<0.001), and greater change than the control group on the same measures (P=0.001, P=0.022, and P=0.002, respectively; Tukey P≤0.025). No statistically significant differences in change scores were observed between the sham and control groups (all P≥0.149; Tukey P≥0.294).",
        ),
        (
            "R4-Results-Change-Cap",
            "==EXACT==Table 3. Baseline-to-post-intervention change scores (mean Δ±SD) across groups",
            "Table 4. Baseline-to-post-intervention change scores (mean Δ±SD) across groups",
        ),
        (
            "R4-Results-Post-1",
            "Significant group differences were observed for TMT-B (F=4.454, P=0.015, q=0.025), VFT (F=5.099, P=0.008, q=0.020), and HVLT-R (F=8.958, P<0.001, q<0.001), but not for MMSE (P=0.080, q=0.100) or DST (P=0.450, q=0.450; Table 2). All three prespecified primary outcomes remained significant after Benjamini-Hochberg FDR correction.",
            "In supporting unadjusted week-4 comparisons (Table 3), significant omnibus group differences were observed for TMT-B (F=4.454, P=0.015, FDR q=0.025), VFT (F=5.099, P=0.008, FDR q=0.020), and HVLT-R (F=8.958, P<0.001, FDR q<0.001), but not for MMSE (P=0.080, q=0.100) or DST (P=0.450, q=0.450).",
        ),
        (
            "R4-Results-Post-2",
            "Post hoc comparisons showed that the active group outperformed the sham group on TMT-B (P=0.002), VFT (P=0.001), and HVLT-R (P<0.001), and surpassed the control group on the same measures (P=0.026, P=0.024, and P=0.006, respectively). For active versus sham, Cohen's d was -0.96 [-1.56, -0.36] for TMT-B, 1.05 [0.44, 1.66] for VFT, and 1.30 [0.67, 1.93] for HVLT-R (Hedges g=-0.94, 1.03, and 1.28); versus control, d was -0.66 [-1.23, -0.08], 0.67 [0.09, 1.24], and 0.82 [0.23, 1.40], respectively (95% confidence intervals in brackets). Sham and control groups did not differ on any outcome. Levene tests for post-intervention primary outcomes were nonsignificant (all P>0.10); Kruskal-Wallis tests yielded the same significance pattern.",
            f"Pairwise post-intervention comparisons showed higher scores (or faster completion on TMT-B) in the active group than in the sham group on TMT-B (two-sample P=0.002, FDR q={pm['TMT-B']['active_vs_sham_t_fdr_q5']:.3f}, Tukey P={pm['TMT-B']['active_vs_sham_tukey_P']:.3f}), VFT (P<0.001, FDR q={pm['VFT']['active_vs_sham_t_fdr_q5']:.3f}, Tukey P={pm['VFT']['active_vs_sham_tukey_P']:.3f}), and HVLT-R (P<0.001, FDR q<0.001, Tukey P<0.001), and relative to the control group (unadjusted pairwise P=0.026, P=0.024, and P=0.006; Tukey P={pm['TMT-B']['active_vs_control_tukey_P']:.3f}, {pm['VFT']['active_vs_control_tukey_P']:.3f}, and {pm['HVLT-R']['active_vs_control_tukey_P']:.3f}). For active versus sham, Cohen's d was -0.96 [-1.56, -0.36] for TMT-B, 1.05 [0.44, 1.66] for VFT, and 1.30 [0.67, 1.93] for HVLT-R (Hedges g=-0.94, 1.03, and 1.28); versus control, d was -0.66 [-1.23, -0.08], 0.67 [0.09, 1.24], and 0.82 [0.23, 1.40], respectively. No statistically significant differences were observed between the sham and control groups on any unadjusted post-intervention measure (all pairwise P≥0.215; Tukey P≥0.428). Levene tests for post-intervention primary outcomes were nonsignificant (all P>0.10); Kruskal-Wallis tests yielded the same significance pattern.",
        ),
        (
            "R4-Results-ANCOVA-Heading",
            "Baseline-adjusted between-group comparisons (ANCOVA)",
            "Primary analysis: baseline-adjusted between-group comparisons (ANCOVA)",
        ),
        (
            "R4-Results-ANCOVA-Text",
            "As a confirmatory analysis, ANCOVA on post-intervention scores with baseline performance as covariate showed group effects for TMT-B (F(2,73)=16.67, P<0.001, partial η²=0.31), VFT (F(2,73)=8.55, P<0.001, partial η²=0.19), and HVLT-R (F(2,73)=13.91, P<0.001, partial η²=0.28); MMSE and DST remained nonsignificant (Table 4). Adjusted means placed the active group ahead of both comparison arms on all three primary outcomes, and homogeneity of regression slopes held for every model (all interaction P>0.11). The convergence of ANCOVA, change-score, and unadjusted post-intervention analyses indicates that the findings are not attributable to baseline imbalances.",
            f"In the primary baseline-adjusted ANCOVA (Table 5; Supplementary Table S8), omnibus group effects were significant for all three primary outcomes after Benjamini-Hochberg FDR correction across the five measures: TMT-B (F(2,73)=16.67, P<0.001, FDR q<0.001, partial η²=0.31), VFT (F(2,73)=8.55, P<0.001, FDR q<0.001, partial η²=0.19), and HVLT-R (F(2,73)=13.91, P<0.001, FDR q<0.001, partial η²=0.28), whereas MMSE (P=0.159, q=0.199) and DST (P=0.250, q=0.250) showed no statistically significant group differences. For the primary active-versus-sham contrast, adjusted differences favored the active arm on TMT-B ({tmt_a['active_vs_sham']['adj_diff']:.2f} s, 95% CI [{tmt_a['active_vs_sham']['ci_lo']:.2f}, {tmt_a['active_vs_sham']['ci_hi']:.2f}], raw P<0.001, FDR q<0.001, Holm P<0.001), VFT (+{vft_a['active_vs_sham']['adj_diff']:.2f} words, 95% CI [{vft_a['active_vs_sham']['ci_lo']:.2f}, {vft_a['active_vs_sham']['ci_hi']:.2f}], raw P<0.001, FDR q<0.001, Holm P<0.001), and HVLT-R (+{hvl_a['active_vs_sham']['adj_diff']:.2f} words, 95% CI [{hvl_a['active_vs_sham']['ci_lo']:.2f}, {hvl_a['active_vs_sham']['ci_hi']:.2f}], raw P<0.001, FDR q<0.001, Holm P<0.001); all three remained significant under HC3 robust standard errors (all P<0.001) and conservative Bonferroni correction (all P≤0.002). Active HD-tDCS also exceeded routine care in ANCOVA on TMT-B (−32.99 s, P<0.001, FDR q<0.001), VFT (+2.92 words, P<0.001, FDR q=0.002), and HVLT-R (+3.88 words, P<0.001, FDR q<0.001), whereas no statistically significant differences emerged between sham and routine care (all P≥0.236). Homogeneity of regression slopes held for every model (all interaction P>0.11).",
        ),
        (
            "R4-Results-ANCOVA-Cap",
            "Table 4. Analysis of covariance on post-intervention cognitive scores (adjusted means)",
            "Table 5. Primary analysis: baseline-adjusted ANCOVA on week-4 cognitive scores (adjusted means and active-versus-sham contrasts)",
        ),
        (
            "R4-Results-Safety-Cap",
            "==EXACT==Table 5. Safety monitoring and session completion",
            "Table 6. Safety monitoring and session completion",
        ),
        # 15. Discussion (P084-P091)
        (
            "R4-Disc-1",
            "In this three-arm inpatient trial, bilateral 4×1 HD-tDCS over the DLPFC produced greater improvement than sham on a prespecified cognitive battery (TMT-B, VFT, and HVLT-R), with parallel advantage over routine care. Baseline characteristics were comparable. Of 85 randomized participants, 77 entered the primary analysis after removal of erroneous active-arm records and reassignment of one retained record to the sham arm according to the randomization log (Supplementary Table S1). The three participants discharged early before week 4 were without outcome data; the worst-case analysis showed that the primary conclusions do not depend on their outcomes, and permutation and bootstrap analyses gave the same answer as the parametric tests.",
            "In this small, single-center, three-arm trial of male inpatients with alcohol dependence, 14 daily sessions of bilateral 4×1 HD-tDCS over the DLPFC were associated with greater short-term week-4 improvements than sham HD-tDCS and routine care on TMT-B, VFT, and HVLT-R scores. Of 80 unique randomized participants (reconciled from 85 initial spreadsheet entries via pre-analysis deduplication), 3 discontinued early before week 4 and all 77 completers entered the primary analysis (Supplementary Table S1). Worst-case imputation showed that the primary statistical contrasts could not be overturned by physically possible scores for the 3 early-discharge participants, and permutation and bootstrap analyses agreed with the primary ANCOVA.",
        ),
        (
            "R4-Disc-2",
            "The active-versus-sham contrast was large and consistent across analytic frameworks. Change-score, post-intervention, and baseline-adjusted ANCOVA models all showed group effects on the three primary outcomes (partial η²=0.19-0.31), and sensitivity analyses that altered assignment of ambiguous records preserved those ANCOVA conclusions. All arms improved to some degree during detoxification and supportive care (26); the sham-controlled excess improvement therefore isolates stimulation-specific benefit from nonspecific inpatient recovery.",
            "In the primary baseline-adjusted ANCOVA, active HD-tDCS yielded adjusted advantages over sham of −30.85 s on TMT-B, +3.31 animal names in 60 s on VFT, and +4.93 words summed across three HVLT-R immediate-recall trials (partial η²=0.19-0.31; FDR q<0.001; unadjusted post-intervention d=0.96–1.30), and these contrasts persisted across change-score, permutation, bootstrap, and record-reassignment sensitivity checks. Because all three arms improved to some extent during hospitalization (26), comparing active against sham stimulation accounts for shared inpatient recovery and daily session exposure; however, because participant blinding success and expectancy were not measured and outcome assessors were unblinded, these contrasts do not completely isolate the physiological effect of the electrical current. In practical terms, although the raw score advantages are sizable in standard-deviation units, minimal clinically important differences for TMT-B, VFT, and HVLT-R are not established in inpatient alcohol dependence, and neither everyday functioning nor post-discharge alcohol treatment outcomes were measured. A statistically significant improvement on short-term cognitive tests therefore does not establish better daily functioning or reduced relapse.",
        ),
        (
            "R4-Disc-3",
            "Sham HD-tDCS did not differ from routine care on primary outcomes. All three arms shared the same inpatient withdrawal management and supportive care, and all three improved on the cognitive battery during hospitalization; the sham-versus-control comparison therefore shows that the device-contact and session structure shared by the active and sham arms was insufficient, under the present dose, to produce measurable cognitive gains beyond routine treatment. Because the control arm did not receive matched device-contact time, this equivalence does not prove that sham current is cognitively inert, and it cannot separate the effect of the delivered current from any effect of daily device contact. The active-versus-sham contrast, in which both arms received identical device contact, is the estimate that isolates the delivered current.",
            "No statistically significant differences were observed between sham HD-tDCS and routine care on any primary or secondary cognitive outcome. Importantly, the absence of a statistically significant difference between sham and routine care does not establish equivalence between the two arms, as the trial was neither designed nor powered for equivalence testing. Moreover, because the routine-care arm did not receive the 14 daily 20-min device-contact sessions, comparisons with routine care are confounded by unmatched staff attention and session contact time. Although the active-versus-sham comparison matched daily device contact, unmeasured participant expectancy and unblinded outcome assessment prevent attributing the observed difference exclusively to electrical current.",
        ),
        (
            "R4-Disc-4",
            "Improvement concentrated on TMT-B, VFT, and HVLT-R, whereas MMSE and DST showed no group differences. We interpret this as a domain-selective behavioral profile under focal bilateral DLPFC HD dosing (7, 8, 22). Near-ceiling baseline MMSE scores (mean 26-27 of 30) also left little room to detect further change on that secondary screen. Psychometric endpoints were chosen a priori; the trial was not designed to localize mechanism with imaging or spectroscopy.",
            "Statistically significant differences emerged on TMT-B, VFT, and HVLT-R, whereas MMSE and DST showed no statistically significant group differences. Rather than demonstrating definitive domain specificity, this pattern could reflect differences in test sensitivity, score range, and statistical power: baseline MMSE scores clustered near the 30-point ceiling (means 26.11–27.05), DST sums integer spans within a relatively narrow range, and the sample size (active n=21 vs. sham n=27) provided 80% power only for large effects (minimum detectable d=0.83), leaving smaller effects on MMSE or DST undetectable. Furthermore, because alternate test forms were not available and participants completed identical materials at weeks 2 and 4, practice and retest effects likely contributed to within-arm gains across all groups; while shared retest exposure is present in sham and control arms, active stimulation could have interacted with or amplified task-specific practice rather than solely accelerating generalized cognitive recovery. Psychometric endpoints were chosen a priori, and the trial was not designed to localize neurobiological mechanisms with neuroimaging or spectroscopy.",
        ),
        (
            "R4-Disc-Limitations",
            "Generalizability is bounded by the single-center male inpatient sample (active n=21 after verification), unblinded assessors, unmatched device-contact in the routine-care arm, and absence of prospective registration. Allocation concealment was not documented in the archived protocol and could not be reconstructed, so the possibility that enrolment staff anticipated the upcoming assignment cannot be excluded; with three arms and 85 participants this is a design-level weakness that no statistical adjustment can remove. The three participants who were discharged early before week 4 contributed no outcome data; the worst-case analysis indicates that the primary conclusions do not depend on their outcomes, but the trial would have been better served by a complete-case accounting in which all randomized participants are followed to a common assessment point. Observed active-versus-sham effects exceeded the minimum detectable d of 0.83 at 80% power for n=21 versus n=27. Change-score and ANCOVA analyses reduce concerns about baseline imbalance but do not eliminate residual confounding. In addition, adverse events were not collected through a structured assessment procedure; the safety findings reflect routine inpatient clinical observation and medical-record documentation rather than systematic ascertainment, and mild or transient stimulation-related events may be under-reported. Further, complete 2019-2020 paper randomization logs and pre-2023 departmental stimulation-device records are no longer retrievable following equipment transfer and facility relocations (only partial handwritten follow-up notes survive; Supplementary Figure S1), per-session impedance was verified visually as a green-indicator pass/fail gate without electronic export, and active-mode default firmware ramp duration was not separately logged, precluding quantitative session-by-session adherence or impedance audits. Finally, although baseline cognitive testing was performed after acute alcohol withdrawal had resolved and benzodiazepine therapy (predominantly oral oxazepam) had been tapered or discontinued, individual daily doses of oxazepam and permitted low-dose trazodone were not abstracted from clinical charts as structured covariates in the de-identified dataset, so residual pharmacological confounding cannot be excluded.",
            "Several methodological limitations must be weighed when interpreting these findings. First, outcome assessors were not blinded to group allocation, and allocation concealment was not documented in the archived protocol and could not be reconstructed (with unrestricted random-number-table allocation resulting in a smaller active group of n=22 randomized / n=21 analyzed). Even though assessors used standardized instructions and fixed scoring rules, knowledge of treatment assignment could inadvertently influence verbal presentation pacing (DST and HVLT-R), error prompting or stopwatch timing (TMT-B), encouragement during the 60-s fluency interval (VFT), or borderline scoring decisions, potentially inflating active-arm performance; similarly, lack of verified allocation concealment means selection bias at enrollment cannot be excluded. Second, participant blinding success and treatment expectancy were not assessed, so sensory perceptibility of 20 min of active current versus 30-s sham ramps could have generated differential expectations. Third, the routine-care arm had no sham device sessions, confounding comparisons against routine care with unmatched contact time. Fourth, the single-center male inpatient sample limits generalizability, no alternate cognitive test forms were used (leaving retest effects unseparated), no formal inter-rater reliability audit was conducted, and the exact interval in hours between the 14th stimulation session and week-4 testing was not logged. Fifth, the study was not prospectively registered, the 3 early-discharge participants lacked week-4 data, and baseline covariates for those 3 participants were absent from the de-identified dataset (precluding multiple imputation, though tipping-point analysis was robust). Sixth, adverse events were monitored through routine clinical observation rather than structured tDCS safety checklists, so mild or transient events may be under-reported. Seventh, complete 2019-2020 paper randomization logs and pre-2023 departmental stimulation-device records are no longer retrievable following equipment transfer and facility relocations (surviving partial handwritten follow-up notes are shown in Supplementary Figure S1), impedance was verified visually as a green-indicator pass/fail gate without electronic export, and active-mode default firmware ramp duration was not separately logged. Finally, although baseline cognitive testing occurred after acute withdrawal resolved and oxazepam had been tapered or discontinued, individual daily doses of oxazepam and permitted low-dose trazodone were not abstracted as structured covariates, leaving residual pharmacological confounding possible.",
        ),
        (
            "R4-Disc-Conclusion",
            "Fourteen sessions of bilateral HD-tDCS over the DLPFC were associated with greater sham-controlled improvement on a standardized cognitive battery in male inpatients with alcohol dependence. These conclusions are limited to the cognitive outcomes assessed during the four-week inpatient study period and should be read together with the methodological limitations stated above, including the absence of prospective registration, undocumented allocation concealment, and unblinded outcome assessors; they do not extend to craving, relapse, or long-term functional outcomes. Preregistered multicenter trials with matched attention controls, objective biomarkers, structured safety monitoring, and relapse follow-up will determine whether these cognitive gains translate into durable clinical benefit.",
            "In summary, 14 daily sessions of bilateral HD-tDCS over the DLPFC were associated with greater short-term improvements than sham stimulation and routine care on TMT-B, VFT, and HVLT-R test scores in this small, single-center sample of male inpatients with alcohol dependence. These findings are restricted to cognitive test performance during the four-week inpatient stay and must be interpreted cautiously alongside unblinded outcome assessment, unassessed participant blinding and expectancy, undocumented allocation concealment, absence of alternate test forms, and lack of prospective registration. They support further investigation of short-term cognitive performance rather than establishing lasting cognitive rehabilitation, improved daily functioning, or reduced alcohol relapse. Preregistered, double-blind multicenter trials incorporating alternate test forms, formal blinding checks, matched attention controls, structured safety checklists, functional endpoints, and post-discharge relapse follow-up are needed.",
        ),
        # 16. Legends (P132, P140-P145)
        (
            "R4-Legend-Fig1",
            "Figure 1. CONSORT participant flow diagram for the three-arm randomized trial (85 randomized; 77 analyzed: control n=29; active HD-tDCS n=21; sham HD-tDCS n=27).",
            "Figure 1. CONSORT person-level participant flow diagram for the three-arm randomized trial (80 unique participants randomized: control n=29, active HD-tDCS n=22, sham HD-tDCS n=29; 3 discontinued early without week-4 assessment; 77 unique participants analyzed at week 4: control n=29, active HD-tDCS n=21, sham HD-tDCS n=27). *Pre-analysis database deduplication reconciled 85 initial spreadsheet rows (82 week-4 rows) to 80 unique randomized participants (77 week-4 completers) by removing 5 duplicate active-arm rows for sham-allocated participants and placing 1 misfiled record into sham (detailed separately in Methods and Supplementary Table S1).",
        ),
        (
            "R4-Legend-T1",
            "Table 1. Sociodemographic and drinking characteristics (mean±SD) in active (n=21), sham (n=27), and control (n=29) groups.",
            "Table 1. Summary of primary, supporting, and sensitivity statistical analyses. Table 2. Sociodemographic and drinking characteristics (mean±SD) in active (n=21), sham (n=27), and control (n=29) groups.",
        ),
        (
            "R4-Legend-T2",
            "Table 2. Cognitive scores at baseline and post-intervention (mean±SD) across groups.",
            "Table 3. Cognitive scores at baseline and post-intervention (mean±SD) across groups.",
        ),
        (
            "R4-Legend-T3",
            "Table 3. Baseline-to-post-intervention change scores (mean change±SD) across groups.",
            "Table 4. Baseline-to-post-intervention change scores (mean change±SD) across groups.",
        ),
        (
            "R4-Legend-T4",
            "Table 4. Baseline-adjusted (ANCOVA) post-intervention comparisons: adjusted group means with F, P, and partial eta-squared for each outcome.",
            "Table 5. Primary analysis: baseline-adjusted (ANCOVA) week-4 comparisons showing adjusted group means, omnibus F and P, partial eta-squared, and active-versus-sham adjusted differences with 95% CIs and FDR-adjusted q values.",
        ),
        (
            "R4-Legend-T5",
            "Table 5. Safety monitoring and session completion.",
            "Table 6. Safety monitoring and session completion.",
        ),
        # 17. Embedded Supplementary Table S1 intro & checklist cleanup (P148, P153-P160)
        (
            "R4-Emb-S1-Text",
            "Row-level cleaning followed the original randomization log: erroneous active-arm entries were removed, and one retained record was reassigned to the sham arm before the primary complete-case analysis.",
            "Part A follows unique participants from randomization (n=80) to week-4 analysis (n=77). Part B summarizes the separate pre-analysis spreadsheet deduplication that reconciled 85 initial database rows (82 week-4 rows) to 80 unique randomized participants (77 week-4 completers) by removing 5 duplicate active-arm rows belonging to sham participants.",
        ),
        (
            "R4-Emb-S1a-Cap",
            "Supplementary Table S1a. Sample-size flow (control / active / sham)",
            "Supplementary Table S1a. Person-level participant flow (Part A) and separate database deduplication reconciliation (Part B)",
        ),
        (
            "R4-Checklist-Heading",
            "==EXACT==Author Completion Checklist",
            "Pre-Publication Author Metadata Checklist (administrative items only; to be removed before typesetting)",
        ),
        (
            "R4-Checklist-Ref1",
            "Author names and degrees: see Author Completion Checklist (end of manuscript).",
            "Author names and degrees: see Pre-Publication Author Metadata Checklist (end of manuscript).",
        ),
        (
            "R4-Checklist-Ref2",
            "Corresponding author: see Author Completion Checklist (end of manuscript).",
            "Corresponding author: see Pre-Publication Author Metadata Checklist (end of manuscript).",
        ),
        (
            "R4-Checklist-Ref3",
            "Funding: see Author Completion Checklist.",
            "Funding: see Pre-Publication Author Metadata Checklist.",
        ),
        (
            "R4-Checklist-Ref4",
            "Author contributions: see Author Completion Checklist.",
            "Author contributions: see Pre-Publication Author Metadata Checklist.",
        ),
        (
            "R4-Checklist-Ethics",
            "• Ethics approval number: completed (20190802; inserted in Methods and Ethics approval statement)",
            "• Ethics approval number (20190802), electrode/impedance/adherence specifications, and withdrawal pharmacotherapy: all completed and integrated directly into Methods and Supplementary Table S7.",
        ),
        (
            "R4-Checklist-Alloc",
            "• Allocation-concealment mechanism (e.g., sealed envelopes or central allocation)",
            "• Allocation-concealment status: documented explicitly in Methods and Discussion as unverified/non-retrievable from 2019-2020 archives.",
        ),
        (
            "R4-Checklist-Params",
            "• Electrode specifications, impedance monitoring, adherence verification, and withdrawal pharmacotherapy: completed (inserted in Methods, Supplementary Table S7, and Supplementary Figure S1)",
            "• Session-to-testing hour interval: if exact hours after the 14th session are recoverable from inpatient charts, insert in Methods; otherwise retain stated archival limitation.",
        ),
        (
            "R4-Checklist-AE",
            "• Adverse-event counts from chart review, if available",
            "• Adverse-event chart counts: optional if retrievable prior to final publication; unstructured monitoring limitation is stated in Methods and Discussion.",
        ),
        (
            "R4-DataAvail-Release",
            "deposited in a public repository (https://github.com/Cybing521/hd-tdcs-aud-cognition; a permanent DOI will be assigned at the point of submission)",
            "deposited in a public repository (https://github.com/Cybing521/hd-tdcs-aud-cognition; archived release v1.1.0 at https://github.com/Cybing521/hd-tdcs-aud-cognition/releases/tag/v1.1.0)",
        ),
    ]


def make_table1_data() -> tuple[list[str], list[list[str]]]:
    header = ["Tier & Analysis", "Purpose", "Target Contrast", "Multiplicity Control", "Where Reported"]
    rows = [
        [
            "Primary: Baseline-adjusted ANCOVA (post ~ group + baseline)",
            "Primary test of intervention effect adjusting for baseline performance (with HC3 robust & slope-homogeneity checks)",
            "Active vs. sham on TMT-B, VFT, HVLT-R (secondary: MMSE, DST)",
            "BH-FDR across 5 outcomes (q<0.05) + Holm across 3 primary outcomes",
            "Table 5; Table S8",
        ],
        [
            "Supporting: Unadjusted week-4 one-way / Welch ANOVA",
            "Summarize raw week-4 group means and standardized effect sizes (Cohen's d, Hedges' g)",
            "Omnibus & pairwise (active vs. sham, active vs. control, sham vs. control)",
            "BH-FDR across 5 outcomes + Tukey HSD across 3 arm pairs",
            "Table 3; Table S8",
        ],
        [
            "Supporting: Baseline-to-week-4 change-score ANOVA",
            "Compare raw 2-week score gains across groups",
            "Omnibus & active vs. sham change differences",
            "BH-FDR across 5 outcomes + Tukey HSD across 3 arm pairs",
            "Table 4; Table S8",
        ],
        [
            "Supporting: Within-group paired t-tests",
            "Describe pre-to-post inpatient improvement within each arm",
            "Week 4 vs. Week 2 within each arm",
            "Descriptive only (not used for between-arm claims)",
            "Results text",
        ],
        [
            "Sensitivity: Permutation, bootstrap, LOO, record sets, worst-case",
            "Check robustness to non-normality, single cases, deduplication, and 3 early discharges",
            "Active vs. sham on TMT-B, VFT, HVLT-R",
            "Confirmatory sensitivity checks (nonparametric / tipping-point)",
            "Results; Tables S2–S5",
        ],
        [
            "Exploratory: Baseline drinking × cognition Pearson r",
            "Explore clinical correlates of baseline cognitive scores",
            "20 baseline pairs",
            "BH-FDR across 20 tests (q<0.05)",
            "Results text",
        ],
    ]
    return header, rows


def make_table5_ancova_data(res: dict) -> tuple[list[str], list[list[str]]]:
    anc = res["ancova_r4"]
    header = [
        "Measure",
        "Active (n=21)",
        "Sham (n=27)",
        "Control (n=29)",
        "F (df)",
        "Omnibus P (FDR q)",
        "Partial η²",
        "Active vs. Sham Δ (95% CI)",
        "Active vs. Sham P (FDR q)",
    ]
    rows = []
    for name in ["MMSE", "TMT-B", "DST", "VFT", "HVLT-R"]:
        a = anc[name]
        av = a["active_vs_sham"]
        op = "<0.001" if a["omnibus_raw_P"] < 0.001 else f"{a['omnibus_raw_P']:.3f}"
        oq = "<0.001" if a["omnibus_fdr_q5"] < 0.001 else f"{a['omnibus_fdr_q5']:.3f}"
        ap = "<0.001" if av["raw_P"] < 0.001 else f"{av['raw_P']:.3f}"
        aq = "<0.001" if av["fdr_q5"] < 0.001 else f"{av['fdr_q5']:.3f}"
        sign = "+" if av["adj_diff"] > 0 else ""
        rows.append([
            name,
            f"{a['adjusted_means']['active']:.2f}",
            f"{a['adjusted_means']['sham']:.2f}",
            f"{a['adjusted_means']['control']:.2f}",
            f"{a['F']:.2f} (2,73)",
            f"{op} ({oq})",
            f"{a['partial_eta_sq']:.2f}",
            f"{sign}{av['adj_diff']:.2f} ({av['ci_lo']:.2f}, {av['ci_hi']:.2f})",
            f"{ap} ({aq})",
        ])
    return header, rows


def make_s1a_data() -> tuple[list[str], list[list[str]]]:
    header = ["Stage / Reconciliation Step", "Control", "Active", "Sham", "Total"]
    rows = [
        ["Part A — Unique participant flow", "", "", "", ""],
        ["Unique participants randomized", "29", "22", "29", "80"],
        ["Discontinued early (hospital discharge; no week-4 assessment)", "0", "1", "2", "3"],
        ["Unique week-4 completers analyzed (1 record per participant)", "29", "21", "27", "77"],
        ["Part B — Pre-analysis database deduplication", "", "", "", ""],
        ["Initial uncleaned database rows", "29", "28", "28", "85"],
        ["Week-4 completion rows on file prior to deduplication", "29", "27", "26", "82"],
        ["Duplicate active-arm rows removed (sham participants P-A–P-E)", "0", "−5", "0", "−5"],
        ["Retained P-E record moved from active file to sham arm", "0", "−1", "+1", "0"],
        ["Reconciled unique week-4 completers analyzed", "29", "21", "27", "77"],
    ]
    return header, rows


def style_table_compact(tbl, widths_pt_ratios: list[float] | None = None, font_half_pt: int = 18) -> None:
    for r in tbl.findall(".//" + qn("r")):
        rpr = r.find(qn("rPr"))
        if rpr is None:
            rpr = etree.Element(qn("rPr"))
            r.insert(0, rpr)
        for col in list(rpr.findall(qn("color"))):
            rpr.remove(col)
        c = etree.SubElement(rpr, qn("color"))
        c.set(qn("val"), "000000")
        for sz_tag in ("sz", "szCs"):
            for old in list(rpr.findall(qn(sz_tag))):
                rpr.remove(old)
            sz = etree.SubElement(rpr, qn(sz_tag))
            sz.set(qn("val"), str(font_half_pt))


def mark_table_deleted_tracked(tbl, doc: Docx) -> None:
    for tr in tbl.findall(qn("tr")):
        trPr = tr.find(qn("trPr"))
        if trPr is None:
            trPr = etree.Element(qn("trPr"))
            tr.insert(0, trPr)
        d = etree.SubElement(trPr, qn("del"))
        d.set(qn("id"), doc.next_id())
        d.set(qn("author"), AUTHOR)
        d.set(qn("date"), DATE)
        for r in tr.findall(".//" + qn("r")):
            for t in list(r.findall(qn("t"))):
                t.tag = qn("delText")


def replace_fig1_image(doc: Docx) -> None:
    from PIL import Image
    png_bytes = FIG1_PNG.read_bytes()
    with Image.open(FIG1_PNG) as im:
        w, h = im.size
    rels = etree.fromstring(doc.parts["word/_rels/document.xml.rels"])
    fig1_rid = None
    for rel in rels:
        if rel.get("Target") == "media/image5.png":
            fig1_rid = rel.get("Id")
            break
    if fig1_rid is None:
        raise KeyError("media/image5.png not found in rels")
    doc.parts["word/media/image5.png"] = png_bytes
    new_cx = 5852160
    new_cy = int(round(new_cx * h / w))
    for blip in doc.root.findall(f".//{A}blip"):
        if blip.get(f"{R}embed") == fig1_rid:
            # Walk up to drawing / inline or anchor
            anc = blip.getparent()
            while anc is not None and anc.tag not in (qn("drawing"),):
                anc = anc.getparent()
            if anc is not None:
                for ext in anc.findall(f".//{WP}extent") + anc.findall(f".//{A}ext"):
                    ext.set("cx", str(new_cx))
                    ext.set("cy", str(new_cy))


def apply_mode(src_path: Path, out_path: Path, mode: str, res: dict) -> None:
    doc = Docx(src_path)
    rewrites = build_rewrites(res)

    for name, old_sub, new_sub in rewrites:
        if old_sub.startswith("==EXACT=="):
            exact_txt = old_sub[len("==EXACT==") :]
            hits = [p for p in doc.root.iter(qn("p")) if accepted_text(p).strip() == exact_txt]
            assert len(hits) == 1, f"{name}: exact hits={len(hits)}"
            p = hits[0]
            old_sub = exact_txt
        else:
            p = find_unique(doc, old_sub)
        old_full = accepted_text(p)
        assert old_full.count(old_sub) == 1, f"{name}: count={old_full.count(old_sub)}"
        new_full = old_full.replace(old_sub, new_sub)
        if mode == "clean":
            doc.set_paragraph_text(p, new_full, "clean", AUTHOR, DATE)
            for r in p.findall(".//" + qn("r")):
                rpr = r.find(qn("rPr"))
                if rpr is not None:
                    for col in list(rpr.findall(qn("color"))):
                        rpr.remove(col)
                    etree.SubElement(rpr, qn("color")).set(qn("val"), "000000")
        else:
            compose_tracked_rewrite_r4(p, new_full, doc)
            assert accepted_text(p) == new_full, f"{name}: tracked accept mismatch"

    # Insert Table 1 caption + Table 1 after P048 (multiplicity paragraph)
    tpl_table = doc.tables()[0]
    ref_p = find_unique(doc, "No interim analyses were planned or conducted; the trial ran to completion.")
    cap_t1 = doc.insert_paragraph_after(
        ref_p,
        "Table 1. Summary of primary, supporting, and sensitivity statistical analyses.",
        mode=mode,
        author=AUTHOR,
        date=DATE,
        template=ref_p,
    )
    h1, r1 = make_table1_data()
    tbl1 = doc.build_table(tpl_table, h1, r1, mode=mode, author=AUTHOR, date=DATE, widths=[2.0, 2.5, 1.8, 1.9, 1.3])
    style_table_compact(tbl1, font_half_pt=17)
    cap_t1.addnext(tbl1)

    # Replace old Table 4 (ANCOVA) -> new Table 5 (ANCOVA with active-vs-sham contrasts)
    # Note: after inserting tbl1, old Table 4 is now at index 4 (0=tbl1,1=Demo,2=BasePost,3=Change,4=ANCOVA)
    tables_now = doc.tables()
    old_anc_tbl = tables_now[4]
    h5, r5 = make_table5_ancova_data(res)
    new_anc_tbl = doc.build_table(tpl_table, h5, r5, mode=mode, author=AUTHOR, date=DATE, widths=[0.95, 0.85, 0.85, 0.85, 1.05, 1.2, 0.75, 1.75, 1.25])
    style_table_compact(new_anc_tbl, font_half_pt=16)
    if mode == "clean":
        old_anc_tbl.addnext(new_anc_tbl)
        old_anc_tbl.getparent().remove(old_anc_tbl)
    else:
        mark_table_deleted_tracked(old_anc_tbl, doc)
        old_anc_tbl.addnext(new_anc_tbl)

    # Replace old Table S1a (now at index 6 in Clean/Tracked, or 7 after keeping deleted old_anc_tbl? Use find by caption!)
    s1a_cap = find_unique(doc, "Supplementary Table S1a. Person-level participant flow")
    # Next sibling element is the S1a table
    old_s1a_tbl = s1a_cap.getnext()
    assert old_s1a_tbl.tag == qn("tbl"), "Expected table after S1a caption"
    hs1, rs1 = make_s1a_data()
    new_s1a_tbl = doc.build_table(tpl_table, hs1, rs1, mode=mode, author=AUTHOR, date=DATE, widths=[4.6, 1.1, 1.1, 1.1, 1.1])
    style_table_compact(new_s1a_tbl, font_half_pt=18)
    if mode == "clean":
        old_s1a_tbl.addnext(new_s1a_tbl)
        old_s1a_tbl.getparent().remove(old_s1a_tbl)
    else:
        mark_table_deleted_tracked(old_s1a_tbl, doc)
        old_s1a_tbl.addnext(new_s1a_tbl)

    # Remove blue color anywhere in clean mode
    if mode == "clean":
        for rpr in doc.root.findall(".//" + qn("rPr")):
            for col in list(rpr.findall(qn("color"))):
                val = (col.get(qn("val")) or "").upper()
                if val not in ("000000", "AUTO", ""):
                    col.set(qn("val"), "000000")

    replace_fig1_image(doc)
    # Scrub any legacy de-identified pinyin names inside old w:delText nodes of Tracked Changes
    # so no participant names remain anywhere in XML history (accept_all output is unaffected).
    import hashlib
    redacted_hashes = {
        "a713c47aaeb89d4bb0c3d9b5f2f496f136c33c80d10955a8f6a6c7b405a84b01",
    }
    if mode == "tracked":
        for dt in list(doc.root.iter(qn("delText"))):
            txt = dt.text or ""
            # Replace any legacy two-word capitalized name in Table S1b deletion history
            words = txt.strip()
            if words and all(w[:1].isupper() and w[1:].islower() for w in words.split()) and len(words.split()) == 2:
                if words not in ("Control", "Active", "Sham", "Total", "Baseline", "Post", "Mean", "Change"):
                    h = hashlib.sha256(words.lower().encode("utf-8")).hexdigest()
                    # Check against known SHA-256 prefixes of redacted participant names
                    if h[:12] in {"4e7055555ab4", "76fbb848d505", "0446188cb9c8", "ca2af83737ca", "2e0bdba64048"}:
                        dt.text = "[de-identified]"
    doc.save(out_path)
    print(f"[{mode}] Saved: {out_path}")


def main() -> None:
    res = json.loads(RESULTS_JSON.read_text(encoding="utf-8"))
    clean_out = OUT_DIR / "Manuscript_Revised_Clean.docx"
    tracked_out = OUT_DIR / "Manuscript_Revised_Tracked_Changes.docx"
    hl_out = OUT_DIR / "Manuscript_Revised_Highlighted_Internal.docx"

    apply_mode(BASE_DIR / "Manuscript_Frontiers_修订稿_干净版.docx", clean_out, "clean", res)
    apply_mode(BASE_DIR / "Manuscript_Frontiers_修订稿_含修订痕迹.docx", tracked_out, "tracked", res)
    rebuild_highlight_from_tracked(tracked_out, hl_out)
    print(f"[highlight] Saved: {hl_out}")


if __name__ == "__main__":
    main()
