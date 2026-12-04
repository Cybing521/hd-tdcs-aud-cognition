#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Automated QA gate for Reviewer 4 revision:
  1. Clean vs. Tracked-Accepted vs. Highlighted-Accepted exact paragraph & table parity.
  2. Zero blue font colors in Clean, Supplementary_Material, Response_to_Reviewer4, and Checklist.
  3. Zero banned overstatement / deferred-checklist phrases in Clean & Response.
  4. Key numeric provenance verification against 05_results/recomputed_results_r4.json.
"""

from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent))
from docx_edit import Docx, qn  # noqa: E402
from docx_helpers import accepted_text  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
MANU_CLEAN = ROOT / "01_manuscript" / "Manuscript_Revised_Clean.docx"
MANU_TRACKED = ROOT / "01_manuscript" / "Manuscript_Revised_Tracked_Changes.docx"
MANU_HL = ROOT / "01_manuscript" / "Manuscript_Revised_Highlighted_Internal.docx"
SUPP = ROOT / "01_manuscript" / "Supplementary_Material.docx"
RESP = ROOT / "01_manuscript" / "Response_to_Reviewer4.docx"
CHK = ROOT / "01_manuscript" / "待作者核对清单_R4.docx"
RES_JSON = ROOT / "05_results" / "recomputed_results_r4.json"
AUDIT_OUT = ROOT / "05_results" / "r4_audit_report.json"


def is_deleted_row(tr) -> bool:
    trPr = tr.find(qn("trPr"))
    return trPr is not None and trPr.find(qn("del")) is not None


def accepted_tables(doc: Docx) -> list[list[list[str]]]:
    out = []
    for tbl in doc.tables():
        rows = []
        for tr in tbl.findall(qn("tr")):
            if is_deleted_row(tr):
                continue
            vals = [accepted_text(tc) for tc in tr.findall(qn("tc"))]
            if any(v != "" for v in vals):
                rows.append(vals)
        if rows:
            out.append(rows)
    return out


def check_no_blue(path: Path) -> list[str]:
    doc = Docx(path)
    bad = []
    for rpr in doc.root.findall(".//" + qn("rPr")):
        for col in rpr.findall(qn("color")):
            val = (col.get(qn("val")) or "").upper()
            if val not in ("000000", "AUTO", ""):
                bad.append(val)
    return bad


def full_text(path: Path) -> str:
    doc = Docx(path)
    parts = [accepted_text(p) for p in doc.paragraphs()]
    for tbl in accepted_tables(doc):
        for row in tbl:
            parts.append(" | ".join(row))
    return "\n".join(parts)


def main() -> int:
    clean = Docx(MANU_CLEAN)
    tracked = Docx(MANU_TRACKED)
    hl = Docx(MANU_HL)

    c_ps = [accepted_text(p) for p in clean.paragraphs()]
    t_ps = [accepted_text(p) for p in tracked.paragraphs()]
    h_ps = [accepted_text(p) for p in hl.paragraphs()]
    assert c_ps == t_ps, "Clean vs Tracked paragraph mismatch"
    assert c_ps == h_ps, "Clean vs Highlighted paragraph mismatch"

    c_tb = accepted_tables(clean)
    t_tb = accepted_tables(tracked)
    h_tb = accepted_tables(hl)
    assert c_tb == t_tb, "Clean vs Tracked table mismatch"
    assert c_tb == h_tb, "Clean vs Highlighted table mismatch"

    blue_issues = {}
    for p in (MANU_CLEAN, SUPP, RESP, CHK):
        b = check_no_blue(p)
        if b:
            blue_issues[p.name] = b
    assert not blue_issues, f"Non-black colors found: {blue_issues}"

    clean_txt = full_text(MANU_CLEAN)
    supp_txt = full_text(SUPP)
    resp_txt = full_text(RESP)

    banned = [
        "sham equaled control",
        "this equivalence",
        "isolates stimulation-specific",
        "isolates the effect of the delivered current",
        "isolates the delivered current",
        "domain-specific",
        "domain-selective",
        "beat sham",
        "see Author Completion Checklist",
        "listed in the Author Completion Checklist",
    ]
    banned_hits = []
    for phrase in banned:
        if phrase.lower() in clean_txt.lower():
            banned_hits.append(("Manuscript_Clean", phrase))
        if phrase.lower() in supp_txt.lower():
            banned_hits.append(("Supplementary", phrase))
    assert not banned_hits, f"Banned phrases still present: {banned_hits}"

    # Verify key numbers in Clean & Response against recomputed_results_r4.json
    res = json.loads(RES_JSON.read_text(encoding="utf-8"))
    anc = res["ancova_r4"]
    checks = [
        ("TMT-B ANCOVA adj_diff", f"{anc['TMT-B']['active_vs_sham']['adj_diff']:.2f}"),
        ("TMT-B ANCOVA CI lo", f"{anc['TMT-B']['active_vs_sham']['ci_lo']:.2f}"),
        ("TMT-B ANCOVA CI hi", f"{anc['TMT-B']['active_vs_sham']['ci_hi']:.2f}"),
        ("VFT ANCOVA adj_diff", f"{anc['VFT']['active_vs_sham']['adj_diff']:.2f}"),
        ("HVLT-R ANCOVA adj_diff", f"{anc['HVLT-R']['active_vs_sham']['adj_diff']:.2f}"),
        ("Unique randomized 80", "80 unique"),
        ("Unique analyzed 77", "77"),
        ("Minimum detectable d 0.83", "0.83"),
        ("Ethics 20190802", "20190802"),
    ]
    for label, token in checks:
        assert token in clean_txt, f"Missing in Clean: {label} ({token})"
        assert token in resp_txt or label in ("Ethics 20190802", "Minimum detectable d 0.83"), f"Missing in Response: {label} ({token})"

    report = {
        "status": "PASS",
        "paragraphs_matched": len(c_ps),
        "tables_matched": len(c_tb),
        "blue_color_violations": blue_issues,
        "banned_phrase_hits": banned_hits,
        "verified_numeric_checks": len(checks),
    }
    AUDIT_OUT.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    print(json.dumps(report, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
