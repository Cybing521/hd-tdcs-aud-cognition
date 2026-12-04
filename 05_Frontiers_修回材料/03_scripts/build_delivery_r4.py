#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Assemble clean submission pack, standalone reproducibility package (v1.1.0),
and out-of-pack PDFs/internal review references in 07_delivery/.
"""

from __future__ import annotations

import hashlib
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side

ROOT = Path(__file__).resolve().parents[1]
BASELINE_UPSTREAM = Path("/Users/cyibin/Documents/first-year/docx/11.29/西瓜味/hd_tdcs_aud_cognition/04_raw_data/upstream_repo")
DELIV = ROOT / "07_delivery"
SUB_PACK = DELIV / "hd_tdcs_aud_cognition_submission_pack"
REPRO = DELIV / "reproducibility_package_v1.1.0"
PDF_DIR = DELIV / "preview_pdfs"
INT_DIR = DELIV / "internal_review"

THIN = Side(style="thin", color="000000")
MEDIUM = Side(style="medium", color="000000")
NO_SIDE = Side(style=None)


def style_workbook_three_line(path: Path) -> None:
    wb = openpyxl.load_workbook(path)
    for ws in wb.worksheets:
        max_r = ws.max_row
        max_c = ws.max_column
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = Font(name="Times New Roman", size=10, bold=(r == 1), color="000000")
                cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center", wrap_text=True)
                if r == 1:
                    cell.border = Border(top=MEDIUM, bottom=THIN, left=NO_SIDE, right=NO_SIDE)
                elif r == max_r:
                    cell.border = Border(bottom=MEDIUM, left=NO_SIDE, right=NO_SIDE)
                else:
                    cell.border = Border(left=NO_SIDE, right=NO_SIDE)
        for c in range(1, max_c + 1):
            col_letter = openpyxl.utils.get_column_letter(c)
            max_len = max((len(str(ws.cell(row=r, column=c).value or "")) for r in range(1, max_r + 1)), default=10)
            ws.column_dimensions[col_letter].width = max(12, min(42, max_len + 4))
        ws.freeze_panes = "A2"
    wb.save(path)


def copy_file(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)


def zip_dir(src: Path, out_zip: Path) -> None:
    if out_zip.exists():
        out_zip.unlink()
    with zipfile.ZipFile(out_zip, "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(src.rglob("*")):
            if p.is_file():
                z.write(p, str(p.relative_to(src)))


def sha256_file(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def build_submission_pack() -> Path:
    if SUB_PACK.exists():
        shutil.rmtree(SUB_PACK)
    # 01_manuscript (strictly ASCII, clean upload-ready files only)
    for fname in (
        "Manuscript_Revised_Clean.docx",
        "Manuscript_Revised_Tracked_Changes.docx",
        "Response_to_Reviewer4.docx",
        "Supplementary_Material.docx",
    ):
        copy_file(ROOT / "01_manuscript" / fname, SUB_PACK / "01_manuscript" / fname)

    # 02_figures
    for fname in ("Figure1_CONSORT_flowchart.png", "Figure1_CONSORT_flowchart.pdf"):
        copy_file(ROOT / "02_figures" / fname, SUB_PACK / "02_figures" / fname)

    # 03_tables
    xlsx_dst = SUB_PACK / "03_tables" / "Result_Tables.xlsx"
    copy_file(ROOT / "03_tables" / "Result_Tables.xlsx", xlsx_dst)
    style_workbook_three_line(xlsx_dst)

    # 04_scripts (strictly PII-free)
    for fname in (
        "recompute_all_r4.py",
        "consort_flow_r4.py",
        "docx_edit.py",
        "docx_helpers.py",
        "apply_round4_reviewer4.py",
        "update_supplementary_r4.py",
        "build_response_r4.py",
        "verify_revisions_r4.py",
    ):
        copy_file(ROOT / "04_scripts" / fname, SUB_PACK / "04_scripts" / fname)

    zip_path = DELIV / "hd_tdcs_aud_cognition_submission_pack.zip"
    zip_dir(SUB_PACK, zip_path)
    return zip_path


def build_repro_package() -> Path:
    if REPRO.exists():
        shutil.rmtree(REPRO)

    rename = {
        "比较_deid.xlsx": "comparison_deid.xlsx",
        "真刺激组_deid.xlsx": "active_arm_deid.xlsx",
        "真刺激组比较_deid.xlsx": "active_arm_comparison_deid.xlsx",
        "伪刺激组_deid.xlsx": "sham_arm_deid.xlsx",
        "伪刺激组比较_deid.xlsx": "sham_arm_comparison_deid.xlsx",
        "酒依赖组_deid.xlsx": "control_arm_deid.xlsx",
        "酒依赖比较_deid.xlsx": "control_arm_comparison_deid.xlsx",
        "ambiguous_participants.json": "ambiguous_participants.json",
        "DEID_REPORT.json": "DEID_REPORT.json",
    }
    src_deid = BASELINE_UPSTREAM / "data" / "deid"
    for src_name, dst_name in rename.items():
        copy_file(src_deid / src_name, REPRO / "data" / "deid" / dst_name)

    copy_file(ROOT / "05_results" / "baseline_recomputed.json", REPRO / "upstream" / "baseline_recomputed.json")
    for jname in ("data_cleaning_log.json", "consort_flow.json"):
        copy_file(BASELINE_UPSTREAM / "04_data" / "processed" / jname, REPRO / "upstream" / jname)

    for sname in ("recompute_all_r4.py", "consort_flow_r4.py", "docx_edit.py", "docx_helpers.py", "verify_revisions_r4.py"):
        copy_file(ROOT / "04_scripts" / sname, REPRO / "scripts" / sname)

    copy_file(ROOT / "05_results" / "recomputed_results_r4.json", REPRO / "results" / "recomputed_results_r4.json")
    copy_file(SUB_PACK / "03_tables" / "Result_Tables.xlsx", REPRO / "results" / "Result_Tables.xlsx")
    copy_file(ROOT / "05_results" / "r4_audit_report.json", REPRO / "results" / "r4_audit_report.json")

    for fname in ("Figure1_CONSORT_flowchart.png", "Figure1_CONSORT_flowchart.pdf"):
        copy_file(ROOT / "02_figures" / fname, REPRO / "figures" / fname)

    readme = (
        "# Reproducibility Package (v1.1.0) — HD-tDCS for Cognition in Alcohol Dependence\n\n"
        "Manuscript: *Effects of High-Definition Transcranial Direct Current Stimulation on Cognitive Function "
        "in Male Inpatients with Alcohol Dependence: A Randomized Sham-Controlled Trial*\n\n"
        "Journal: *Frontiers in Psychology* — Manuscript ID 1308143 (Reviewer 4 Revision)\n"
        "Repository: <https://github.com/Cybing521/hd-tdcs-aud-cognition>\n"
        "Release Tag: `v1.1.0`\n\n"
        "## Quick Verification\n\n"
        "```bash\n"
        "python3 -m venv .venv && . .venv/bin/activate\n"
        "pip install numpy pandas scipy statsmodels openpyxl matplotlib pillow lxml python-docx\n"
        "python3 scripts/recompute_all_r4.py\n"
        "```\n\n"
        "Running `scripts/recompute_all_r4.py` reads `data/deid/comparison_deid.xlsx` (n=77, one record per "
        "week-4 completer), verifies exact parity against `upstream/baseline_recomputed.json`, and writes "
        "`results/recomputed_results_r4.json` and `results/Result_Tables.xlsx`.\n\n"
        "## Contents\n\n"
        "- `data/deid/` — De-identified individual-level dataset (`comparison_deid.xlsx`, 77 × 24), arm tables, "
        "`ambiguous_participants.json`, and `DEID_REPORT.json`\n"
        "- `scripts/` — `recompute_all_r4.py`, `consort_flow_r4.py`, `verify_revisions_r4.py`, and DOCX utilities\n"
        "- `upstream/` — Baseline recomputed reference (`baseline_recomputed.json`), `data_cleaning_log.json`, `consort_flow.json`\n"
        "- `results/` — `recomputed_results_r4.json`, `Result_Tables.xlsx`, `r4_audit_report.json`\n"
        "- `figures/` — Person-level CONSORT `Figure1_CONSORT_flowchart.png` (600 dpi) and `.pdf`\n"
        "- `SHA256SUMS.txt` — SHA-256 checksums for every file in this archive\n\n"
        "## De-identification Statement\n\n"
        "Participant names were removed at source and replaced with hashed `study_id` pseudonyms; the name-to-code "
        "mapping remains local to the originating hospital and is not distributed.\n"
    )
    (REPRO / "README.md").write_text(readme, encoding="utf-8")

    # Write SHA256SUMS.txt
    sums = []
    for p in sorted(REPRO.rglob("*")):
        if p.is_file() and p.name != "SHA256SUMS.txt":
            sums.append(f"{sha256_file(p)}  {p.relative_to(REPRO)}")
    (REPRO / "SHA256SUMS.txt").write_text("\n".join(sums) + "\n", encoding="utf-8")

    zip_path = DELIV / "reproducibility_package_v1.1.0.zip"
    zip_dir(REPRO, zip_path)
    return zip_path


def self_test_repro_zip(zip_path: Path) -> None:
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        with zipfile.ZipFile(zip_path) as z:
            z.extractall(tmp_dir)
        res = subprocess.run(
            ["python3", "scripts/recompute_all_r4.py"],
            cwd=tmp_dir,
            capture_output=True,
            text=True,
            check=True,
        )
        print("Repro zip self-test output:", res.stdout.strip())


def build_pdfs_and_internal() -> None:
    if PDF_DIR.exists():
        shutil.rmtree(PDF_DIR)
    if INT_DIR.exists():
        shutil.rmtree(INT_DIR)
    PDF_DIR.mkdir(parents=True, exist_ok=True)
    INT_DIR.mkdir(parents=True, exist_ok=True)

    copy_file(ROOT / "01_manuscript" / "Manuscript_Revised_Highlighted_Internal.docx", INT_DIR / "Manuscript_Revised_Highlighted_Internal.docx")
    copy_file(ROOT / "01_manuscript" / "待作者核对清单_R4.docx", INT_DIR / "待作者核对清单_R4.docx")

    to_convert = [
        ROOT / "01_manuscript" / "Manuscript_Revised_Clean.docx",
        ROOT / "01_manuscript" / "Manuscript_Revised_Tracked_Changes.docx",
        ROOT / "01_manuscript" / "Response_to_Reviewer4.docx",
        ROOT / "01_manuscript" / "Supplementary_Material.docx",
        ROOT / "01_manuscript" / "待作者核对清单_R4.docx",
    ]
    subprocess.run(
        ["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(PDF_DIR)] + [str(p) for p in to_convert],
        check=True,
    )


def main() -> None:
    DELIV.mkdir(parents=True, exist_ok=True)
    # Refresh local styled Result_Tables.xlsx too
    style_workbook_three_line(ROOT / "03_tables" / "Result_Tables.xlsx")

    sub_zip = build_submission_pack()
    repro_zip = build_repro_package()
    self_test_repro_zip(repro_zip)
    build_pdfs_and_internal()

    print("Submission pack zip:", sub_zip, sha256_file(sub_zip))
    print("Repro package zip :", repro_zip, sha256_file(repro_zip))


if __name__ == "__main__":
    main()
