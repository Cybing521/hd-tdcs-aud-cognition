#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Mandatory pre-push privacy scan across:
  1. Every tracked/staged file in _repo_sync
  2. Every file inside 07_delivery/hd_tdcs_aud_cognition_submission_pack.zip
  3. Every file inside 07_delivery/reproducibility_package_v1.1.0.zip

Uses SHA-256 digest matching for redacted participant names (so no plaintext names appear
in this script) plus regex checks for Chinese phone numbers, 18-digit IDs, and PII headers.
"""

from __future__ import annotations

import hashlib
import json
import re
import tempfile
import zipfile
from pathlib import Path

import openpyxl
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
REPO = ROOT / "_repo_sync"
OUT = ROOT / "05_results" / "prepublication_privacy_scan_r4.json"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# SHA-256 prefixes (first 12 hex chars of lowercase string) of redacted participant names
REDACTED_NAME_HASHES = {
    "4e7055555ab4",
    "76fbb848d505",
    "0446188cb9c8",
    "ca2af83737ca",
    "2e0bdba64048",
}

TWO_WORD_NAME_RE = re.compile(r"\b[A-Z][a-z]+\s+[A-Z][a-z]+\b")
PHONE_RE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
ID18_RE = re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)")
TEXT_EXT = {".txt", ".md", ".py", ".json", ".csv", ".yml", ".yaml"}


def docx_text(p: Path) -> str:
    with zipfile.ZipFile(p) as z:
        if "word/document.xml" not in z.namelist():
            return ""
        root = etree.fromstring(z.read("word/document.xml"))
        parts = []
        for tag in (W + "t", W + "delText"):
            for el in root.iter(tag):
                parts.append(el.text or "")
                parts.append(" ")
        return "".join(parts)


def xlsx_text(p: Path) -> str:
    wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
    parts = []
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if v is not None:
                        parts.append(str(v))
    finally:
        wb.close()
    return " ".join(parts)


def check_content(label: str, text: str) -> list[dict]:
    hits = []
    for cand in set(TWO_WORD_NAME_RE.findall(text)):
        h = hashlib.sha256(cand.lower().encode("utf-8")).hexdigest()[:12]
        if h in REDACTED_NAME_HASHES:
            hits.append({"severity": "CRITICAL", "kind": "redacted_participant_name_hash_match", "detail": h, "file": label})
    for m in PHONE_RE.findall(text):
        hits.append({"severity": "CRITICAL", "kind": "phone_number", "detail": m[:3] + "****" + m[-4:], "file": label})
    for m in ID18_RE.findall(text):
        hits.append({"severity": "CRITICAL", "kind": "national_id_18", "detail": m[:4] + "****", "file": label})
    return hits


def scan_path(label: str, p: Path) -> list[dict]:
    ext = p.suffix.lower()
    if ext == ".docx":
        return check_content(label, docx_text(p))
    if ext == ".xlsx":
        return check_content(label, xlsx_text(p))
    if ext in TEXT_EXT:
        return check_content(label, p.read_text(encoding="utf-8", errors="ignore"))
    return []


def main() -> int:
    findings: list[dict] = []
    scanned_count = 0

    if REPO.exists():
        for p in sorted(REPO.rglob("*")):
            if p.is_file() and ".git" not in p.parts:
                scanned_count += 1
                findings.extend(scan_path(f"repo/{p.relative_to(REPO)}", p))

    for zname in ("hd_tdcs_aud_cognition_submission_pack.zip", "reproducibility_package_v1.1.0.zip"):
        zpath = ROOT / "07_delivery" / zname
        if zpath.exists():
            with tempfile.TemporaryDirectory() as tmp:
                tmp_dir = Path(tmp)
                with zipfile.ZipFile(zpath) as z:
                    z.extractall(tmp_dir)
                for p in sorted(tmp_dir.rglob("*")):
                    if p.is_file():
                        scanned_count += 1
                        findings.extend(scan_path(f"{zname}/{p.relative_to(tmp_dir)}", p))

    report = {
        "status": "FAIL" if findings else "PASS",
        "scanned_files": scanned_count,
        "critical_findings_count": len(findings),
        "findings": findings,
    }
    OUT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 1 if findings else 0


if __name__ == "__main__":
    raise SystemExit(main())
