#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Clean DOCX revision helpers (accepted-text extraction, unique anchor lookup, highlight rebuild)."""

from __future__ import annotations

from pathlib import Path
from lxml import etree

from docx_edit import Docx, qn


def all_paragraphs(doc: Docx) -> list:
    return [p for p in doc.root.iter(qn("p"))]


def accepted_text(p) -> str:
    """Return text obtained after accepting all tracked changes / ignoring struck-through runs."""
    parts = []
    for r in p.iter(qn("r")):
        if any(a.tag == qn("del") for a in r.iterancestors()):
            continue
        rpr = r.find(qn("rPr"))
        if rpr is not None and rpr.find(qn("strike")) is not None:
            continue
        for t in r.findall(qn("t")):
            parts.append(t.text or "")
    return "".join(parts)


def find_unique(doc: Docx, needle: str):
    hits = [p for p in all_paragraphs(doc) if needle in accepted_text(p)]
    if len(hits) != 1:
        raise KeyError(f"Expected 1 match for anchor, got {len(hits)}: {needle[:60]!r}")
    return hits[0]


def rebuild_highlight_from_tracked(tracked_path: Path, out_path: Path) -> None:
    """Convert Tracked Changes DOCX to internal Highlighted DOCX (w:ins->yellow highlight, w:del->strike)."""
    doc = Docx(tracked_path)
    for d in list(doc.root.iter(qn("del"))):
        parent = d.getparent()
        idx = list(parent).index(d)
        for r in list(d):
            parent.insert(idx, r)
            idx += 1
            t = r.find(qn("delText"))
            if t is not None:
                t.tag = qn("t")
            rpr = r.find(qn("rPr"))
            if rpr is None:
                rpr = etree.Element(qn("rPr"))
                r.insert(0, rpr)
            etree.SubElement(rpr, qn("strike"))
        parent.remove(d)
    for ins in list(doc.root.iter(qn("ins"))):
        parent = ins.getparent()
        if parent.tag == qn("rPr"):
            parent.remove(ins)
            continue
        idx = list(parent).index(ins)
        for r in list(ins):
            parent.insert(idx, r)
            idx += 1
            rpr = r.find(qn("rPr"))
            if rpr is None:
                rpr = etree.Element(qn("rPr"))
                r.insert(0, rpr)
            etree.SubElement(rpr, qn("highlight")).set(qn("val"), "yellow")
        parent.remove(ins)
    doc.save(out_path)
