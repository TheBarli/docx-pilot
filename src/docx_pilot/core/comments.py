"""Shared OOXML comment extraction helper (headless backend)."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List
import zipfile

from lxml import etree

from docx_pilot.core.constants import W_NS


def extract_comments_from_docx(path: Path) -> List[Dict[str, Any]]:
    """Read ``word/comments.xml`` and match comment IDs to anchor text snippets in ``document.xml``."""
    with zipfile.ZipFile(path, "r") as zf:
        if "word/comments.xml" not in zf.namelist():
            return []
        comments_xml = etree.fromstring(zf.read("word/comments.xml"))
        doc_xml = etree.fromstring(zf.read("word/document.xml"))

    snippets: Dict[str, str] = {}
    body = doc_xml.find("w:body", namespaces={"w": W_NS})
    if body is not None:
        active_ids: List[str] = []
        buffers: Dict[str, List[str]] = {}
        w_start = f"{{{W_NS}}}commentRangeStart"
        w_end = f"{{{W_NS}}}commentRangeEnd"
        w_ref = f"{{{W_NS}}}commentReference"
        w_t = f"{{{W_NS}}}t"
        w_id = f"{{{W_NS}}}id"
        for el in body.iter():
            tag = el.tag
            if tag == w_start:
                cid = el.attrib.get(w_id)
                if cid is not None:
                    active_ids.append(cid)
                    buffers.setdefault(cid, [])
            elif tag == w_end:
                cid = el.attrib.get(w_id)
                if cid in active_ids:
                    active_ids.remove(cid)
                if cid is not None and cid in buffers:
                    snippets[cid] = "".join(buffers[cid]).strip()
            elif tag == w_t and el.text and active_ids:
                for cid in active_ids:
                    buffers[cid].append(el.text)
            elif tag == w_ref:
                cid = el.attrib.get(w_id)
                if cid is not None and cid not in snippets:
                    parent = el.getparent()
                    while parent is not None and parent.tag != f"{{{W_NS}}}p":
                        parent = parent.getparent()
                    if parent is not None:
                        snippets[cid] = "".join(
                            t.text for t in parent.findall(".//w:t", namespaces={"w": W_NS}) if t.text
                        ).strip()[:120]

    results: List[Dict[str, Any]] = []
    for c in comments_xml.findall("w:comment", namespaces={"w": W_NS}):
        cid = str(c.attrib.get(f"{{{W_NS}}}id", ""))
        text = "".join(
            t.text for t in c.findall(".//w:t", namespaces={"w": W_NS}) if t.text
        ).strip()
        results.append({
            "id": cid,
            "author": str(c.attrib.get(f"{{{W_NS}}}author", "")),
            "date": str(c.attrib.get(f"{{{W_NS}}}date", "")),
            "text": text,
            "target_snippet": snippets.get(cid, "")[:120],
        })
    return results
