#!/usr/bin/env python3
"""Apply genuine OOXML Track Changes (<w:ins>/<w:del>) and Comments to a .docx.

Key engineering guarantees:
  - Uses lxml exclusively so Word namespace prefixes stay intact (no ns0: bugs).
  - Handles text split across multiple <w:r> runs (common in Chinese Word/WPS docs).
  - Works on BOTH body paragraphs and table cells.
  - Allocates globally unique integer w:id across w:ins, w:del, and w:comment.
  - Enforces SOP rule: every `delete` operation MUST carry a comment explaining why.
  - Enables <w:trackRevisions/> in word/settings.xml and registers word/comments.xml
    cleanly in [Content_Types].xml and word/_rels/document.xml.rels.
  - Sanitizes docProps/core.xml creator/lastModifiedBy to avoid AI traces.
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
DC_NS = "http://purl.org/dc/elements/1.1/"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"

W = f"{{{W_NS}}}"
XML = f"{{{XML_NS}}}"
COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"

AI_AUTHOR_TOKENS = {"ai", "chatgpt", "gpt", "claude", "gemini", "llm", "bot", "antigravity", "copilot"}


def sanitize_author(author: str) -> str:
    cleaned = (author or "").strip() or "合同审查律师"
    low = cleaned.lower()
    if any(tok in low for tok in AI_AUTHOR_TOKENS):
        return "合同审查律师"
    return cleaned


def format_comment(comment_obj: Any) -> str:
    if comment_obj is None:
        return ""
    if isinstance(comment_obj, str):
        return comment_obj.strip()
    if isinstance(comment_obj, dict):
        parts: list[str] = []
        level = comment_obj.get("level", "").strip()
        if level:
            parts.append(f"【{level}】")
        reason = comment_obj.get("reason", "").strip()
        risk = comment_obj.get("risk", "").strip()
        suggestion = comment_obj.get("suggestion", "").strip()
        body_parts: list[str] = []
        if reason:
            body_parts.append(f"【修改理由】{reason}")
        if risk:
            body_parts.append(f"【潜在风险】{risk}")
        if suggestion:
            body_parts.append(f"【实务建议】{suggestion}")
        if parts and body_parts:
            return "".join(parts) + "\n" + "\n".join(body_parts)
        return "\n".join(parts + body_parts)
    return str(comment_obj).strip()


def make_run(text: str, rpr: etree._Element | None = None, is_del: bool = False) -> etree._Element:
    r = etree.Element(f"{W}r")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t_tag = f"{W}delText" if is_del else f"{W}t"
    t = etree.SubElement(r, t_tag)
    if text and (text[0].isspace() or text[-1].isspace() or "  " in text):
        t.set(f"{XML}space", "preserve")
    t.text = text
    return r


def make_comment_ref_run(comment_id: int) -> etree._Element:
    r = etree.Element(f"{W}r")
    rpr = etree.SubElement(r, f"{W}rPr")
    rstyle = etree.SubElement(rpr, f"{W}rStyle")
    rstyle.set(f"{W}val", "CommentReference")
    cref = etree.SubElement(r, f"{W}commentReference")
    cref.set(f"{W}id", str(comment_id))
    return r


def build_paragraph_block_map(body: etree._Element) -> dict[str, etree._Element]:
    mapping: dict[str, etree._Element] = {}
    p_idx = 0
    t_idx = 0
    for child in body:
        if child.tag == f"{W}p":
            p_idx += 1
            mapping[f"P{p_idx:03d}"] = child
        elif child.tag == f"{W}tbl":
            t_idx += 1
            for r_idx, tr in enumerate(child.findall(f"{W}tr"), start=1):
                for c_idx, tc in enumerate(tr.findall(f"{W}tc"), start=1):
                    for cp_idx, cp in enumerate(tc.findall(f"{W}p"), start=1):
                        mapping[f"T{t_idx:02d}_R{r_idx:02d}_C{c_idx:02d}_P{cp_idx:03d}"] = cp
    return mapping


def get_editable_runs_text(p_elem: etree._Element) -> tuple[list[tuple[int, int, etree._Element, str]], str]:
    """Map direct child <w:r> text runs (and <w:ins>/<w:r> runs) into character spans.

    Strips <w:proofErr> so spell-check tags never split matching spans.
    """
    for pe in p_elem.findall(f"{W}proofErr"):
        p_elem.remove(pe)

    segments: list[tuple[int, int, etree._Element, str]] = []
    chunks: list[str] = []
    pos = 0

    for child in list(p_elem):
        if child.tag == f"{W}r":
            # Only consider simple single-<w:t> or text-bearing runs without drawing/commentRef
            t_elems = child.findall(f"{W}t")
            has_special = any(
                sub.tag in {f"{W}drawing", f"{W}pict", f"{W}commentReference", f"{W}fldChar", f"{W}instrText"}
                for sub in child
            )
            if t_elems and not has_special:
                txt = "".join(t.text or "" for t in t_elems)
                if txt:
                    segments.append((pos, pos + len(txt), child, txt))
                    chunks.append(txt)
                    pos += len(txt)
        elif child.tag == f"{W}hyperlink":
            for sub_r in child.findall(f"{W}r"):
                t_elems = sub_r.findall(f"{W}t")
                if t_elems:
                    txt = "".join(t.text or "" for t in t_elems)
                    if txt:
                        segments.append((pos, pos + len(txt), sub_r, txt))
                        chunks.append(txt)
                        pos += len(txt)
    return segments, "".join(chunks)


def find_nth_occurrence(haystack: str, needle: str, occurrence: int) -> int:
    start = 0
    for _ in range(occurrence):
        idx = haystack.find(needle, start)
        if idx == -1:
            return -1
        start = idx + 1
    return start - 1


def find_max_existing_id(xml_roots: list[etree._Element]) -> int:
    max_id = 0
    for root in xml_roots:
        for el in root.iter():
            val = el.get(f"{W}id")
            if val is not None:
                try:
                    num = int(val)
                    if num > max_id:
                        max_id = num
                except ValueError:
                    pass
    return max_id


def replace_span_in_paragraph(
    p_elem: etree._Element,
    start: int,
    end: int,
    replacement_elems: list[etree._Element],
    segments: list[tuple[int, int, etree._Element, str]],
) -> etree._Element | None:
    """Replace character span [start, end) across one or more <w:r> runs.

    Returns the matched run's <w:rPr> (if any) used to style new runs.
    """
    overlapping = [seg for seg in segments if seg[1] > start and seg[0] < end]
    if not overlapping:
        return None

    first_s, first_e, first_run, first_txt = overlapping[0]
    last_s, last_e, last_run, last_txt = overlapping[-1]

    sample_rpr = first_run.find(f"{W}rPr")
    parent = first_run.getparent()
    if parent is None:
        return None

    # Only direct children of p_elem can be cleanly split across arbitrary runs
    if any(seg[2].getparent() is not p_elem for seg in overlapping):
        raise RuntimeError("暂不支持跨超链接节点拆分修订，请缩小匹配子串范围")

    prefix_txt = first_txt[: max(0, start - first_s)]
    suffix_txt = last_txt[max(0, end - last_s) :]

    insert_pos = list(p_elem).index(first_run)

    # Remove overlapping runs
    for _, _, r_elem, _ in overlapping:
        p_elem.remove(r_elem)

    new_nodes: list[etree._Element] = []
    if prefix_txt:
        new_nodes.append(make_run(prefix_txt, sample_rpr, is_del=False))
    new_nodes.extend(replacement_elems)
    if suffix_txt:
        last_rpr = last_run.find(f"{W}rPr")
        new_nodes.append(make_run(suffix_txt, last_rpr, is_del=False))

    for offset, node in enumerate(new_nodes):
        p_elem.insert(insert_pos + offset, node)

    return sample_rpr


def get_span_text(
    segments: list[tuple[int, int, etree._Element, str]], start: int, end: int
) -> str:
    return "".join(
        txt[max(0, start - s) : min(len(txt), end - s)]
        for s, e, _, txt in segments
        if e > start and s < end
    )


def get_span_rpr(
    segments: list[tuple[int, int, etree._Element, str]], start: int, end: int
) -> etree._Element | None:
    for s, e, r_elem, _ in segments:
        if e > start and s < end:
            return r_elem.find(f"{W}rPr")
    return None


class IdAllocator:
    def __init__(self, start_after: int = 0) -> None:
        self._next = start_after + 1

    def next_id(self) -> int:
        val = self._next
        self._next += 1
        return val


def create_comment_element(comment_id: int, text: str, author: str, date_iso: str) -> etree._Element:
    c = etree.Element(f"{W}comment")
    c.set(f"{W}id", str(comment_id))
    c.set(f"{W}author", author)
    c.set(f"{W}date", date_iso)
    initials = author[:2] if author else "律师"
    c.set(f"{W}initials", initials)
    for line in text.splitlines() or [""]:
        p = etree.SubElement(c, f"{W}p")
        ppr = etree.SubElement(p, f"{W}pPr")
        pstyle = etree.SubElement(ppr, f"{W}pStyle")
        pstyle.set(f"{W}val", "CommentText")
        r = etree.SubElement(p, f"{W}r")
        rpr = etree.SubElement(r, f"{W}rPr")
        sz = etree.SubElement(rpr, f"{W}sz")
        sz.set(f"{W}val", "18")
        szcs = etree.SubElement(rpr, f"{W}szCs")
        szcs.set(f"{W}val", "18")
        t = etree.SubElement(r, f"{W}t")
        if line and (line[0].isspace() or line[-1].isspace()):
            t.set(f"{XML}space", "preserve")
        t.text = line
    return c


def ensure_comments_part(files: dict[str, bytes]) -> etree._Element:
    if "word/comments.xml" in files:
        return etree.fromstring(files["word/comments.xml"])
    nsmap = {"w": W_NS, "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    return etree.Element(f"{W}comments", nsmap=nsmap)


def ensure_content_types_for_comments(files: dict[str, bytes]) -> None:
    ct_root = etree.fromstring(files["[Content_Types].xml"])
    exists = any(
        el.get("PartName") == "/word/comments.xml"
        for el in ct_root.findall(f"{{{CT_NS}}}Override")
    )
    if not exists:
        ov = etree.SubElement(ct_root, f"{{{CT_NS}}}Override")
        ov.set("PartName", "/word/comments.xml")
        ov.set("ContentType", COMMENTS_CONTENT_TYPE)
        files["[Content_Types].xml"] = etree.tostring(
            ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes"
        )


def ensure_rels_for_comments(files: dict[str, bytes]) -> None:
    rels_path = "word/_rels/document.xml.rels"
    rels_root = etree.fromstring(files[rels_path])
    exists = any(
        el.get("Type") == COMMENTS_REL_TYPE or el.get("Target") in ("comments.xml", "/word/comments.xml")
        for el in rels_root.findall(f"{{{REL_NS}}}Relationship")
    )
    if not exists:
        existing_nums = []
        for el in rels_root.findall(f"{{{REL_NS}}}Relationship"):
            m = re.match(r"rId(\d+)$", el.get("Id", ""))
            if m:
                existing_nums.append(int(m.group(1)))
        next_rid = f"rId{(max(existing_nums) + 1) if existing_nums else 1}"
        rel = etree.SubElement(rels_root, f"{{{REL_NS}}}Relationship")
        rel.set("Id", next_rid)
        rel.set("Type", COMMENTS_REL_TYPE)
        rel.set("Target", "comments.xml")
        files[rels_path] = etree.tostring(
            rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes"
        )


def ensure_track_revisions_setting(files: dict[str, bytes]) -> None:
    settings_path = "word/settings.xml"
    if settings_path not in files:
        return
    root = etree.fromstring(files[settings_path])
    if root.find(f"{W}trackRevisions") is None:
        tr = etree.Element(f"{W}trackRevisions")
        root.insert(0, tr)
        files[settings_path] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone="yes"
        )


def sanitize_core_props(files: dict[str, bytes], author: str, date_iso: str) -> None:
    core_path = "docProps/core.xml"
    if core_path not in files:
        return
    root = etree.fromstring(files[core_path])
    creator = root.find(f"{{{DC_NS}}}creator")
    if creator is not None:
        creator.text = author
    last_mod = root.find(f"{{{CP_NS}}}lastModifiedBy")
    if last_mod is not None:
        last_mod.text = author
    desc = root.find(f"{{{DC_NS}}}description")
    if desc is not None and desc.text:
        low = desc.text.lower()
        if any(tok in low for tok in AI_AUTHOR_TOKENS):
            desc.text = ""
    modified = root.find("{http://purl.org/dc/terms/}modified")
    if modified is not None:
        modified.text = date_iso
    files[core_path] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone="yes"
    )


def find_target_paragraph(
    block_map: dict[str, etree._Element],
    block_id: str | None,
    needle: str,
    occurrence: int,
) -> tuple[str | None, etree._Element | None, list[tuple[int, int, etree._Element, str]], int]:
    if block_id:
        p = block_map.get(block_id)
        if p is None:
            return block_id, None, [], -1
        segs, full_txt = get_editable_runs_text(p)
        idx = find_nth_occurrence(full_txt, needle, occurrence)
        return block_id, p, segs, idx

    seen = 0
    for bid, p in block_map.items():
        segs, full_txt = get_editable_runs_text(p)
        start = 0
        while True:
            idx = full_txt.find(needle, start)
            if idx == -1:
                break
            seen += 1
            if seen == occurrence:
                return bid, p, segs, idx
            start = idx + 1
    return None, None, [], -1


def apply_edits(
    input_docx: Path,
    spec: dict[str, Any],
    output_docx: Path,
    author: str,
    date_iso: str,
) -> dict[str, Any]:
    author = sanitize_author(author)
    with zipfile.ZipFile(input_docx, "r") as zf:
        files: dict[str, bytes] = {info.filename: zf.read(info.filename) for info in zf.infolist()}

    doc_root = etree.fromstring(files["word/document.xml"])
    body = doc_root.find(f"{W}body")
    if body is None:
        raise ValueError("word/document.xml 缺少 <w:body>")

    comments_root = ensure_comments_part(files)
    allocator = IdAllocator(find_max_existing_id([doc_root, comments_root]))
    block_map = build_paragraph_block_map(body)

    edits: list[dict[str, Any]] = spec.get("edits", [])
    applied: list[dict[str, Any]] = []
    failed: list[dict[str, Any]] = []
    comments_added = 0

    def add_comment_if_present(comment_raw: Any) -> int | None:
        nonlocal comments_added
        txt = format_comment(comment_raw)
        if not txt:
            return None
        cid = allocator.next_id()
        comments_root.append(create_comment_element(cid, txt, author, date_iso))
        comments_added += 1
        return cid

    for i, edit in enumerate(edits, start=1):
        op = edit.get("op", "")
        block_id = edit.get("block_id")
        occurrence = int(edit.get("occurrence", 1))
        comment_raw = edit.get("comment")

        try:
            if op == "replace":
                needle = edit["match_text"]
                replacement = edit["replacement_text"]
                bid, p_elem, segs, idx = find_target_paragraph(block_map, block_id, needle, occurrence)
                if p_elem is None or idx == -1:
                    failed.append({"index": i, "op": op, "block_id": block_id, "reason": f"未匹配原文: {needle[:40]}"})
                    continue
                sample_rpr = get_span_rpr(segs, idx, idx + len(needle))
                nodes: list[etree._Element] = []
                cid = add_comment_if_present(comment_raw)
                if cid is not None:
                    crs = etree.Element(f"{W}commentRangeStart")
                    crs.set(f"{W}id", str(cid))
                    nodes.append(crs)

                del_el = etree.Element(f"{W}del")
                del_el.set(f"{W}id", str(allocator.next_id()))
                del_el.set(f"{W}author", author)
                del_el.set(f"{W}date", date_iso)
                del_el.append(make_run(needle, sample_rpr, is_del=True))
                nodes.append(del_el)

                if replacement != "":
                    ins_el = etree.Element(f"{W}ins")
                    ins_el.set(f"{W}id", str(allocator.next_id()))
                    ins_el.set(f"{W}author", author)
                    ins_el.set(f"{W}date", date_iso)
                    ins_el.append(make_run(replacement, sample_rpr, is_del=False))
                    nodes.append(ins_el)

                if cid is not None:
                    cre = etree.Element(f"{W}commentRangeEnd")
                    cre.set(f"{W}id", str(cid))
                    nodes.append(cre)
                    nodes.append(make_comment_ref_run(cid))

                replace_span_in_paragraph(p_elem, idx, idx + len(needle), nodes, segs)
                applied.append({"index": i, "op": op, "block_id": bid, "comment_id": cid})

            elif op == "delete":
                needle = edit["match_text"]
                if not format_comment(comment_raw):
                    failed.append({
                        "index": i,
                        "op": op,
                        "block_id": block_id,
                        "reason": "SOP 禁止无理由删除原文：delete 操作必须提供 comment（说明理由、风险、建议）",
                    })
                    continue
                bid, p_elem, segs, idx = find_target_paragraph(block_map, block_id, needle, occurrence)
                if p_elem is None or idx == -1:
                    failed.append({"index": i, "op": op, "block_id": block_id, "reason": f"未匹配原文: {needle[:40]}"})
                    continue
                sample_rpr = get_span_rpr(segs, idx, idx + len(needle))
                cid = add_comment_if_present(comment_raw)
                assert cid is not None
                crs = etree.Element(f"{W}commentRangeStart")
                crs.set(f"{W}id", str(cid))
                del_el = etree.Element(f"{W}del")
                del_el.set(f"{W}id", str(allocator.next_id()))
                del_el.set(f"{W}author", author)
                del_el.set(f"{W}date", date_iso)
                del_el.append(make_run(needle, sample_rpr, is_del=True))
                cre = etree.Element(f"{W}commentRangeEnd")
                cre.set(f"{W}id", str(cid))
                replace_span_in_paragraph(
                    p_elem, idx, idx + len(needle), [crs, del_el, cre, make_comment_ref_run(cid)], segs
                )
                applied.append({"index": i, "op": op, "block_id": bid, "comment_id": cid})

            elif op == "insert_after":
                anchor = edit["anchor_text"]
                insert_txt = edit["insert_text"]
                bid, p_elem, segs, idx = find_target_paragraph(block_map, block_id, anchor, occurrence)
                if p_elem is None or idx == -1:
                    failed.append({"index": i, "op": op, "block_id": block_id, "reason": f"未匹配锚点: {anchor[:40]}"})
                    continue
                sample_rpr = get_span_rpr(segs, idx, idx + len(anchor))
                nodes = [make_run(anchor, sample_rpr, is_del=False)]
                cid = add_comment_if_present(comment_raw)
                if cid is not None:
                    crs = etree.Element(f"{W}commentRangeStart")
                    crs.set(f"{W}id", str(cid))
                    nodes.append(crs)
                ins_el = etree.Element(f"{W}ins")
                ins_el.set(f"{W}id", str(allocator.next_id()))
                ins_el.set(f"{W}author", author)
                ins_el.set(f"{W}date", date_iso)
                ins_el.append(make_run(insert_txt, sample_rpr, is_del=False))
                nodes.append(ins_el)
                if cid is not None:
                    cre = etree.Element(f"{W}commentRangeEnd")
                    cre.set(f"{W}id", str(cid))
                    nodes.append(cre)
                    nodes.append(make_comment_ref_run(cid))
                replace_span_in_paragraph(p_elem, idx, idx + len(anchor), nodes, segs)
                applied.append({"index": i, "op": op, "block_id": bid, "comment_id": cid})

            elif op == "comment_only":
                needle = edit["match_text"]
                cid = add_comment_if_present(comment_raw)
                if cid is None:
                    failed.append({"index": i, "op": op, "block_id": block_id, "reason": "comment_only 缺少批注内容"})
                    continue
                bid, p_elem, segs, idx = find_target_paragraph(block_map, block_id, needle, occurrence)
                if p_elem is None or idx == -1:
                    failed.append({"index": i, "op": op, "block_id": block_id, "reason": f"未匹配原文: {needle[:40]}"})
                    continue
                sample_rpr = get_span_rpr(segs, idx, idx + len(needle))
                crs = etree.Element(f"{W}commentRangeStart")
                crs.set(f"{W}id", str(cid))
                cre = etree.Element(f"{W}commentRangeEnd")
                cre.set(f"{W}id", str(cid))
                nodes = [crs, make_run(needle, sample_rpr, is_del=False), cre, make_comment_ref_run(cid)]
                replace_span_in_paragraph(p_elem, idx, idx + len(needle), nodes, segs)
                applied.append({"index": i, "op": op, "block_id": bid, "comment_id": cid})

            elif op == "insert_paragraph_after":
                anchor = edit["anchor_text"]
                new_text = edit["paragraph_text"]
                bid, p_elem, segs, idx = find_target_paragraph(block_map, block_id, anchor, occurrence)
                if p_elem is None or idx == -1:
                    failed.append({"index": i, "op": op, "block_id": block_id, "reason": f"未匹配锚点段落: {anchor[:40]}"})
                    continue
                parent = p_elem.getparent()
                if parent is None:
                    failed.append({"index": i, "op": op, "block_id": block_id, "reason": "锚点段落无父节点"})
                    continue
                sample_rpr = get_span_rpr(segs, idx, idx + len(anchor))
                if sample_rpr is None:
                    first_r = p_elem.find(f"{W}r")
                    sample_rpr = first_r.find(f"{W}rPr") if first_r is not None else None

                new_p = etree.Element(f"{W}p")
                src_ppr = p_elem.find(f"{W}pPr")
                new_ppr = copy.deepcopy(src_ppr) if src_ppr is not None else etree.Element(f"{W}pPr")
                # Mark paragraph mark itself as inserted
                new_ppr_rpr = new_ppr.find(f"{W}rPr")
                if new_ppr_rpr is None:
                    new_ppr_rpr = etree.SubElement(new_ppr, f"{W}rPr")
                p_ins = etree.SubElement(new_ppr_rpr, f"{W}ins")
                p_ins.set(f"{W}id", str(allocator.next_id()))
                p_ins.set(f"{W}author", author)
                p_ins.set(f"{W}date", date_iso)
                new_p.append(new_ppr)

                cid = add_comment_if_present(comment_raw)
                if cid is not None:
                    crs = etree.SubElement(new_p, f"{W}commentRangeStart")
                    crs.set(f"{W}id", str(cid))
                ins_el = etree.SubElement(new_p, f"{W}ins")
                ins_el.set(f"{W}id", str(allocator.next_id()))
                ins_el.set(f"{W}author", author)
                ins_el.set(f"{W}date", date_iso)
                ins_el.append(make_run(new_text, sample_rpr, is_del=False))
                if cid is not None:
                    cre = etree.SubElement(new_p, f"{W}commentRangeEnd")
                    cre.set(f"{W}id", str(cid))
                    new_p.append(make_comment_ref_run(cid))

                p_pos = list(parent).index(p_elem)
                parent.insert(p_pos + 1, new_p)
                # Refresh block_map if future edits reference later blocks by text
                applied.append({"index": i, "op": op, "block_id": bid, "comment_id": cid})

            else:
                failed.append({"index": i, "op": op, "block_id": block_id, "reason": f"未知操作类型: {op}"})

        except Exception as exc:
            failed.append({"index": i, "op": op, "block_id": block_id, "reason": str(exc)})

    files["word/document.xml"] = etree.tostring(
        doc_root, xml_declaration=True, encoding="UTF-8", standalone="yes"
    )
    if comments_added > 0 or "word/comments.xml" in files:
        files["word/comments.xml"] = etree.tostring(
            comments_root, xml_declaration=True, encoding="UTF-8", standalone="yes"
        )
        ensure_content_types_for_comments(files)
        ensure_rels_for_comments(files)

    ensure_track_revisions_setting(files)
    sanitize_core_props(files, author, date_iso)

    output_docx.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output_docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for fname, content in files.items():
            zout.writestr(fname, content)

    return {
        "output_docx": str(output_docx),
        "author": author,
        "date": date_iso,
        "total_edits": len(edits),
        "applied_count": len(applied),
        "comments_added": comments_added,
        "failed_count": len(failed),
        "applied": applied,
        "failed": failed,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="将结构化修订指令写入真实 Word 修订模式与批注")
    parser.add_argument("--input-docx", required=True, help="原始 .docx 文件")
    parser.add_argument("--spec-json", required=True, help="修订指令 JSON 文件")
    parser.add_argument("--output-docx", required=True, help="输出律师审查版 .docx 文件")
    parser.add_argument("--author", default=None, help="修订与批注作者（默认 合同审查律师）")
    parser.add_argument("--date", default=None, help="ISO 8601 时间戳（默认当前 UTC）")
    args = parser.parse_args()

    in_path = Path(args.input_docx).expanduser().resolve()
    spec_path = Path(args.spec_json).expanduser().resolve()
    out_path = Path(args.output_docx).expanduser().resolve()

    if not in_path.is_file():
        print(f"ERROR: 输入合同不存在: {in_path}", file=sys.stderr)
        return 1
    if not spec_path.is_file():
        print(f"ERROR: 修订指令 JSON 不存在: {spec_path}", file=sys.stderr)
        return 1

    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    author = args.author or spec.get("author") or "合同审查律师"
    date_iso = args.date or spec.get("date") or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    report = apply_edits(in_path, spec, out_path, author, date_iso)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["failed_count"] == 0 else 2


if __name__ == "__main__":
    raise SystemExit(main())
