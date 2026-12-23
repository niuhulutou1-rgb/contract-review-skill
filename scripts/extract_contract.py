#!/usr/bin/env python3
"""Extract structured contract blocks from a .docx file via OOXML (lxml).

Produces stable block IDs (P001, T01_R02_C01_P001, ...) for both body
paragraphs and table cells, evaluates effective post-acceptance text even if
the input already contains Word Track Changes, and summarizes existing
revisions and comments.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"

CLAUSE_RE = re.compile(
    r"^\s*(第[零一二三四五六七八九十百千万0-9]+条"
    r"|[0-9]+(?:\.[0-9]+){0,3}[\s、．.]"
    r"|[一二三四五六七八九十]+、"
    r"|（[一二三四五六七八九十0-9]+）)"
)


def get_effective_paragraph_text(p_elem: etree._Element) -> str:
    """Return paragraph text as if all Track Changes were accepted.

    Includes <w:t> inside normal runs and <w:ins>, ignores <w:del> and <w:delText>.
    Handles <w:tab/> and <w:br/> minimally.
    """
    parts: list[str] = []

    def walk(node: etree._Element, in_del: bool = False) -> None:
        tag = node.tag
        if tag == f"{W}del" or tag == f"{W}moveFrom":
            return
        if tag == f"{W}delText":
            return
        if tag == f"{W}t" and not in_del:
            if node.text:
                parts.append(node.text)
            return
        if tag == f"{W}tab" and not in_del:
            parts.append("\t")
            return
        if tag == f"{W}br" and not in_del:
            parts.append("\n")
            return
        for child in node:
            walk(child, in_del)

    walk(p_elem, False)
    return "".join(parts)


def get_deleted_text(p_elem: etree._Element) -> list[str]:
    deleted: list[str] = []
    for dt in p_elem.findall(f".//{W}delText"):
        if dt.text:
            deleted.append(dt.text)
    return deleted


def get_inserted_text(p_elem: etree._Element) -> list[str]:
    inserted: list[str] = []
    for ins in p_elem.findall(f".//{W}ins"):
        txt = "".join(t.text or "" for t in ins.findall(f".//{W}t"))
        if txt:
            inserted.append(txt)
    return inserted


def parse_comments(zf: zipfile.ZipFile) -> list[dict[str, str]]:
    comments: list[dict[str, str]] = []
    if "word/comments.xml" not in zf.namelist():
        return comments
    root = etree.fromstring(zf.read("word/comments.xml"))
    for c in root.findall(f"{W}comment"):
        cid = c.get(f"{W}id", "")
        author = c.get(f"{W}author", "")
        date = c.get(f"{W}date", "")
        text = "".join(t.text or "" for t in c.findall(f".//{W}t")).strip()
        comments.append({"id": cid, "author": author, "date": date, "text": text})
    return comments


def parse_core_props(zf: zipfile.ZipFile) -> dict[str, str]:
    props: dict[str, str] = {}
    if "docProps/core.xml" not in zf.namelist():
        return props
    root = etree.fromstring(zf.read("docProps/core.xml"))
    for child in root:
        local = etree.QName(child).localname
        if child.text and child.text.strip():
            props[local] = child.text.strip()
    return props


def iter_document_blocks(body: etree._Element) -> list[tuple[str, etree._Element, str]]:
    """Return ordered list of (block_id, <w:p> element, location_type)."""
    blocks: list[tuple[str, etree._Element, str]] = []
    p_idx = 0
    t_idx = 0
    for child in body:
        if child.tag == f"{W}p":
            p_idx += 1
            blocks.append((f"P{p_idx:03d}", child, "body"))
        elif child.tag == f"{W}tbl":
            t_idx += 1
            for r_idx, tr in enumerate(child.findall(f"{W}tr"), start=1):
                for c_idx, tc in enumerate(tr.findall(f"{W}tc"), start=1):
                    for cp_idx, cp in enumerate(tc.findall(f"{W}p"), start=1):
                        bid = f"T{t_idx:02d}_R{r_idx:02d}_C{c_idx:02d}_P{cp_idx:03d}"
                        blocks.append((bid, cp, "table"))
    return blocks


def extract_contract(docx_path: Path) -> dict[str, Any]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_xml = zf.read("word/document.xml")
        comments = parse_comments(zf)
        core_props = parse_core_props(zf)

    root = etree.fromstring(doc_xml)
    body = root.find(f"{W}body")
    if body is None:
        raise ValueError("word/document.xml 缺少 <w:body> 节点")

    blocks_out: list[dict[str, Any]] = []
    rev_ins_count = 0
    rev_del_count = 0
    clause_outline: list[dict[str, str]] = []

    for bid, p_elem, loc in iter_document_blocks(body):
        eff_text = get_effective_paragraph_text(p_elem)
        ins_list = get_inserted_text(p_elem)
        del_list = get_deleted_text(p_elem)
        rev_ins_count += len(p_elem.findall(f".//{W}ins"))
        rev_del_count += len(p_elem.findall(f".//{W}del"))
        comment_refs = [
            el.get(f"{W}id", "") for el in p_elem.findall(f".//{W}commentReference")
        ]

        m = CLAUSE_RE.match(eff_text)
        marker = m.group(1).strip() if m else ""
        if marker and loc == "body":
            clause_outline.append({"block_id": bid, "marker": marker, "preview": eff_text[:60]})

        if eff_text.strip() or ins_list or del_list or comment_refs:
            entry: dict[str, Any] = {
                "block_id": bid,
                "location": loc,
                "text": eff_text,
            }
            if marker:
                entry["clause_marker"] = marker
            if ins_list:
                entry["insertions"] = ins_list
            if del_list:
                entry["deletions"] = del_list
            if comment_refs:
                entry["comment_ids"] = comment_refs
            blocks_out.append(entry)

    return {
        "source_file": str(docx_path),
        "block_count": len(blocks_out),
        "revision_counts": {
            "ins": rev_ins_count,
            "del": rev_del_count,
            "comments": len(comments),
        },
        "core_properties": core_props,
        "clause_outline": clause_outline,
        "comments": comments,
        "blocks": blocks_out,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="提取 .docx 合同结构化文本（支持修订生效文本）")
    parser.add_argument("--input-docx", required=True, help="输入 .docx 文件路径")
    parser.add_argument("--output-json", help="输出 JSON 文件路径（缺省打印到 stdout）")
    args = parser.parse_args()

    path = Path(args.input_docx).expanduser().resolve()
    if not path.is_file():
        print(f"ERROR: 文件不存在: {path}", file=sys.stderr)
        return 1

    data = extract_contract(path)
    payload = json.dumps(data, ensure_ascii=False, indent=2)
    if args.output_json:
        out_path = Path(args.output_json).expanduser().resolve()
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(payload, encoding="utf-8")
        print(f"OK: 已提取 {data['block_count']} 个文本块 -> {out_path}")
    else:
        print(payload)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
