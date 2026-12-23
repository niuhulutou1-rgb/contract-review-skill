#!/usr/bin/env python3
"""Stage-6 Final Consistency Auditor & Package Rebuilder.

Checks a human-confirmed Track-Changes .docx (+ Risk Memo JSON/DOCX + optional
original .docx) across 6 deterministic dimensions on the EFFECTIVE accepted text:
  1. Risk memo numbering continuity (gaps / duplicates / non-1 start)
  2. Contract clause numbering continuity (第X条, X.Y)
  3. Cross-reference integrity & clause-shift warning (vs original .docx)
  4. Coupled/related-clause reminders & RMB uppercase/lowercase check
  5. Comment-to-risk-memo alignment & internal draft-note residue
  6. Unfilled placeholders & De-AI trace scan (text, comments, core.xml)

Optionally rebuilds the final 3 standardized deliverables:
  - 【合同名】-律师审查版-YYYYMMDD.docx
  - 【合同名】-清洁定稿版-YYYYMMDD.docx
  - 【合同名】-风险提示/法律意见书-YYYYMMDD.docx
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

# Allow sibling imports whether invoked directly or via module
sys.path.insert(0, str(Path(__file__).resolve().parent))
from extract_contract import extract_contract
from generate_clean_docx import generate_clean_docx
from generate_risk_memo import build_risk_memo
from init_review_workspace import build_artifact_names

CN_DIGITS = {"零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
CN_UNITS = {"十": 10, "百": 100, "千": 1000}

TOP_ARTICLE_RE = re.compile(r"^\s*第([零一二三四五六七八九十百千万0-9]+)条[\s、．.:：]*(.*)$")
ALT_TOP_ARTICLE_RE = re.compile(r"^\s*([一二三四五六七八九十百]+)、\s*(.{1,35})$")
SUB_CLAUSE_RE = re.compile(r"^\s*(\d+)\.(\d+)(?!\.\d)[\s、．.]*(.*)$")
ALT_SUB_CLAUSE_RE = re.compile(r"^\s*(\d+)[、．.](?!\d)\s*(.+)$")
CROSS_REF_RE = re.compile(r"(?:本合同|本协议|上述|前述|依照|依据|根据|见|详见|适用)?第([零一二三四五六七八九十百千万0-9]+)条")
SUB_REF_RE = re.compile(r"第(\d+\.\d+)(?:条|款)")

PLACEHOLDER_PATTERNS = [
    (re.compile(r"【待[^】]{0,12}】"), "中文方括号待填占位符"),
    (re.compile(r"\[待[^\]]{0,12}\]"), "英文方括号待填占位符"),
    (re.compile(r"_{3,}"), "连续下划线空白"),
    (re.compile(r"(?<![A-Za-z])(?:XX|XXX|TBD|TODO)(?![A-Za-z])", re.IGNORECASE), "XX/TBD/TODO 占位符"),
]

INTERNAL_DRAFT_WORDS = ["TODO", "TBD", "核对一下", "待确认", "再改", "此处存疑", "问客户", "FIXME"]

AI_CLICHES = [
    "值得注意的是",
    "综上所述",
    "总而言之",
    "毫无疑问",
    "显而易见",
    "毋庸置疑",
    "不仅如此",
    "旨在",
    "赋能",
    "抓手",
    "闭环赋能",
    "颗粒度",
    "需要特别指出的是",
    "从某种意义上说",
]

AI_AUTHOR_TOKENS = ["chatgpt", "gpt", "claude", "gemini", "antigravity", "copilot", "openai", "llm"]

# Coupled clause keywords: if modified clause contains key A, remind to verify clauses matching B
COUPLED_RULES = [
    (("交付", "验收", "里程碑"), ("付款", "价款", "质保", "逾期", "违约"), "交付/验收条款变动 → 建议同步核查付款条件、质保期起算与逾期违约金起算点"),
    (("解除", "终止"), ("违约", "结算", "退还", "保密", "知识产权", "清理"), "解除/终止条款变动 → 建议同步核查违约责任、已付款退还/结算及保密/IP存续条款"),
    (("价款", "费用", "总价", "单价"), ("发票", "税", "付款", "违约金"), "价款/费用条款变动 → 建议同步核查含税口径、发票类型、支付节点及违约金计算基数"),
    (("知识产权", "著作权", "专利", "源代码"), ("保密", "侵权", "背景", "付款"), "知识产权条款变动 → 建议同步核查背景IP归属、权利转移与尾款绑定关系及侵权责任"),
    (("争议解决", "管辖", "仲裁"), ("送达", "通知", "地址", "法律适用"), "争议解决条款变动 → 建议同步核查有效送达地址与法律适用条款"),
]


def cn_to_int(s: str) -> int | None:
    s = s.strip()
    if s.isdigit():
        return int(s)
    total = 0
    num = 0
    for ch in s:
        if ch in CN_DIGITS:
            num = CN_DIGITS[ch]
        elif ch in CN_UNITS:
            unit = CN_UNITS[ch]
            if num == 0:
                num = 1
            total += num * unit
            num = 0
        else:
            return None
    return total + num if (total + num) > 0 else None


def normalize_heading(text: str) -> str:
    return re.sub(r"[\s：:、，,。．.\-—（）()]", "", text)[:10]


def parse_risk_ids_from_docx(docx_path: Path) -> tuple[list[int], list[str]]:
    """Extract numbered risk item IDs from the summary table or detailed headings of a risk memo .docx."""
    data = extract_contract(docx_path)
    summary_ids: list[int] = []
    detail_ids: list[int] = []
    risk_texts: list[str] = []

    for blk in data["blocks"]:
        txt = blk["text"].strip()
        if blk["location"] == "table" and re.match(r"^T\d+_R\d+_C01_P001$", blk["block_id"]):
            # Ignore header rows / metadata tables by matching pure positive integers in summary table
            if re.fullmatch(r"\d{1,3}", txt):
                summary_ids.append(int(txt))
        elif blk["location"] == "body":
            m = re.match(r"^(\d{1,3})[\.、．]\s*【(?:高风险|中风险|低风险)】", txt)
            if m:
                detail_ids.append(int(m.group(1)))
                risk_texts.append(txt)

    ids = summary_ids if summary_ids else detail_ids
    return ids, risk_texts


def extract_risk_info(risk_memo_path: Path) -> tuple[list[int], list[int], list[str], dict[str, Any] | None]:
    """Return (summary_ids, detail_ids, combined_texts, raw_json_spec_or_None)."""
    if risk_memo_path.suffix.lower() == ".json":
        spec = json.loads(risk_memo_path.read_text(encoding="utf-8"))
        risks = spec.get("risks", [])
        ids = [int(r.get("id", -1)) for r in risks]
        texts = [
            " ".join(str(r.get(k, "")) for k in ("title", "clause", "analysis", "suggestion", "level"))
            for r in risks
        ]
        return ids, ids, texts, spec
    else:
        data = extract_contract(risk_memo_path)
        summary_ids: list[int] = []
        detail_ids: list[int] = []
        texts: list[str] = []
        # Find the table containing "风险等级" or "核心问题"
        risk_tables: set[str] = set()
        for blk in data["blocks"]:
            if blk["location"] == "table" and ("风险等级" in blk["text"] or "核心问题" in blk["text"]):
                risk_tables.add(blk["block_id"].split("_")[0])
        for blk in data["blocks"]:
            txt = blk["text"].strip()
            if blk["location"] == "table":
                t_prefix = blk["block_id"].split("_")[0]
                if t_prefix in risk_tables and re.match(r"^T\d+_R\d+_C01_P001$", blk["block_id"]):
                    if re.fullmatch(r"\d{1,3}", txt):
                        summary_ids.append(int(txt))
                texts.append(txt)
            else:
                m = re.match(r"^(\d{1,3})[\.、．]\s*【(?:高风险|中风险|低风险)】", txt)
                if m:
                    detail_ids.append(int(m.group(1)))
                texts.append(txt)
        return summary_ids, detail_ids, texts, None


def check_sequence_issues(label: str, nums: list[int]) -> list[dict[str, str]]:
    findings: list[dict[str, str]] = []
    if not nums:
        return findings
    seen: set[int] = set()
    dups: list[int] = []
    for n in nums:
        if n in seen:
            dups.append(n)
        seen.add(n)
    if dups:
        findings.append({
            "severity": "BLOCKER",
            "category": f"{label}重复",
            "detail": f"发现重复序号 {sorted(set(dups))}，当前序列：{nums}",
        })
    if nums[0] != 1:
        findings.append({
            "severity": "BLOCKER",
            "category": f"{label}起始异常",
            "detail": f"序号未从 1 开始（实际起始={nums[0]}），当前序列：{nums}",
        })
    gaps: list[tuple[int, int]] = []
    for prev, curr in zip(nums, nums[1:]):
        if curr > prev + 1:
            gaps.append((prev, curr))
        elif curr < prev:
            findings.append({
                "severity": "BLOCKER",
                "category": f"{label}逆序",
                "detail": f"发现序号回退：{prev} → {curr}，当前序列：{nums}",
            })
    for prev, curr in gaps:
        missing = list(range(prev + 1, curr))
        findings.append({
            "severity": "BLOCKER",
            "category": f"{label}跳号",
            "detail": f"序号从 {prev} 跳至 {curr}，缺失 {missing}",
        })
    return findings


def audit_package(
    reviewed_docx: Path,
    risk_memo_path: Path | None = None,
    original_docx: Path | None = None,
) -> dict[str, Any]:
    reviewed = extract_contract(reviewed_docx)
    findings: list[dict[str, str]] = []

    # 1. Risk memo numbering continuity
    risk_texts: list[str] = []
    risk_spec: dict[str, Any] | None = None
    if risk_memo_path and risk_memo_path.is_file():
        s_ids, d_ids, risk_texts, risk_spec = extract_risk_info(risk_memo_path)
        if s_ids:
            findings.extend(check_sequence_issues("风险提示汇总表序号", s_ids))
        if d_ids and d_ids != s_ids:
            findings.extend(check_sequence_issues("风险提示详述序号", d_ids))
            if s_ids and s_ids != d_ids:
                findings.append({
                    "severity": "BLOCKER",
                    "category": "风险提示表与正文不一致",
                    "detail": f"汇总表序号 {s_ids} 与第三部分详述序号 {d_ids} 不一致",
                })
        if not s_ids and not d_ids:
            findings.append({
                "severity": "WARNING",
                "category": "风险提示序号未识别",
                "detail": "未能从风险提示文件中解析出标准数字序号，请人工核对序号连续性",
            })

    # 2. Contract clause numbering continuity (supports both "第X条 / X.Y" and "一、 / 1、")
    top_articles: list[tuple[int, str, str]] = []  # (num, heading, block_id)
    sub_clauses: dict[int, list[int]] = {}
    body_blocks = [b for b in reviewed["blocks"] if b["location"] == "body"]

    # Detect whether document primarily uses "第X条" or "一、" style
    uses_tiao = any(TOP_ARTICLE_RE.match(b["text"]) for b in body_blocks)
    active_top_re = TOP_ARTICLE_RE if uses_tiao else ALT_TOP_ARTICLE_RE

    curr_alt_parent: int | None = None
    for blk in body_blocks:
        txt = blk["text"]
        m_top = active_top_re.match(txt)
        if m_top:
            num = cn_to_int(m_top.group(1))
            if num is not None:
                top_articles.append((num, normalize_heading(m_top.group(2)), blk["block_id"]))
                curr_alt_parent = num
            continue
        if uses_tiao:
            m_sub = SUB_CLAUSE_RE.match(txt)
            if m_sub:
                parent_n = int(m_sub.group(1))
                child_n = int(m_sub.group(2))
                sub_clauses.setdefault(parent_n, []).append(child_n)
        else:
            m_sub = ALT_SUB_CLAUSE_RE.match(txt)
            if m_sub and curr_alt_parent is not None:
                child_n = int(m_sub.group(1))
                sub_clauses.setdefault(curr_alt_parent, []).append(child_n)

    article_nums = [a[0] for a in top_articles]
    article_num_set = set(article_nums)
    findings.extend(check_sequence_issues("合同主条款编号", article_nums))
    for parent_n, children in sorted(sub_clauses.items()):
        findings.extend(check_sequence_issues(f"第{parent_n}条子款编号", children))

    # 3. Cross-reference integrity & clause-shift detection
    all_sub_refs = {f"{p}.{c}" for p, cs in sub_clauses.items() for c in cs}
    orig_headings: dict[str, int] = {}
    if original_docx and original_docx.is_file():
        orig = extract_contract(original_docx)
        for blk in orig["blocks"]:
            if blk["location"] == "body":
                m_top = active_top_re.match(blk["text"])
                if m_top:
                    num = cn_to_int(m_top.group(1))
                    heading = normalize_heading(m_top.group(2))
                    if num is not None and heading:
                        orig_headings[heading] = num

    shifted_map: dict[int, tuple[int, str]] = {}
    if orig_headings:
        for curr_num, curr_heading, _ in top_articles:
            if curr_heading and curr_heading in orig_headings:
                old_num = orig_headings[curr_heading]
                if old_num != curr_num:
                    shifted_map[old_num] = (curr_num, curr_heading)

    for blk in reviewed["blocks"]:
        txt = blk["text"]
        bid = blk["block_id"]
        for m in CROSS_REF_RE.finditer(txt):
            raw_num = m.group(1)
            ref_num = cn_to_int(raw_num)
            if ref_num is None:
                continue
            # Skip self-heading at start of line
            if m.start() < 2 and TOP_ARTICLE_RE.match(txt):
                continue
            if article_num_set and ref_num not in article_num_set:
                findings.append({
                    "severity": "BLOCKER",
                    "category": "交叉引用失效",
                    "detail": f"[{bid}] 引用了「第{raw_num}条」，但当前生效文本中不存在该条（最大条款号：{max(article_num_set)}）",
                })
            elif ref_num in shifted_map:
                new_num, heading = shifted_map[ref_num]
                findings.append({
                    "severity": "WARNING",
                    "category": "疑似条款顺移旧引用",
                    "detail": f"[{bid}] 引用了「第{raw_num}条」，但原条款「{heading}」已顺移为第{new_num}条，请人工核实引用对象",
                })
        for m in SUB_REF_RE.finditer(txt):
            ref_sub = m.group(1)
            if all_sub_refs and ref_sub not in all_sub_refs:
                findings.append({
                    "severity": "WARNING",
                    "category": "子款引用待核实",
                    "detail": f"[{bid}] 引用了「第{ref_sub}条/款」，未在生效文本子款列表中找到对应编号",
                })

    # 4. Coupled / related-clause modification check
    modified_blocks = [b for b in reviewed["blocks"] if b.get("insertions") or b.get("deletions")]
    # Map each clause heading block index to its body text + child sub-clauses until the next 第X条
    article_sections: list[tuple[str, str, bool]] = []
    curr_label = ""
    curr_texts: list[str] = []
    curr_mod = False
    for blk in body_blocks:
        m = active_top_re.match(blk["text"])
        if m:
            if curr_label:
                article_sections.append((curr_label, " ".join(curr_texts), curr_mod))
            curr_label = f"第{m.group(1)}条"
            curr_texts = [blk["text"]]
            curr_mod = blk in modified_blocks
        elif curr_label:
            curr_texts.append(blk["text"])
            if blk in modified_blocks:
                curr_mod = True
    if curr_label:
        article_sections.append((curr_label, " ".join(curr_texts), curr_mod))

    modified_text = " ".join(b["text"] for b in modified_blocks)
    for trigger_kws, peer_kws, msg in COUPLED_RULES:
        if any(kw in modified_text for kw in trigger_kws):
            untouched_peers = [
                label
                for label, sec_text, is_mod in article_sections
                if (not is_mod) and any(pk in sec_text for pk in peer_kws)
            ]
            if untouched_peers:
                uniq_peers = list(dict.fromkeys(untouched_peers))[:5]
                findings.append({
                    "severity": "WARNING",
                    "category": "关联条款联动提醒",
                    "detail": f"{msg}（当前未见修订的相关条款：{', '.join(uniq_peers)}）",
                })

    # 5. Comment alignment & internal draft marker scan
    all_risk_blob = "\n".join(risk_texts)
    for c in reviewed["comments"]:
        ctext = c["text"]
        if any(w.lower() in ctext.lower() for w in INTERNAL_DRAFT_WORDS):
            findings.append({
                "severity": "WARNING",
                "category": "内部草稿批注残留",
                "detail": f"批注 #{c['id']} 含内部草稿词，交付前请确认清理或改写：{ctext[:60]}",
            })
        if risk_memo_path and "高风险" in ctext and all_risk_blob:
            clean_c = re.sub(r"【[^】]+】", " ", ctext)
            # Extract meaningful Chinese keywords using overlapping 2-4 char bigrams/trigrams
            phrases = re.findall(r"[\u4e00-\u9fff]{2,}", clean_c)
            grams = set()
            for ph in phrases:
                for n in (4, 3, 2):
                    for i in range(0, len(ph) - n + 1):
                        g = ph[i : i + n]
                        if g not in {"修改", "条款", "本合同", "应当", "甲方", "乙方", "约定", "风险", "建议", "原条款"}:
                            grams.add(g)
            # Require at least 2 distinct 3-4 char hits or 3 bigram hits for alignment
            long_hits = [g for g in grams if len(g) >= 3 and g in all_risk_blob]
            if grams and len(long_hits) < 2:
                findings.append({
                    "severity": "WARNING",
                    "category": "高风险批注与风险提示可能脱节",
                    "detail": f"批注 #{c['id']} 标为【高风险】，但未在风险提示中匹配到核心词，请核对是否漏写：{ctext[:60]}",
                })

    # 6. Placeholder & De-AI trace scan
    for blk in reviewed["blocks"]:
        txt = blk["text"]
        bid = blk["block_id"]
        for pat, desc in PLACEHOLDER_PATTERNS:
            m = pat.search(txt)
            if m:
                findings.append({
                    "severity": "WARNING",
                    "category": "未填占位符",
                    "detail": f"[{bid}] 检测到{desc}「{m.group(0)}」：{txt[:60]}",
                })
        for cliche in AI_CLICHES:
            if cliche in txt:
                findings.append({
                    "severity": "WARNING",
                    "category": "疑似 AI 痕迹用词",
                    "detail": f"[{bid}] 正文含套话「{cliche}」，建议改为简洁法言法语",
                })

    for c in reviewed["comments"]:
        for cliche in AI_CLICHES:
            if cliche in c["text"]:
                findings.append({
                    "severity": "WARNING",
                    "category": "疑似 AI 痕迹用词（批注）",
                    "detail": f"批注 #{c['id']} 含套话「{cliche}」",
                })

    for k, v in reviewed["core_properties"].items():
        if any(tok in v.lower() for tok in AI_AUTHOR_TOKENS):
            findings.append({
                "severity": "BLOCKER",
                "category": "文档元数据残留 AI 标识",
                "detail": f"docProps/core.xml 字段 {k}='{v}' 含工具/模型标识",
            })
    for c in reviewed["comments"]:
        if any(tok in c["author"].lower() for tok in AI_AUTHOR_TOKENS):
            findings.append({
                "severity": "BLOCKER",
                "category": "批注作者残留 AI 标识",
                "detail": f"批注 #{c['id']} 作者为 '{c['author']}'",
            })

    # Check if AI cliché exists in risk memo
    for idx, rt in enumerate(risk_texts, start=1):
        for cliche in AI_CLICHES:
            if cliche in rt:
                findings.append({
                    "severity": "WARNING",
                    "category": "疑似 AI 痕迹用词（风险提示）",
                    "detail": f"风险提示第 {idx} 段含套话「{cliche}」",
                })

    blockers = [f for f in findings if f["severity"] == "BLOCKER"]
    warnings = [f for f in findings if f["severity"] == "WARNING"]

    return {
        "reviewed_docx": str(reviewed_docx),
        "risk_memo": str(risk_memo_path) if risk_memo_path else None,
        "original_docx": str(original_docx) if original_docx else None,
        "revision_counts": reviewed["revision_counts"],
        "article_count": len(top_articles),
        "blocker_count": len(blockers),
        "warning_count": len(warnings),
        "passed": len(blockers) == 0,
        "findings": findings,
        "_risk_spec": risk_spec,
    }


def render_markdown_report(report: dict[str, Any]) -> str:
    status = "通过（可导出最终版三件套）" if report["passed"] else "未通过（存在阻塞项，须先修复）"
    lines = [
        "# 终稿一致性审计报告（SOP 第六步）",
        "",
        f"- **审计结论**：{status}",
        f"- **待审文件**：`{Path(report['reviewed_docx']).name}`",
        f"- **阻塞项（BLOCKER）**：{report['blocker_count']} 项",
        f"- **提醒项（WARNING）**：{report['warning_count']} 项",
        f"- **主条款数量**：{report['article_count']} 条",
        f"- **当前修订/批注数**：插入 {report['revision_counts']['ins']} 处 / 删除 {report['revision_counts']['del']} 处 / 批注 {report['revision_counts']['comments']} 条",
        "",
    ]
    if not report["findings"]:
        lines.append("未发现任何编号异常、失效引用、占位符或 AI 痕迹问题。")
    else:
        lines.append("## 审计问题明细")
        lines.append("")
        lines.append("| 级别 | 类别 | 详情 |")
        lines.append("| :---: | :--- | :--- |")
        for f in report["findings"]:
            detail = f["detail"].replace("|", "\\|")
            lines.append(f"| **{f['severity']}** | {f['category']} | {detail} |")
    lines.append("")
    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser(description="SOP 第六步：人工确认修订版一致性审计与终稿三件套重导出")
    parser.add_argument("--reviewed-docx", required=True, help="人工确认后的带修订律师审查版 .docx")
    parser.add_argument("--risk-memo", default=None, help="风险提示/法律意见书（.json 或 .docx）")
    parser.add_argument("--original-docx", default=None, help="原合同 .docx（可选，用于检测条款顺移）")
    parser.add_argument("--output-report-md", default=None, help="输出 Markdown 审计报告路径")
    parser.add_argument("--output-report-json", default=None, help="输出 JSON 审计报告路径")
    parser.add_argument("--rebuild-dir", default=None, help="审计通过后重新生成最终三件套的输出目录")
    parser.add_argument("--contract-name", default=None, help="合同名称（重导出时必填）")
    parser.add_argument("--date", default="20261223", help="终稿日期 YYYYMMDD")
    parser.add_argument("--doc-type", choices=["风险提示", "法律意见书"], default="风险提示")
    parser.add_argument("--force-rebuild", action="store_true", help="即使有阻塞项也强制重导出（谨慎使用）")
    args = parser.parse_args()

    rev_path = Path(args.reviewed_docx).expanduser().resolve()
    rm_path = Path(args.risk_memo).expanduser().resolve() if args.risk_memo else None
    orig_path = Path(args.original_docx).expanduser().resolve() if args.original_docx else None

    if not rev_path.is_file():
        print(f"ERROR: 修订版文件不存在: {rev_path}", file=sys.stderr)
        return 1

    report = audit_package(rev_path, rm_path, orig_path)
    risk_spec = report.pop("_risk_spec")

    md_text = render_markdown_report(report)
    if args.output_report_md:
        p_md = Path(args.output_report_md).expanduser().resolve()
        p_md.parent.mkdir(parents=True, exist_ok=True)
        p_md.write_text(md_text, encoding="utf-8")

    if args.output_report_json:
        p_js = Path(args.output_report_json).expanduser().resolve()
        p_js.parent.mkdir(parents=True, exist_ok=True)
        p_js.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    rebuilt_files: dict[str, str] = {}
    if args.rebuild_dir and args.contract_name and (report["passed"] or args.force_rebuild):
        out_dir = Path(args.rebuild_dir).expanduser().resolve()
        out_dir.mkdir(parents=True, exist_ok=True)
        names = build_artifact_names(args.contract_name, args.date, args.doc_type)

        # 1. Final reviewed docx
        dst_rev = out_dir / names["reviewed"]
        if rev_path != dst_rev:
            shutil.copy2(rev_path, dst_rev)
        rebuilt_files["reviewed"] = str(dst_rev)

        # 2. Final clean docx
        dst_clean = out_dir / names["clean"]
        generate_clean_docx(rev_path, dst_clean, author="法务团队")
        rebuilt_files["clean"] = str(dst_clean)

        # 3. Final risk memo
        if rm_path and rm_path.is_file():
            dst_rm = out_dir / names["risk_memo"]
            if rm_path.suffix.lower() == ".json" and risk_spec is not None:
                build_risk_memo(risk_spec, dst_rm, args.doc_type)
            elif rm_path != dst_rm:
                shutil.copy2(rm_path, dst_rm)
            rebuilt_files["risk_memo"] = str(dst_rm)

        report["rebuilt_files"] = rebuilt_files
        report["delivery_message"] = (
            f"现将《{args.contract_name}》最终版审查文件发送如下，请查收：\n"
            f"1. 附件1：律师审查版（带修改痕迹）—— {names['reviewed']}\n"
            f"2. 附件2：清洁定稿版（可直接使用）—— {names['clean']}\n"
            f"3. 附件3：合同{args.doc_type} —— {names['risk_memo']}"
        )

    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["passed"] else 2


if __name__ == "__main__":
    raise SystemExit(main())
