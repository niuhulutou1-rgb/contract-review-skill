#!/usr/bin/env python3
"""End-to-end automated test suite for contract-review-skill scripts.

Covers:
  1. init_review_workspace.py folder structure & standardized naming
  2. extract_contract.py body + table block extraction
  3. apply_track_changes.py genuine OOXML Track Changes, split-run Chinese match,
     table-cell edit, comments.xml registration, settings trackRevisions,
     clean author/core.xml, AND SOP enforcement blocking commentless delete
  4. generate_clean_docx.py zero-residual clean export check
  5. generate_risk_memo.py structured .docx output & numbering validation
  6. audit_final_package.py:
       - NEGATIVE test: injects skipped risk number, skipped clause number,
         broken cross-reference, leftover placeholder, AI cliché, and AI author
         -> asserts auditor catches ALL injected issues with exit code 2
       - POSITIVE test: verifies clean demo package passes with 0 blockers and
         rebuilds final 3 standardized attachments + delivery message
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from docx import Document
from lxml import etree

REPO = Path(__file__).resolve().parent.parent
SCRIPTS = REPO / "scripts"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


def run(cmd: list[str]) -> subprocess.CompletedProcess[str]:
    return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")


def test_full_pipeline() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)

        # Build demo contract
        raw_docx = tmp_path / "raw.docx"
        sys.path.insert(0, str(REPO / "examples"))
        from build_demo_contract import build_demo_contract
        build_demo_contract(raw_docx)
        assert raw_docx.is_file()

        # 1. init_review_workspace.py
        r1 = run([
            sys.executable, str(SCRIPTS / "init_review_workspace.py"),
            "--contract-name", "软件技术咨询服务合同",
            "--input-docx", str(raw_docx),
            "--output-dir", str(tmp_path / "ws"),
            "--date", "20261223",
            "--stance", "counterparty_draft",
            "--party-role", "甲方（委托方）",
            "--deadline", "2026-12-24 12:00",
            "--contract-type", "咨询服务合同",
        ])
        assert r1.returncode == 0, f"init failed: {r1.stderr}"
        ws = json.loads(r1.stdout)
        orig_path = Path(ws["paths"]["original"])
        rev_path = Path(ws["paths"]["reviewed"])
        clean_path = Path(ws["paths"]["clean"])
        memo_path = Path(ws["paths"]["risk_memo"])
        assert orig_path.is_file()
        assert Path(ws["paths"]["checklist"]).is_file()

        # 2. extract_contract.py
        extracted_json = tmp_path / "extracted.json"
        r2 = run([
            sys.executable, str(SCRIPTS / "extract_contract.py"),
            "--input-docx", str(orig_path),
            "--output-json", str(extracted_json),
        ])
        assert r2.returncode == 0, f"extract failed: {r2.stderr}"
        ex = json.loads(extracted_json.read_text(encoding="utf-8"))
        assert any(b["location"] == "table" for b in ex["blocks"]), "Missing table extraction"
        assert len(ex["clause_outline"]) >= 10

        # 3a. apply_track_changes.py — negative check: commentless delete MUST fail
        bad_del_spec = tmp_path / "bad_del.json"
        bad_del_spec.write_text(
            json.dumps({"edits": [{"op": "delete", "match_text": "双方日常沟通"}]}),
            encoding="utf-8",
        )
        r_bad_del = run([
            sys.executable, str(SCRIPTS / "apply_track_changes.py"),
            "--input-docx", str(orig_path),
            "--spec-json", str(bad_del_spec),
            "--output-docx", str(tmp_path / "bad_del.docx"),
        ])
        assert r_bad_del.returncode == 2, "Commentless delete should be blocked by SOP!"

        # 3b. apply_track_changes.py — positive run with full demo spec + split-run test
        split_docx = tmp_path / "split.docx"
        d_split = Document(str(orig_path))
        p_split = d_split.add_paragraph()
        p_split.add_run("补充条款：甲")
        p_split.add_run("乙双方确认")
        p_split.add_run("遵守反商业贿赂规则。")
        d_split.save(str(split_docx))

        split_spec = json.loads((REPO / "examples" / "demo-revision-spec.json").read_text(encoding="utf-8"))
        split_spec["edits"].append({
            "op": "replace",
            "match_text": "甲乙双方确认遵守",
            "replacement_text": "双方共同承诺遵守",
            "comment": "跨 run 中文切分测试批注",
        })
        split_spec["edits"].append({
            "op": "replace",
            "match_text": "合同生效后7个工作日内支付",
            "replacement_text": "合同生效且收到合规专票后10个工作日内支付",
            "comment": {
                "level": "中风险",
                "reason": "表格付款节点需与第2.3款先票后款联动。",
                "risk": "正文与表格付款条件不一致易引发争议。",
                "suggestion": "同步明确表格中首付款触发前提。"
            }
        })
        spec_tmp = tmp_path / "spec_full.json"
        spec_tmp.write_text(json.dumps(split_spec, ensure_ascii=False), encoding="utf-8")

        r3 = run([
            sys.executable, str(SCRIPTS / "apply_track_changes.py"),
            "--input-docx", str(split_docx),
            "--spec-json", str(spec_tmp),
            "--output-docx", str(rev_path),
            "--author", "Gemini Bot",  # Must be sanitized to 合同审查律师!
        ])
        assert r3.returncode == 0, f"apply failed: {r3.stdout}\n{r3.stderr}"
        rep3 = json.loads(r3.stdout)
        assert rep3["failed_count"] == 0
        assert rep3["author"] == "合同审查律师", f"Author not sanitized: {rep3['author']}"

        # Inspect OOXML integrity of reviewed docx
        with zipfile.ZipFile(rev_path, "r") as zf:
            names = set(zf.namelist())
            assert "word/comments.xml" in names
            doc_root = etree.fromstring(zf.read("word/document.xml"))
            ins_els = doc_root.findall(f".//{W}ins")
            del_els = doc_root.findall(f".//{W}del")
            assert len(ins_els) > 0 and len(del_els) > 0
            # Globally unique w:id check across ins + del
            ids = [el.get(f"{W}id") for el in ins_els + del_els]
            assert len(ids) == len(set(ids)), f"Duplicate revision IDs: {ids}"
            settings_xml = zf.read("word/settings.xml").decode("utf-8")
            assert "trackRevisions" in settings_xml
            ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
            assert "comments.xml" in ct_xml
            rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8")
            assert "comments.xml" in rels_xml

        # 4. generate_clean_docx.py
        r4 = run([
            sys.executable, str(SCRIPTS / "generate_clean_docx.py"),
            "--input-docx", str(rev_path),
            "--output-docx", str(clean_path),
        ])
        assert r4.returncode == 0, f"clean export failed: {r4.stderr}"
        with zipfile.ZipFile(clean_path, "r") as zf:
            assert "word/comments.xml" not in zf.namelist()
            doc_root = etree.fromstring(zf.read("word/document.xml"))
            for tag in ("ins", "del", "commentRangeStart", "commentRangeEnd", "commentReference"):
                assert len(doc_root.findall(f".//{W}{tag}")) == 0, f"Residual {tag} found!"
            all_txt = "".join(t.text or "" for t in doc_root.findall(f".//{W}t"))
            assert "双方共同承诺遵守" in all_txt
            assert "合同生效且收到合规专票后10个工作日内支付" in all_txt
            assert "随时解除本合同" not in all_txt

        # 5. generate_risk_memo.py
        r5 = run([
            sys.executable, str(SCRIPTS / "generate_risk_memo.py"),
            "--spec-json", str(REPO / "examples" / "demo-risk-memo.json"),
            "--output-docx", str(memo_path),
        ])
        assert r5.returncode == 0, f"risk memo failed: {r5.stdout}\n{r5.stderr}"
        assert memo_path.is_file() and memo_path.stat().st_size > 10000

        # 6a. audit_final_package.py — NEGATIVE test (inject real human-edit mistakes)
        bad_doc = tmp_path / "human_buggy.docx"
        d_bad = Document(str(clean_path))
        d_bad.add_paragraph("第十五条 额外补充条款（故意跳号：11 -> 15）")
        d_bad.add_paragraph("依据本合同第二十条及值得注意的是，金额为XX元。")
        d_bad.core_properties.author = "Claude Assistant"
        d_bad.save(str(bad_doc))

        bad_memo = json.loads((REPO / "examples" / "demo-risk-memo.json").read_text(encoding="utf-8"))
        bad_memo["risks"][2]["id"] = 4  # 1, 2, 4, 4, ... -> gap + duplicate!
        bad_memo_path = tmp_path / "bad_memo.json"
        bad_memo_path.write_text(json.dumps(bad_memo, ensure_ascii=False), encoding="utf-8")

        r6_neg = run([
            sys.executable, str(SCRIPTS / "audit_final_package.py"),
            "--reviewed-docx", str(bad_doc),
            "--risk-memo", str(bad_memo_path),
            "--original-docx", str(orig_path),
        ])
        assert r6_neg.returncode == 2, f"Negative audit should fail with code 2, got {r6_neg.returncode}"
        rep_neg = json.loads(r6_neg.stdout)
        cats = {f["category"] for f in rep_neg["findings"]}
        assert any("风险提示" in c and ("跳号" in c or "重复" in c) for c in cats), f"Missed risk memo seq issue: {cats}"
        assert any("主条款编号跳号" in c for c in cats), f"Missed clause gap: {cats}"
        assert any("交叉引用失效" in c for c in cats), f"Missed broken xref: {cats}"
        assert any("占位符" in c for c in cats), f"Missed placeholder: {cats}"
        assert any("AI 痕迹" in c for c in cats), f"Missed AI cliché: {cats}"
        assert any("AI 标识" in c for c in cats), f"Missed AI author metadata: {cats}"

        # 6b. audit_final_package.py — POSITIVE test + rebuild final 3 deliverables
        rebuild_dir = tmp_path / "final_rebuild"
        r6_pos = run([
            sys.executable, str(SCRIPTS / "audit_final_package.py"),
            "--reviewed-docx", str(rev_path),
            "--risk-memo", str(memo_path),
            "--original-docx", str(orig_path),
            "--rebuild-dir", str(rebuild_dir),
            "--contract-name", "软件技术咨询服务合同",
            "--date", "20261224",
        ])
        assert r6_pos.returncode == 0, f"Positive audit failed: {r6_pos.stdout}"
        rep_pos = json.loads(r6_pos.stdout)
        assert rep_pos["blocker_count"] == 0
        assert len(list(rebuild_dir.glob("*.docx"))) == 3

        # 6c. audit_final_package.py — Chinese "一、 / 1、" numbering style check
        alt_doc = tmp_path / "alt_style.docx"
        d_alt = Document()
        d_alt.add_paragraph("服务协议")
        d_alt.add_paragraph("一、服务内容")
        d_alt.add_paragraph("1、乙方提供技术咨询。")
        d_alt.add_paragraph("3、故意跳过第2款触发检查。")
        d_alt.add_paragraph("二、费用与结算")
        d_alt.add_paragraph("1、按约付款。")
        d_alt.save(str(alt_doc))

        r6_alt = run([
            sys.executable, str(SCRIPTS / "audit_final_package.py"),
            "--reviewed-docx", str(alt_doc),
        ])
        assert r6_alt.returncode == 2, f"Alt numbering gap should be caught: {r6_alt.stdout}"
        rep_alt = json.loads(r6_alt.stdout)
        assert rep_alt["article_count"] == 2
        assert any("子款编号跳号" in f["category"] for f in rep_alt["findings"])

        print("ALL PIPELINE TESTS PASSED!")
        print(f"  - Reviewed OOXML: ins={len(ins_els)}, del={len(del_els)}, comments={rep3['comments_added']}")
        print(f"  - Negative Audit caught {rep_neg['blocker_count']} blockers & {rep_neg['warning_count']} warnings")
        print(f"  - Positive Audit passed with 0 blockers & rebuilt 3 final attachments")


if __name__ == "__main__":
    test_full_pipeline()
