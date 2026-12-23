#!/usr/bin/env python3
"""Generate a polished Chinese Legal Risk Memo / Legal Opinion (.docx).

Takes a structured JSON spec (see templates/revision-spec-schema.json),
validates risk numbering continuity (1..N), and produces an executive-grade
Word document with clean typography, color-coded risk matrix, detailed risk
cards, pending verification checklist, and operational notes.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

NAVY = RGBColor(0x1B, 0x36, 0x5D)
SLATE = RGBColor(0x4A, 0x55, 0x68)
DARK_TEXT = RGBColor(0x1A, 0x20, 0x2C)
MUTED = RGBColor(0x71, 0x80, 0x96)

LEVEL_COLORS = {
    "高风险": ("C53030", "FFF5F5"),
    "中风险": ("B7791F", "FFFFF0"),
    "低风险": ("2B6CB0", "EBF8FF"),
}

FONT_CN = "Microsoft YaHei"


def set_run_font(run, size_pt: float = 10.0, bold: bool = False, color: RGBColor = DARK_TEXT, name: str = FONT_CN) -> None:
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.font.color.rgb = color
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), name)
    rfonts.set(qn("w:hAnsi"), name)
    rfonts.set(qn("w:eastAsia"), name)
    rfonts.set(qn("w:cs"), name)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top: int = 80, bottom: int = 80, left: int = 120, right: int = 120) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color: str = "CBD5E0") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_bottom_border(paragraph, color: str = "1B365D", sz: str = "12") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def add_section_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    set_run_font(r, size_pt=12.5, bold=True, color=NAVY)
    add_bottom_border(p, color="CBD5E0", sz="6")


def validate_risk_ids(risks: list[dict[str, Any]]) -> list[str]:
    issues: list[str] = []
    if not risks:
        return issues
    ids = [int(r.get("id", -1)) for r in risks]
    expected = list(range(1, len(risks) + 1))
    if ids != expected:
        issues.append(f"风险提示序号不连续或未从1开始: 实际={ids}, 期望={expected}")
    return issues


def build_risk_memo(spec: dict[str, Any], output_docx: Path, doc_type: str) -> dict[str, Any]:
    risks: list[dict[str, Any]] = spec.get("risks", [])
    numbering_issues = validate_risk_ids(risks)

    doc = Document()
    # Page margins
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)
        # Footer
        fp = section.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run(f"《{spec.get('contract_name', '合同')}》{doc_type} · 仅供委托方内部决策参考")
        set_run_font(fr, size_pt=8.0, color=MUTED)

    # Clean document properties
    doc.core_properties.author = "合同审查律师"
    doc.core_properties.last_modified_by = "合同审查律师"
    doc.core_properties.title = f"《{spec.get('contract_name', '合同')}》{doc_type}"
    doc.core_properties.comments = ""

    # Header Banner Title
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tp.paragraph_format.space_before = Pt(4)
    tp.paragraph_format.space_after = Pt(2)
    tr_sub = tp.add_run("合同审查交付文件")
    set_run_font(tr_sub, size_pt=9.5, color=SLATE)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(12)
    tr = title_p.add_run(f"《{spec.get('contract_name', '未命名合同')}》{doc_type}")
    set_run_font(tr, size_pt=18, bold=True, color=NAVY)
    add_bottom_border(title_p, color="1B365D", sz="18")

    # Metadata table
    meta_rows = [
        ("合同名称", spec.get("contract_name", ""), "审查日期", spec.get("review_date", "")),
        ("委托方角色", spec.get("client_role", "待确认"), "起草方立场", spec.get("drafting_party", "待确认")),
        ("总体风险评级", spec.get("overall_risk", "中风险"), "基础信息核验", spec.get("verification_status", "部分待人工核验")),
    ]
    mt = doc.add_table(rows=len(meta_rows), cols=4)
    mt.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(mt)
    col_widths = [Cm(2.9), Cm(5.4), Cm(2.9), Cm(5.4)]
    for r_idx, row_vals in enumerate(meta_rows):
        row = mt.rows[r_idx]
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            cell.width = col_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, 70, 70, 100, 100)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            if c_idx in (0, 2):
                set_cell_shading(cell, "EDF2F7")
                r = p.add_run(str(val))
                set_run_font(r, size_pt=9.5, bold=True, color=NAVY)
            else:
                if r_idx == 2 and c_idx == 1 and str(val) in LEVEL_COLORS:
                    fg_hex, bg_hex = LEVEL_COLORS[str(val)]
                    set_cell_shading(cell, bg_hex)
                    r = p.add_run(str(val))
                    set_run_font(
                        r,
                        size_pt=9.5,
                        bold=True,
                        color=RGBColor.from_string(fg_hex),
                    )
                else:
                    r = p.add_run(str(val))
                    set_run_font(r, size_pt=9.5, color=DARK_TEXT)

    # 1. Executive Summary
    add_section_heading(doc, "一、核心结论与签约建议")
    exec_sum = spec.get("executive_summary", "")
    if exec_sum:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.45
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(exec_sum)
        set_run_font(r, size_pt=10.0)
    sign_rec = spec.get("signing_recommendation", "")
    if sign_rec:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.45
        p.paragraph_format.space_after = Pt(4)
        r1 = p.add_run("签约建议：")
        set_run_font(r1, size_pt=10.0, bold=True, color=NAVY)
        r2 = p.add_run(sign_rec)
        set_run_font(r2, size_pt=10.0)

    # 2. Risk Summary Table
    add_section_heading(doc, "二、风险汇总清单")
    headers = ["序号", "涉及条款", "风险等级", "核心问题", "处理状态"]
    st = doc.add_table(rows=1 + len(risks), cols=5)
    st.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(st)
    s_widths = [Cm(1.3), Cm(2.8), Cm(2.0), Cm(7.5), Cm(3.0)]
    for c_idx, h in enumerate(headers):
        cell = st.rows[0].cells[c_idx]
        cell.width = s_widths[c_idx]
        set_cell_shading(cell, "1B365D")
        set_cell_margins(cell, 80, 80, 90, 90)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in (0, 2) else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        set_run_font(r, size_pt=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))

    for idx, risk in enumerate(risks, start=1):
        row = st.rows[idx]
        level = risk.get("level", "中风险")
        fg_hex, bg_hex = LEVEL_COLORS.get(level, ("4A5568", "F7FAFC"))
        vals = [
            str(risk.get("id", idx)),
            risk.get("clause", ""),
            level,
            risk.get("title", ""),
            risk.get("status", "已在审查版修改"),
        ]
        for c_idx, val in enumerate(vals):
            cell = row.cells[c_idx]
            cell.width = s_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, 65, 65, 85, 85)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in (0, 2) else WD_ALIGN_PARAGRAPH.LEFT
            if c_idx == 2:
                set_cell_shading(cell, bg_hex)
                r = p.add_run(val)
                set_run_font(r, size_pt=9.0, bold=True, color=RGBColor.from_string(fg_hex))
            else:
                if idx % 2 == 0:
                    set_cell_shading(cell, "F7FAFC")
                r = p.add_run(val)
                set_run_font(r, size_pt=9.0, color=DARK_TEXT)

    # 3. Detailed Risk Items
    add_section_heading(doc, "三、主要风险分析与实务修改建议")
    for risk in risks:
        rid = risk.get("id", "")
        level = risk.get("level", "中风险")
        fg_hex, bg_hex = LEVEL_COLORS.get(level, ("4A5568", "F7FAFC"))

        hp = doc.add_paragraph()
        hp.paragraph_format.space_before = Pt(9)
        hp.paragraph_format.space_after = Pt(3)
        hp.paragraph_format.keep_with_next = True
        r_num = hp.add_run(f"{rid}. ")
        set_run_font(r_num, size_pt=10.5, bold=True, color=NAVY)
        r_lvl = hp.add_run(f"【{level}】")
        set_run_font(r_lvl, size_pt=10.0, bold=True, color=RGBColor.from_string(fg_hex))
        r_t = hp.add_run(risk.get("title", ""))
        set_run_font(r_t, size_pt=10.5, bold=True, color=DARK_TEXT)

        details = [
            ("涉及条款", risk.get("clause", "")),
            ("风险分析", risk.get("analysis", "")),
            ("修改建议", risk.get("suggestion", "")),
        ]
        if risk.get("linked_clauses"):
            details.append(("关联联动", risk["linked_clauses"]))

        dt = doc.add_table(rows=len(details), cols=2)
        dt.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(dt, border_color="E2E8F0")
        for r_i, (label, content) in enumerate(details):
            row = dt.rows[r_i]
            c0, c1 = row.cells[0], row.cells[1]
            c0.width = Cm(2.4)
            c1.width = Cm(14.2)
            set_cell_shading(c0, bg_hex if r_i == 0 else "F7FAFC")
            set_cell_margins(c0, 55, 55, 85, 85)
            set_cell_margins(c1, 55, 55, 100, 100)
            p0 = c0.paragraphs[0]
            p0.paragraph_format.space_after = Pt(0)
            rl = p0.add_run(label)
            set_run_font(rl, size_pt=9.0, bold=True, color=SLATE)
            p1 = c1.paragraphs[0]
            p1.paragraph_format.line_spacing = 1.38
            p1.paragraph_format.space_after = Pt(0)
            rc = p1.add_run(str(content))
            set_run_font(rc, size_pt=9.5, color=DARK_TEXT)

    # 4. Pending Verifications
    pending = spec.get("pending_verifications", [])
    if pending:
        add_section_heading(doc, "四、基础信息与资信待核验清单")
        vt = doc.add_table(rows=1 + len(pending), cols=3)
        vt.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(vt)
        v_widths = [Cm(7.2), Cm(3.0), Cm(6.4)]
        for c_idx, h in enumerate(["待核验事项", "当前状态", "建议核验渠道"]):
            cell = vt.rows[0].cells[c_idx]
            cell.width = v_widths[c_idx]
            set_cell_shading(cell, "EDF2F7")
            set_cell_margins(cell, 65, 65, 85, 85)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(h)
            set_run_font(r, size_pt=9.0, bold=True, color=NAVY)
        for i, item in enumerate(pending, start=1):
            row = vt.rows[i]
            for c_idx, val in enumerate(
                [item.get("item", ""), item.get("status", "待人工核验"), item.get("channel", "官方公示平台/原件核验")]
            ):
                cell = row.cells[c_idx]
                cell.width = v_widths[c_idx]
                set_cell_margins(cell, 55, 55, 85, 85)
                p = cell.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(str(val))
                set_run_font(r, size_pt=9.0, color=DARK_TEXT)

    # 5. Operational Notes
    notes = spec.get("operational_notes", [])
    if notes:
        add_section_heading(doc, "五、签约及履约操作提示")
        for idx, note in enumerate(notes, start=1):
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.4
            p.paragraph_format.space_after = Pt(3)
            r = p.add_run(f"（{idx}）{note}")
            set_run_font(r, size_pt=9.5, color=DARK_TEXT)

    # 6. Disclaimer
    disclaimer = spec.get(
        "disclaimer",
        "本意见基于委托方提供的合同文本及截至审查日的现行法律法规出具，仅供内部决策及谈判参考。"
        "未在附件中提供的事实材料或尚未经官方渠道核验的主体资信信息，请于正式签约前核实确认。",
    )
    add_section_heading(doc, "六、声明")
    dp = doc.add_paragraph()
    dp.paragraph_format.line_spacing = 1.38
    dr = dp.add_run(disclaimer)
    set_run_font(dr, size_pt=9.0, color=SLATE)

    output_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_docx))

    return {
        "output_docx": str(output_docx),
        "risk_count": len(risks),
        "numbering_issues": numbering_issues,
        "high_count": sum(1 for r in risks if r.get("level") == "高风险"),
        "medium_count": sum(1 for r in risks if r.get("level") == "中风险"),
        "low_count": sum(1 for r in risks if r.get("level") == "低风险"),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="生成格式化《合同风险提示/法律意见书》.docx")
    parser.add_argument("--spec-json", required=True, help="风险提示结构化 JSON 文件")
    parser.add_argument("--output-docx", required=True, help="输出 .docx 路径")
    parser.add_argument("--doc-type", choices=["风险提示", "法律意见书"], default=None, help="覆盖文档类型")
    args = parser.parse_args()

    spec_path = Path(args.spec_json).expanduser().resolve()
    if not spec_path.is_file():
        print(f"ERROR: 风险提示 JSON 不存在: {spec_path}", file=sys.stderr)
        return 1

    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    doc_type = args.doc_type or spec.get("doc_type") or "风险提示"
    out_path = Path(args.output_docx).expanduser().resolve()

    report = build_risk_memo(spec, out_path, doc_type)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if not report["numbering_issues"] else 2


if __name__ == "__main__":
    raise SystemExit(main())
