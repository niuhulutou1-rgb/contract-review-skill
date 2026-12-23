#!/usr/bin/env python3
"""Create a completely original, anonymized demo contract (.docx) with realistic
commercial & legal traps for portfolio showcase and end-to-end testing."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT = "Microsoft YaHei"


def _font(run, size: float = 10.5, bold: bool = False) -> None:
    run.font.name = FONT
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor(0x1A, 0x20, 0x2C)
    rpr = run._r.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for k in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(k), FONT)


def add_p(doc: Document, text: str, size: float = 10.5, bold: bool = False, align=WD_ALIGN_PARAGRAPH.LEFT, space_after: float = 5) -> None:
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.4
    r = p.add_run(text)
    _font(r, size, bold)


def build_demo_contract(out_path: Path) -> None:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(2.2)
        sec.bottom_margin = Cm(2.2)
        sec.left_margin = Cm(2.4)
        sec.right_margin = Cm(2.4)
    doc.core_properties.author = "示例客户"
    doc.core_properties.last_modified_by = "示例客户"

    add_p(doc, "软件技术咨询服务合同（示例脱敏版）", size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    add_p(doc, "合同编号：DEMO-2026-001", size=9.5, align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=8)

    add_p(doc, "甲方（委托方）：星辰科技有限公司")
    add_p(doc, "统一社会信用代码：待补充")
    add_p(doc, "法定代表人：张某    住所地：XX省XX市高新区科技路10号")
    add_p(doc, "乙方（服务方）：云帆信息技术有限公司")
    add_p(doc, "统一社会信用代码：待补充")
    add_p(doc, "法定代表人：李某    住所地：XX省XX市滨江区创新大道88号", space_after=10)

    add_p(doc, "鉴于甲方拟进行企业内部数据中台建设，委托乙方提供软件系统定制开发及技术咨询服务，经友好协商，达成如下协议：", space_after=8)

    add_p(doc, "第一条 服务内容与范围", bold=True)
    add_p(doc, "1.1 乙方应按照甲方要求提供数据中台需求调研、架构设计、定制开发及上线咨询服务，具体功能清单及技术指标详见附件一《技术需求说明书》。")
    add_p(doc, "1.2 未经甲方书面同意，乙方不得将本合同项下核心工作转包或分包给第三方。")

    add_p(doc, "第二条 合同价款与支付方式", bold=True)
    add_p(doc, "2.1 本合同含税总价为人民币500,000元（大写：伍拾万元整）。除本合同明确约定外，甲方无需支付其他任何费用。")
    add_p(doc, "2.2 付款节点如下表所示：")

    tbl = doc.add_table(rows=4, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["付款批次", "比例与金额", "付款条件"]
    rows_data = [
        ("首付款", "30%（150,000元）", "合同生效后7个工作日内支付"),
        ("中期款", "40%（200,000元）", "测试环境部署完成后支付"),
        ("尾款", "30%（150,000元）", "上线运行满30日且验收合格后支付"),
    ]
    for c_i, h in enumerate(headers):
        p = tbl.rows[0].cells[c_i].paragraphs[0]
        r = p.add_run(h)
        _font(r, 9.5, True)
    for r_i, vals in enumerate(rows_data, start=1):
        for c_i, val in enumerate(vals):
            p = tbl.rows[r_i].cells[c_i].paragraphs[0]
            r = p.add_run(val)
            _font(r, 9.5, False)

    add_p(doc, "2.3 乙方收款后提供收据。")

    add_p(doc, "第三条 交付与验收", bold=True)
    add_p(doc, "3.1 乙方应于2027年3月31日前完成全部系统交付。")
    add_p(doc, "3.2 系统上线后由甲方进行测试验收，如甲方在收到交付物后未提出书面意见，则视为验收合格。")

    add_p(doc, "第四条 质保与运维支持", bold=True)
    add_p(doc, "4.1 乙方自交付之日起提供6个月免费缺陷修复服务，响应时间按行业惯例执行。")

    add_p(doc, "第五条 知识产权归属", bold=True)
    add_p(doc, "5.1 本合同履行过程中形成的所有成果（包括源代码、设计文档及通用技术工具）的知识产权均归乙方所有，甲方仅享有内部非独占使用权。")

    add_p(doc, "第六条 保密义务", bold=True)
    add_p(doc, "6.1 双方应对在履行本合同过程中获知的对方商业秘密和技术资料予以保密，未经书面同意不得向第三方披露。")

    add_p(doc, "第七条 合同变更与解除", bold=True)
    add_p(doc, "7.1 乙方可根据自身业务安排随时解除本合同，且已收取款项不予退还。")
    add_p(doc, "7.2 一方解除本合同的，不影响第八条违约责任的适用。")

    add_p(doc, "第八条 违约责任", bold=True)
    add_p(doc, "8.1 任何一方违反本合同约定的，应向守约方赔偿一切损失。")
    add_p(doc, "8.2 甲方逾期付款的，每逾期一日按合同总价的1%向乙方支付违约金，且上不封顶。")

    add_p(doc, "第九条 争议解决", bold=True)
    add_p(doc, "9.1 因本合同引起的任何争议，由双方友好协商解决；协商不成的，提交当地仲裁委员会仲裁，或向双方所在地人民法院提起诉讼。")

    add_p(doc, "第十条 通知与送达", bold=True)
    add_p(doc, "10.1 双方日常沟通可通过微信或电子邮件进行。")

    add_p(doc, "第十一条 其他约定", bold=True)
    add_p(doc, "11.1 本合同自双方盖章之日起生效，一式两份，双方各执一份。")

    p_sig = doc.add_paragraph()
    p_sig.paragraph_format.space_before = Pt(18)
    _font(p_sig.add_run("甲方（盖章）：星辰科技有限公司              乙方（盖章）：云帆信息技术有限公司"))
    p_sig2 = doc.add_paragraph()
    _font(p_sig2.add_run("授权代表签字：__________________              授权代表签字：__________________"))
    p_sig3 = doc.add_paragraph()
    _font(p_sig3.add_run("签署日期：2026年12月  日                      签署日期：2026年12月  日"))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    print(f"OK: 示例待审合同已生成 -> {out_path}")


if __name__ == "__main__":
    target = Path(__file__).resolve().parent / "demo-contract-raw.docx"
    build_demo_contract(target)
