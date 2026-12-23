#!/usr/bin/env python3
"""Initialize a standardized, version-isolated contract review workspace.

Creates:
  <output-dir>/<contract-name>-审查工作区-<date>/
    ├── 01-原合同/
    ├── 02-律师审查版/
    ├── 03-清洁定稿版/
    ├── 04-风险提示与法律意见书/
    ├── 05-沟通记录/基础信息核实表.md
    └── work/
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from datetime import datetime
from pathlib import Path


def sanitize_filename(name: str) -> str:
    """Remove filesystem-unsafe characters from a contract name."""
    for ch in ['/', '\\', ':', '*', '?', '"', '<', '>', '|']:
        name = name.replace(ch, '_')
    return name.strip().strip('《》【】')


def build_artifact_names(contract_name: str, date_str: str, doc_type: str = "风险提示") -> dict[str, str]:
    safe = sanitize_filename(contract_name)
    return {
        "original": f"【{safe}】-原合同-{date_str}.docx",
        "reviewed": f"【{safe}】-律师审查版-{date_str}.docx",
        "clean": f"【{safe}】-清洁定稿版-{date_str}.docx",
        "risk_memo": f"【{safe}】-{doc_type}-{date_str}.docx",
    }


def render_intake_checklist(
    contract_name: str,
    date_str: str,
    stance: str,
    party_role: str,
    deadline: str,
    contract_type: str,
) -> str:
    our_checked = "x" if stance == "our_draft" else " "
    cp_checked = "x" if stance == "counterparty_draft" else " "
    std_checked = "x" if stance == "standard_template" else " "
    formatted_date = f"{date_str[:4]}-{date_str[4:6]}-{date_str[6:8]}" if len(date_str) == 8 else date_str

    return f"""# 合同审查核心基础信息核实表

> **说明**：请于正式修改条款前完成本表核实。凡尚未通过官方渠道核验的事项，不得主观推断，必须在《风险提示》中列为“待人工核验项”。

## 一、项目与版本信息

| 项目 | 填写内容 |
| :--- | :--- |
| 合同名称 | {contract_name} |
| 审查日期 | {formatted_date} |
| 要求交付时间 | {deadline or "待确认"} |
| 我方客户 / 交易角色 | {party_role or "待确认"} |
| 合同起草方 | [{our_checked}] 我方起草（主场）  [{cp_checked}] 对方初稿（客场）  [{std_checked}] 行业标准/监管模板 |
| 合同类型（路由） | {contract_type or "待识别"} |
| 原始文件是否已归档 | [x] 是（已复制至 01-原合同/） |
| 是否包含历史修订/批注/附件 | [ ] 无  [ ] 有（请说明：________） |

## 二、合同主体基础信息核实（需对照营业执照/官方公示核验）

| 核查项 | 甲方 | 乙方 | 其他方（如有） |
| :--- | :--- | :--- | :--- |
| 营业执照全称 | [ ] 待核验 | [ ] 待核验 | [ ] 不适用 |
| 统一社会信用代码（18位） | [ ] 待核验 | [ ] 待核验 | [ ] 不适用 |
| 登记状态（存续/在业等） | [ ] 待核验 | [ ] 待核验 | [ ] 不适用 |
| 法定代表人 / 执行事务合伙人 | [ ] 待核验 | [ ] 待核验 | [ ] 不适用 |
| 注册地址 | [ ] 待核验 | [ ] 待核验 | [ ] 不适用 |
| 有效送达地址与邮箱 | [ ] 待核验 | [ ] 待核验 | [ ] 不适用 |
| 签约资质/特殊许可（如需要） | [ ] 待核验 | [ ] 待核验 | [ ] 不适用 |

## 三、签约授权、内部程序与涉诉/资信核查

- [ ] **签约人授权核验**：非法定代表人签约的，已取得有效《授权委托书》（核验授权范围、期限、金额上限、签字/公章效力）。
- [ ] **内部决议程序**：涉及对外担保、关联交易、股权转让、重大资产处置的，已核验董事会/股东会决议及章程限制。
- [ ] **涉诉与被执行排查**（国家企业信用信息公示系统 / 中国执行信息公开网 / 中国裁判文书网 / 企查查 / 天眼查）：
  - [ ] 经营异常名录 / 严重违法失信名单
  - [ ] 被执行人 / 失信被执行人 / 限制高消费
  - [ ] 重大未决诉讼、仲裁或行政处罚
  - [ ] 股权出质、动产抵押或资产冻结记录
- [ ] **交易背景补充确认**：是否存在口头承诺、前期意向书、补充协议或既有框架协议。

## 四、审查尺度确认

- [ ] **最小化修改**：对方初稿默认最小化修订，仅处理实质风险与明确瑕疵。
- [ ] **修订模式与批注**：所有删改保留痕迹，重要修改附三段式批注（理由 / 风险 / 建议）。
- [ ] **去 AI 痕迹**：修订作者统一为中性职业身份，正文与批注杜绝 AI 套话。
"""


def main() -> int:
    parser = argparse.ArgumentParser(description="初始化合同审查标准化工作区")
    parser.add_argument("--contract-name", required=True, help="合同简称或名称（不含书名号）")
    parser.add_argument("--input-docx", required=True, help="原始待审合同 .docx 路径")
    parser.add_argument("--output-dir", required=True, help="审查工作区父目录")
    parser.add_argument("--date", default=datetime.now().strftime("%Y%m%d"), help="日期 YYYYMMDD")
    parser.add_argument(
        "--stance",
        choices=["our_draft", "counterparty_draft", "standard_template"],
        default="counterparty_draft",
        help="起草方立场",
    )
    parser.add_argument("--party-role", default="", help="我方角色，如 甲方/买方/委托方")
    parser.add_argument("--deadline", default="", help="要求交付时间")
    parser.add_argument("--contract-type", default="", help="合同类型（对照 references/contracts/INDEX.md）")
    parser.add_argument("--doc-type", choices=["风险提示", "法律意见书"], default="风险提示", help="附件3类型")
    args = parser.parse_args()

    input_path = Path(args.input_docx).expanduser().resolve()
    if not input_path.is_file():
        print(f"ERROR: 原始合同文件不存在: {input_path}", file=sys.stderr)
        return 1

    safe_name = sanitize_filename(args.contract_name)
    workspace_dir = Path(args.output_dir).expanduser().resolve() / f"{safe_name}-审查工作区-{args.date}"

    subdirs = {
        "original": workspace_dir / "01-原合同",
        "reviewed": workspace_dir / "02-律师审查版",
        "clean": workspace_dir / "03-清洁定稿版",
        "risk_memo": workspace_dir / "04-风险提示与法律意见书",
        "comms": workspace_dir / "05-沟通记录",
        "work": workspace_dir / "work",
    }
    for d in subdirs.values():
        d.mkdir(parents=True, exist_ok=True)

    names = build_artifact_names(safe_name, args.date, args.doc_type)
    original_dst = subdirs["original"] / names["original"]
    shutil.copy2(input_path, original_dst)

    checklist_path = subdirs["comms"] / "基础信息核实表.md"
    checklist_path.write_text(
        render_intake_checklist(
            contract_name=safe_name,
            date_str=args.date,
            stance=args.stance,
            party_role=args.party_role,
            deadline=args.deadline,
            contract_type=args.contract_type,
        ),
        encoding="utf-8",
    )

    result = {
        "workspace_dir": str(workspace_dir),
        "contract_name": safe_name,
        "date": args.date,
        "stance": args.stance,
        "party_role": args.party_role,
        "deadline": args.deadline,
        "doc_type": args.doc_type,
        "paths": {
            "original": str(original_dst),
            "reviewed": str(subdirs["reviewed"] / names["reviewed"]),
            "clean": str(subdirs["clean"] / names["clean"]),
            "risk_memo": str(subdirs["risk_memo"] / names["risk_memo"]),
            "checklist": str(checklist_path),
            "work_dir": str(subdirs["work"]),
        },
        "filenames": names,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
