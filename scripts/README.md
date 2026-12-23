# `scripts/` DOCX 处理与终稿校对脚本说明

本目录包含 6 个独立可运行的 Python 脚本，仅依赖 `python-docx` 与 `lxml`（见根目录 `requirements.txt`）。分工方式为：Agent 负责风险分析、修改决策与批注内容；脚本负责在 `.docx` 底层 OOXML 中写入修订、批注、生成清洁版和意见书，并执行终稿校对。

## 安装依赖

```bash
pip3 install -r requirements.txt
```

## 脚本清单

| 脚本 | 作用 | 主要校验 |
| :--- | :--- | :--- |
| `init_review_workspace.py` | 建立 `01-原合同` 至 `05-沟通记录` 独立文件夹、按规范归档原件、生成预填 `基础信息核实表.md` | 统一四类标准文件名，避免覆盖原件 |
| `extract_contract.py` | 提取正文段落与表格单元格，分配稳定 `block_id`（`P001`、`T01_R02_C03_P001`） | 遇到已含修订的 `.docx` 按接受后生效文本提取，并列出已有批注与元数据 |
| `apply_track_changes.py` | 按 JSON 指令写入 `<w:ins>` / `<w:del>` 修订痕迹与 `word/comments.xml` | 使用 `lxml` 保留命名空间；支持跨 `<w:r>` 中文匹配与表格内修订；全局唯一修订 `w:id`；开启 `<w:trackRevisions/>`；拦截无批注的 `delete` 操作；清洗作者名与 `core.xml` 中的工具标识 |
| `generate_clean_docx.py` | 接受全部修订并清除批注、修订开关与多余元数据，输出清洁定稿版 `.docx` | 兼容 Word/WPS 人工保存的修订稿；移除 `comments*.xml` 及关系声明；回读检查确保无残留修订和批注标记 |
| `generate_risk_memo.py` | 按 JSON 数据生成排版规整的《风险提示 / 法律意见书》`.docx` | 含基础信息表、风险分级汇总表、逐项分析卡片、待核验清单和签约提示；自动校验风险序号 `1..N` 连续性 |
| `audit_final_package.py` | 人工回传终稿六项校对，并支持通过后重新生成最终版三件套 | 基于生效文本检查风险提示序号、合同条款编号、交叉引用与顺移、关联条款提醒、批注与草稿词残留、占位符与 AI 痕迹；存在阻塞项时退出码为 `2` |

## 输入 JSON 格式

`apply_track_changes.py` 与 `generate_risk_memo.py` 的输入结构遵循 [../templates/revision-spec-schema.json](../templates/revision-spec-schema.json)，示例见：

- [../examples/demo-revision-spec.json](../examples/demo-revision-spec.json)
- [../examples/demo-risk-memo.json](../examples/demo-risk-memo.json)

`apply_track_changes.py` 支持的操作类型：

- `replace`：局部替换，可选附三段式批注（生成 `<w:del>` + `<w:ins>`）。
- `insert_after`：在锚点子串后插入文本（生成 `<w:ins>`）。
- `delete`：删除指定文本（生成 `<w:del>`，必须提供 `comment` 说明理由）。
- `insert_paragraph_after`：在锚点段落后沿用原段落样式新增整段修订文本。
- `comment_only`：不修改原文，仅添加批注。

## 自动化测试

在仓库根目录运行：

```bash
python3 tests/test_pipeline.py
```

测试覆盖工作区初始化、表格及跨 Run 中文修订、无批注删除拦截、AI 作者名清洗、清洁版零残留校验、风险提示生成，以及终稿校对的正反向用例。
