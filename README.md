# Element-based｜要素式起诉状

## 简介

Element-based 为“要素式起诉状”标准范本（67 类案由）提供自动填充能力，产出供当事人或律师审核后提交的 `.docx` 草案。
使用方式：在 Agent 中加载本 skill，描述案情，AI agent 自动提取当事人信息与诉讼要素并调用填充脚本生成正式文书。

Agent 工作流（含询问策略、要素提取规范、关键区分）详见 [SKILL.md](./SKILL.md)。

---

## 依赖

**运行时（必须）**

- Python 3.8+
- `python-docx`（`pip install python-docx`）

**构建时（仅重建模板时需要，普通用户无需关心）**

- Windows + Microsoft Word（用于 `.doc` → `.docx` 转换）
- `pywin32`（可选；当需要通过 Python 脚本无头调用 Word COM 时使用）

---

## 目录结构

```
element-based/
├── SKILL.md                    # Skill 入口：agent 工作流与规范
├── references/
│   ├── intake-extraction.md    # 数据提取指南
│   ├── key-distinctions.md     # 关键概念区分
│   └── filling-guide.md        # 填写规范
├── assets/
│   ├── template_index.json     # 67 类案由索引（file/category/text_keys/checkbox_groups/required）
│   └── templates/              # 67 个 .docx 模板（已 token 化）
└── scripts/
    ├── fill_engine.py           # 核心填充引擎（token 替换，格式保留）
    ├── fill_complaint.py        # CLI 入口
    ├── dump_structure.py        # 诊断：打印模板内所有 token
    └── build_*.py / build_convert.ps1  # 构建管道（开发用，非运行时依赖）
```

---

## 使用

### 填充命令（绝对路径）

```bash
python "<SKILL_DIR>/scripts/fill_complaint.py" \
  --template "<SKILL_DIR>/assets/templates/<file>" \
  --values "<values.json>" \
  --out "<结果.docx>"
```

- `<SKILL_DIR>` 为本 skill 安装目录，例如 `~/.workbuddy/skills/element-based`
- `<file>` 取自 `<SKILL_DIR>/assets/template_index.json` 中对应案由的 `file` 字段

### values JSON 格式

```json
{
  "text": {
    "原告.自然人.姓名": "张三",
    "原告.自然人.出生日期": "1980-01-01",
    "原告.自然人.民族": "汉",
    "原告.自然人.联系电话": "138xxxxxxxx",
    "原告.自然人.住所地": "XX省XX市XX区XX路XX号",
    "被告.自然人.姓名": "李四",
    "claims.完整表述": "请求法院判令被告偿还借款本金人民币50000元及利息。",
    "facts.完整表述": "原被告系朋友关系，2023年1月被告向原告借款50000元……",
    "facts.请求依据": "《民法典》第667条、第676条"
  },
  "checkboxes": {
    "原告.自然人.性别": "男"
  },
  "party_types": {
    "原告": "自然人",
    "被告": "自然人",
    "第三人": "无"
  }
}
```

**注意**：键名因案由而异。以上为拆分型模板（当事人分自然人/法人两套）示例；不拆分的模板（如离婚纠纷）使用裸键 `原告.姓名`。**每次必须先读取 `template_index.json` 中目标案由的 `text_keys`/`checkbox_groups` 确认实际键名**。对于拆分型模板，`party_types` 应明确填写每个已出现的当事人类型：`自然人`、`法人` 或 `非法人组织`；第三人不存在时填 `无`。填充时会删除另一类型的整行当事人信息及第三人的两类信息行。经常居住地、证件号码固定另起一行；所有表格单元格中的全部段落都会清除左缩进、右缩进和首行缩进，使用完整单元格宽度，表格大标题保持居中，且不缩小原字号。自然人的住所地/经常居住地及法人、非法人组织的住所地（主要办事机构所在地）/注册地或登记地仅有一项时自动同步；两项均有且不同则保持原值。具状人（签字、签章）与日期固定分两行、右对齐显示。

成功时输出类似：`filled 12 paragraph(s) → 结果.docx`

---

## 覆盖范围（务必如实）

| 范围 | 数量 | 可用程度 | 说明 |
|------|------|----------|------|
| **全部模板** | **67 类** | **完整端到端可用** | 所有模板均已按表格结构完整 token 化：当事人（自然人/法人分列、互不串填）、诉讼请求/事实与理由各要素项、`claims.完整表述`/`facts.完整表述`/`facts.请求依据`、调解意愿 checkbox groups、`具状人`/`日期` 落款均可填充 |

各模板的实际键名因案由而异——**消费方必须读取 `template_index.json` 中目标案由的 `text_keys` / `checkbox_groups`**，不可跨模板假设键名。

**已知注意事项**：
- 部分要素键名可能较长或将多个要素语义合并为一键（确定性填充，不影响使用）；个别 checkbox 选项标签因范本模板原行将标签+空格+checkbox 打包，可能含噪声字符——均以 `template_index.json` 列出的实际选项为准。
- 范本模板单元格尺寸和跨页版式是固有排版，不能擅自缩小或调整；产出后建议人工打开 `.docx` 核对视觉版式。

---

## 重建模板（构建管道）

> `_build/` 与 `tests/` 为开发专用目录，**不包含在已部署的 skill 内**。

按顺序执行以下步骤：

1. `python scripts/build_fetch_manifest.py` — 抓取范本来源目录页，生成 `_build/manifest.json`
2. `python scripts/build_download.py` — 按 manifest 下载原始 `.doc`/`.docx` 文件到 `_build/`
3. **转换 `.doc` → `.docx`**（二选一）：
   - **交互式 PowerShell**（推荐）：在普通 PowerShell 窗口中运行 `scripts/build_convert.ps1`（通过 Word COM 批量转换；注意：在沙箱/无头环境下通过 `powershell.exe -File` 调用会挂起，必须在交互式会话中运行）
   - **Python win32com**（备选，可无头）：调用 `win32com.client.Dispatch("Word.Application")` 逐文件转换，与 `build_convert.ps1` 等效
4. `python scripts/build_preprocess.py` — 幂等；调用 `build_tokenize2.tokenize_table_aware` 将模板按表格结构 token 化（`{{T:key}}`/`{{C:group=option}}`），跳过已处理文件，通过 `extract_index` 重新推导索引，保留 `category`/`required`
5. `python scripts/build_apply_category.py` — 补全分类信息
6. `python scripts/build_selfcheck.py` — 验证所有模板可被正常加载与解析，报告问题

---

## 修订某个案由的 token（Refinement Guide）

如需调整已有模板的 token 化结果（例如范本源更新了原始文件）：

1. **检查现有 token**：`python scripts/dump_structure.py "<SKILL_DIR>/assets/templates/<file>"` — 打印全部 token 及上下文
2. **重新 token 化**：`python scripts/build_preprocess.py`（幂等，调用 `build_tokenize2.tokenize_table_aware`，仅更新改动文件）
3. **验证索引**：`python scripts/build_selfcheck.py` — 验证所有模板可被正常加载与解析
4. **增加或更新端到端测试**：参照 `tests/test_e2e_full_fill.py` 中的测试样式，为修改的模板更新填充测试

---

## 免责

本 skill 提供参考，不构成法律意见。
