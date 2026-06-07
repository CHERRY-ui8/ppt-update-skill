# Investment PPT Updater Skill

**template.pptx + source_report.pdf → updated_presentation.pptx**

将投价报告 PDF 内容迁移到现有 PPTX 模板，保留模板版式、配色、母版、图表风格。

## 项目结构

```
.
├── .claude/skills/investment-ppt-updater/
│   ├── SKILL.md              ← Skill 定义（AI Agent 指令）
│   └── scripts/
│       ├── extract_pdf.py     ← PDF 文本提取
│       ├── inspect_pptx.py    ← PPTX 结构分析
│       ├── update_pptx.py     ← PPTX 内容替换
│       ├── qa_check.py        ← QA 质量检查
│       └── requirements.txt   ← Python 依赖
├── input/                     ← 放模板和源报告
│   ├── template.pptx
│   ├── source_report.pdf
│   └── task.md
├── intermediate/              ← 中间产物
├── output/                    ← 输出产物
│   ├── updated_presentation.pptx
│   └── qa_report.md
└── README.md
```

## 使用流程

### 1. 安装依赖

```bash
pip install -r .claude/skills/investment-ppt-updater/scripts/requirements.txt
```

### 2. 放文件

将模板 PPTX 和源报告 PDF 放入 `input/` 目录：

```
input/template.pptx       ← 国寿养老投价报告模板
input/source_report.pdf   ← 惠科股份投价报告
input/task.md             ← 任务说明（可选）
```

### 3. 执行 Skill

在 Claude Code 中说：

```
请使用 investment-ppt-updater skill 完成 PPT 更新任务。
```

或手动分步执行：

```bash
# 步骤1: 提取 PDF
python .claude/skills/investment-ppt-updater/scripts/extract_pdf.py

# 步骤2: 分析模板
python .claude/skills/investment-ppt-updater/scripts/inspect_pptx.py

# 步骤3-5: AI 生成映射和替换计划（在 Claude Code 中完成）
# 步骤6: 执行替换
python .claude/skills/investment-ppt-updater/scripts/update_pptx.py

# 步骤7: QA 检查
python .claude/skills/investment-ppt-updater/scripts/qa_check.py
```

## 核心原则

1. **保留模板样式** — 不破坏版式、配色、母版
2. **理解后再替换** — 不是机械全文替换，而是理解段落角色后替换
3. **不编造数据** — 财务和估值数据必须来自源报告，没有就写"待补充"
4. **先计划后执行** — 先生成 replacement_plan，确认后再编辑 PPTX
