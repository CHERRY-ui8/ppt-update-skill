# Investment PPT Updater Skill

## Purpose

Use this skill when the user wants to update an existing investment presentation PPTX by keeping the original template style and replacing its old company content with content from a new source report, usually a PDF, Word document, Excel file, or Markdown file.

Typical use case:

- **Input template**: an existing PPTX presentation for Company A.
- **Input source**: an investment value analysis report for Company B.
- **Output**: a new PPTX using Company A presentation style but Company B content.

Example:

- Template PPTX: `input/template.pptx` (e.g., 国寿养老投价报告模板)
- Source PDF: `input/source_report.pdf` (e.g., 惠科股份投价报告)
- Output PPTX: `output/updated_presentation.pptx`

## Core Principle

**Do not simply copy text from the source report into the PowerPoint.**

Always perform the full 7-step pipeline:

1. **Source extraction** — extract structured content from the source report.
2. **Template inspection** — analyze the template PPTX structure per slide.
3. **Slide role identification** — classify each slide's purpose.
4. **Content mapping** — map template slides to source content.
5. **Replacement planning** — define exact operations before editing.
6. **PPTX update** — apply changes programmatically.
7. **QA check** — verify output quality and completeness.

The final presentation **must** preserve the style, layout, colors, typography, master slides, recurring headers, footers, charts, and visual hierarchy of the template PPTX as much as possible.

## Required Inputs

The working directory should contain:

- `input/template.pptx` — the template presentation
- `input/source_report.pdf` — the source investment report (or `.docx`, `.xlsx`, `.md`)
- Optional: `input/task.md` — task-specific instructions
- Optional: `input/company_info.md` — supplementary company info
- Optional: `input/financial_data.xlsx` — supplementary financial data

If filenames differ, normalize them or ask the user for confirmation.

## Required Outputs

Generate:

- `output/updated_presentation.pptx` — the updated presentation
- `output/qa_report.md` — quality assurance report

Also create intermediate files:

- `intermediate/source_report.md` — extracted source content
- `intermediate/template_structure.json` — template analysis
- `intermediate/content_mapping.md` — slide-level content mapping
- `intermediate/replacement_plan.json` — exact replacement operations

## Workflow

### Step 1: Read Task

Read `input/task.md` if available. Identify:

- target company name (新公司)
- old company name (旧公司)
- output filename
- required number of slides
- whether to preserve slide count
- special instructions

If missing, infer from filenames and document contents. If still unclear, ask the user.

### Step 2: Extract Source Content

If the source is a PDF, run the extraction script:

```bash
python .claude/skills/investment-ppt-updater/scripts/extract_pdf.py \
  input/source_report.pdf \
  intermediate/source_report.md
```

If the extracted text is garbled (scan/dual-column PDF), manually clean and restructure it into a structured summary in `intermediate/source_report.md`.

Capture at least:

| Field | Description |
|-------|-------------|
| company_full_name | 公司全称 |
| company_short_name | 公司简称 |
| stock_code | 股票代码（如有） |
| industry | 所属行业 |
| main_business | 主营业务 |
| business_model | 商业模式 |
| investment_highlights | 核心投资亮点 |
| market_position | 市场地位 |
| competitive_advantages | 竞争优势 |
| industry_trends | 行业趋势 |
| products_services | 主要产品或服务 |
| customer_segments | 客户群体 |
| revenue_breakdown | 收入结构 |
| profitability | 盈利能力 |
| growth_drivers | 增长驱动因素 |
| valuation_analysis | 估值分析 |
| peer_comparison | 同业比较 |
| fundraising_use | 募资用途（如适用） |
| risk_factors | 风险因素 |
| financial_data | 重要财务数据 |

Rules:

- **Do not invent missing facts.**
- Mark unknown fields as `待补充`.
- Preserve numeric values exactly when extracted.
- Include page references if available.

### Step 3: Inspect Template PPTX

Run the template inspection script:

```bash
python .claude/skills/investment-ppt-updater/scripts/inspect_pptx.py \
  input/template.pptx \
  intermediate/template_structure.json
```

For each slide, identify:

- slide number
- slide title
- apparent slide role
- old company references
- main text placeholders
- tables
- charts
- images
- speaker notes if any
- recurring header/footer content
- candidate fields to replace

Each slide should be classified into one of these roles:

| Role | Description |
|------|-------------|
| `cover` | 封面 |
| `disclaimer` | 免责声明 |
| `table_of_contents` | 目录 |
| `company_overview` | 公司概况 |
| `investment_highlights` | 投资亮点 |
| `industry_analysis` | 行业分析 |
| `business_model` | 商业模式 |
| `product_or_service` | 产品/服务 |
| `financial_analysis` | 财务分析 |
| `valuation_analysis` | 估值分析 |
| `peer_comparison` | 同业比较 |
| `risk_factors` | 风险因素 |
| `conclusion` | 结论 |
| `appendix` | 附录 |
| `unknown` | 待识别 |

### Step 4: Build Content Mapping

Review `intermediate/template_structure.json` alongside `intermediate/source_report.md` and create `intermediate/content_mapping.md`.

For each slide, define:

- what original content means
- what new source content should replace it
- which fields should be updated
- which elements should be preserved
- which elements should be marked as `待补充`

Example mapping:

```markdown
## Slide 3: 公司概况

Template role: company_overview

Replace:
- 国寿养老 company overview -> 惠科股份 company overview
- original business description -> 惠科股份主营业务
- original establishment / shareholder info -> 惠科股份对应信息 if available

Preserve:
- title position
- left-side info card layout
- bottom footer
- color palette
```

### Step 5: Generate Replacement Plan

Create `intermediate/replacement_plan.json`.

The plan should specify exact operations. Each operation includes:

| Field | Description |
|-------|-------------|
| `slide_number` | slide index (1-based) |
| `element_type` | `text`, `table`, `chart`, `footer` |
| `old_text` | exact original text to find |
| `new_text` | replacement text |
| `confidence` | `high`, `medium`, `low` |
| `source_reference` | where the new text came from |
| `notes` | any additional context |

Format:

```json
{
  "target_company": "惠科股份",
  "old_company": "国寿养老",
  "output": "output/updated_presentation.pptx",
  "operations": [
    {
      "slide_number": 1,
      "element_type": "text",
      "old_text": "国寿养老",
      "new_text": "惠科股份",
      "confidence": "high",
      "source_reference": "source_report.md",
      "notes": "封面公司名称替换"
    }
  ]
}
```

**Important: Do not execute PPT editing until the replacement plan is complete and confirmed.**

### Step 6: Update PPTX

Run the update script:

```bash
python .claude/skills/investment-ppt-updater/scripts/update_pptx.py \
  input/template.pptx \
  intermediate/replacement_plan.json \
  output/updated_presentation.pptx
```

Rules:

- Preserve existing slide dimensions.
- Preserve slide order unless instructed otherwise.
- Preserve layout and styling.
- Reuse existing text boxes whenever possible.
- Avoid changing decorative shapes.
- Keep font size and color unless text overflow requires adjustment.
- For long text, summarize to fit the existing placeholder.
- For tables, update cell values while preserving table style.
- For charts, update embedded chart data if technically possible; otherwise replace nearby textual descriptions and note limitation in QA report.
- **Never delete disclaimers unless explicitly instructed.**

### Step 7: QA Check

Run the QA check script:

```bash
python .claude/skills/investment-ppt-updater/scripts/qa_check.py \
  output/updated_presentation.pptx \
  output/qa_report.md \
  "<old_company_terms>" \
  "<target_company_terms>"
```

Example:

```bash
python .claude/skills/investment-ppt-updater/scripts/qa_check.py \
  output/updated_presentation.pptx \
  output/qa_report.md \
  "国寿养老,国寿,养老" \
  "惠科股份,惠科"
```

Manually verify the QA report covers:

- output file exists
- slide count
- old company name residuals
- target company name occurrence
- missing fields marked as `待补充`
- possible text overflow
- broken tables
- charts that could not be updated
- files generated
- assumptions made

## Editing Guidelines

### Preserve Style

The template style has priority over generating new designs. Preserve:

- master slide
- page size
- theme colors
- fonts
- title positions
- recurring footer
- logo placement
- chart style
- table style
- disclaimer structure

### Content Compression

The source report may be long. Convert content into PPT-ready language:

- headings
- short bullets
- insight-first statements
- tables
- metrics cards
- concise risk factors

**Avoid long paragraphs.** Each slide should convey one core idea.

### Financial and Valuation Data

For financial data:

- preserve units
- preserve years
- do not convert unless necessary
- do not invent missing years
- mark unavailable fields as `待补充`

For valuation data:

- use the methodology and assumptions from the source report
- if valuation conclusion is absent, mark as `待补充`
- **do not fabricate** target price, market cap, PE, PB, EV/EBITDA, or valuation ranges

### Company Name Replacement

Always check and replace variants of the old company name, including:

- full name
- short name
- abbreviations
- stock code
- subsidiaries if obviously template-specific

**But do not replace** names that appear in historical comparison or peer benchmark context unless the mapping requires it.

### Critical: Understand Before Replacing

Do not do simple string replacement blindly. For example:

> ❌ Wrong: "国寿养老拥有长期养老金管理经验" → "惠科股份拥有长期养老金管理经验"
>
> This creates a factual error.

> ✅ Correct: Replace the entire sentence with content from the source PDF:
> "惠科股份聚焦半导体显示面板及相关显示终端业务……"

Always understand what role the original text plays in the slide, then find the appropriate replacement from the source.

### Safety

- Do not browse the internet unless the user explicitly requests external verification.
- Use only the provided documents by default.
- Do not include confidential source text verbatim beyond what is needed for the PPT.

## Completion Message

After finishing, report:

- generated PPTX path
- QA report path
- key warnings
- any fields that need manual completion
- list of charts/tables that could not be fully updated
- pages recommended for manual review

## Scripts Reference

All scripts are located at `.claude/skills/investment-ppt-updater/scripts/`.

| Script | Purpose | Usage |
|--------|---------|-------|
| `extract_pdf.py` | Extract PDF text to Markdown | `python extract_pdf.py <input.pdf> <output.md>` |
| `inspect_pptx.py` | Analyze PPTX structure to JSON | `python inspect_pptx.py <input.pptx> <output.json>` |
| `update_pptx.py` | Apply replacement plan to PPTX | `python update_pptx.py <template.pptx> <plan.json> <output.pptx>` |
| `qa_check.py` | QA check on generated PPTX | `python qa_check.py <input.pptx> <report.md> <old_terms> <target_terms>` |

Install dependencies:

```bash
pip install -r .claude/skills/investment-ppt-updater/scripts/requirements.txt
```
