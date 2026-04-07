---
name: excel-financial-analyst
description: Leia e analise planilhas Excel (.xlsx, .xlsm, .xls) encontradas na pasta do projeto, extraindo estrutura, sinais financeiros e contexto de negócio para responder como um analista financeiro. Use quando Codex precisar inspecionar arquivos Excel do workspace, resumir desempenho financeiro, comparar realizado vs. orçamento ou forecast, identificar tendências de receita/custo/caixa, detectar riscos e anomalias, ou transformar dados de planilhas em uma análise executiva.
---

# Excel Financial Analyst

## Overview

Use this skill to inspect Excel workbooks in the current project, extract a structured view of the tabs and columns, and then write an analyst-style financial assessment grounded in the workbook contents.

Prioritize evidence from the files. Separate direct observations from inferred business conclusions.

## Workflow

1. Locate the relevant workbook files in the project.
2. Run `scripts/extract_excel_financial_context.py` against the project root or a narrower folder.
3. Read the generated report before opening large workbooks manually.
4. Use `references/financial-analysis-framework.md` to shape the narrative.
5. Answer with executive language, quantified findings, caveats, and next actions.

## Quick Start

Run the extractor from the skill directory or by absolute path.

```bash
python scripts/extract_excel_financial_context.py --project-root .
```

Write the report to a file when the workbook set is large.

```bash
python scripts/extract_excel_financial_context.py --project-root . --output excel-financial-context.md
```

Narrow profiling when there are many files or very wide tabs.

```bash
python scripts/extract_excel_financial_context.py --project-root . --max-files 3 --max-columns 8
```

Emit JSON only when another tool or script needs structured output.

```bash
python scripts/extract_excel_financial_context.py --project-root . --json
```

## Analysis Rules

Treat the extractor output as the first-pass map of the workbook set.

- Use the workbook and sheet summaries to decide which tabs deserve deeper inspection.
- Call out the exact columns or tabs that support each important conclusion.
- When the extractor identifies `actual-vs-budget` or `trend` signals, convert them into business commentary.
- If the workbook has obvious finance columns but weak labels, inspect the sheet manually before concluding.
- If no Excel files are found, say that clearly and ask for the file location only after checking the workspace.

## Interpretation Guidance

Default to a finance-business lens.

- Explain what the dataset most likely represents: budget, P&L, forecast, cash flow, sales mix, expenses, or another operating view.
- Comment on scale, concentration, direction of change, and variance drivers.
- Quantify the largest absolute and percentage changes when possible.
- Distinguish facts from hypotheses when labels are ambiguous.
- Mention data-quality limits that weaken confidence, such as sparse tabs, mixed units, repeated headers, or missing periods.

## Manual Follow-up Triggers

Open the workbook or specific tabs manually when any of these happen:

- The extractor reports errors loading a workbook or sheet.
- A sheet looks important but has generic headers like `Unnamed: 0`.
- There are formulas, merged cells, or formatting conventions that may hide the real header row.
- The user asks for a detailed conclusion on one file, one sheet, or one business question.

## Output Style

Structure the answer like a concise financial analyst note unless the user requests a different format.

1. Executive summary
2. Key findings
3. Trend or variance interpretation
4. Risks and data-quality caveats
5. Recommended next checks

## Resources

### scripts/extract_excel_financial_context.py

Scan the project recursively for `.xlsx`, `.xlsm`, and `.xls` files, skip common dependency/build directories, and profile workbook tabs into a markdown or JSON report.

The script highlights:
- Workbook and sheet inventory
- Row and column counts
- Column profiles and sample values
- Numeric summary signals
- Actual versus budget comparisons when compatible columns exist
- Basic period-over-period trend signals when a date-like column is present

### references/financial-analysis-framework.md

Read this file after running the extractor when you need help framing the final analysis, choosing which metrics to emphasize, or deciding which risks and caveats to surface.
