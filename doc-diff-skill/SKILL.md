---
name: doc-diff
description: >-
  Compare two documents, files, spreadsheets, PDFs, or directories and produce a structured Chinese difference report.
  Use when the user asks to compare files, find document differences, generate a diff report, inspect version changes,
  analyze contract/legal wording changes, create an HTML comparison report, or build a web page/tool based on document
  comparison logic. Trigger examples include 对比文件, 文档区别, 差异报告, 版本变化, compare files, and diff documents.
---

# Doc Diff

Compare two files or folders and present the result as a structured Chinese report. Prefer an HTML report when the user needs a shareable, visual, or web-ready output.

## Workflow

1. Confirm the user provided two accessible paths.
2. Identify the input type: `.docx`, plain text/code/data files, PDF, Excel, or directory.
3. Use the matching comparison method below.
4. Generate a Chinese report with enough context for each change.
5. For important contracts or legal/business documents, add risk analysis for changes to amounts, dates, obligations, scope, liability, and termination terms.

## DOCX Comparison

Use `scripts/docx_compare.py` for `.docx` files.

Do not rely only on `python-docx` paragraph text extraction for files that may contain Word Track Changes. `python-docx` can skip `<w:ins>` and `<w:del>` content, producing incomplete final text. The bundled script includes:

- `accept_all_revisions()` to programmatically accept Track Changes before text extraction.
- `detect_track_changes()` to detect revision markup.
- Paragraph alignment with `SequenceMatcher` and character-level diff.
- Table comparison by cell.
- Change classification for numbers, symbols, wording, and formatting-like differences.
- Risk labels and a visual HTML report.

Execution pattern:

1. Copy or edit `scripts/docx_compare.py` in the active workspace.
2. Set `FILE_A`, `FILE_B`, and `OUTPUT_HTML`.
3. Ensure `python-docx` and `lxml` are available.
4. Run the script and inspect the HTML output.
5. Return the HTML report path and summarize the highest-risk changes.

## Other File Types

For plain text, Markdown, CSV, JSON, XML, code, and similar files, use a unified diff first:

```bash
diff -u file_a file_b
```

Use whitespace-tolerant diff when formatting-only noise is high:

```bash
diff -u -b -B file_a file_b
```

Use side-by-side diff when the user asks for parallel comparison:

```bash
diff -y --width=120 file_a file_b
```

For PDFs, extract readable text first, then compare by paragraph or section. Preserve page references when available.

For Excel files, compare workbook structure first, then compare sheet names, row/column dimensions, formulas, and cell values. Use a Python spreadsheet library such as `openpyxl` or `pandas` when available.

For directories, start with:

```bash
diff -rq dir_a/ dir_b/
```

Then inspect changed files with the appropriate file-level method.

## Report Requirements

Write reports in Chinese unless the user asks otherwise.

Use these visual semantics in HTML reports:

- Additions: green highlight with `+`.
- Deletions: red highlight, strikethrough when useful, with `-`.
- Modifications: show before and after text, with character-level highlighting when practical.
- Risk: `高风险`, `中风险`, `低风险`.

Always call out symbol-level differences such as `%`, `‰`, currency symbols, punctuation in legal clauses, decimal places, and date formats. Small symbol changes can materially alter contract meaning.

## Web Page Or Tool Creation

When the user asks to create a web page, web app, or local tool based on this skill:

1. Treat `scripts/docx_compare.py` as the source comparison engine for `.docx`.
2. Build a practical interface with two file inputs, compare action, progress/error states, summary metrics, risk filters, a change list, and an HTML report preview/download.
3. Keep the first screen as the usable comparison tool, not a marketing landing page.
4. Preserve the same Chinese report semantics and risk categories from this skill.
5. If the app cannot safely process files in-browser, create a local backend endpoint that runs the comparison script and returns the generated report.

## Delivery

Return the generated report path, summarize the most important changes, and mention any limitations such as unreadable PDFs, unsupported binary files, missing dependencies, or comparison noise from formatting.
