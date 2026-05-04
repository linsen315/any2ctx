---
name: any2ctx
description: |
  Universal document-to-AI-context bridge. Extracts text from doc, docx, pdf, ppt, pptx, xlsx, csv, json, html, rtf, md and 30+ formats with AI-optimized output.

  Use this skill when you need to:
  - Read document content that Claude cannot natively open (.docx, .pdf, .pptx, .xlsx)
  - Extract text from documents for AI analysis, summarization, or translation
  - Read CJK documents (Chinese, Japanese, Korean) with correct encoding
  - Sample or truncate long documents to fit context budgets
  - Convert documents to clean text for use in AI coding tools

  Triggers: "read this file", "read doc", "read pdf", "extract text from", "what does this file say", "读取文件", "读文件", "读doc", "读pdf", "读ppt", "查看文件内容", "提取文字", "文件里写了什么", "这个文件内容是什么".

  Supports: .doc, .docx, .pdf, .ppt, .pptx, .xls, .xlsx, .txt, .csv, .md, .html, .htm, .json, .xml, .rtf, .log, .ini, .cfg, .yaml, .yml, .toml, .sql, .py, .js, .ts, .java, .c, .cpp, .h, .css, .sh, .bat, .r
---

# any2ctx: Universal Document-to-AI Bridge

Extract text from any document format for AI consumption. One command, any format, AI-optimized output.

## Quick Start

```bash
python E:/any2ctx/any2ctx.py "C:\path\to\file.docx"
```

## Usage Examples

### Read any document
```bash
python E:/any2ctx/any2ctx.py report.docx
python E:/any2ctx/any2ctx.py paper.pdf
python E:/any2ctx/any2ctx.py presentation.pptx
python E:/any2ctx/any2ctx.py data.xlsx
```

### Context-budget-aware reading
```bash
python E:/any2ctx/any2ctx.py thesis.pdf --budget 6000
python E:/any2ctx/any2ctx.py spec.docx --sample 2000+500
python E:/any2ctx/any2ctx.py large_doc.pdf --outline
```

### Format detection
```bash
python E:/any2ctx/any2ctx.py unknown_file --probe
```

## Key Features

1. **AI-Optimized Output** — auto-strips page numbers, repeated headers, divider noise
2. **Context Budget Intelligence** — `--budget`, `--sample`, `--outline`, `--tables`
3. **CJK-First Encoding** — chardet detection + GBK/GB2312/GB18030/Big5 fallback chain
4. **Pipe-Aware** — auto-detects pipe mode, outputs clean text without metadata wrappers
5. **Format Auto-Probe** — magic-byte detection for files without extensions

## Notes
- Legacy `.doc` and `.ppt` require Microsoft Word/PowerPoint (COM automation on Windows)
- PDF extraction uses pdfplumber primary, PyPDF2 fallback
- Token estimates are approximate: ~4 chars per token for Claude/GPT

## Dependencies
```
python-docx python-pptx pdfplumber PyPDF2 openpyxl striprtf chardet pywin32
```
