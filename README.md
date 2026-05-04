# any2ctx

**Bridge any document into AI context. One command.**

> The missing `cat` for binary documents. Designed for the vibecoding era.

## Why?

Every AI coder knows this friction:

```text
1. See a .docx/.pdf that's relevant to your task
2. Double-click → wait for Word/Edge to launch (5s)
3. Ctrl+A → Ctrl+C
4. Click back to terminal / AI chat
5. Ctrl+V
6. Clean up formatting noise (page numbers, weird line breaks)
7. Check: "Did I get ALL the text?"
```

That's a ~15-second tax every time. × 30 times/day × 250 days = **31 hours/year lost to copy-paste**.

`any2ctx` collapses this into one command:

```bash
any2ctx spec.docx              # read in terminal
any2ctx paper.pdf | clip       # pipe to clipboard (Windows)
any2ctx data.xlsx --budget 4000 # AI-context-optimized extraction
```

## Quick Start

```bash
# Install
pip install -r requirements.txt

# Read anything
python any2ctx.py report.docx
python any2ctx.py paper.pdf
python any2ctx.py slides.pptx
python any2ctx.py data.xlsx

# Make it a global command (Windows PowerShell, run as admin):
# New-Item -ItemType SymbolicLink -Path "C:\Windows\System32\any2ctx.cmd" -Target "E:\any2ctx\any2ctx.cmd"
```

Or add to PATH:
```powershell
setx PATH "%PATH%;E:\any2ctx"
```

Then:
```bash
any2ctx report.docx
```

## Features

### AI-Optimized Output
No more formatting noise in your AI context. Auto-strips page numbers, repeated headers, dividers. Structure preserved with section markers. Token count estimated upfront.

```xml
<any2ctx name="paper.pdf" size="245K" est_tokens="~3,200" format="PDF">
-- Abstract --
[clean text]
-- Introduction --
[clean text]
</any2ctx>
```

### Context Budget Intelligence
```bash
any2ctx thesis.pdf --budget 6000     # Limit to ~6000 tokens
any2ctx spec.docx --outline          # Headings only
any2ctx paper.pdf --sample 2000+500  # Intro + conclusion
any2ctx data.xlsx --tables           # Tables only
```

### CJK-First Encoding
Chinese, Japanese, Korean documents detected and decoded automatically. GBK/GB2312/GB18030/Big5 fallback chain. No more "浣犲ソ" in your AI context.

### Pipe-First Design
Auto-detects pipe mode. Metadata in terminal, clean text in pipes:
```bash
any2ctx report.docx              # terminal: metadata + content
any2ctx report.docx | grep "关键词"  # pipe: pure text, no metadata
any2ctx report.docx | clip         # copy to clipboard, ready for AI chat
```

### Format Auto-Probe
```bash
any2ctx unknown_file --probe  # Shows: magic bytes, format guess, supported?
```

## Supported Formats

| Category | Extensions | Engine |
|----------|-----------|--------|
| Word | `.docx`, `.doc` | python-docx + COM |
| PDF | `.pdf` | pdfplumber / PyPDF2 |
| PowerPoint | `.pptx`, `.ppt` | python-pptx + COM |
| Excel | `.xlsx`, `.xlsm` | openpyxl |
| Web | `.html`, `.htm` | HTML text extraction |
| Rich Text | `.rtf` | striprtf |
| Data | `.json`, `.csv`, `.tsv`, `.xml` | Native |
| Text | `.txt`, `.md`, `.log`, `.ini`, `.cfg` | Auto-encoding |
| Code | `.py`, `.js`, `.ts`, `.java`, `.c`, `.cpp`, `.go`, `.rs` + 20 more | Auto-encoding |

> **Note**: Legacy `.doc` and `.ppt` require Microsoft Word/PowerPoint on Windows (COM automation).

## CLI Reference

```
any2ctx <file>                    Read document (AI-optimized)
any2ctx <file> --budget N         Limit to ~N tokens
any2ctx <file> --max-chars N      Limit to N characters
any2ctx <file> --sample HEAD+TAIL Extract beginning + end
any2ctx <file> --outline          Headings/section titles only
any2ctx <file> --tables           Tables only
any2ctx <file> --json             Machine-readable JSON output
any2ctx <file> --info             File metadata only
any2ctx <file> --probe            Detect file format
any2ctx <file> --pipe             Force clean text (no metadata)
any2ctx <file> --encoding ENC     Force encoding (e.g. gbk, utf-8)
```

## How It Works

```
┌───────────────────────────────────────────────────┐
│                    any2ctx                         │
├───────────────────────────────────────────────────┤
│  .docx / .pptx / .xlsx  →  python-docx/pptx/      │
│                              openpyxl (XML-based)  │
│  .doc / .ppt             →  win32com COM           │
│                              (w/ PowerShell fallback)│
│  .pdf                    →  pdfplumber / PyPDF2    │
│  .html                   →  html.parser            │
│  .rtf                    →  striprtf               │
│  .txt / .md / code / cfg →  chardet → GBK chain   │
│  .json / .csv            →  native Python          │
├───────────────────────────────────────────────────┤
│  AI Output Optimizer                               │
│  • noise cancellation  • structural markers        │
│  • smart truncation    • token estimation          │
│  • pipe auto-detection • encoding reporting        │
└───────────────────────────────────────────────────┘
```

## Requirements

- Python 3.9+
- `pip install -r requirements.txt`
- Windows (for `.doc`/`.ppt` COM support; all other formats cross-platform)

## Why "any2ctx"?

**any** format → **ctx** (AI context). It's pronounced "any-to-context". Because every format is just context waiting to be extracted.

## License

MIT
