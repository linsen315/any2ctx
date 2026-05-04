#!/usr/bin/env python3
"""
any2ctx — Bridge any document into AI context. One command.

Extracts clean, AI-optimized text from .doc, .docx, .pdf, .ppt, .pptx,
.xlsx, .html, .rtf, .csv, .json, .xml, .txt, .md, and 25+ code/config formats.

Designed for vibecoding: no more "open → select all → copy → paste → clean."
"""

import sys
import os
import json
import subprocess
import argparse
import io
import re
import struct
from pathlib import Path

# ── console encoding (windows) ──────────────────────────────────────
if sys.platform == 'win32':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

IS_PIPE = not sys.stdout.isatty()
VERSION = "1.0.0"


# ══════════════════════════════════════════════════════════════════════
# ENCODING ENGINE (CJK-first)
# ══════════════════════════════════════════════════════════════════════

def detect_encoding(file_path: str):
    """Returns (encoding, confidence). CJK-aware chain with chardet."""
    try:
        import chardet
        with open(file_path, 'rb') as f:
            raw = f.read()
        result = chardet.detect(raw)
        enc = result.get('encoding', 'utf-8') or 'utf-8'
        conf = result.get('confidence', 0.5)
        if enc and 'gb' in enc.lower():
            enc = 'gbk'
        return enc, conf
    except ImportError:
        return 'utf-8', 0.0


def read_text(file_path: str, enc_override: str = None):
    """Read plain text. Returns (content, encoding_used)."""
    if enc_override:
        chain = [enc_override]
    else:
        detected, conf = detect_encoding(file_path)
        chain = [detected, 'utf-8', 'gbk', 'gb2312', 'gb18030', 'big5', 'latin-1']

    tried = set()
    for enc in chain:
        if enc in tried:
            continue
        tried.add(enc)
        try:
            with open(file_path, 'r', encoding=enc) as f:
                return f.read(), enc
        except (UnicodeDecodeError, LookupError):
            continue

    with open(file_path, 'r', encoding='utf-8', errors='replace') as f:
        return f.read(), 'utf-8 (replace)'


# ══════════════════════════════════════════════════════════════════════
# FORMAT READERS
# ══════════════════════════════════════════════════════════════════════

def _docx(path: str) -> str:
    import docx
    doc = docx.Document(path)
    out = []
    for p in doc.paragraphs:
        if p.style.name.startswith('Heading') and p.text.strip():
            level = p.style.name.replace('Heading ', '').replace('Heading', '1')
            out.append("\n%s %s" % ('#' * int(level), p.text.strip()))
        elif p.text.strip():
            out.append(p.text.strip())
    for t in doc.tables:
        for row in t.rows:
            row_text = [c.text.strip() for c in row.cells]
            if any(row_text):
                out.append(' | '.join(row_text))
    return '\n'.join(out)


def _doc(path: str) -> str:
    """Legacy .doc via win32com, with PowerShell COM fallback."""
    abs_path = os.path.abspath(path)
    try:
        import pythoncom, win32com.client
        pythoncom.CoInitialize()
        word = None
        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(abs_path, ReadOnly=True)
            text = doc.Content.Text
            doc.Close(SaveChanges=0)
            return text
        finally:
            if word:
                word.Quit()
                pythoncom.CoUninitialize()
    except (ImportError, Exception):
        pass

    # PowerShell COM fallback
    safe = abs_path.replace("'", "''")
    ps = (
        "$w=New-Object -ComObject Word.Application;"
        "$w.Visible=$false;"
        "$d=$w.Documents.Open('%s');"
        "$t=$d.Content.Text;"
        "$d.Close($false);"
        "$w.Quit();"
        "[IO.File]::WriteAllText('%s.tmp',$t,[Text.Encoding]::UTF8)"
    ) % (safe, safe)
    subprocess.run(['powershell', '-NoProfile', '-Command', ps],
                   capture_output=True, timeout=60, check=True)
    tmp = abs_path + '.tmp'
    if os.path.exists(tmp):
        with open(tmp, 'r', encoding='utf-8-sig') as f:
            content = f.read()
        os.remove(tmp)
        return content
    return "[ERROR] .doc requires Microsoft Word."


def _pdf(path: str) -> str:
    try:
        import pdfplumber
        lines = []
        with pdfplumber.open(path) as pdf:
            for i, p in enumerate(pdf.pages):
                text = p.extract_text()
                if text:
                    lines.append("\n-- Page %d --" % (i + 1))
                    lines.append(text)
        return '\n'.join(lines)
    except Exception:
        pass
    try:
        import PyPDF2
        reader = PyPDF2.PdfReader(path)
        lines = []
        for i, p in enumerate(reader.pages):
            t = p.extract_text()
            if t:
                lines.append("\n-- Page %d --" % (i + 1))
                lines.append(t)
        return '\n'.join(lines)
    except Exception as e:
        return "[ERROR] PDF read failed: %s" % e


def _pptx(path: str) -> str:
    from pptx import Presentation
    prs = Presentation(path)
    lines = []
    for i, slide in enumerate(prs.slides):
        lines.append("\n-- Slide %d --" % (i + 1))
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    if para.text.strip():
                        lines.append(para.text.strip())
            if shape.has_table:
                for row in shape.table.rows:
                    row_text = [c.text.strip() for c in row.cells]
                    if any(row_text):
                        lines.append(' | '.join(row_text))
    return '\n'.join(lines)


def _ppt(path: str) -> str:
    """Legacy .ppt via win32com, with PowerShell COM fallback."""
    abs_path = os.path.abspath(path)
    try:
        import pythoncom, win32com.client
        pythoncom.CoInitialize()
        ppt = None
        try:
            ppt = win32com.client.DispatchEx("PowerPoint.Application")
            ppt.Visible = False
            prs = ppt.Presentations.Open(abs_path, ReadOnly=True)
            lines = []
            for i, slide in enumerate(prs.Slides):
                lines.append("\n-- Slide %d --" % (i + 1))
                for shape in slide.Shapes:
                    if shape.HasTextFrame:
                        t = shape.TextFrame.TextRange.Text.strip()
                        if t:
                            lines.append(t)
            prs.Close()
            return '\n'.join(lines)
        finally:
            if ppt:
                ppt.Quit()
                pythoncom.CoUninitialize()
    except (ImportError, Exception):
        pass

    # PowerShell COM fallback
    safe = abs_path.replace("'", "''")
    ps = (
        "$p=New-Object -ComObject PowerPoint.Application;"
        "$p.Visible=$false;"
        "$prs=$p.Presentations.Open('%s');"
        "$L=@();"
        "for($i=0;$i -lt $prs.Slides.Count;$i++){"
        "  $L+='-- Slide '+($i+1)+' --';"
        "  foreach($s in $prs.Slides.Item($i+1).Shapes){"
        "    if($s.HasTextFrame){"
        "      $t=$s.TextFrame.TextRange.Text.Trim();"
        "      if($t){$L+=$t}"
        "    }"
        "  }"
        "};"
        "$prs.Close();$p.Quit();"
        "[IO.File]::WriteAllLines('%s.tmp',$L,[Text.Encoding]::UTF8)"
    ) % (safe, safe)
    subprocess.run(['powershell', '-NoProfile', '-Command', ps],
                   capture_output=True, timeout=60, check=True)
    tmp = abs_path + '.tmp'
    if os.path.exists(tmp):
        with open(tmp, 'r', encoding='utf-8-sig') as f:
            content = f.read()
        os.remove(tmp)
        return content
    return "[ERROR] .ppt requires Microsoft PowerPoint."


def _xlsx(path: str) -> str:
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    lines = []
    for name in wb.sheetnames:
        ws = wb[name]
        lines.append("\n-- Sheet: %s --" % name)
        for row in ws.iter_rows(values_only=True):
            row_text = [str(c).strip() if c is not None else '' for c in row]
            if any(row_text):
                lines.append(' | '.join(row_text))
    wb.close()
    return '\n'.join(lines)


def _html(path: str) -> str:
    from html.parser import HTMLParser
    content, _ = read_text(path)

    class Txt(HTMLParser):
        def __init__(self):
            super().__init__()
            self.out, self.skip = [], False

        def handle_starttag(self, tag, attrs):
            if tag in ('script', 'style', 'noscript'):
                self.skip = True

        def handle_endtag(self, tag):
            if tag in ('script', 'style', 'noscript'):
                self.skip = False

        def handle_data(self, data):
            if not self.skip and data.strip():
                self.out.append(data.strip())

    ext = Txt()
    ext.feed(content)
    return '\n'.join(ext.out)


def _rtf(path: str) -> str:
    from striprtf.striprtf import rtf_to_text
    content, _ = read_text(path)
    return rtf_to_text(content)


def _csv(path: str) -> str:
    import csv
    content, _ = read_text(path)
    lines = [' | '.join(row) for row in csv.reader(io.StringIO(content))]
    return '\n'.join(lines)


def _json(path: str) -> str:
    content, _ = read_text(path)
    data = json.loads(content)
    return json.dumps(data, indent=2, ensure_ascii=False)


# ── reader registry ──────────────────────────────────────────────────

READERS = {
    '.docx': (_docx, 'Word Document'),
    '.doc': (_doc, 'Word (Legacy)'),
    '.pdf': (_pdf, 'PDF'),
    '.pptx': (_pptx, 'PowerPoint'),
    '.ppt': (_ppt, 'PowerPoint (Legacy)'),
    '.xlsx': (_xlsx, 'Excel'),
    '.xlsm': (_xlsx, 'Excel'),
    '.html': (_html, 'HTML'), '.htm': (_html, 'HTML'),
    '.rtf': (_rtf, 'Rich Text'),
    '.csv': (_csv, 'CSV'), '.tsv': (_csv, 'CSV'),
    '.json': (_json, 'JSON'),
    '.xml': (lambda p: read_text(p)[0], 'XML'),
}

TEXT_EXTS = {
    '.txt', '.md', '.log', '.ini', '.cfg', '.toml',
    '.yaml', '.yml', '.py', '.js', '.ts', '.jsx', '.tsx',
    '.java', '.c', '.cpp', '.h', '.hpp', '.css', '.scss',
    '.sh', '.bash', '.zsh', '.bat', '.ps1', '.r', '.sql',
    '.go', '.rs', '.swift', '.kt', '.rb', '.lua', '.tex',
}

HEADING_PATTERN = re.compile(
    r'^(?:第[一二三四五六七八九十\d]+[章节]|'
    r'(?:Abstract|Introduction|Method|Result|Discussion|Conclusion|'
    r'Reference|Appendix|Background|Related Work|Experiment|Summary|'
    r'目[录次]|摘[要]|引[言论]|结[论语]|参考[文资]|致[谢]|附[录])|'
    r'[一二三四五六七八九十]、|'
    r'\d+[.、]|'
    r'[（(][一二三四五六七八九十\d]+[)）])',
    re.IGNORECASE
)

NOISE_PATTERNS = [
    re.compile(r'^[-\s=_]{10,}$'),
    re.compile(r'^第?\s*\d+\s*页\s*$'),
    re.compile(r'^\d+\s*/\s*\d+\s*$'),
    re.compile(r'^Page\s+\d+$', re.IGNORECASE),
    re.compile(r'^Confidential$', re.IGNORECASE),
    re.compile(r'^Draft\b', re.IGNORECASE),
    re.compile(r'^\S+\.(docx?|pdf|pptx?|xlsx?)$', re.IGNORECASE),
]


# ══════════════════════════════════════════════════════════════════════
# AI OUTPUT OPTIMIZER
# ══════════════════════════════════════════════════════════════════════

def est_tokens(text: str) -> int:
    """Rough token estimate: ~4 chars per token for Claude/GPT."""
    return max(1, len(text) // 4)


def optimize_output(text: str) -> str:
    """Clean output for AI consumption: dedup, denoise, structural markers."""
    lines = text.split('\n')
    cleaned = []
    prev = None
    blank_streak = 0

    for line in lines:
        stripped = line.strip()
        if not stripped:
            blank_streak += 1
            continue

        # noise filter
        if any(p.match(stripped) for p in NOISE_PATTERNS):
            continue

        # dedup consecutive identical lines
        if stripped == prev:
            continue

        # structural marker enhancement
        if HEADING_PATTERN.match(stripped) and not stripped.startswith('--'):
            cleaned.append('')
            cleaned.append('-- %s --' % stripped)
            prev = stripped
            blank_streak = 0
            continue

        cleaned.append(stripped)
        prev = stripped
        blank_streak = 0

    return '\n'.join(cleaned)


def trim_at_boundary(text: str, max_chars: int) -> str:
    """Truncate at paragraph boundary, not mid-word."""
    if len(text) <= max_chars:
        return text

    cut = text[:max_chars]
    last_break = max(
        cut.rfind('\n\n'), cut.rfind('\n'),
        cut.rfind('. '), cut.rfind('。')
    )
    if last_break > max_chars * 0.5:
        cut = text[:last_break + 1]

    trimmed_chars = len(text) - len(cut)
    trimmed_toks = est_tokens(text[len(cut):])
    cut += "\n\n[... %s chars / ~%s tokens truncated]" % (
        "{:,}".format(trimmed_chars), "{:,}".format(trimmed_toks)
    )
    return cut


# ══════════════════════════════════════════════════════════════════════
# FORMAT PROBE (magic bytes)
# ══════════════════════════════════════════════════════════════════════

MAGIC_SIGS = [
    (b'%PDF', '.pdf'),
    (b'PK\x03\x04', '.docx/.pptx/.xlsx (ZIP container)'),
    (b'{\\rtf', '.rtf'),
    (b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1', '.doc/.ppt (OLE compound document)'),
    (b'<?xml', '.xml'),
]


def probe_format(file_path: str) -> str:
    """Detect format by magic bytes."""
    try:
        with open(file_path, 'rb') as f:
            head = f.read(8)
        for sig, fmt in MAGIC_SIGS:
            if head.startswith(sig):
                return fmt
        try:
            head.decode('utf-8')
            return 'text (UTF-8 compatible)'
        except UnicodeDecodeError:
            return 'binary (unknown)'
    except Exception as e:
        return "unreadable (%s)" % e


# ══════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════

def read_file(file_path: str, max_chars: int = 0, enc_override: str = None):
    """Read a file and return (content, metadata_dict)."""
    path = Path(file_path)
    meta = {'name': path.name, 'path': str(path.absolute()), 'ok': False}

    if not path.exists():
        return "[ERROR] File not found: %s" % file_path, meta

    stat = path.stat()
    meta['size_bytes'] = stat.st_size
    if stat.st_size < 1024 * 1024:
        meta['size_human'] = "%.1f KB" % (stat.st_size / 1024)
    else:
        meta['size_human'] = "%.1f MB" % (stat.st_size / (1024 * 1024))

    ext = path.suffix.lower()

    # ── registered readers ──
    if ext in READERS:
        reader_fn, fmt_name = READERS[ext]
        meta['format'] = fmt_name
        meta['engine'] = reader_fn.__name__
        try:
            content = reader_fn(file_path)
            meta['ok'] = True
        except Exception as e:
            return "[ERROR] %s read failed: %s" % (fmt_name, e), meta

    # ── plain text ──
    elif ext in TEXT_EXTS:
        content, enc = read_text(file_path, enc_override=enc_override)
        meta['format'] = 'Text (%s)' % ext
        meta['encoding'] = enc
        meta['ok'] = True

    # ── fallback: try as plain text ──
    else:
        try:
            content, enc = read_text(file_path, enc_override=enc_override)
            meta['format'] = 'Unknown (%s) -> treated as text' % ext
            meta['encoding'] = enc
            meta['ok'] = True
        except Exception:
            return ("[ERROR] Unsupported format: %s\n"
                    "Try: any2ctx %s --probe" % (ext, file_path)), meta

    # ── post-processing ──
    content = optimize_output(content)
    meta['est_tokens'] = est_tokens(content)
    meta['chars'] = len(content)

    if max_chars > 0 and len(content) > max_chars:
        content = trim_at_boundary(content, max_chars)
        meta['truncated'] = True

    return content, meta


def main():
    parser = argparse.ArgumentParser(
        description='any2ctx v%s - Bridge any document into AI context.' % VERSION,
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Modes:
  any2ctx report.docx                Read document (AI-optimized output)
  any2ctx thesis.pdf --budget 6000   Limit to ~6000 tokens
  any2ctx spec.docx --outline        Extract headings only
  any2ctx data.xlsx --sample 2000+500  First 2000 + last 500 chars
  any2ctx report.pptx --json         Machine-readable JSON output
  any2ctx unknown.dat --probe        Detect file format
  any2ctx paper.pdf --pipe           Clean text (no metadata wrapper)
  any2ctx doc.doc --encoding gbk     Force encoding (for CJK files)

Formats: .doc .docx .pdf .ppt .pptx .xlsx .xlsm .csv .tsv
         .html .htm .rtf .json .xml .txt .md .log
         .ini .cfg .toml .yaml .yml + 25+ code formats
        """
    )
    parser.add_argument('file', help='Path to the file to read')

    g = parser.add_mutually_exclusive_group()
    g.add_argument('--budget', type=int, metavar='TOKENS',
                   help='Limit output to ~TOKENS tokens (1 token ~ 4 chars)')
    g.add_argument('--max-chars', type=int, default=0, metavar='N',
                   help='Limit output to N characters')
    g.add_argument('--sample', metavar='HEAD[+TAIL]',
                   help='Extract HEAD chars + optionally TAIL chars (e.g. 2000+500)')
    g.add_argument('--outline', action='store_true',
                   help='Extract headings / section titles only')
    g.add_argument('--tables', action='store_true',
                   help='Extract tables only')

    parser.add_argument('--json', action='store_true',
                        help='Output as JSON')
    parser.add_argument('--pipe', action='store_true',
                        help='Force plain-text output (no metadata)')
    parser.add_argument('--info', action='store_true',
                        help='Show file metadata only')
    parser.add_argument('--probe', action='store_true',
                        help='Show format detection result and exit')
    parser.add_argument('--encoding', metavar='ENC',
                        help='Force text encoding (e.g. gbk, utf-8)')
    parser.add_argument('--version', action='version',
                        version='any2ctx v%s' % VERSION)

    args = parser.parse_args()
    file_path = os.path.abspath(args.file) if not os.path.isabs(args.file) else args.file

    # ── --probe mode ──
    if args.probe:
        p = Path(file_path)
        if not p.exists():
            print("[ERROR] File not found: %s" % file_path)
            sys.exit(1)
        sig = probe_format(file_path)
        ext = p.suffix.lower() or '(none)'
        meta = {
            'name': p.name, 'extension': ext, 'magic_sig': sig,
            'size': "%.1f KB" % (p.stat().st_size / 1024),
            'supported': ext in READERS or ext in TEXT_EXTS
        }
        if args.json:
            print(json.dumps(meta, indent=2, ensure_ascii=False))
        else:
            print("  Name:      %s" % meta['name'])
            print("  Extension: %s" % meta['extension'])
            print("  Size:      %s" % meta['size'])
            print("  Magic:     %s" % meta['magic_sig'])
            print("  Supported: %s" % ('yes' if meta['supported'] else 'no (try --force-text or convert)'))
        return

    # ── resolve budget / sample / max-chars ──
    max_chars = args.max_chars
    if args.budget:
        max_chars = args.budget * 4

    # ── read ──
    content, meta = read_file(file_path, max_chars=max_chars, enc_override=args.encoding)

    if not meta.get('ok') and content.startswith('[ERROR]'):
        print(content, file=sys.stderr)
        sys.exit(1)

    # ── --outline mode ──
    if args.outline:
        outlines = []
        for line in content.split('\n'):
            stripped = line.strip()
            if stripped.startswith('--') or HEADING_PATTERN.match(stripped):
                outlines.append(stripped)
            elif stripped.startswith('#') or stripped.startswith('##'):
                outlines.append(stripped)
        content = '\n'.join(outlines) if outlines else '(no headings detected)'
        meta['mode'] = 'outline'

    # ── --tables mode ──
    if args.tables:
        tbl_lines = [l for l in content.split('\n') if ' | ' in l]
        content = '\n'.join(tbl_lines) if tbl_lines else '(no tables detected)'
        meta['mode'] = 'tables'

    # ── --sample mode ──
    if args.sample:
        parts = args.sample.split('+')
        head_n = int(parts[0])
        tail_n = int(parts[1]) if len(parts) > 1 else 0
        if len(content) > head_n + tail_n:
            head = content[:head_n]
            tail = content[-tail_n:] if tail_n else ''
            sep = "\n\n[... %s chars skipped]\n\n" % "{:,}".format(
                len(content) - head_n - tail_n
            )
            content = head + sep + tail
        meta['mode'] = 'sample (%s)' % args.sample

    # ── output ──
    if args.json:
        result = dict(meta)
        result['content'] = content
        print(json.dumps(result, indent=2, ensure_ascii=False, default=str))
        return

    if args.info:
        for k, v in meta.items():
            print("  %s: %s" % (k, v))
        return

    pipe_mode = IS_PIPE or args.pipe

    if not pipe_mode:
        print('<any2ctx name="%s" size="%s" est_tokens="~%s" format="%s"%s>' % (
            meta['name'],
            meta.get('size_human', '?'),
            "{:,}".format(meta.get('est_tokens', 0)),
            meta.get('format', '?'),
            ' encoding="%s"' % meta['encoding'] if meta.get('encoding') else ''
        ))

    print(content)

    if not pipe_mode:
        print('</any2ctx>')


if __name__ == '__main__':
    main()
