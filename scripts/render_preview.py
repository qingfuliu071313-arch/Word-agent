#!/usr/bin/env python3
"""
Visual Preview Renderer for Word Documents
Renders a .docx to PDF and per-page PNG images so the AI can visually
proofread layout (fonts, spacing, tables, pagination) after edits.

Backends (auto-selected, best fidelity first):
    word        Microsoft Word via AppleScript (macOS only) — native rendering,
                identical to what the user sees in Word. Ground truth for
                font pairing / CJK layout issues.
    libreoffice LibreOffice headless — cross-platform fallback. Pagination and
                line breaking may differ slightly from Word.

Usage:
    python3 render_preview.py input.docx [--outdir DIR] [--backend auto|word|libreoffice]
                              [--pages 1-3,7] [--dpi 120] [--format png|pdf] [--json]

Examples:
    python3 render_preview.py paper.docx                     # all pages → paper_preview/
    python3 render_preview.py paper.docx --pages 1-3         # first 3 pages only
    python3 render_preview.py paper.docx --backend libreoffice --json
    python3 render_preview.py paper.docx --format pdf        # PDF only, skip PNG

Output:
    {outdir}/{stem}.pdf              rendered PDF
    {outdir}/{stem}_p001.png ...     one PNG per requested page

Exit codes: 0 = success, 1 = error.
"""

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile

RENDER_TIMEOUT = 180  # seconds per backend attempt
DEFAULT_DPI = 120     # A4 @120dpi ≈ 992x1403 px — readable for AI vision, moderate size
MAX_PAGES_DEFAULT = 20

LIBREOFFICE_CANDIDATES = [
    'soffice',
    'libreoffice',
    '/Applications/LibreOffice.app/Contents/MacOS/soffice',
    '/usr/bin/soffice',
    'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
]

# AppleScript run via `osascript - <in> <out>`; argv keeps paths safely quoted.
# Reuses the document if one with the same basename is already open in Word,
# and only closes documents this script itself opened.
WORD_APPLESCRIPT = '''
on run argv
    set inPath to item 1 of argv
    set outPath to item 2 of argv
    set inName to do shell script "basename " & quoted form of inPath
    tell application "Microsoft Word" to launch
    -- Word rejects Apple events (-1708) while still starting up; poll until ready
    set ready to false
    repeat 30 times
        try
            tell application "Microsoft Word" to count documents
            set ready to true
            exit repeat
        on error
            delay 1
        end try
    end repeat
    if not ready then error "Microsoft Word did not become ready for automation"
    tell application "Microsoft Word"
        set wasOpen to false
        set theDoc to missing value
        try
            repeat with d in documents
                if (name of d) is inName then
                    set theDoc to d
                    set wasOpen to true
                    exit repeat
                end if
            end repeat
        end try
        if theDoc is missing value then
            open POSIX file inPath
            set theDoc to active document
        end if
        save as theDoc file name outPath file format format PDF
        if not wasOpen then close theDoc saving no
    end tell
    return "ok"
end run
'''


def find_libreoffice():
    for cand in LIBREOFFICE_CANDIDATES:
        path = shutil.which(cand) or (cand if os.path.isfile(cand) else None)
        if path:
            return path
    return None


def word_available():
    if sys.platform != 'darwin':
        return False
    return os.path.isdir('/Applications/Microsoft Word.app')


def render_pdf_word(input_path, pdf_path):
    """Render via Microsoft Word AppleScript (macOS). Raises RuntimeError on failure."""
    result = subprocess.run(
        ['osascript', '-', input_path, pdf_path],
        input=WORD_APPLESCRIPT, capture_output=True, text=True, timeout=RENDER_TIMEOUT,
    )
    if result.returncode != 0 or not os.path.isfile(pdf_path):
        raise RuntimeError(f"Word render failed: {result.stderr.strip() or 'no PDF produced'}")


def render_pdf_libreoffice(input_path, pdf_path):
    """Render via LibreOffice headless. Raises RuntimeError on failure."""
    soffice = find_libreoffice()
    if not soffice:
        raise RuntimeError("LibreOffice not found (tried soffice/libreoffice/app bundle)")
    with tempfile.TemporaryDirectory(prefix='lo_render_') as tmpdir:
        # Isolated user profile avoids lock conflicts with a running LibreOffice GUI
        profile_dir = os.path.join(tmpdir, 'profile')
        result = subprocess.run(
            [soffice, '--headless', '--norestore',
             f'-env:UserInstallation=file://{profile_dir}',
             '--convert-to', 'pdf', '--outdir', tmpdir, input_path],
            capture_output=True, text=True, timeout=RENDER_TIMEOUT,
        )
        produced = os.path.join(
            tmpdir, os.path.splitext(os.path.basename(input_path))[0] + '.pdf')
        if result.returncode != 0 or not os.path.isfile(produced):
            raise RuntimeError(f"LibreOffice render failed: {result.stderr.strip() or 'no PDF produced'}")
        shutil.move(produced, pdf_path)


def parse_pages(spec, page_count):
    """Parse '1-3,7' into a sorted list of 1-based page numbers within range."""
    if not spec:
        return list(range(1, page_count + 1))
    pages = set()
    for part in spec.split(','):
        part = part.strip()
        if '-' in part:
            lo, hi = part.split('-', 1)
            pages.update(range(int(lo), int(hi) + 1))
        elif part:
            pages.add(int(part))
    return sorted(p for p in pages if 1 <= p <= page_count)


def pdf_to_pngs(pdf_path, outdir, stem, pages_spec, dpi, max_pages, warnings):
    """Convert PDF pages to PNGs. Prefers pymupdf, falls back to pdftoppm."""
    try:
        import fitz  # pymupdf
        doc = fitz.open(pdf_path)
        page_count = doc.page_count
        pages = parse_pages(pages_spec, page_count)
        if not pages_spec and len(pages) > max_pages:
            warnings.append(
                f"document has {page_count} pages; rendering first {max_pages} "
                f"(use --pages or --max-pages to override)")
            pages = pages[:max_pages]
        zoom = dpi / 72.0
        matrix = fitz.Matrix(zoom, zoom)
        files = []
        for pno in pages:
            pix = doc[pno - 1].get_pixmap(matrix=matrix)
            png_path = os.path.join(outdir, f'{stem}_p{pno:03d}.png')
            pix.save(png_path)
            files.append(png_path)
        doc.close()
        return files, page_count
    except ImportError:
        pass

    if not shutil.which('pdftoppm'):
        raise RuntimeError("neither pymupdf nor pdftoppm available for PDF→PNG "
                           "(pip install pymupdf)")
    # pdftoppm fallback: render page ranges one contiguous chunk at a time
    pdfinfo = subprocess.run(['pdfinfo', pdf_path], capture_output=True, text=True)
    page_count = 0
    for line in pdfinfo.stdout.splitlines():
        if line.startswith('Pages:'):
            page_count = int(line.split()[-1])
    pages = parse_pages(pages_spec, page_count or 9999)
    if not pages_spec and len(pages) > max_pages:
        warnings.append(f"document has {page_count} pages; rendering first {max_pages}")
        pages = pages[:max_pages]
    files = []
    for pno in pages:
        prefix = os.path.join(outdir, f'{stem}_p{pno:03d}')
        subprocess.run(['pdftoppm', '-png', '-r', str(dpi), '-f', str(pno), '-l', str(pno),
                        '-singlefile', pdf_path, prefix], check=True, timeout=RENDER_TIMEOUT)
        files.append(prefix + '.png')
    return files, page_count


def main():
    parser = argparse.ArgumentParser(description='Render .docx to PDF/PNG for visual proofing')
    parser.add_argument('input', help='Input .docx file')
    parser.add_argument('--outdir', help='Output directory (default: {input_dir}/{stem}_preview)')
    parser.add_argument('--backend', choices=['auto', 'word', 'libreoffice'], default='auto',
                        help='Render backend (default: auto = Word if available, else LibreOffice)')
    parser.add_argument('--pages', help="Pages to rasterize, e.g. '1-3,7' (default: all, capped)")
    parser.add_argument('--dpi', type=int, default=DEFAULT_DPI,
                        help=f'PNG resolution (default: {DEFAULT_DPI})')
    parser.add_argument('--max-pages', type=int, default=MAX_PAGES_DEFAULT,
                        help=f'Cap when --pages omitted (default: {MAX_PAGES_DEFAULT})')
    parser.add_argument('--format', choices=['png', 'pdf'], default='png',
                        help='png = PDF + per-page PNGs (default); pdf = PDF only')
    parser.add_argument('--json', action='store_true', help='Machine-readable JSON output')
    args = parser.parse_args()

    input_path = os.path.abspath(args.input)
    if not os.path.isfile(input_path):
        print(json.dumps({'status': 'error', 'error': f'file not found: {input_path}'})
              if args.json else f"Error: file not found: {input_path}")
        sys.exit(1)

    stem = os.path.splitext(os.path.basename(input_path))[0]
    outdir = os.path.abspath(args.outdir or os.path.join(os.path.dirname(input_path), f'{stem}_preview'))
    os.makedirs(outdir, exist_ok=True)
    pdf_path = os.path.join(outdir, f'{stem}.pdf')

    warnings = []
    backend_used = None
    try:
        # Pick backend: Word = native fidelity (ground truth), LibreOffice = fallback
        if args.backend in ('auto', 'word') and word_available():
            try:
                render_pdf_word(input_path, pdf_path)
                backend_used = 'word'
            except (RuntimeError, subprocess.TimeoutExpired) as e:
                if args.backend == 'word':
                    raise
                warnings.append(f"Word backend failed ({e}); fell back to LibreOffice")
        elif args.backend == 'word':
            raise RuntimeError('Word backend requires macOS with Microsoft Word installed')

        if backend_used is None:
            render_pdf_libreoffice(input_path, pdf_path)
            backend_used = 'libreoffice'
            warnings.append('rendered with LibreOffice — pagination/line breaks may '
                            'differ slightly from Word')

        png_files, page_count = ([], None)
        if args.format == 'png':
            png_files, page_count = pdf_to_pngs(
                pdf_path, outdir, stem, args.pages, args.dpi, args.max_pages, warnings)

        result = {
            'status': 'ok', 'backend': backend_used, 'pdf': pdf_path,
            'page_count': page_count, 'pages': png_files, 'warnings': warnings,
        }
        if args.json:
            print(json.dumps(result, ensure_ascii=False, indent=2))
        else:
            print(f"Rendered with backend: {backend_used}")
            print(f"PDF: {pdf_path}")
            if page_count is not None:
                print(f"Pages in document: {page_count}")
            for f in png_files:
                print(f"PNG: {f}")
            for w in warnings:
                print(f"Warning: {w}")
    except (RuntimeError, subprocess.TimeoutExpired, subprocess.CalledProcessError) as e:
        if args.json:
            print(json.dumps({'status': 'error', 'error': str(e), 'warnings': warnings},
                             ensure_ascii=False))
        else:
            print(f"Error: {e}")
            for w in warnings:
                print(f"Warning: {w}")
        sys.exit(1)


if __name__ == '__main__':
    main()
