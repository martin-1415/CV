"""Estimate how many pages a CV built on the Trask A4 template takes in Word.

LibreOffice is not installed, so Word pages can't be rendered here. This script simulates
the layout instead:
  - text widths come from the real Arial fonts in C:/Windows/Fonts (via Pillow)
  - greedy word wrap with the text widths, bullet indents and paragraph/line spacing from the file
  - forced page breaks ("page break before") are honoured

It is conservative: an Arial single line counts as 1.15 em and lines never split. Treat the result
as an estimate and keep about 1 cm free. The user still checks the final page count in Word.

Layouts it understands:
  - banner layout (current templates): body paragraphs only. Page 1 starts with a spacer paragraph
    that anchors the "Banner" text box (name, full page width) and the "Ribbon p1" text box (left
    side). Every further page starts with a paragraph that has "page break before" and anchors its
    own "Ribbon pN" copy. Ribbon text boxes don't flow, so their text must fit (checked).
    tools/cv_pages.py sets the page breaks and the ribbon copies.
  - older two-column table layout (backup/ files): header row + body row with sidebar and main cell.

Usage:
  python -I tools/layout_sim.py <cv.docx> [-v]
  -v lists every paragraph as "p<page> <lines>x<line height in twips> <text>".

A CV that is open in Word can still be read: if a normal open() is refused, the file is read
through the Windows API with full sharing flags (read only, nothing is written).
"""
import io
import math
import sys
import docx
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from PIL import ImageFont

DEFAULT_SIZE = 9.5      # template docDefaults: w:sz 19
SINGLE_LINE_EM = 1.15   # conservative Arial single line height
EMU = 635               # EMU per twip
WPS = '{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'

_FONTS = {}


def _font(bold):
    if bold not in _FONTS:
        name = 'arialbd.ttf' if bold else 'arial.ttf'
        _FONTS[bold] = ImageFont.truetype(f'C:/Windows/Fonts/{name}', 1000)
    return _FONTS[bold]


def text_width(text, size, bold, caps, spacing_tw):
    if caps:
        text = text.upper()
    return _font(bold).getlength(text) / 1000 * size * 20 + spacing_tw * len(text)


def run_props(run):
    rpr = run._r.rPr
    spacing = 0
    if rpr is not None and rpr.find(qn('w:spacing')) is not None:
        spacing = int(rpr.find(qn('w:spacing')).get(qn('w:val')))
    size = run.font.size.pt if run.font.size else DEFAULT_SIZE
    return size, bool(run.font.bold), bool(run.font.all_caps), spacing


def bullet_indents(document):
    """numId -> left indent (twips) of list level 0."""
    out = {}
    try:
        numbering = document.part.numbering_part.element
    except (KeyError, NotImplementedError):
        return out
    abstract = {}
    for an in numbering.findall(qn('w:abstractNum')):
        for lvl in an.findall(qn('w:lvl')):
            if lvl.get(qn('w:ilvl')) == '0':
                ppr = lvl.find(qn('w:pPr'))
                ind = ppr.find(qn('w:ind')) if ppr is not None else None
                abstract[an.get(qn('w:abstractNumId'))] = int(ind.get(qn('w:left'), 0)) if ind is not None else 0
    for num in numbering.findall(qn('w:num')):
        out[num.get(qn('w:numId'))] = abstract.get(num.find(qn('w:abstractNumId')).get(qn('w:val')), 0)
    return out


def paragraph_lines(p, avail):
    """Greedy word wrap over runs; returns (number of lines, largest font size)."""
    tokens = []
    for r in p.runs:
        props = run_props(r)
        if r.text == '\t':
            tokens.append(('\t', props))
            continue
        parts = r.text.split(' ')
        for i, w in enumerate(parts):
            tokens.append((w + (' ' if i < len(parts) - 1 else ''), props))
    if not tokens:
        return 1, DEFAULT_SIZE
    size = max(t[1][0] for t in tokens)
    if any(t[0] == '\t' for t in tokens):
        # right-tab line (e.g. "Company | Position <tab> 2019 – 2021"): everything must fit on one line
        width = sum(text_width(t, *pr) for t, pr in tokens if t != '\t')
        return (1 if width + 100 <= avail else 2), size
    lines, cur = 1, 0.0
    for t, pr in tokens:
        w, w_trim = text_width(t, *pr), text_width(t.rstrip(' '), *pr)
        if cur + w_trim > avail and cur > 0:
            lines, cur = lines + 1, w
        else:
            cur += w
    return lines, size


def metrics(p, text_w, indents):
    """dict(lines, line_h, before, after, keep_next, break_before) for one paragraph."""
    pPr = p._p.pPr
    indent = 0
    if pPr is not None and pPr.numPr is not None and pPr.numPr.numId is not None:
        indent = indents.get(str(pPr.numPr.numId.val), 0)
    n, size = paragraph_lines(p, text_w - indent)
    sp = pPr.find(qn('w:spacing')) if pPr is not None else None
    get = (lambda k, dflt: int(sp.get(qn(k), dflt))) if sp is not None else (lambda k, dflt: dflt)
    line = get('w:line', 240)
    rule = sp.get(qn('w:lineRule')) if sp is not None else None
    flag = lambda tag: pPr is not None and pPr.find(qn(tag)) is not None and \
        pPr.find(qn(tag)).get(qn('w:val'), 'true') not in ('0', 'false')
    return dict(lines=n, line_h=line if rule == 'exact' else size * SINGLE_LINE_EM * 20 * line / 240,
                before=get('w:before', 0), after=get('w:after', 0),
                keep_next=flag('w:keepNext'), break_before=flag('w:pageBreakBefore'))


def body_layout(d):
    """Simulate the banner layout. Returns (paragraphs, list of dict(page, top, m), usable height)."""
    sec = d.sections[0]
    usable = sec.page_height.twips - sec.top_margin.twips - sec.bottom_margin.twips
    text_w = sec.page_width.twips - sec.left_margin.twips - sec.right_margin.twips
    indents = bullet_indents(d)
    ps = [Paragraph(p, None) for p in d.element.body.findall(qn('w:p'))]
    out, page, used = [], 1, 0
    for p in ps:
        m = metrics(p, text_w, indents)
        if m['break_before'] and used > 0:
            page, used = page + 1, 0
        used += m['before']
        top = None
        for _ in range(m['lines']):
            if used + m['line_h'] > usable:
                page, used = page + 1, 0
            if top is None:
                top = (page, used)
            used += m['line_h']
        out.append(dict(page=top[0], top=top[1], end_page=page, end=used, m=m))
        used += m['after']
    return ps, out, usable


def shapes(d):
    """docPr name -> (wsp element, height twips, inner text height available twips)."""
    out = {}
    for anchor in d.element.body.iter(WP + 'anchor'):
        wsp = anchor.find('.//' + WPS + 'wsp')
        if wsp is None:
            continue
        name = anchor.find(WP + 'docPr').get('name')
        ext = anchor.find(WP + 'extent')
        bp = wsp.find(WPS + 'bodyPr')
        ins = {k: int(bp.get(k, 91440)) / EMU for k in ('lIns', 'rIns', 'tIns', 'bIns')}
        w, h = int(ext.get('cx')) / EMU, int(ext.get('cy')) / EMU
        out[name] = dict(wsp=wsp, anchor=anchor, w=w - ins['lIns'] - ins['rIns'], h=h - ins['tIns'] - ins['bIns'])
    return out


def box_text_height(d, box):
    indents = bullet_indents(d)
    tb = box['wsp'].find('.//' + qn('w:txbxContent'))
    tot = 0
    for p in tb.findall(qn('w:p')):
        m = metrics(Paragraph(p, None), box['w'], indents)
        tot += m['lines'] * m['line_h'] + m['before'] + m['after']
    return tot


def report_banner(d, verbose):
    ps, lay, usable = body_layout(d)
    pages = max(x['end_page'] for x in lay)
    shp = shapes(d)
    ok = True
    for name in sorted(n for n in shp if n.startswith('Ribbon')):
        need = box_text_height(d, shp[name])
        fits = need <= shp[name]['h']
        ok &= fits
        print(f'{name:9s}: {need:.0f}/{shp[name]["h"]:.0f} tw ({(shp[name]["h"] - need) / 567:.1f} cm free)'
              f'{"" if fits else "  -> DOES NOT FIT, text is cut off"}')
    starts = {x['page'] for x in lay if x['m']['break_before']}
    for pg in range(1, pages + 1):
        last = [x for x in lay if x['end_page'] == pg]
        used = max(x['end'] for x in last) if last else 0
        print(f'page {pg}   : {used:.0f}/{usable} tw used ({(usable - used) / 567:.1f} cm free)')
    ribbons = sum(1 for n in shp if n.startswith('Ribbon'))
    if ribbons != pages:
        print(f'WARNING: {pages} pages but {ribbons} ribbon text boxes -> run tools/cv_pages.py')
    if verbose:
        for p, x in zip(ps, lay):
            m = x['m']
            print(f'    p{x["page"]} {m["lines"]}x{m["line_h"]:.0f} {"[break] " if m["break_before"] else ""}{p.text[:80]}')
    print(f'ESTIMATED PAGES: {pages}' + ('' if ok else '  (a ribbon overflows!)'))
    return pages


# ---------------- older two-column table layout ----------------
def cell_geometry(cell):
    tcPr = cell._tc.tcPr
    width = int(tcPr.find(qn('w:tcW')).get(qn('w:w')))
    mar = {'top': 0, 'left': 108, 'bottom': 0, 'right': 108}
    tcMar = tcPr.find(qn('w:tcMar'))
    if tcMar is not None:
        for side in mar:
            el = tcMar.find(qn(f'w:{side}'))
            if el is not None:
                mar[side] = int(el.get(qn('w:w')))
    return width - mar['left'] - mar['right'], mar['top'], mar['bottom']


def report_table(d, verbose):
    sec = d.sections[0]
    usable = sec.page_height.twips - sec.top_margin.twips - sec.bottom_margin.twips
    indents = bullet_indents(d)
    rows = [r for t in d.tables for r in t.rows]
    head, body = rows[0].cells[0], list(dict.fromkeys(rows[-1].cells))
    hw, ht, hb = cell_geometry(head)
    hm = [metrics(p, hw, indents) for p in head.paragraphs]
    header_h = ht + hb + sum(m['lines'] * m['line_h'] + m['before'] + m['after'] for m in hm)
    pages = 0
    for name, cell in zip(('sidebar', 'main'), body):
        w, top, bottom = cell_geometry(cell)
        page, used, cap = 1, top, usable - header_h - 20
        for p in cell.paragraphs:
            m = metrics(p, w, indents)
            used += m['before']
            for _ in range(m['lines']):
                if used + m['line_h'] + bottom > cap:
                    page, cap, used = page + 1, usable - 20, top
                used += m['line_h']
            used += m['after']
            if verbose:
                print(f'    {m["lines"]}x{m["line_h"]:.0f} {p.text[:80]}')
        pages = max(pages, page)
        print(f'{name:8s}: ends on page {page} ({(cap - used - bottom) / 567:.1f} cm free)')
    print(f'ESTIMATED PAGES: {pages}')
    return pages


def read_bytes(path):
    """Read a file even while Word has it open (Word blocks Python's normal open())."""
    try:
        with open(path, 'rb') as f:
            return f.read()
    except PermissionError:
        if sys.platform != 'win32':
            raise
    import ctypes
    from ctypes import wintypes
    k32 = ctypes.WinDLL('kernel32', use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                                wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    h = k32.CreateFileW(str(path), 0x80000000, 0x7, None, 3, 0, None)
    if h == wintypes.HANDLE(-1).value:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        chunks, buf, n = [], ctypes.create_string_buffer(1 << 16), wintypes.DWORD()
        while k32.ReadFile(h, buf, len(buf), ctypes.byref(n), None) and n.value:
            chunks.append(buf.raw[:n.value])
        return b''.join(chunks)
    finally:
        k32.CloseHandle(h)


def open_doc(path):
    return docx.Document(io.BytesIO(read_bytes(path)))


def main(path, verbose=False):
    d = open_doc(path)
    if any(True for _ in d.element.body.iter(WPS + 'wsp')) and not d.tables:
        return report_banner(d, verbose)
    return report_table(d, verbose)


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    args = [a for a in sys.argv[1:] if a != '-v']
    if len(args) != 1:
        sys.exit(__doc__)
    main(args[0], '-v' in sys.argv)
