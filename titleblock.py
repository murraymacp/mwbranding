#!/usr/bin/env python3
"""Munro Wilson drawing sheet: border and title block, as a true-size vector PDF.

Colours, company details and logos come from brand.json and the image files
beside this script, so drawings and Word documents share one source.

The revision table is drawn on internal revisions only. When the version is an
issue, the table is left off and its space goes to the notes and key.

  python titleblock.py --blank -o sheet.pdf [--size A3]
  python titleblock.py --spec spec.json -o drawing.pdf [--merge artwork.pdf]

spec.json may be one sheet (object) or a set (array). --merge lays artwork pages
of the same sheet size over the sheets, page for page, at 100%.

From Python: area = draw_sheet(canvas, brand, spec) returns the clear drawing
area as (x, y, width, height) in mm from the bottom left of the sheet.
"""
import argparse, io, json, os, re
from PIL import Image
from reportlab.lib.colors import HexColor
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader, simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas as rl

SIZES = {'A4': (297, 210), 'A3': (420, 297), 'A2': (594, 420), 'A1': (841, 594), 'A0': (1189, 841)}
MARGIN, PANEL, PAD = 10, 74, 3
DEFAULT_NOTES = ['All dimensions are in millimetres unless stated otherwise.',
                 'Print at actual size on the sheet size shown.']
# Type is the form code in the UK National Annex (2021) to BS EN ISO 19650-2:
# D drawing, G diagram, L list. MW-ABB-S-001 was issued before this was adopted.
NUMBER = re.compile(r'^(MW-[A-Z]{2,4}-[DGL]-\d{3}|MW-ABB-S-001)$')
REVISION, ISSUE = re.compile(r'^\d\d\.(?!00)\d\d$'), re.compile(r'^Issue (?!00)\d\d$')


def fonts():
    """Arial where installed, otherwise Liberation Sans, which has the same widths."""
    for reg, bold in (('/usr/share/fonts/truetype/msttcorefonts/Arial.ttf', '/usr/share/fonts/truetype/msttcorefonts/Arial_Bold.ttf'),
                      ('/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf', '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf')):
        if os.path.exists(reg) and os.path.exists(bold):
            pdfmetrics.registerFont(TTFont('MW', reg)); pdfmetrics.registerFont(TTFont('MW-B', bold))
            return 'MW', 'MW-B'
    return 'Helvetica', 'Helvetica-Bold'


class Brand:
    def __init__(self, folder):
        t = json.load(open(os.path.join(folder, 'brand.json'), encoding='utf-8'))
        self.c = {k: HexColor('#' + v) for k, v in t['colour'].items() if re.fullmatch('[0-9A-Fa-f]{6}', v)}
        self.co, self.f, self.fb = t['company'], *fonts()
        def img(name):
            im = Image.open(os.path.join(folder, name)).convert('RGBA')
            im = im.crop(im.getchannel('A').point(lambda a: 255 if a > 8 else 0).getbbox())
            buf = io.BytesIO(); im.save(buf, 'PNG'); buf.seek(0)
            return ImageReader(buf), im.width / im.height
        self.logo = img(t['assets']['logoPrimary']['file'])
        self.badges = [(*img(a['file']), a.get('scale', 1)) for a in t['assets']['accreditations']]


def check(s):
    n = s.get('number', '')
    if n and not NUMBER.match(n):
        raise SystemExit(f'Drawing number must look like MW-ABB-G-001 (D drawing, G diagram, L list), not "{n}".')
    v = s.get('version', '')
    if not v:
        return
    if not (REVISION.match(v) or ISSUE.match(v)):
        raise SystemExit(f'Version must look like 00.01 or Issue 01, not "{v}".')
    hist = [r[0] for r in s.get('history', [])]
    if ISSUE.match(v):
        if s.get('status') == 'In progress':
            raise SystemExit('An issued drawing cannot have the status In progress.')
        return
    if hist and hist[0] != v:
        raise SystemExit(f'The newest revision table row ({hist[0]}) must match the version ({v}).')


def draw_sheet(c, b, s):
    check(s)
    W, H = SIZES[s.get('size', 'A3')]
    c.setPageSize((W * mm, H * mm))
    navy, pale, mid, ink, mute, white = (b.c[k] for k in ('navy', 'tintPale', 'tintMid', 'textBody', 'textMuted', 'white'))
    x0, xr = W - MARGIN - PANEL, W - MARGIN

    def rect(x, y, w, h, fill=None, stroke=None, lw=.25):
        c.setLineWidth(lw * mm)
        if fill: c.setFillColor(fill)
        if stroke: c.setStrokeColor(stroke)
        c.rect(x * mm, y * mm, w * mm, h * mm, fill=bool(fill), stroke=bool(stroke))

    def line(xa, ya, xb, yb, col=mid, lw=.25):
        c.setStrokeColor(col); c.setLineWidth(lw * mm); c.line(xa * mm, ya * mm, xb * mm, yb * mm)

    def text(x, y, t, size, bold=False, col=ink, align='l', maxw=None):
        f = b.fb if bold else b.f
        while maxw and pdfmetrics.stringWidth(t, f, size) > maxw * mm and size > 5.5:
            size -= .25
        if maxw and pdfmetrics.stringWidth(t, f, size) > maxw * mm:
            raise SystemExit(f'Text too long for its title block cell: "{t}"')
        c.setFont(f, size); c.setFillColor(col)
        {'l': c.drawString, 'c': c.drawCentredString, 'r': c.drawRightString}[align](x * mm, y * mm, t)

    def block(top, height, parts, col=None):
        """Centred, wrapped lines, vertically centred. parts = [(text, size, bold, colour)]"""
        L = [(ln, z, bo, k) for t, z, bo, k in parts if t for ln in simpleSplit(t, b.fb if bo else b.f, z, (PANEL - 2 * PAD) * mm)]
        lead = lambda z: z * 1.25 * .3528
        tot = sum(lead(z) for _, z, _, _ in L)
        if tot > height - 2:
            raise SystemExit(f'Too much text for its title block band: "{parts[0][0]}"')
        y = top - (height - tot) / 2
        for ln, z, bo, k in L:
            y -= lead(z); text(x0 + PANEL / 2, y + z * .3528 * .3, ln, z, bo, k, 'c')

    def cell(x, y, w, h, label, value, big=9):
        rect(x, y + h - 3.9, w, 3.9, fill=pale)
        rect(x, y, w, h, stroke=mid)
        text(x + 1.6, y + h - 2.9, label, 6.5, True, navy)
        if value: text(x + 1.6, y + 1.7, str(value), big, True, maxw=w - 3)

    # Lower part of the panel, built upwards from the border
    y = MARGIN
    co = b.co
    reg = [f"{co['registeredName']} Registered in {co['jurisdiction']} no. {co['companyNumber']}",
           f"Registered Office: {co['registeredOffice']}", f"VAT no. {co['vat']}"]
    for i, t in enumerate(reg):
        text(x0 + PANEL / 2, y + 7.4 - i * 2.7, t, 6, col=mute, align='c', maxw=PANEL - 3)
    y += 10.6; line(x0, y, xr, y)
    bh, gap = 9.5, 7
    ws = [bh * k * r for _, r, k in b.badges]; bx = x0 + (PANEL - sum(ws) - gap * (len(ws) - 1)) / 2
    for (im, r, k), w in zip(b.badges, ws):
        c.drawImage(im, bx * mm, (y + 2.2 + bh * (1 - k) / 2) * mm, w * mm, bh * k * mm, mask='auto'); bx += w + gap
    y += 14
    third, half, h = PANEL / 3, PANEL / 2, 9.4
    for i, k in enumerate(('drawn', 'checked')):
        cell(x0 + i * half, y, half, h, k.capitalize(), s.get(k))
    y += h
    for i, (l, k) in enumerate((('Scale', 'scale'), ('Sheet size', 'size'), ('Sheet', 'sheet'))):
        cell(x0 + i * third, y, third, h, l, s.get(k, 'A3' if k == 'size' else None))
    y += h
    v = s.get('version')
    cell(x0, y, half, h, 'Issue' if v and v.startswith('Issue') else 'Version', v)
    cell(x0 + half, y, half, h, 'Date', s.get('date')); y += h
    cell(x0, y, PANEL, h + 1.6, 'Drawing number', s.get('number'), 12); y += h + 1.6
    # Title band, then client band: the document cover's two bands
    rect(x0, y, PANEL, 23, fill=navy)
    block(y + 23, 23, [(s.get('title', ''), 13, True, white), (s.get('subtitle', ''), 8.5, False, white)])
    if s.get('blank'): text(x0 + PAD, y + 19.2, 'Drawing title', 6.5, True, white)
    y += 23
    rect(x0, y, PANEL, 22, fill=pale)
    line(x0, y + 22, xr, y + 22, navy, .35)
    block(y + 22, 22, [(s.get('client', ''), 10.5, True, navy), (s.get('project', ''), 8, False, ink)])
    if s.get('blank'): text(x0 + PAD, y + 18.2, 'Client and site', 6.5, True, navy)
    y += 22
    # Status
    rect(x0, y, 20, 8, fill=pale); rect(x0, y, PANEL, 8, stroke=mid)
    text(x0 + 1.6, y + 3, 'Status', 6.5, True, navy)
    if s.get('status'): text(x0 + 22, y + 2.7, s['status'], 9, True, navy, maxw=PANEL - 24)
    y += 8
    # Revision table, newest first: internal revisions only, never on an issue
    if not (v and v.startswith('Issue')):
        hist, rows, rh = s.get('history', []), s.get('historyRows', 4), 4.8
        rows = max(rows, len(hist))
        cols = [0, 14, 31, 66]
        for i in range(rows):
            ry = y + (rows - 1 - i) * rh
            if i % 2: rect(x0, ry, PANEL, rh, fill=b.c['tintFaint'])
            line(x0, ry, xr, ry)
            if i < len(hist):
                for cx, t, w in zip(cols, hist[i], (13, 16, 34, 7)):
                    text(x0 + cx + 1.6, ry + 1.5, t, 6.5, cx == 0, maxw=w - 1.8 if w > 8 else w)
        y += rows * rh
        rect(x0, y, PANEL, 5.2, fill=navy)
        for cx, t in zip(cols, ('Revision', 'Date', 'Description', 'By')):
            text(x0 + cx + 1.6, y + 1.7, t, 6.5, True, white)
        y += 5.2
    # Logo at the top, notes and key between
    top = H - MARGIN
    lw = 54; lh = lw / b.logo[1]
    c.drawImage(b.logo[0], (x0 + (PANEL - lw) / 2) * mm, (top - 5 - lh) * mm, lw * mm, lh * mm, mask='auto')
    ny = top - 10 - lh
    line(x0, ny, xr, ny, navy, .35); ny -= 4.6
    def heading(t):
        nonlocal ny
        text(x0 + PAD, ny, t, 8, True, navy); line(x0 + PAD, ny - 1.3, xr - PAD, ny - 1.3); ny -= 4.8
    def room(n):
        if n < y + 1.5:
            raise SystemExit('Notes and key do not fit the panel. Move the notes to their own sheet or area.')
    heading('Notes')
    for i, n in enumerate(s.get('notes', DEFAULT_NOTES), 1):
        for j, ln in enumerate(simpleSplit(n, b.f, 7, (PANEL - 2 * PAD - 4.5) * mm)):
            room(ny)
            if not j: text(x0 + PAD, ny, f'{i}.', 7)
            text(x0 + PAD + 4.5, ny, ln, 7); ny -= 3.1
        ny -= .7
    if s.get('key'):
        ny -= 2; heading('Key')
        for i, (lab, col, dash) in enumerate((*k, False)[:3] for k in s['key']):
            kx = x0 + PAD + (i % 2) * (PANEL / 2 - 2); room(ny)
            c.setDash([1.6 * mm, 1 * mm] if dash else [])
            line(kx, ny + .8, kx + 8, ny + .8, HexColor(col), .7); c.setDash()
            text(kx + 9.5, ny, lab, 6.5, maxw=PANEL / 2 - 14)
            if i % 2 or i == len(s['key']) - 1: ny -= 3.8
    # Scale bar at the foot of the drawing area, for drawings to scale
    m = re.fullmatch(r'1:(\d+)', s.get('scale', ''))
    if m:
        n = int(m[1]); step = next(k for k in (10, 20, 50, 100, 200, 500, 1000, 2000, 5000, 10000, 20000, 50000) if k / n >= 9.99)
        unit, div = ('m', 1000) if step >= 500 else ('mm', 1)
        sx, sy = MARGIN + 6, MARGIN + 7
        for i in range(5): rect(sx + i * step / n, sy, step / n, 1.6, fill=navy if i % 2 == 0 else white, stroke=navy, lw=.2)
        for i in range(6): text(sx + i * step / n, sy - 3, f'{i * step / div:g}', 6.5, col=mute, align='c')
        text(sx + 5 * step / n + 4, sy, f'{unit} at 1:{n} on {s.get("size", "A3")}', 6.5, col=mute)
    # Border last, so nothing overlaps it
    line(x0, MARGIN, x0, top, navy, .5)
    rect(MARGIN, MARGIN, W - 2 * MARGIN, H - 2 * MARGIN, stroke=navy, lw=.5)
    return MARGIN, MARGIN + (12 if m else 0), x0 - MARGIN, H - 2 * MARGIN - (12 if m else 0)


def main():
    a = argparse.ArgumentParser(); a.add_argument('--brand', default=os.path.dirname(os.path.abspath(__file__))); a.add_argument('--spec'); a.add_argument('--blank', action='store_true')
    a.add_argument('--size', default='A3', choices=SIZES); a.add_argument('--merge'); a.add_argument('-o', required=True)
    o = a.parse_args(); b = Brand(o.brand)
    if o.blank: specs = [{'blank': True, 'size': o.size}]
    elif o.spec: specs = json.load(open(o.spec, encoding='utf-8')); specs = specs if isinstance(specs, list) else [specs]
    else: a.error('give --spec or --blank')
    buf = io.BytesIO(); c = rl.Canvas(buf)
    c.setAuthor('Munro Wilson'); c.setTitle('Drawing sheet' if o.blank else f"{specs[0].get('number', '')} {specs[0].get('title', '')}".strip())
    for s in specs:
        x = draw_sheet(c, b, s); c.showPage()
        print(f"{s.get('number', 'sheet')}: clear drawing area x={x[0]} y={x[1]} w={x[2]} h={x[3]} mm")
    c.save()
    if o.merge:
        from pypdf import PdfReader, PdfWriter
        w, art = PdfWriter(clone_from=io.BytesIO(buf.getvalue())), PdfReader(o.merge)
        if len(art.pages) != len(w.pages): raise SystemExit('Artwork and spec have different page counts.')
        for p, q in zip(w.pages, art.pages):
            if any(abs(float(m) - float(n)) > 1 for m, n in zip(p.mediabox, q.mediabox)): raise SystemExit('Artwork page is not the same size as the sheet.')
            p.merge_page(q)
        w.write(o.o)
    else: open(o.o, 'wb').write(buf.getvalue())

if __name__ == '__main__': main()
