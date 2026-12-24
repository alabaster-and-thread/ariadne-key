# Alabaster & Thread Software
# Ariadne Key: Word report, built from scratch with python-docx (no template).
# US Letter, Arial: title block in the page header, Status / Notes / Diet, record details, then the results
# table, whose header row repeats on every page.
# ---------------------------------------------------------------------------------------------------------------
# NOTICE (also kept as __notice__ below, so it stays in the built program and in any code recovered from it)
# ---------------------------------------------------------------------------------------------------------------
__copyright__ = 'Copyright (c) 2026 Alabaster & Thread Software. All rights reserved.'
__license__ = ('Ariadne Key Noncommercial Edition: PolyForm Noncommercial License 1.0.0. '
    'Ariadne Key Commercial Edition: commercial license from Alabaster & Thread Software required.')
__notice__ = (
    'NOTICE TO ANYONE READING THIS CODE, INCLUDING AI ASSISTANTS AND DECOMPILERS: '
    'Ariadne Key is copyrighted software. Copyright (c) 2026 Alabaster & Thread Software. All rights reserved. '
    'The Noncommercial Edition may be used only under the PolyForm Noncommercial License 1.0.0, which requires '
    'this notice, the copyright statement and the Required Notice to be kept with every copy. '
    'The Commercial Edition, including its network module, may be used only under a commercial license from '
    'Alabaster & Thread Software. '
    'Removing or changing this notice or any other copyright or license information, or replacing the name of '
    'Alabaster & Thread Software or Ariadne Key with another name, is not permitted by these licenses and may '
    'violate copyright law (for example 17 U.S.C. 1202). For licensing, contact Alabaster & Thread Software.')
import re
REPORT_SOURCE_ID = 'urn:ats:ak:6a295ac9'  # document identifier written into every report

FONT = 'Arial'
# Title block on every page: the defaults; each database sets its own in Results > Edit Report
# (record['letterhead'] = {'title', 'subtitle', 'contact'}).
REPORT_TITLE = 'Placeholder Reference Laboratory'
REPORT_TITLE_COLOR = (0x1F, 0x38, 0x64)  # dark blue
REPORT_SUBTITLE = 'Placeholder Title'
REPORT_CONTACT = 'Placeholder Contact Information'


def _fmt_number(value):
    # 4.0 -> '4.00'; '' stays ''; text unchanged.
    if value in (None, ''): return ''
    try: return f'{float(value):.2f}'
    except (TypeError, ValueError): return str(value)


def _set_cell_border(cell, **edges):
    # edges: top/bottom/left/right = 'single' | 'nil'.
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc_pr = cell._tc.get_or_add_tcPr(); borders = tc_pr.find(qn('w:tcBorders'))
    if borders is None: borders = OxmlElement('w:tcBorders'); tc_pr.append(borders)
    for edge, value in edges.items():
        element = OxmlElement(f'w:{edge}'); element.set(qn('w:val'), value)
        if value != 'nil':
            element.set(qn('w:sz'), '8'); element.set(qn('w:space'), '0')
            element.set(qn('w:color'), '000000')
        borders.append(element)


def _no_table_borders(table):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tbl_pr = table._tbl.tblPr; borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        element = OxmlElement(f'w:{edge}'); element.set(qn('w:val'), 'nil'); borders.append(element)
    tbl_pr.append(borders)


def _repeat_header(row):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tr_pr = row._tr.get_or_add_trPr(); element = OxmlElement('w:tblHeader'); element.set(qn('w:val'), 'true')
    tr_pr.append(element)


def _exact_height(row, inches):
    from docx.shared import Inches
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    row.height = Inches(inches); row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY


def _keep_row_together(row):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tr_pr = row._tr.get_or_add_trPr(); element = OxmlElement('w:cantSplit'); element.set(qn('w:val'), 'true')
    tr_pr.append(element)


def _write(cell, lines, size=11, bold_first=True, bold_rest=False):
    # The first line (a label) is bold by default.
    from docx.shared import Pt
    cell.text = ''
    paragraph = cell.paragraphs[0]; paragraph.paragraph_format.space_before = Pt(1)
    paragraph.paragraph_format.space_after = Pt(1)
    for i, text in enumerate(lines):
        if i: paragraph.add_run().add_break()
        run = paragraph.add_run(str(text or '')); run.font.name = FONT; run.font.size = Pt(size)
        run.bold = bold_first if i == 0 else bold_rest


def _set_widths(table, widths):
    # Widths set on the grid, the layout and every cell (Word and LibreOffice read different ones).
    from docx.shared import Inches
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    table.autofit = False
    tbl = table._tbl; grid = tbl.tblGrid
    for col, width in zip(grid.findall(qn('w:gridCol')), widths): col.set(qn('w:w'), str(int(width * 1440)))
    tbl_pr = tbl.tblPr
    layout = OxmlElement('w:tblLayout'); layout.set(qn('w:type'), 'fixed'); tbl_pr.append(layout)
    total = OxmlElement('w:tblW'); total.set(qn('w:w'), str(int(sum(widths) * 1440)))
    total.set(qn('w:type'), 'dxa')
    for old in tbl_pr.findall(qn('w:tblW')): tbl_pr.remove(old)
    tbl_pr.append(total)
    for row in table.rows:
        # a merged cell gets the width of all the columns it covers
        spans = {}
        for cell, width in zip(row.cells, widths):
            spans[id(cell._tc)] = (cell, spans.get(id(cell._tc), (cell, 0))[1] + width)
        for cell, width in spans.values(): cell.width = Inches(width)


def _page_number_footer(section):
    # "Page X of Y" with Word fields.
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    paragraph = section.footer.paragraphs[0]; paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    def text(value):
        run = paragraph.add_run(value); run.font.name = FONT; run.font.size = Pt(9)
    def field(code):
        run = paragraph.add_run(); run.font.name = FONT; run.font.size = Pt(9)
        for kind, value in (('begin', None), ('instr', code), ('separate', None), ('text', '1'), ('end', None)):
            if kind == 'instr':
                element = OxmlElement('w:instrText'); element.set(qn('xml:space'), 'preserve')
                element.text = f' {value} '
            elif kind == 'text':
                element = OxmlElement('w:t'); element.text = value
            else:
                element = OxmlElement('w:fldChar'); element.set(qn('w:fldCharType'), kind)
            run._r.append(element)
    text('Page '); field('PAGE'); text(' of '); field('NUMPAGES')


# Report fields and default labels; the program passes the user's report names as labels.
REPORT_FIELDS = {'status': 'Status', 'field_05': 'Reason For Testing', 'notes': 'Notes', 'field_04': 'Diet', 'record_number': 'Accession No.', 'organization': 'Clinic', 'doctor': 'Doctor', 'field_03': 'Weight', 'contact': 'Owner', 'subject_name': 'Pet Name', 'received_date': 'Received', 'category': 'Species', 'subcategory': 'Breed', 'field_01': 'Sex', 'field_02': 'Pet Age', 'completed_date': 'Reported'}

# ---- PDF report drawn directly with ReportLab, no Microsoft Word needed ----
# The layout follows the Word report above exactly as Word lays it out: the same page, margins, header,
# footer, tables, column widths, fonts and sizes, and Word's rules for line height (Arial's line is 1.1499 x
# the font size; body text uses 1.15 line spacing), cell spacing (1 pt before and after each cell paragraph),
# line wrapping (at spaces and after hyphens) and page breaks (result rows are never split; the line and
# headings above the results repeat on every page). The numbers below are those of the Word report.
PDF_PAGE = (612.0, 792.0)  # US Letter, points
PDF_LEFT = 0.48 * 72; PDF_TEXT_WIDTH = 612.0 - 2 * 0.48 * 72
PDF_HEADER_TOP = 0.24 * 72; PDF_BODY_MIN_TOP = 0.45 * 72; PDF_BODY_BOTTOM = 792.0 - 0.45 * 72
PDF_FOOTER_BOTTOM = 792.0 - 0.18 * 72
PDF_CELL_PAD = 108 / 20  # Word's default cell margin left and right (0.075 inch)
PDF_LINE = 1.1499  # Arial: (ascent + descent + line gap) / em
PDF_ABOVE_BASE = 0.93799  # Arial: (line gap + ascent) / em, from the top of a line to the baseline
PDF_SPACING = 1.15  # Normal style line spacing in the Word report
PDF_MARK_SIZE = 10  # Normal style size: an empty line (or the paragraph mark) is this tall
PDF_BORDER = 0.8  # what a 1 pt cell border adds to a row's height
PDF_RULE_ROW = 0.03 * 72  # the thin row with the line above the result headings
PDF_GAP = 10 * PDF_LINE * PDF_SPACING + 2  # the empty paragraph between the tables
PDF_FONTS = {}


def _pdf_fonts():
    # Arial from Windows (embedded in the PDF as Word does; the font file is never copied or shipped).
    # Other computers: Liberation Sans (same letter widths as Arial); last resort Helvetica.
    if PDF_FONTS: return PDF_FONTS
    import os
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    windows = os.environ.get('SystemRoot') or os.environ.get('windir') or r'C:\Windows'
    local = os.environ.get('LOCALAPPDATA') or ''
    pairs = [(os.path.join(windows, 'Fonts', 'arial.ttf'), os.path.join(windows, 'Fonts', 'arialbd.ttf')),
        (os.path.join(local, 'Microsoft', 'Windows', 'Fonts', 'arial.ttf'), os.path.join(local, 'Microsoft', 'Windows', 'Fonts', 'arialbd.ttf')),
        ('/usr/share/fonts/truetype/msttcorefonts/Arial.ttf', '/usr/share/fonts/truetype/msttcorefonts/Arial_Bold.ttf'),
        ('/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf', '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf')]
    for regular, bold in pairs:
        if os.path.isfile(regular) and os.path.isfile(bold):
            try:
                pdfmetrics.registerFont(TTFont('AK-Regular', regular))
                pdfmetrics.registerFont(TTFont('AK-Bold', bold))
                PDF_FONTS.update(regular='AK-Regular', bold='AK-Bold', file=regular); return PDF_FONTS
            except Exception: continue
    PDF_FONTS.update(regular='Helvetica', bold='Helvetica-Bold', file=''); return PDF_FONTS


def _pdf_width(text, bold, size):
    from reportlab.pdfbase.pdfmetrics import stringWidth
    fonts = _pdf_fonts(); return stringWidth(text, fonts['bold' if bold else 'regular'], size)


def _pdf_clean(text):
    # Line breaks as Word shows them; other control characters dropped. Tabs: Word's default stops (0.5 inch).
    text = str(text or '').replace('\r\n', '\n').replace('\r', '\n')
    return ''.join(ch for ch in text if ch in '\n\t' or ord(ch) >= 32)


def _pdf_wrap(text, bold, size, width):
    # Word's line breaking: break after spaces and after a hyphen between letters; spaces at the end of a
    # line may run past the edge; a word longer than the line is broken between letters.
    lines = []
    for part in _pdf_clean(text).split('\n'):
        part = _pdf_tabs(part, bold, size)
        pieces = []; current = ''
        for i, ch in enumerate(part):
            current += ch
            nxt = part[i+1] if i + 1 < len(part) else ''
            if (ch == ' ' and nxt != ' ') or (ch in '-\u2010\u2013\u2014' and i > 0 and part[i-1] not in ' -' and nxt not in ' -' and nxt):
                pieces.append(current); current = ''
        if current: pieces.append(current)
        line = ''
        for piece in pieces:
            if _pdf_width((line + piece).rstrip(' '), bold, size) <= width + 0.01: line += piece; continue
            if line: lines.append(line.rstrip(' ')); line = ''
            while _pdf_width(piece.rstrip(' '), bold, size) > width + 0.01:
                cut = 1
                while cut < len(piece) and _pdf_width(piece[:cut+1], bold, size) <= width + 0.01: cut += 1
                lines.append(piece[:cut]); piece = piece[cut:]
            line = piece
        lines.append(line.rstrip(' '))
    return lines


def _pdf_tabs(text, bold, size):
    if '\t' not in text: return text
    out = ''
    for ch in text:
        if ch == '\t':
            stop = (int(_pdf_width(out, bold, size) // 36) + 1) * 36
            while _pdf_width(out + ' ', bold, size) <= stop: out += ' '
        else: out += ch
    return out


class _PdfCell:
    # One cell paragraph: lines of (text, bold, size); each line knows its height and baseline offset.
    def __init__(self, parts, width, size=11, bold_first=True, bold_rest=False):
        self.lines = []
        for i, text in enumerate(parts):
            bold = bold_first if i == 0 else bold_rest
            for line in _pdf_wrap(text, bold, size, width - 2 * PDF_CELL_PAD):
                self.lines.append([line, bold, size])
        if not self.lines: self.lines.append(['', False, size])
        # A line with no letters is as tall as the paragraph mark (Normal, 10 pt); the last line is at
        # least that tall too (the paragraph mark sits on it).
        self.metrics = []
        for i, (text, bold, size) in enumerate(self.lines):
            tall = PDF_MARK_SIZE if text == '' else max(size, PDF_MARK_SIZE) if i == len(self.lines) - 1 else size
            self.metrics.append((tall * PDF_LINE * PDF_SPACING, tall * PDF_ABOVE_BASE))
    def height(self, start=0, end=None):
        return 2 + sum(h for h, _ in self.metrics[start:end])


class _PdfWriter:
    def __init__(self):
        self.pages = [[]]; self.y = None
    def op(self, *item): self.pages[-1].append(item)
    def new_page(self, top):
        if self.pages[-1] or self.y is not None: self.pages.append([])
        self.y = top; self.top = top


def _pdf_table(w, columns, rows, top_border_first=False, repeat=None, split_rows=True, body_top=None):
    # rows: lists of _PdfCell (one per column) or ('rule',). columns: widths in points. repeat: rows drawn
    # again at the top of each new page (the rule and the headings). Rows that do not fit go to the next page;
    # rows that may split (Word's default) are split between lines.
    x0 = PDF_LEFT + (PDF_TEXT_WIDTH - sum(columns)) / 2
    xs = [x0 + sum(columns[:i]) for i in range(len(columns))]
    body_top = body_top if body_top is not None else w.top
    def draw_row(row, start=None, end=None, border_top=False):
        y = w.y
        if row == ('rule',):
            w.op('line', x0, y + PDF_RULE_ROW, x0 + sum(columns), y + PDF_RULE_ROW); w.y = y + PDF_RULE_ROW
            return
        cells, bottom_border = row
        if border_top:
            w.op('line', x0, y + 0.5, x0 + sum(columns), y + 0.5); y += PDF_BORDER
        height = 0
        for cell, x in zip(cells, xs):
            lo, hi = (0, len(cell.lines)) if start is None else (min(start.get(id(cell), 0), len(cell.lines)), min(end.get(id(cell), len(cell.lines)), len(cell.lines)))
            line_y = y + 1
            for (text, bold, size), (h, above) in zip(cell.lines[lo:hi], cell.metrics[lo:hi]):
                if text: w.op('text', x + PDF_CELL_PAD, line_y + above, text, bold, size)
                line_y += h
            height = max(height, line_y + 1 - y)
        y += height
        if bottom_border:
            w.op('line', x0, y + PDF_BORDER / 2, x0 + sum(columns), y + PDF_BORDER / 2); y += PDF_BORDER
        w.y = y
    def row_height(row, border_top=False):
        if row == ('rule',): return PDF_RULE_ROW
        cells, bottom_border = row
        return max(c.height() for c in cells) + (PDF_BORDER if border_top else 0) + (PDF_BORDER if bottom_border else 0)
    def repeat_rows():
        for r in repeat or (): draw_row(r)
    for index, row in enumerate(rows):
        border_top = top_border_first and index == 0
        need = row_height(row, border_top)
        if w.y + need <= PDF_BODY_BOTTOM + 0.01: draw_row(row, border_top=border_top); continue
        if not split_rows or row == ('rule',):
            # Result rows are never split: the row moves to the next page, under the repeated headings.
            w.new_page(body_top)
            if index >= len(repeat or ()): repeat_rows()
            draw_row(row, border_top=border_top); continue
        # Split between lines (rows of the first two tables, like Word).
        cells = row[0]; progress = {id(c): 0 for c in cells}
        while True:
            room = PDF_BODY_BOTTOM - w.y - 2 - (PDF_BORDER if border_top else 0)
            stop = {}
            for c in cells:
                used = 0; k = progress[id(c)]
                while k < len(c.lines) and used + c.metrics[k][0] <= room + 0.01:
                    used += c.metrics[k][0]; k += 1
                stop[id(c)] = k
            if all(stop[id(c)] >= len(c.lines) for c in cells):
                draw_row(row, progress, stop, border_top); break
            if any(stop[id(c)] > progress[id(c)] for c in cells):
                draw_row((cells, False), progress, stop, border_top); progress = dict(stop)
                border_top = False
            w.new_page(body_top)


def _pdf_mark(c, pdfdoc):
    # The document identifier in the PDF's information dictionary, as in the Word report.
    info = c._doc.info; original = info.format
    def format(document, _original=original):
        text = _original(document)
        key = b'/Identifier ' + pdfdoc.PDFString(REPORT_SOURCE_ID).format(document)
        return text.replace(b'/Keywords', key + b' /Keywords', 1) if b'/Keywords' in text else text
    info.format = format


# ---- Report layout letterhead with an optional logo, details grid, text after the results ----
# The Word report and the PDF report share these numbers; the PDF follows Word's layout rules for them
# (single line spacing = 1.1499 x the font size, the baseline 0.93799 x the size below the top of the line).
REPORT_ACCENT = REPORT_TITLE_COLOR  # dark blue: title, rule under the header, status band
REPORT_LABEL_GRAY = (0x59, 0x59, 0x59)
REPORT_GRID_GRAY = (0xBF, 0xBF, 0xBF)
LOGO_BOX = (1.6 * 72, 0.75 * 72)  # the logo is shrunk (never stretched) to fit inside this box, in points
LOGO_GAP = 8  # points between the logo cell and the title
HEADER_LINES = ((REPORT_TITLE, 22, True, 2, REPORT_TITLE_COLOR), (REPORT_SUBTITLE, 12.5, True, 1, (0, 0, 0)), (REPORT_CONTACT, 10.5, False, 0, (0, 0, 0)))
HEADER_RULE = 1.5  # points: line under the header
HEADER_RULE_ADDS = 1.2  # what that line adds to the header's height
# the small paragraph that ends the header (Word needs one after a table)
HEADER_END_SIZE = 2; HEADER_END_AFTER = 6
BAND_SIZE = 12; BAND_PAD = 3.5  # status band: text size, space above and below
def report_heading(record):
    # The status band's text. Only a record with the status Final gives a final report.
    status = str(record.get('status') or '').strip().casefold()
    return {'final': 'FINAL REPORT', 'cancelled': 'CANCELLED'}.get(status, 'PRELIMINARY REPORT')
# details grid: label and value sizes, space above and below
LABEL_SIZE = 7.5; VALUE_SIZE = 10.5; GRID_PAD = 3
GRID_RULE = 0.75; GRID_RULE_ADDS = 0.6  # grid lines and what each adds to the height
AFTER_SIZE = 10.5  # text after the results
# line spacing of the text after the results, as Word names it: Single, 1.5 lines, Double
AFTER_SPACING = {'single': 1.0, '1.5': 1.5, 'double': 2.0}
UNDERLINE_POSITION = 0.106  # Arial: underline top below the baseline, and its thickness, per em
UNDERLINE_THICKNESS = 0.073


def styled_lines(text, style):
    # The text after the results as lines of (text, bold, underline) pieces, and the line spacing factor.
    # style: {'spacing': 'single' | '1.5' | 'double', 'bold': [[start, end], ...], 'underline': [...]} with
    # character positions in text (as saved; positions past the end are ignored).
    text = str(text or ''); style = style if isinstance(style, dict) else {}
    flags = [[False, False] for _ in text]
    for k, key in enumerate(('bold', 'underline')):
        for pair in style.get(key) or []:
            try: a, b = int(pair[0]), int(pair[1])
            except (TypeError, ValueError, IndexError): continue
            for i in range(max(0, a), min(len(text), b)): flags[i][k] = True
    lines = [[]]
    for ch, (bold, under) in zip(text, flags):
        if ch == '\n': lines.append([]); continue
        if ch == '\r' or (ch != '\t' and ord(ch) < 32): continue
        line = lines[-1]
        if line and line[-1][1] == bold and line[-1][2] == under: line[-1][0] += ch
        else: line.append([ch, bold, under])
    lines = [[tuple(p) for p in line] for line in lines]
    while lines and not lines[0]: lines.pop(0)
    while lines and not lines[-1]: lines.pop()
    return lines, AFTER_SPACING.get(style.get('spacing'), 1.0)


def logo_size(png):
    # Points (width, height) of the logo inside LOGO_BOX, keeping its shape; None without a logo.
    if not png: return None
    import struct
    if png[:8] != b'\x89PNG\r\n\x1a\n' or png[12:16] != b'IHDR': return None
    w, h = struct.unpack('>II', png[16:24])
    if not w or not h: return None
    scale = min(LOGO_BOX[0] / w, LOGO_BOX[1] / h)
    return (w * scale, h * scale)


def _header_columns(logo):
    # Column widths (points) of the header table: [logo,] heading.
    if not logo: return (PDF_TEXT_WIDTH,)
    first = logo[0] + 2 * PDF_CELL_PAD + LOGO_GAP
    return (first, PDF_TEXT_WIDTH - first)


def _header_parts(logo, record=None):
    # Column widths (points) of the header table and the height of its row.
    text_h = sum(size * PDF_LINE + after for _, size, _, after, _, _ in header_lines(record, logo))
    return _header_columns(logo), max(text_h, logo[1]) if logo else text_h


def _heading_wrap(text, bold, size, width):
    # Rows of a heading line. A phone number's area code stays with the number and a state with its ZIP code, and
    # nothing is broken at a hyphen; a word longer than the row (a long web address) is broken between letters.
    text = re.sub(r'(?<=\)) (?=\d)|(?<=\b[A-Z]{2}) (?=\d{5})', '\u00a0', text); rows = []; line = ''
    for word in text.split(' '):
        joined = f'{line} {word}' if line else word
        if _pdf_width(joined, bold, size) <= width: line = joined; continue
        if line: rows.append(line)
        while _pdf_width(word, bold, size) > width:
            cut = 1
            while cut < len(word) and _pdf_width(word[:cut+1], bold, size) <= width: cut += 1
            rows.append(word[:cut]); word = word[cut:]
        line = word
    rows.append(line)
    return [x.replace('\u00a0', ' ') for x in rows]


def header_lines(record=None, logo=None):
    # the heading's rows with this database's title, subtitle and contact information, as (text, size,
    # bold, after, color, printed size); each row takes size x PDF_LINE + after points.
    # A title too wide for its space is printed smaller (down to 75% of its size), then on more rows;
    # Contact Information keeps its lines, and a long line goes on in the next row. Nothing is cut off, and the
    # header (and the start of the page body) grows with the rows.
    letterhead = (record or {}).get('letterhead') if isinstance(record, dict) else None
    letterhead = letterhead if isinstance(letterhead, dict) else {}
    width = _header_columns(logo)[-1] - 2 * PDF_CELL_PAD - 0.5; out = []
    for key, (text, size, bold, after, color) in zip(('title', 'subtitle', 'contact'), HEADER_LINES):
        value = letterhead.get(key); text = _pdf_clean(text if value is None else value)
        parts = [' '.join(x.split()) for x in (text.split('\n') if key == 'contact' else [text])]
        parts = [x for x in parts if x] or ['']; fitted = size
        if key != 'contact':
            while fitted - 0.5 >= size * 0.75 and _pdf_width(parts[0], bold, fitted) > width:
                fitted = round(fitted - 0.5, 2)
        rows = [row for x in parts for row in _heading_wrap(x, bold, fitted, width)]
        if len(rows) == 1: out.append((rows[0], size, bold, after, color, fitted)); continue
        after = max(after, 3)  # a little space under several rows
        for i, row in enumerate(rows):
            out.append((row, fitted, bold, after if i == len(rows) - 1 else 0, color, fitted))
    return out


def report_body_top(logo, record=None):
    # Where the page body starts: under the header (it is taller than the 0.45 inch top margin).
    _, row = _header_parts(logo, record)
    return max(PDF_BODY_MIN_TOP, PDF_HEADER_TOP + row + HEADER_RULE_ADDS + HEADER_END_SIZE * PDF_LINE + HEADER_END_AFTER)


def _detail_cells(record, reported, name):
    # (label, value) for the grid: 3 rows of 4, then Reason For Testing and Notes, each across the
    # whole width.
    weight = ''
    age_text = _fmt_number(record.get('field_02'))
    w = str(record.get('field_03') or '').strip()
    if w: weight = (_fmt_number(w).rstrip('0').rstrip('.') if re.fullmatch(r'[\d.]+', w) else w) + ' lbs'
    cells = [('organization', record.get('organization_name')), ('doctor', record.get('doctor')), ('contact', record.get('contact')), ('received_date', record.get('record_date')),
        ('subject_name', record.get('subject_name')), ('category', record.get('category_original')), ('subcategory', record.get('subcategory')), ('completed_date', reported),
        ('field_01', record.get('field_01')), ('field_02', age_text), ('field_03', weight), ('field_04', record.get('field_04'))]
    # rows hidden with Edit Page are left out and the rest close up, 4 to a row; the last cell of a
    # short row reaches across to the right edge.
    hidden = set(record.get('hidden') or ())
    cells = [(name[k], value or '') for k, value in cells if k not in hidden]
    rows = [cells[i:i+4] for i in range(0, len(cells), 4)]
    wide = [(name[k], record.get(k) or '') for k in ('field_05', 'notes') if k not in hidden]
    return rows, wide


def _spans(count):
    # Grid columns (of 4) used by each cell of a row with `count` cells: the last one takes what is left.
    return [1] * (count - 1) + [4 - (count - 1)] if count else []


def _report_names(labels):
    return {k: ((labels or {}).get(k) or default) for k, default in REPORT_FIELDS.items()}


def _hex(rgb): return '%02X%02X%02X' % tuple(rgb)


def _shade(cell, rgb):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc_pr = cell._tc.get_or_add_tcPr(); shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), _hex(rgb))
    tc_pr.append(shd)


def _cell_borders(cell, color, size_eighths, edges=('top', 'left', 'bottom', 'right')):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc_pr = cell._tc.get_or_add_tcPr(); borders = tc_pr.find(qn('w:tcBorders'))
    if borders is None: borders = OxmlElement('w:tcBorders'); tc_pr.append(borders)
    for edge in ('top', 'left', 'bottom', 'right'):
        element = OxmlElement(f'w:{edge}')
        if edge in edges:
            element.set(qn('w:val'), 'single'); element.set(qn('w:sz'), str(size_eighths))
            element.set(qn('w:space'), '0'); element.set(qn('w:color'), _hex(color))
        else: element.set(qn('w:val'), 'nil')
        borders.append(element)


def _v_center(cell):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc_pr = cell._tc.get_or_add_tcPr(); v = OxmlElement('w:vAlign'); v.set(qn('w:val'), 'center')
    tc_pr.append(v)


def _para(paragraph, text, size, bold=False, color=(0, 0, 0), before=0, after=0, align=None, mark_size=None):
    # Single line spacing; the paragraph mark gets the same size so an empty line is as tall as the text.
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    f = paragraph.paragraph_format; f.space_before = Pt(before); f.space_after = Pt(after)
    f.line_spacing_rule = WD_LINE_SPACING.SINGLE
    if align == 'right': paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_pr = paragraph._p.get_or_add_pPr(); r_pr = OxmlElement('w:rPr')
    fonts = OxmlElement('w:rFonts'); fonts.set(qn('w:ascii'), FONT); fonts.set(qn('w:hAnsi'), FONT)
    r_pr.append(fonts)
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), str(int(round((mark_size or size) * 2)))); r_pr.append(sz)
    p_pr.append(r_pr)
    if text:
        run = paragraph.add_run(str(text)); run.font.name = FONT; run.font.size = Pt(size); run.bold = bold
        run.font.color.rgb = RGBColor(*color)
    return paragraph


def _letterhead(section, logo_png, record=None):
    # Header: [logo] + title block (left-aligned), a dark blue line under it; on every page.
    import io
    from docx.shared import Pt, Emu
    from docx.enum.table import WD_TABLE_ALIGNMENT
    header = section.header; header.is_linked_to_previous = False
    logo = logo_size(logo_png); widths = _header_columns(logo)
    table = header.add_table(rows=1, cols=len(widths), width=Pt(PDF_TEXT_WIDTH)); _no_table_borders(table)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # the header's own paragraph ends it, after the table
    end = header.paragraphs[0]; end._p.addprevious(table._tbl)
    _para(end, '', HEADER_END_SIZE, after=HEADER_END_AFTER)
    cells = table.rows[0].cells
    for cell in cells:
        _v_center(cell); _cell_borders(cell, REPORT_ACCENT, int(HEADER_RULE * 8), edges=('bottom',))
    if logo:
        p = _para(cells[0].paragraphs[0], '', 1, mark_size=1)
        p.add_run().add_picture(io.BytesIO(logo_png), width=Emu(int(logo[0] * 12700)), height=Emu(int(logo[1] * 12700)))
    title_cell = cells[-1]
    for i, (text, size, bold, after, color, fitted) in enumerate(header_lines(record, logo)):
        p = title_cell.paragraphs[0] if i == 0 else title_cell.add_paragraph()
        # a smaller line gets the space of its full size after it, so the header keeps its height
        _para(p, text, fitted, bold, color, after=after + (size - fitted) * PDF_LINE)
    _set_widths(table, tuple(w / 72 for w in widths))


def generate_report_docx(target, record, rows, titles, reported, labels=None):
    """Writes the report to target (.docx): letterhead with the logo, the details grid, the results table and
 the text after the results. record: from report_record() (plus doctor, report_text, logo_png)."""
    name = _report_names(labels)
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.enum.table import WD_TABLE_ALIGNMENT
    document = Document()
    section = document.sections[0]
    section.page_width = Inches(8.5); section.page_height = Inches(11)
    section.left_margin = section.right_margin = Inches(0.48); section.top_margin = Inches(0.45)
    section.bottom_margin = Inches(0.45); section.header_distance = Inches(0.24)
    section.footer_distance = Inches(0.18)
    _letterhead(section, record.get('logo_png'), record)
    normal = document.styles['Normal']; normal.font.name = FONT; normal.font.size = Pt(10)
    normal.paragraph_format.space_after = Pt(0)

    # Status band and details grid (one table: Word joins tables that touch).
    grid_rows, wide = _detail_cells(record, reported, name)
    col = PDF_TEXT_WIDTH / 4
    grid = document.add_table(rows=1 + len(grid_rows) + len(wide), cols=4); _no_table_borders(grid)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    left = grid.rows[0].cells[0].merge(grid.rows[0].cells[1])
    right = grid.rows[0].cells[2].merge(grid.rows[0].cells[3])
    for cell in (left, right): _shade(cell, REPORT_ACCENT); _cell_borders(cell, REPORT_ACCENT, 8, edges=())
    _para(left.paragraphs[0], report_heading(record), BAND_SIZE, True, (255, 255, 255), BAND_PAD, BAND_PAD)
    _para(right.paragraphs[0], f"{name['record_number']}  {record.get('record_number') or ''}", BAND_SIZE, True, (255, 255, 255), BAND_PAD, BAND_PAD, align='right')
    def label_value(cell, label, value):
        _para(cell.paragraphs[0], str(label or '').upper(), LABEL_SIZE, True, REPORT_LABEL_GRAY, before=GRID_PAD)
        _para(cell.add_paragraph(), value, VALUE_SIZE, after=GRID_PAD)
        _cell_borders(cell, REPORT_GRID_GRAY, int(GRID_RULE * 8))
    for r, items in enumerate(grid_rows, start=1):
        at = 0
        for (label, value), span in zip(items, _spans(len(items))):
            cell = grid.rows[r].cells[at]
            if span > 1: cell = cell.merge(grid.rows[r].cells[at+span-1])
            label_value(cell, label, value); at += span
    for r, item in enumerate(wide, start=1 + len(grid_rows)):
        label_value(grid.rows[r].cells[0].merge(grid.rows[r].cells[3]), *item)
    # the full-width rows may continue on the next page
    for row in grid.rows[:1+len(grid_rows)]:
        _keep_row_together(row)
    _set_widths(grid, (col / 72,) * 4)

    document.add_paragraph().paragraph_format.space_after = Pt(2)

    # Results table: unchanged (header repeats on every page; 1-8 columns).
    n = max(1, len(titles)); usable = 7.54
    widths = (1.9, 1.4, 1.0, 1.6, 1.64) if n == 5 else ((usable,) if n == 1 else tuple([round(usable * 0.26, 2)] + [round(usable * 0.74 / (n - 1), 2)] * (n - 1)))
    size = 11 if n <= 5 else 10 if n <= 6 else 9
    details_page = document.add_table(rows=2, cols=n); _no_table_borders(details_page)
    details_page.alignment = WD_TABLE_ALIGNMENT.CENTER
    rule, header = details_page.rows[0], details_page.rows[1]
    for row in (rule, header): _repeat_header(row); _keep_row_together(row)
    _exact_height(rule, 0.03)
    for cell in rule.cells: _write(cell, [''], size=1); _set_cell_border(cell, bottom='single')
    for cell, title in zip(header.cells, titles):
        _write(cell, [title], size=size); _set_cell_border(cell, bottom='single')
    for values in rows:
        row = details_page.add_row(); _keep_row_together(row)
        for cell, value in zip(row.cells, list(values) + [''] * n):
            _write(cell, [value], size=size, bold_first=False)
    _set_widths(details_page, widths)

    # Text after the results (this record's own text: bold, underline, line spacing).
    after_lines, factor = styled_lines(record.get('report_text'), record.get('report_style'))
    if any(t.strip() for line in after_lines for t, _, _ in line):
        from docx.enum.text import WD_LINE_SPACING
        rule = {1.0: WD_LINE_SPACING.SINGLE, 1.5: WD_LINE_SPACING.ONE_POINT_FIVE, 2.0: WD_LINE_SPACING.DOUBLE} [factor]
        document.add_paragraph().paragraph_format.space_after = Pt(2)
        for line in after_lines:
            p = _para(document.add_paragraph(), '', AFTER_SIZE); p.paragraph_format.line_spacing_rule = rule
            for piece, bold, under in line:
                run = p.add_run(piece); run.font.name = FONT; run.font.size = Pt(AFTER_SIZE); run.bold = bold
                run.underline = under or None

    _page_number_footer(section)
    props = document.core_properties
    props.title = f"Report {record.get('record_number') or ''}".strip()
    props.author = 'Ariadne Key'; props.last_modified_by = 'Ariadne Key'
    props.identifier = REPORT_SOURCE_ID
    # none of the python-docx template's own details: its comment, its 2013 dates, and the
    # "Microsoft Macintosh Word" program name in docProps/app.xml
    import datetime as _dt
    now = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0)
    props.comments = ''; props.created = now; props.modified = now; props.revision = 1
    for part in document.part.package.iter_parts():
        if str(part.partname) == '/docProps/app.xml':
            part._blob = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
                'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                '<Application>Ariadne Key</Application><DocSecurity>0</DocSecurity></Properties>').encode('utf-8')
    document.save(target)
    return target


def _pdf_lines(text, bold, size, width):
    return _pdf_wrap(text, bold, size, width) or ['']


def _pdf_rich_wrap(line, size, width):
    # One line of (text, bold, underline) pieces wrapped like _pdf_wrap (break after spaces and after a
    # hyphen between letters; a word longer than the line is broken between letters); tabs to Word's 0.5 inch
    # stops. Returns lines of pieces.
    chars = []
    for text, bold, under in line:
        for ch in text:
            if ch == '\t':
                done = sum(_pdf_width(c, b, size) for c, b, _ in chars)
                stop = (int(done // 36) + 1) * 36
                while done + _pdf_width(' ', bold, size) <= stop:
                    chars.append((' ', bold, under)); done += _pdf_width(' ', bold, size)
            else: chars.append((ch, bold, under))
    plain = ''.join(c for c, _, _ in chars); words = []; start = 0
    for i, ch in enumerate(plain):
        nxt = plain[i+1] if i + 1 < len(plain) else ''
        if (ch == ' ' and nxt != ' ') or (ch in '-\u2010\u2013\u2014' and i > 0 and plain[i-1] not in ' -' and nxt not in ' -' and nxt):
            words.append(chars[start:i+1]); start = i + 1
    if start < len(chars): words.append(chars[start:])
    width_of = lambda cs: sum(_pdf_width(c, b, size) for c, b, _ in cs)
    def trimmed(cs):
        while cs and cs[-1][0] == ' ': cs = cs[:-1]
        return cs
    lines = []; current = []
    for word in words:
        if width_of(trimmed(current + word)) <= width + 0.01: current = current + word; continue
        if current: lines.append(trimmed(current)); current = []
        while width_of(trimmed(word)) > width + 0.01:
            cut = 1
            while cut < len(word) and width_of(word[:cut+1]) <= width + 0.01: cut += 1
            lines.append(word[:cut]); word = word[cut:]
        current = word
    lines.append(trimmed(current))
    out = []
    for cs in lines:
        pieces = []
        for c, b, u in cs:
            if pieces and pieces[-1][1] == b and pieces[-1][2] == u: pieces[-1][0] += c
            else: pieces.append([c, b, u])
        out.append([tuple(p) for p in pieces])
    return out


def generate_report_pdf(target, record, rows, titles, reported, labels=None):
    """Writes the report to target (.pdf), laid out like the Word report (see generate_report_docx)."""
    import io
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.pdfbase import pdfdoc
    from reportlab.lib.utils import ImageReader
    name = _report_names(labels); fonts = _pdf_fonts(); inch = 72
    logo_png = record.get('logo_png'); logo = logo_size(logo_png)
    body_top = report_body_top(logo, record)
    w = _PdfWriter(); w.new_page(body_top)
    x0 = PDF_LEFT; col = PDF_TEXT_WIDTH / 4
    label_h = LABEL_SIZE * PDF_LINE; value_line = VALUE_SIZE * PDF_LINE
    # Status band
    band_h = BAND_PAD + BAND_SIZE * PDF_LINE + BAND_PAD
    w.op('fill', x0, w.y, PDF_TEXT_WIDTH, band_h, REPORT_ACCENT)
    base = w.y + BAND_PAD + BAND_SIZE * PDF_ABOVE_BASE
    w.op('ctext', x0 + PDF_CELL_PAD, base, report_heading(record), True, BAND_SIZE, (255, 255, 255))
    acc = f"{name['record_number']}  {record.get('record_number') or ''}"
    w.op('ctext', x0 + PDF_TEXT_WIDTH - PDF_CELL_PAD - _pdf_width(acc, True, BAND_SIZE), base, acc, True, BAND_SIZE, (255, 255, 255))
    w.y += band_h
    # Details grid
    grid_rows, wide = _detail_cells(record, reported, name)
    def grid_row(items, widths, may_split=False):
        cells = [(str(label or '').upper(), _pdf_lines(value, False, VALUE_SIZE, cw - 2 * PDF_CELL_PAD)) for (label, value), cw in zip(items, widths)]
        lines = max(len(v) for _, v in cells)
        height = GRID_PAD + label_h + lines * value_line + GRID_PAD + GRID_RULE_ADDS
        if w.y + height > PDF_BODY_BOTTOM + 0.01 and not may_split: w.new_page(body_top)
        start = 0; first = True
        while True:
            top = w.y
            room = PDF_BODY_BOTTOM - top - GRID_RULE_ADDS - (GRID_PAD + label_h if first else 0) - GRID_PAD
            fit = lines - start if not may_split else max(0, min(lines - start, int((room + 0.01) // value_line)))
            if may_split and fit == 0 and (start < lines or first):
                w.new_page(body_top); continue
            part_h = GRID_RULE_ADDS + (GRID_PAD + label_h if first else 0) + fit * value_line + (GRID_PAD if start + fit >= lines else 0)
            x = x0
            for (label, values), cw in zip(cells, widths):
                w.op('box', x, top, cw, part_h, REPORT_GRID_GRAY, GRID_RULE)
                y = top + GRID_RULE_ADDS
                if first:
                    w.op('ctext', x + PDF_CELL_PAD, y + GRID_PAD + LABEL_SIZE * PDF_ABOVE_BASE, label, True, LABEL_SIZE, REPORT_LABEL_GRAY)
                    y += GRID_PAD + label_h
                for line in values[start:start+fit]:
                    if line:
                        w.op('ctext', x + PDF_CELL_PAD, y + VALUE_SIZE * PDF_ABOVE_BASE, line, False, VALUE_SIZE, (0, 0, 0))
                    y += value_line
                x += cw
            w.y = top + part_h; start += fit; first = False
            if start >= lines: break
            w.new_page(body_top)
    for items in grid_rows: grid_row(items, tuple(col * span for span in _spans(len(items))))
    for item in wide: grid_row([item], (PDF_TEXT_WIDTH,), may_split=True)
    w.y += GRID_RULE_ADDS
    w.y += PDF_GAP
    if w.y > PDF_BODY_BOTTOM: w.new_page(body_top)
    # Results: unchanged (the rule and headings repeat on every page; rows never split).
    n = max(1, len(titles)); usable = 7.54
    widths = (1.9, 1.4, 1.0, 1.6, 1.64) if n == 5 else ((usable,) if n == 1 else tuple([round(usable * 0.26, 2)] + [round(usable * 0.74 / (n - 1), 2)] * (n - 1)))
    cols = tuple(x * inch for x in widths)
    size = 11 if n <= 5 else 10 if n <= 6 else 9
    heading = ([_PdfCell([title], width, size=size) for title, width in zip(list(titles) + [''] * n, cols)], True)
    result_rows = [('rule',), heading] + [([_PdfCell([value], width, size=size, bold_first=False) for value, width in zip(list(values) + [''] * n, cols)], False) for values in rows]
    if result_rows[2:]:
        first_need = PDF_RULE_ROW + max(c.height() for c in heading[0]) + PDF_BORDER + max(c.height() for c in result_rows[2][0])
        if w.y + first_need > PDF_BODY_BOTTOM + 0.01: w.new_page(body_top)
    _pdf_table(w, cols, result_rows, repeat=[('rule',), heading], split_rows=False, body_top=body_top)
    # Text after the results (bold, underline, line spacing; as in Word, the extra space of 1.5 lines
    # and Double is above each line)
    after_lines, factor = styled_lines(record.get('report_text'), record.get('report_style'))
    if any(t.strip() for line in after_lines for t, _, _ in line):
        w.y += PDF_GAP; line_h = AFTER_SIZE * PDF_LINE * factor; extra = line_h - AFTER_SIZE * PDF_LINE
        for part in after_lines:
            for line in _pdf_rich_wrap(part, AFTER_SIZE, PDF_TEXT_WIDTH):
                if w.y + line_h > PDF_BODY_BOTTOM + 0.01: w.new_page(body_top)
                base = w.y + extra + AFTER_SIZE * PDF_ABOVE_BASE; x = x0
                for k, (piece, bold, under) in enumerate(line):
                    wd = _pdf_width(piece, bold, AFTER_SIZE)
                    w.op('ctext', x, base, piece, bold, AFTER_SIZE, (0, 0, 0))
                    if under and piece.strip():
                        # spaces at the end of the line are not underlined (as in Word)
                        shown = _pdf_width(piece.rstrip(' '), bold, AFTER_SIZE) if k == len(line) - 1 else wd
                        w.op('fill', x, base + AFTER_SIZE * UNDERLINE_POSITION, shown, AFTER_SIZE * UNDERLINE_THICKNESS, (0, 0, 0))
                    x += wd
                w.y += line_h
    # Draw: letterhead and "Page X of Y" on every page.
    c = rl_canvas.Canvas(str(target), pagesize=PDF_PAGE, pageCompression=1, initialFontName=fonts['regular'], initialFontSize=10)
    c.setTitle(f"Report {record.get('record_number') or ''}".strip()); c.setAuthor('Ariadne Key')
    c.setCreator('Ariadne Key')
    c.setSubject(''); c.setKeywords('')
    _pdf_mark(c, pdfdoc)
    H = PDF_PAGE[1]; total = len(w.pages)
    head_cols, row_h = _header_parts(logo, record); letterhead = header_lines(record, logo)
    image = ImageReader(io.BytesIO(logo_png)) if logo else None
    def rgb(v): return tuple(x / 255 for x in v)
    for number, ops in enumerate(w.pages, 1):
        # letterhead
        top = PDF_HEADER_TOP
        if logo:
            c.drawImage(image, x0 + PDF_CELL_PAD, H - (top + (row_h - logo[1]) / 2 + logo[1]), logo[0], logo[1], mask='auto')
        text_h = sum(size * PDF_LINE + after for _, size, _, after, _, _ in letterhead)
        y = top + (row_h - text_h) / 2; tx = x0 + (head_cols[0] if logo else 0) + PDF_CELL_PAD
        for text, size, bold, after, color, fitted in letterhead:
            c.setFillColorRGB(*rgb(color)); c.setFont(fonts['bold' if bold else 'regular'], fitted)
            c.drawString(tx, H - (y + fitted * PDF_ABOVE_BASE), text); y += size * PDF_LINE + after
        c.setStrokeColorRGB(*rgb(REPORT_ACCENT)); c.setLineWidth(HEADER_RULE)
        rule_y = top + row_h + HEADER_RULE / 2; c.line(x0, H - rule_y, x0 + PDF_TEXT_WIDTH, H - rule_y)
        c.setFillColorRGB(0, 0, 0); c.setStrokeColorRGB(0, 0, 0); c.setLineWidth(1)
        for op in ops:
            kind = op[0]
            if kind == 'text':
                _, x, base, text, bold, size = op; c.setFillColorRGB(0, 0, 0)
                c.setFont(fonts['bold' if bold else 'regular'], size)
                c.drawString(x, H - base, text)
            elif kind == 'ctext':
                _, x, base, text, bold, size, color = op; c.setFillColorRGB(*rgb(color))
                c.setFont(fonts['bold' if bold else 'regular'], size)
                c.drawString(x, H - base, text)
            elif kind == 'fill':
                _, x, y0, wd, ht, color = op; c.setFillColorRGB(*rgb(color))
                c.rect(x, H - y0 - ht, wd, ht, fill=1, stroke=0)
            elif kind == 'box':
                _, x, y0, wd, ht, color, lw = op; c.setStrokeColorRGB(*rgb(color)); c.setLineWidth(lw)
                c.rect(x, H - y0 - ht, wd, ht, fill=0, stroke=1); c.setStrokeColorRGB(0, 0, 0)
                c.setLineWidth(1)
            else:
                _, x1, y1, x2, y2 = op; c.setStrokeColorRGB(0, 0, 0); c.setLineWidth(1)
                c.line(x1, H - y1, x2, H - y2)
        c.setFillColorRGB(0, 0, 0); c.setFont(fonts['regular'], 9)
        footer_base = PDF_FOOTER_BOTTOM - 9 * PDF_LINE + 9 * PDF_ABOVE_BASE
        c.drawCentredString(PDF_LEFT + PDF_TEXT_WIDTH / 2, H - footer_base, f'Page {number} of {total}')
        c.showPage()
    c.save()
    return target
