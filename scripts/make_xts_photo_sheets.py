#!/usr/bin/env python3
"""Generate the five-page xylazine (XTS) tester photo sheets as a Word file.

    python3 scripts/make_xts_photo_sheets.py docs/xts_strip_photo_sheets.docx

Same look and print layout as docs/mts_strip_photo_sheets.docx (US Letter
landscape, 0.5 in margins, 1.0 in bottom margin holding the instructions).
Testers tape the strips into the shaded boxes, write the line intensity, tick
Inv/Neg, photograph the whole page and upload it to the matching photo question
of the xylazine lot-characteristics form.

  Page 1  25 strips, 2500 ng/mL xylazine in DI water
  Page 2  25 strips, 2500 ng/mL xylazine in hard tap water
  Page 3  25 strips, 1000 ng/mL xylazine in DI water
  Page 4  3 DI water blanks + 10 interferents at 2.0 mg/mL
  Page 5  the same 10 interferents at 0.7 mg/mL, then at 0.2 mg/mL (follow-up only)

If the form's interferent panel changes, edit SUBSTANCES below and regenerate.
Requires python-docx.
"""
import sys
from xml.sax.saxutils import escape

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import parse_xml
from docx.shared import Inches, Pt, Twips

W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

# (code printed on the sheet, full name, controlled substance?), in the form's order.
SUBSTANCES = [
    ('APRACLONI', 'apraclonidine', False),
    ('CETIRI', 'cetirizine', False),
    ('CLONI', 'clonidine', False),
    ('DIPHEN', 'diphenhydramine', False),
    ('KETA', 'ketamine', True),
    ('LIDO', 'lidocaine', False),
    ('METH', 'methamphetamine', True),
    ('PROMETH', 'promethazine', False),
    ('ROMI', 'romifidine', False),
    ('TIZA', 'tizanidine', False),
]
SUB_LABELS = [('*' if c else '') + code for code, _, c in SUBSTANCES]

GRAY = '7F7F7F'
TAPE_BORDER = '5B7FA6'
HEAD_FILL = 'DCE6F1'
TAPE_FILL = 'EEF3F8'
FILL_BLANK, FILL_HI, FILL_MID, FILL_LO = 'DDEBDD', 'FBE5D0', 'FFF2CC', 'E4DFEC'

TOTAL_W = 14400          # 10.0 in of printable width, in twips
TAPE_H = 5760            # 4.0 in; strips are at most 4 in long
GENERAL = ('Tape each strip in its shaded box, all in the same orientation (dip end down). '
           'Write the test line intensity (0 to 10; 0 = no test line) in the box below it. '
           'Tick Inv if the control line did not develop (invalid) and Neg if the strip reads negative. '
           'Leave unused positions blank. Photograph the whole page so the brand, lot number, expiration date '
           'and every strip are visible, then enter the results in the form and upload the photo. ')
KEY = ('Key: ' + '; '.join(f'{code} {name}' for code, name, _ in SUBSTANCES)
       + '. An asterisk marks a controlled substance.')


def borders(kind, color):
    return ''.join(f'<w:{s} w:val="{kind}" w:sz="6" w:space="0" w:color="{color}"/>'
                   for s in ('top', 'left', 'bottom', 'right'))


def run(text, size, bold=False, color=None):
    c = f'<w:color w:val="{color}"/>' if color else ''
    return (f'<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial"/>'
            f'<w:b w:val="{1 if bold else 0}"/>{c}<w:sz w:val="{size}"/></w:rPr>'
            f'<w:t xml:space="preserve">{escape(text)}</w:t></w:r>')


def cell(width, content='', span=1, fill=None, kind='single', color=GRAY, vert=False,
         valign='center', jc='center', mar=(20, 20, 20, 20)):
    shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else ''
    span_xml = f'<w:gridSpan w:val="{span}"/>' if span > 1 else ''
    td = '<w:textDirection w:val="btLr"/>' if vert else ''
    t, l, b, r = mar
    return (f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{span_xml}'
            f'<w:tcBorders>{borders(kind, color)}</w:tcBorders>{shd}{td}'
            f'<w:tcMar><w:top w:w="{t}" w:type="dxa"/><w:left w:w="{l}" w:type="dxa"/>'
            f'<w:bottom w:w="{b}" w:type="dxa"/><w:right w:w="{r}" w:type="dxa"/></w:tcMar>'
            f'<w:vAlign w:val="{valign}"/></w:tcPr>'
            f'<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="{jc}"/></w:pPr>{content}</w:p></w:tc>')


def row(height, cells):
    return (f'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="{height}" w:hRule="exact"/></w:trPr>'
            f'{"".join(cells)}</w:tr>')


def table(grid, rows):
    g = ''.join(f'<w:gridCol w:w="{w}"/>' for w in grid)
    return (f'<w:tbl {W_NS}><w:tblPr><w:tblW w:w="{sum(grid)}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'
            f'<w:tblGrid>{g}</w:tblGrid>{"".join(rows)}</w:tbl>')


def header_table(page_no, n_pages, what):
    grid = [3200, 2900, 2400, 2400, 3500]
    title = (run('XYLAZINE', 30, True) + run(f'  test strips  |  Page {page_no} of {n_pages}:  ', 26)
             + run(what, 26, True))
    top = row(420, [cell(TOTAL_W, title, span=5, fill=HEAD_FILL, valign='center', jc='left', mar=(30, 100, 30, 60))])
    labels = ['Brand name', 'Lot number', 'Expiration date', 'Date tested', 'Tester name or initials']
    info = row(540, [cell(w, run(t, 15, color='595959'), valign='top', jc='left', mar=(25, 80, 20, 40))
                     for w, t in zip(grid, labels)])
    return table(grid, [top, info])


def spacer(size=6):
    return (f'<w:p {W_NS}><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>'
            f'<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="{size}"/></w:rPr>'
            f'<w:t xml:space="preserve"> </w:t></w:r></w:p>')


def strip_table(groups, label_h=None, label_size=13):
    """groups: list of (group title or None, fill, [position labels]).
    Rows: [group title], [vertical labels], numbers or labels, tape, intensity, Inv, Neg."""
    n = sum(len(g[2]) for g in groups)
    w = TOTAL_W // n
    grid = [w] * n
    grid[-1] += TOTAL_W - w * n
    rows = []
    has_titles = any(g[0] for g in groups)
    if has_titles:
        rows.append(row(240, [cell(w * len(g[2]) + (TOTAL_W - w * n if gi == len(groups) - 1 else 0),
                                   run(g[0], 15, True), span=len(g[2]), fill=g[1])
                              for gi, g in enumerate(groups)]))
    head = []
    for g in groups:
        for lab in g[2]:
            if label_h:   # named positions: vertical label text
                head.append(cell(w, run(lab, label_size, True), fill=g[1], vert=True))
            else:         # numbered positions
                head.append(cell(w, run(lab, 18, True), fill=HEAD_FILL))
    rows.append(row(label_h or 340, head))
    rows.append(row(TAPE_H, [cell(w, fill=TAPE_FILL, kind='dashed', color=TAPE_BORDER) for _ in range(n)]))
    rows.append(row(640, [cell(w) for _ in range(n)]))
    rows.append(row(320, [cell(w, run('Inv ☐', 16)) for _ in range(n)]))
    rows.append(row(320, [cell(w, run('Neg ☐', 16)) for _ in range(n)]))
    return table(grid, rows)


def pages():
    nums = [str(i) for i in range(1, 26)]
    return [
        ('25 strips at 2500 ng/mL xylazine in DI water',
         [(None, HEAD_FILL, nums)], None, 13,
         GENERAL + '(Strip numbers match the 2500 ng/mL DI water block of the form.)'),
        ('25 strips at 2500 ng/mL xylazine in hard tap water',
         [(None, HEAD_FILL, nums)], None, 13,
         GENERAL + '(Strip numbers match the 2500 ng/mL tap water block of the form.)'),
        ('25 strips at 1000 ng/mL xylazine in DI water',
         [(None, HEAD_FILL, nums)], None, 13,
         GENERAL + '(Strip numbers match the 1000 ng/mL DI water block of the form.)'),
        ('3 DI water blanks and 10 interferents at 2.0 mg/mL',
         [('DI WATER BLANKS (3)', FILL_BLANK, ['DI water 1', 'DI water 2', 'DI water 3']),
          ('INTERFERENTS AT 2.0 mg/mL', FILL_HI, SUB_LABELS)], 1000, 16,
         GENERAL + KEY),
        ('10 interferents at 0.7 mg/mL, then at 0.2 mg/mL (follow-up only)',
         [('INTERFERENTS AT 0.7 mg/mL (follow-up only)', FILL_MID, SUB_LABELS),
          ('INTERFERENTS AT 0.2 mg/mL (follow-up only)', FILL_LO, SUB_LABELS)], 1000, 13,
         GENERAL + 'Run a substance at 0.7 and 0.2 mg/mL only if it was positive or faint at 2.0 mg/mL; '
                   'leave the other positions blank. ' + KEY),
    ]


def build(out_path):
    doc = Document()
    body = doc.element.body
    pg = pages()

    def append(xml):
        body.insert(list(body).index(body.sectPr), parse_xml(xml))

    # python-docx starts with one empty paragraph; drop it so page 1 starts at the top
    for p in list(body.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p')):
        body.remove(p)

    for i, (what, groups, label_h, label_size, _) in enumerate(pg):
        append(header_table(i + 1, len(pg), what))
        append(spacer(6))
        append(strip_table(groups, label_h, label_size))
        append(spacer(4))
        if i < len(pg) - 1:
            doc.add_section(WD_SECTION.NEW_PAGE)

    for sec, (_, _, _, _, footer) in zip(doc.sections, pg):
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width, sec.page_height = Twips(15840), Twips(12240)
        sec.left_margin = sec.right_margin = sec.top_margin = Inches(0.5)
        sec.bottom_margin = Inches(1.0)
        sec.header_distance = sec.footer_distance = Inches(0.5)
        sec.footer.is_linked_to_previous = False
        p = sec.footer.paragraphs[0]
        p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0)
        r = p.add_run(footer)
        r.font.name = 'Arial'
        r.font.size = Pt(6.5)
    doc.core_properties.title = 'Xylazine test strip photo sheets'
    doc.save(out_path)


if __name__ == '__main__':
    build(sys.argv[1] if len(sys.argv) > 1 else 'docs/xts_strip_photo_sheets.docx')
    print('wrote', sys.argv[1] if len(sys.argv) > 1 else 'docs/xts_strip_photo_sheets.docx')
