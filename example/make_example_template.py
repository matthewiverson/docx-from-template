#!/usr/bin/env python3
"""Build the two demo templates used to try the skill.

    python3 make_example_template.py

A real template is made by a person in Word (see reference/making-a-template.md).
This script exists only so the skill can be tried on a machine with no house
letterhead to hand, and as a worked example of what a template needs.

  example-template.docx         a letterhead: a distinct first-page header, a
                                running header with a {{REF}} token and live
                                page numbers, a footer, a Normal style that
                                sets the body font
  example-report-template.docx  a cover page that is kept, then a body section
"""
import sys

try:
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor
except ImportError:
    sys.exit("python-docx is required:  pip install python-docx")

INK = RGBColor(0x2B, 0x5D, 0x4F)


def add_field(paragraph, instruction):
    """Insert a live Word field (e.g. 'PAGE', 'NUMPAGES') into a paragraph."""
    run = paragraph.add_run()
    for kind, attrs, text in (
        ('fldChar', {qn('w:fldCharType'): 'begin'}, None),
        ('instrText', {qn('xml:space'): 'preserve'}, f' {instruction} '),
        ('fldChar', {qn('w:fldCharType'): 'end'}, None),
    ):
        el = run._r.makeelement(qn(f'w:{kind}'), attrs)
        if text is not None:
            el.text = text
        run._r.append(el)
    return run


def body_font(doc):
    """Normal: the font every generated paragraph inherits."""
    normal = doc.styles['Normal']
    normal.font.name = 'Georgia'
    normal.font.size = Pt(11)
    normal.element.rPr.rFonts.set(qn('w:eastAsia'), 'Georgia')
    normal.paragraph_format.space_after = Pt(0)   # letters space with blank lines


def letterhead():
    doc = Document()
    section = doc.sections[0]
    for side in ('top_margin', 'bottom_margin', 'left_margin', 'right_margin'):
        setattr(section, side, Inches(1.0))
    section.different_first_page_header_footer = True
    body_font(doc)

    # first-page header: the letterhead
    p = section.first_page_header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('EXAMPLE CORPORATION')
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = INK

    # running header (page 2 on): a reference line and page numbers
    hp = section.header.paragraphs[0]
    hp.add_run('{{REF}}  |  Page ')        # the token is replaced via "substitutions"
    add_field(hp, 'PAGE')
    hp.add_run(' of ')
    add_field(hp, 'NUMPAGES')
    section.header.add_paragraph()

    for footer in (section.footer, section.first_page_footer):
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.add_run('100 Example Street | Anytown, ST 00000 | (555) 555-0100 | example.com').font.size = Pt(9)

    # a sample body: cleared by the generator, kept so the inspector shows the shape
    doc.add_paragraph('January 1, 2030')
    doc.add_paragraph()
    doc.add_paragraph('Recipient Name\nRecipient Organization')
    doc.add_paragraph()
    doc.add_paragraph('Dear Recipient Name:')
    doc.add_paragraph()
    doc.add_paragraph('Body text goes here.')
    doc.add_paragraph()
    table = doc.add_table(rows=1, cols=2, style='Table Grid')
    table.cell(0, 0).text = 'Label'
    table.cell(0, 1).text = 'Value'
    doc.add_paragraph()
    doc.add_paragraph('Sincerely,')

    doc.save('example-template.docx')
    print('Wrote example-template.docx')


def report():
    """A cover page that must survive, then a body section.

    The cover is ordinary template content. content-report.json keeps it with
    "preserve_body_through": "{{REPORT_DATE}}", the LAST text on the cover, so
    the generator clears only what comes after the cover's section break.
    """
    doc = Document()
    normal = doc.styles['Normal']
    normal.font.name = 'Georgia'
    normal.font.size = Pt(11)
    normal.element.rPr.rFonts.set(qn('w:eastAsia'), 'Georgia')

    # section 1: the cover
    for _ in range(6):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run('EXAMPLE CORPORATION')
    r.bold = True
    r.font.size = Pt(22)
    r.font.color.rgb = INK
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run('{{REPORT_TITLE}}').font.size = Pt(16)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run('{{REPORT_DATE}}')   # the marker: the last text on the cover

    # section 2: the body, with its own running header
    body = doc.add_section(WD_SECTION.NEW_PAGE)
    body.header.is_linked_to_previous = False
    hp = body.header.paragraphs[0]
    hp.add_run('{{REPORT_TITLE}}  |  Page ')
    add_field(hp, 'PAGE')

    # a sample body: cleared by the generator
    doc.add_paragraph('Summary', style='Heading 1')
    doc.add_paragraph('Body text goes here.')
    doc.add_paragraph('A point.', style='List Bullet')   # used once, so the template defines the style

    doc.save('example-report-template.docx')
    print('Wrote example-report-template.docx')


if __name__ == '__main__':
    letterhead()
    report()
