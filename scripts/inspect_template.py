#!/usr/bin/env python3
"""Report what a .docx template offers, so content can be written against it.

    python3 inspect_template.py letterhead.docx

Prints the paragraph and table styles you may name in content.json, the page
setup, the text and fields of each header and footer, the {{TOKENS}} found in
headers, footers and body, the body as it stands (in order), and what in the
file will travel into every document rendered from it (author properties,
comments, images). Works on rendered output too.
"""

import re
import sys
import zipfile

try:
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml.ns import qn
    from docx.shared import Emu
except ImportError:
    sys.exit("python-docx is required:  pip install python-docx")

TOKEN = re.compile(r'\{\{[^{}]+\}\}')


def inches(v):
    return 'n/a' if v is None else f'{Emu(v).inches:.2f}"'


def text_of(el):
    """Text of an element; a line break shows as ' / ' so lines do not run together."""
    out = []
    for node in el.iter(qn('w:t'), qn('w:br'), qn('w:tab')):
        out.append(node.text or '' if node.tag == qn('w:t') else (' / ' if node.tag == qn('w:br') else ' '))
    return ''.join(out)


def plain(el):
    """Text exactly as substitution reads it: text nodes only."""
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))


def fields_in(root):
    """Names of the fields in a part (PAGE, NUMPAGES, DATE ...), in order.

    A field's instruction may be split over several <w:instrText> elements
    ("NUMPAGES", then a formatting switch): only the first one after each
    field start names the field."""
    names, expecting = [], False

    def note(code):
        word = (code or '').split()
        if word and word[0].upper() not in names:
            names.append(word[0].upper())

    for el in root.iter(qn('w:fldChar'), qn('w:instrText'), qn('w:fldSimple')):
        if el.tag == qn('w:fldChar'):
            expecting = el.get(qn('w:fldCharType')) == 'begin'
        elif el.tag == qn('w:instrText'):
            if expecting and (el.text or '').strip():
                note(el.text)
                expecting = False
        else:
            note(el.get(qn('w:instr')))
    return names


def tokens_in(root):
    """(tokens, the ones Word has split across runs) found in a part's paragraphs."""
    found, split = set(), set()
    for p in root.iter(qn('w:p')):
        here = set(TOKEN.findall(plain(p)))
        found |= here
        whole = set()
        for t in p.iter(qn('w:t')):
            whole |= set(TOKEN.findall(t.text or ''))
        split |= here - whole
    return found, split


def show_part(label, root):
    lines = [text_of(p) for p in root.iter(qn('w:p'))]
    lines = [t for t in lines if t.strip()]
    fields = fields_in(root)
    if not lines and not fields:
        return
    print(f'  {label}:')
    for t in lines:
        print(f'    {t!r}')
    if fields:
        print(f'    [fields: {", ".join(fields)} — live; substitution leaves them alone]')


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    path = sys.argv[1]
    try:
        doc = Document(path)
    except Exception as e:
        sys.exit(f'inspect_template: cannot open {path!r}: {e}')

    print('=== PARAGRAPH STYLES (use as "style" on a paragraph or list block) ===')
    para_styles = [s.name for s in doc.styles if s.type == WD_STYLE_TYPE.PARAGRAPH]
    for name in para_styles:
        print(f'  {name}')
    for needed in ('List Bullet', 'List Number'):
        if needed not in para_styles:
            print(f'  NOTE: no "{needed}" style — a list block needs "style" set to one that exists,')
            print('        or apply that list style once in Word so the template defines it.')

    print('\n=== TABLE STYLES (use as "style" on a table block) ===')
    table_styles = [s.name for s in doc.styles if s.type == WD_STYLE_TYPE.TABLE]
    for name in table_styles:
        print(f'  {name}')
    if 'Table Grid' not in table_styles:
        print('  NOTE: no "Table Grid" style (the default for table blocks) — name one of the above.')

    normal = doc.styles['Normal'].font
    print('\n=== DEFAULT (Normal style) ===')
    print(f'  font: {normal.name or "(inherited from theme)"}')
    print(f'  size: {normal.size.pt if normal.size else "(inherited from theme)"}')
    if normal.name is None:
        print('  NOTE: Normal has no explicit font, so it comes from the theme.')
        print('        Table cells sometimes ignore it — if cell text renders in')
        print('        the wrong face, set "default_font" in content.json.')

    print('\n=== SECTIONS ===')
    for i, s in enumerate(doc.sections):
        print(f'  section {i}: margins L {inches(s.left_margin)} R {inches(s.right_margin)} '
              f'T {inches(s.top_margin)} B {inches(s.bottom_margin)}  '
              f'different_first_page={s.different_first_page_header_footer}')

    # Which section uses each header/footer part, and for which pages. Read from
    # the section properties, so nothing is created by asking.
    R_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    PAGES = {'first': 'first page', 'even': 'even pages', 'default': 'other pages'}
    roles = {}
    for n, sect in enumerate(doc.element.body.iter(qn('w:sectPr'))):
        for ref in sect.iter(qn('w:headerReference'), qn('w:footerReference')):
            roles.setdefault(ref.get(R_ID), []).append(f'section {n}, {PAGES.get(ref.get(qn("w:type")), "?")}')

    print('\n=== HEADERS AND FOOTERS (every one the file contains) ===')
    found, split = set(), set()
    shown = False
    for rid, rel in doc.part.rels.items():
        if rel.reltype in (RT.HEADER, RT.FOOTER) and not rel.is_external:
            root = rel.target_part.element
            kind = 'header' if rel.reltype == RT.HEADER else 'footer'
            show_part(f'{kind}: {"; ".join(roles.get(rid, ["not used by any section"]))}', root)
            f, sp = tokens_in(root)
            found |= f
            split |= sp
            shown = True
    if not shown:
        print('  (none)')

    print('\n=== TOKENS FOUND ===')
    print('  headers/footers: ' + (', '.join(sorted(found)) if found else
                                   '(none — type {{TOKENS}} in Word where header or footer text varies)'))
    body_found, body_split = tokens_in(doc.element.body)
    if body_found:
        print('  body: ' + ', '.join(sorted(body_found)))
        print('        (body tokens are substituted only in a region kept with "preserve_body_through";')
        print('         the rest of the body is cleared)')
    if split | body_split:
        print('  split across runs by Word: ' + ', '.join(sorted(split | body_split)))
        print('        (still substituted; the replacement takes the formatting of the run the token starts in)')

    print('\n=== EXISTING BODY, in order (cleared and replaced at render) ===')
    style_name = {s.style_id: s.name for s in doc.styles}
    for el in doc.element.body:
        tag = el.tag.split('}')[-1]
        if tag == 'p':
            t = text_of(el)
            style = el.find(qn('w:pPr') + '/' + qn('w:pStyle'))
            name = style_name.get(style.get(qn('w:val')), style.get(qn('w:val'))) if style is not None else 'Normal'
            brk = '  [section break]' if el.find(qn('w:pPr') + '/' + qn('w:sectPr')) is not None else ''
            if t.strip() or brk:
                print(f'  [{name}] {t[:110]}{brk}')
        elif tag == 'tbl':
            rows = el.findall(qn('w:tr'))
            first = ' | '.join(text_of(c)[:24] for c in rows[0].findall(qn('w:tc'))) if rows else ''
            print(f'  [table, {len(rows)} rows] {first}')
        elif tag == 'sdt':
            print(f'  [content control] {text_of(el)[:110]}')

    print('\n=== TRAVELS INTO EVERY RENDERED DOCUMENT ===')
    cp = doc.core_properties
    props = {'author': cp.author, 'last modified by': cp.last_modified_by, 'title': cp.title,
             'subject': cp.subject, 'keywords': cp.keywords, 'comments': cp.comments}
    props = {k: v for k, v in props.items() if v}
    print('  properties: ' + (', '.join(f'{k}={v!r}' for k, v in props.items()) if props else '(none set)'))
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        app = z.read('docProps/app.xml').decode('utf-8', 'replace') if 'docProps/app.xml' in names else ''
    company = re.search(r'<Company>([^<]+)</Company>', app)
    if company:
        print(f'  company: {company.group(1)!r}')
    media = [n for n in names if n.startswith('word/media/')]
    other = [n for n in names if n in ('word/comments.xml', 'word/footnotes.xml', 'word/endnotes.xml',
                                       'docProps/custom.xml') or n.startswith('docProps/thumbnail.')]
    if media:
        print(f'  images: {len(media)} ({", ".join(m.split("/")[-1] for m in media[:6])}) — including any that only the old body used')
    if other:
        print('  other parts: ' + ', '.join(other))
    print('  Clearing the body does not clear these. Check them before a template is shared.')


if __name__ == '__main__':
    main()
