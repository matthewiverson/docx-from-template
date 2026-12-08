#!/usr/bin/env python3
"""Render a .docx by cloning a hand-made Word template and replacing only its body.

    python3 render_docx.py --template letterhead.docx --content content.json --output letter.docx

The template supplies every visual decision: logo, headers, footers, page
numbering, styles, fonts, margins, theme. This script removes the template's
body content, then writes new paragraphs, lists and tables in its place.
Outside the body it changes one thing only: the text of {{TOKENS}} named under
"substitutions", edited in place so fields and images around them survive.

See SKILL.md for the content.json schema.
"""

import argparse
import json
import re
import sys

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt
except ImportError:
    sys.exit("python-docx is required:  pip install python-docx")

ALIGN = {
    'left': WD_ALIGN_PARAGRAPH.LEFT,
    'center': WD_ALIGN_PARAGRAPH.CENTER,
    'right': WD_ALIGN_PARAGRAPH.RIGHT,
    'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
}
TOKEN = re.compile(r'\{\{[^{}]+\}\}')
BLOCK_TAGS = ('p', 'tbl', 'sdt')   # body-level content: paragraph, table, content control


class ContentError(Exception):
    """Something in content.json that cannot be rendered; the message says what and where."""


def fail(msg):
    sys.exit(f'render_docx: {msg}')


# --------------------------------------------------------------------------
# clearing the body
# --------------------------------------------------------------------------

def _text_of(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))


def clear_body(doc, preserve_through=None):
    """Remove the body's paragraphs, tables and content controls, and nothing else.

    The trailing <w:sectPr> (page size, margins, header/footer links) is not
    one of those, so it survives — which is what keeps the template's page
    setup intact.

    preserve_through: if given, body content is kept UP TO AND INCLUDING the
    first body-level element whose text contains this marker (a paragraph, or a
    table or content control with the marker inside it) — for example a cover
    page that ends with a {{TITLE}} token. After the marker, empty paragraphs
    and the paragraph carrying the cover's section break are kept as well; the
    first element with text ends the kept region, and it and everything after
    it are removed. Kept content is not rebuilt, so the cover's layout
    (borders, section break, centering) survives; only tokens in it are edited.
    """
    body = doc.element.body
    keeping = preserve_through is not None
    # states: 0 = before the marker (keep), 1 = cover tail (keep empty
    # paragraphs and the section-break paragraph), 2 = removing
    state = 0 if keeping else 2
    found = not keeping
    for el in list(body):
        tag = el.tag.split('}')[-1]
        if tag not in BLOCK_TAGS:
            continue  # sectPr, bookmarks and the like always survive
        if state == 0:
            if preserve_through in _text_of(el):
                found = True
                state = 1
            continue
        if state == 1:
            if tag == 'p' and el.find(qn('w:pPr') + '/' + qn('w:sectPr')) is not None:
                state = 2
                continue  # keep the section break itself
            if not _text_of(el).strip():
                continue  # keep blank spacers (an empty paragraph, table or control)
            state = 2
        body.remove(el)
    if keeping and not found:
        fail(f'preserve_body_through marker {preserve_through!r} was not found in the '
             'template body, so nothing was rendered. The marker is matched against the '
             'template as written (the token, not its replacement).')


# --------------------------------------------------------------------------
# {{TOKEN}} substitution in headers, footers and the kept part of the body
# --------------------------------------------------------------------------

def _own_text_nodes(p):
    """The <w:t> nodes that belong to this paragraph itself, not to a paragraph
    nested inside it (a text box anchored in the paragraph has its own)."""
    out = []
    for t in p.iter(qn('w:t')):
        parent = t.getparent()
        while parent is not None and parent.tag != qn('w:p'):
            parent = parent.getparent()
        if parent is p:
            out.append(t)
    return out


def _text_of_paragraph(p):
    return ''.join(t.text or '' for t in _own_text_nodes(p))


def _set_text(node, text):
    """Put text into a <w:t>. A newline becomes a line break and a tab a real
    tab, as new elements placed directly after the node, in the same run.
    Returns the last text node written, which is where following text belongs."""
    pieces = re.split(r'([\n\t])', text)
    node.text = pieces[0]
    node.set(qn('xml:space'), 'preserve')
    last = anchor = node
    for k in range(1, len(pieces), 2):
        sep = node.makeelement(qn('w:br') if pieces[k] == '\n' else qn('w:tab'), {})
        anchor.addnext(sep)
        t = node.makeelement(qn('w:t'), {qn('xml:space'): 'preserve'})
        t.text = pieces[k + 1]
        sep.addnext(t)
        last = anchor = t
    return last


def _substitute_paragraph(p, mapping, used):
    """Replace tokens in one paragraph by editing its text nodes in place.

    Word often splits a token across several runs. The paragraph's <w:t>
    nodes are read as one string; each match is written into the node where it
    starts and cut out of the nodes it runs on into. Nothing else in the
    paragraph is touched or moved: field codes (PAGE, NUMPAGES), images, tabs
    and the formatting of the surrounding runs stay exactly where they were.
    """
    nodes = [t for t in _own_text_nodes(p) if t.text]
    if not nodes:
        return
    joined = ''.join(t.text for t in nodes)
    if not any(k in joined for k in mapping):
        return
    starts, pos = [], 0
    for t in nodes:
        starts.append(pos)
        pos += len(t.text)
    ends = starts[1:] + [pos]
    pattern = re.compile('|'.join(re.escape(k) for k in sorted(mapping, key=len, reverse=True)))
    # Right to left: a replacement changes only text at or after its own start,
    # so the offsets of every earlier match stay valid.
    for m in reversed(list(pattern.finditer(joined))):
        used.add(m.group(0))
        value = mapping[m.group(0)]
        for i, t in enumerate(nodes):
            a, b = starts[i], ends[i]
            if b <= m.start() or a >= m.end():
                continue
            if a <= m.start():                       # the node the token starts in
                head = t.text[:m.start() - a]
                tail = t.text[m.end() - a:] if m.end() <= b else ''
                last = _set_text(t, head + value)
                if tail:                             # text after the token follows the replacement
                    last.text = (last.text or '') + tail
            else:                                    # a node the token runs on into
                t.text = t.text[min(b, m.end()) - a:]
                t.set(qn('xml:space'), 'preserve')


def substitute(doc, mapping):
    """Replace {{TOKEN}} text in every header and footer the template has, and
    in whatever body content was kept. Returns (tokens still present afterwards,
    the substitution keys that matched something)."""
    roots = [doc.element.body]
    # Go through the package's header and footer parts directly. Asking a
    # section for a header it does not have would create an empty one.
    for rel in doc.part.rels.values():
        if rel.reltype in (RT.HEADER, RT.FOOTER) and not rel.is_external:
            roots.append(rel.target_part.element)
    leftover, used = set(), set()
    for root in roots:
        for p in root.iter(qn('w:p')):
            if mapping:
                _substitute_paragraph(p, mapping, used)
            leftover.update(TOKEN.findall(_text_of_paragraph(p)))
    return leftover, used


# --------------------------------------------------------------------------
# body building
# --------------------------------------------------------------------------

def _add_text(run, text):
    """Add text to a run: newline = line break, tab = a real tab."""
    for li, line in enumerate(str(text).split('\n')):
        if li:
            run.add_break(WD_BREAK.LINE)
        for ti, piece in enumerate(line.split('\t')):
            if ti:
                run.add_tab()
            if piece:
                run.add_text(piece)


def _num(spec, key):
    """A number field, or None if absent."""
    v = spec.get(key)
    if v is None:
        return None
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        raise ContentError(f'"{key}" must be a number (got {v!r})')
    return v


def _nums(spec, key):
    v = spec.get(key)
    if v is None:
        return []
    if not isinstance(v, list) or any(isinstance(x, bool) or not isinstance(x, (int, float)) for x in v):
        raise ContentError(f'"{key}" must be a list of numbers (got {v!r})')
    return v


def _flag(spec, key):
    v = spec.get(key)
    if v is not None and not isinstance(v, bool):
        raise ContentError(f'"{key}" must be true or false (got {v!r})')
    return v


def _str(spec, key):
    v = spec.get(key)
    if v is not None and not isinstance(v, str):
        raise ContentError(f'"{key}" must be a string (got {v!r})')
    return v


def add_runs(paragraph, spec, default_font=None):
    """Add text to a paragraph. `spec` has 'text' (one format) or 'runs' (mixed).
    When 'runs' is given, the paragraph-level text and character formatting are ignored."""
    runs = spec.get('runs')
    if runs is None:
        text = spec.get('text')
        if text is None or text == '':
            return
        runs = [{k: spec.get(k) for k in ('text', 'bold', 'italic', 'underline', 'font', 'size_pt')}]
    if not isinstance(runs, list):
        raise ContentError('"runs" must be a list')
    for r in runs:
        if not isinstance(r, dict):
            r = {'text': r}
        run = paragraph.add_run()
        text = r.get('text')
        _add_text(run, '' if text is None else text)
        for key in ('bold', 'italic', 'underline'):
            v = _flag(r, key)
            if v is not None:
                setattr(run, key, v)
        font = _str(r, 'font') or default_font
        if font:
            run.font.name = font
        if _num(r, 'size_pt'):
            run.font.size = Pt(r['size_pt'])


def _align(value):
    if value not in ALIGN:
        raise ContentError(f'"align" must be one of {", ".join(ALIGN)} (got {value!r})')
    return ALIGN[value]


def add_paragraph(doc, spec, default_font=None):
    style = _str(spec, 'style')
    try:
        p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    except (KeyError, ValueError):
        raise ContentError(f'paragraph style {style!r} is not a paragraph style the template defines. '
                           'Run inspect_template.py to list the ones it has.')
    if spec.get('align'):
        p.alignment = _align(spec['align'])
    pf = p.paragraph_format
    if _num(spec, 'space_after_pt') is not None:
        pf.space_after = Pt(spec['space_after_pt'])
    if _num(spec, 'space_before_pt') is not None:
        pf.space_before = Pt(spec['space_before_pt'])
    if _num(spec, 'indent_left_in') is not None:
        pf.left_indent = Inches(spec['indent_left_in'])
    if _num(spec, 'indent_first_line_in') is not None:
        pf.first_line_indent = Inches(spec['indent_first_line_in'])
    for pos in _nums(spec, 'tab_stops_in'):
        pf.tab_stops.add_tab_stop(Inches(pos))
    add_runs(p, spec, default_font)
    if _flag(spec, 'keep_lines'):
        pf.keep_together = True      # the paragraph's own lines stay on one page
    if _flag(spec, 'keep_with_next'):
        pf.keep_with_next = True     # no page break between this and the next
    return p


def add_table(doc, spec, default_font=None):
    """Returns (table, the paragraphs in its cells)."""
    rows = spec.get('rows')
    if not isinstance(rows, list) or not rows or not all(isinstance(r, list) for r in rows):
        raise ContentError('a table needs "rows": a non-empty list of rows, each a list of cells')
    ncols = max(len(r) for r in rows)
    if ncols == 0:
        raise ContentError('a table needs at least one cell')
    style = _str(spec, 'style') or 'Table Grid'
    try:
        table = doc.add_table(rows=len(rows), cols=ncols, style=style)
    except (KeyError, ValueError):
        raise ContentError(f'table style {style!r} is not a table style the template defines. '
                           'Run inspect_template.py to list the ones it has.')
    paragraphs = []
    for i, row in enumerate(rows):
        for j in range(ncols):   # short rows are padded with empty cells
            cell_spec = row[j] if j < len(row) else ''
            if not isinstance(cell_spec, dict):
                cell_spec = {'text': '' if cell_spec is None else str(cell_spec)}
            p = table.cell(i, j).paragraphs[0]
            if cell_spec.get('align'):
                p.alignment = _align(cell_spec['align'])
            add_runs(p, cell_spec, default_font)
            paragraphs.append(p)
    widths = _nums(spec, 'widths_in')
    if widths:
        if len(widths) != ncols:
            raise ContentError(f'"widths_in" has {len(widths)} widths for a table of {ncols} columns')
        for j, w in enumerate(widths):
            for row in table.rows:
                row.cells[j].width = Inches(w)
    elif _flag(spec, 'autofit') is not False:
        _autofit(table)
    return table, paragraphs


def _autofit(table):
    """Reproduce Word's 'AutoFit to Contents': no fixed layout, every cell width auto.
    (A new python-docx table already has its own width set to auto.)"""
    tblPr = table._tbl.tblPr
    for existing in tblPr.findall(qn('w:tblLayout')):
        tblPr.remove(existing)
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            for existing in tcPr.findall(qn('w:tcW')):
                tcPr.remove(existing)
            tcPr.insert(0, tcPr.makeelement(qn('w:tcW'), {qn('w:w'): '0', qn('w:type'): 'auto'}))


def render_blocks(doc, blocks, default_font=None, where='body'):
    """Render a list of blocks; returns every paragraph made, in order."""
    if not isinstance(blocks, list):
        raise ContentError(f'{where} must be a list of blocks')
    made = []
    for n, block in enumerate(blocks):
        here = f'{where}[{n}]'
        if not isinstance(block, dict):
            raise ContentError(f'{here}: a block must be an object like {{"type": "paragraph", "text": "..."}}')
        kind = block.get('type', 'paragraph')
        try:
            if kind == 'blank':
                # an empty paragraph; it may carry the keep flags, so the blank
                # line between a heading and its text does not become the page break
                spec = {k: block[k] for k in ('keep_lines', 'keep_with_next', 'style') if k in block}
                count = block.get('count', 1)
                if isinstance(count, bool) or not isinstance(count, int) or count < 0:
                    raise ContentError(f'"count" must be a whole number (got {count!r})')
                for _ in range(count):
                    made.append(add_paragraph(doc, spec, default_font))
            elif kind == 'paragraph':
                made.append(add_paragraph(doc, block, default_font))
            elif kind == 'list':
                items = block.get('items')
                if not isinstance(items, list):
                    raise ContentError('a list needs "items": a list of strings or paragraph objects')
                style = _str(block, 'style') or 'List Bullet'
                for item in items:
                    spec = item if isinstance(item, dict) else {'text': str(item)}
                    made.append(add_paragraph(doc, dict(spec, style=spec.get('style', style)), default_font))
            elif kind == 'table':
                _, cell_paragraphs = add_table(doc, block, default_font)
                made.extend(cell_paragraphs)
            elif kind == 'page_break':
                p = doc.add_paragraph()
                p.add_run().add_break(WD_BREAK.PAGE)
                made.append(p)
            elif kind == 'keep_together':
                # every paragraph in the group (table cells included) keeps its
                # lines together, and all but the last are bound to the next,
                # so Word moves the whole group rather than splitting it
                inner = render_blocks(doc, block.get('blocks'), default_font, f'{here}.blocks')
                for k, p in enumerate(inner):
                    p.paragraph_format.keep_together = True
                    if k < len(inner) - 1:
                        p.paragraph_format.keep_with_next = True
                made.extend(inner)
            else:
                raise ContentError(f'unknown block type {kind!r} (use paragraph, blank, list, table, '
                                   'page_break or keep_together)')
        except ContentError as e:
            msg = str(e)
            raise ContentError(msg if msg.startswith(where) else f'{here} ({kind}): {msg}')
        except (TypeError, ValueError, KeyError, AttributeError, OverflowError) as e:
            raise ContentError(f'{here} ({kind}): a field has a value of the wrong kind '
                               f'({type(e).__name__}: {str(e)[:120]})')
    return made


def render(template_path, content, output_path):
    """Returns the tokens left unsubstituted and the substitution keys that matched nothing."""
    if not isinstance(content, dict):
        fail('the content file must be a JSON object with a "body" list')
    try:
        doc = Document(template_path)
    except Exception as e:
        fail(f'cannot open template {template_path!r}: {e}')
    mapping = content.get('substitutions') or {}
    if not isinstance(mapping, dict):
        fail('"substitutions" must be an object of {"{{TOKEN}}": "text"}')
    if '' in mapping:
        fail('"substitutions" has an empty key; every key must be the text to replace, such as "{{DATE}}"')
    mapping = {str(k): ('' if v is None else str(v)) for k, v in mapping.items()}
    marker = content.get('preserve_body_through')
    if marker is not None and (not isinstance(marker, str) or not marker):
        fail('"preserve_body_through" must be the text of the last line to keep, such as "{{TITLE}}"')
    default_font = content.get('default_font')
    if default_font is not None and not isinstance(default_font, str):
        fail('"default_font" must be a font name')
    clear_body(doc, marker)
    leftover, used = substitute(doc, mapping)
    try:
        render_blocks(doc, content.get('body', []), default_font)
    except ContentError as e:
        fail(str(e))
    try:
        doc.save(output_path)
    except OSError as e:
        fail(f'cannot write {output_path!r}: {e}')
    return leftover, set(mapping) - used


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--template', help='the hand-made .docx to clone '
                    '(may be given as "template" in the content file instead)')
    ap.add_argument('--content', required=True, help='content JSON (- for stdin)')
    ap.add_argument('--output', required=True, help='output .docx path')
    args = ap.parse_args()

    try:
        if args.content == '-':
            content = json.load(sys.stdin)
        else:
            with open(args.content, encoding='utf-8') as f:
                content = json.load(f)
    except OSError as e:
        fail(f'cannot read {args.content!r}: {e}')
    except ValueError as e:
        fail(f'{args.content} is not valid JSON: {e}')

    template = args.template or (content.get('template') if isinstance(content, dict) else None)
    if not template:
        fail('no template: pass --template, or set "template" in the content file')

    leftover, unused = render(template, content, args.output)
    print(f'Wrote {args.output}')
    if leftover:
        print('WARNING: tokens with no substitution, printed as they are: '
              + ', '.join(sorted(leftover)), file=sys.stderr)
    if unused:
        print('WARNING: substitutions that matched nothing outside the cleared body: '
              + ', '.join(sorted(unused)), file=sys.stderr)


if __name__ == '__main__':
    main()
