#!/usr/bin/env python3
"""Tests for render_docx.py. No test framework needed:

    python3 tests/test_render.py

Each test builds a small template with python-docx, renders it, and reads the
result back out of the .docx zip. They cover the cases that are easy to get
wrong: tokens Word has split across runs, tokens beside page-number fields,
what a kept cover page keeps, and what a bad content file reports.
"""
import json
import os
import re
import subprocess
import sys
import tempfile
import zipfile

from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
RENDER = os.path.join(HERE, '..', 'scripts', 'render_docx.py')
TMP = tempfile.mkdtemp(prefix='docx-from-template-')
INSPECT = os.path.join(HERE, '..', 'scripts', 'inspect_template.py')


def field(paragraph, name):
    """A live field (PAGE, NUMPAGES) in a run of its own."""
    run = paragraph.add_run()
    add_field_to(run, name)
    return run


def add_field_to(run, name):
    for kind, attrs, text in (('fldChar', {qn('w:fldCharType'): 'begin'}, None),
                              ('instrText', {qn('xml:space'): 'preserve'}, f' {name} '),
                              ('fldChar', {qn('w:fldCharType'): 'end'}, None)):
        el = run._r.makeelement(qn(f'w:{kind}'), attrs)
        if text is not None:
            el.text = text
        run._r.append(el)


def render(template, content, expect_ok=True):
    """Render; returns (path, stdout, stderr, returncode)."""
    t = os.path.join(TMP, 'template.docx')
    template.save(t)
    c = os.path.join(TMP, 'content.json')
    with open(c, 'w', encoding='utf-8') as fh:
        json.dump(content, fh)
    out = os.path.join(TMP, 'out.docx')
    if os.path.exists(out):
        os.remove(out)
    r = subprocess.run([sys.executable, RENDER, '--template', t, '--content', c, '--output', out],
                       capture_output=True, text=True)
    if expect_ok:
        assert r.returncode == 0, r.stderr
    return out, r.stdout, r.stderr, r.returncode


def parts(path, pattern):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n).decode('utf-8') for n in z.namelist() if re.fullmatch(pattern, n)}


def text(xml):
    """Visible text and fields of a part, in order: fields show as [PAGE]."""
    out = []
    for m in re.finditer(r'<w:t(?: [^>]*)?>([^<]*)</w:t>|<w:instrText[^>]*>([^<]*)</w:instrText>|<w:br/>|<w:tab/>', xml):
        if m.group(1) is not None:
            out.append(m.group(1))
        elif m.group(2) is not None:
            out.append(f'[{m.group(2).strip()}]')
        elif m.group(0) == '<w:br/>':
            out.append('\n')
        else:
            out.append('\t')
    return ''.join(out)


def headers(path):
    return ' | '.join(text(x) for x in parts(path, r'word/header\d*\.xml').values() if text(x).strip())


def body(path):
    return text(parts(path, r'word/document\.xml')['word/document.xml'])


# ---------------------------------------------------------------- substitution

def test_token_in_its_own_run_beside_fields():
    d = Document()
    p = d.sections[0].header.paragraphs[0]
    p.add_run('{{REF}} - Page ')
    field(p, 'PAGE')
    p.add_run(' of ')
    field(p, 'NUMPAGES')
    out, *_ = render(d, {'substitutions': {'{{REF}}': 'R-1'}, 'body': []})
    assert headers(out) == 'R-1 - Page [PAGE] of [NUMPAGES]', headers(out)


def test_token_split_across_runs_keeps_fields_in_place():
    d = Document()
    p = d.sections[0].header.paragraphs[0]
    p.add_run('{{RE')
    p.add_run('F}} - Page ')
    field(p, 'PAGE')
    p.add_run(' of ')
    field(p, 'NUMPAGES')
    p.add_run(' pages')
    out, *_ = render(d, {'substitutions': {'{{REF}}': 'R-1'}, 'body': []})
    assert headers(out) == 'R-1 - Page [PAGE] of [NUMPAGES] pages', headers(out)


def test_one_whole_and_one_split_token_in_a_paragraph():
    d = Document()
    p = d.sections[0].header.paragraphs[0]
    p.add_run('{{A}} and {{')
    p.add_run('B')
    p.add_run('}} end')
    out, *_ = render(d, {'substitutions': {'{{A}}': 'AAA', '{{B}}': 'BBB'}, 'body': []})
    assert headers(out) == 'AAA and BBB end', headers(out)


def test_token_and_field_in_the_same_run():
    d = Document()
    p = d.sections[0].header.paragraphs[0]
    run = p.add_run('{{REF}} p. ')
    add_field_to(run, 'PAGE')
    out, *_ = render(d, {'substitutions': {'{{REF}}': 'R-1'}, 'body': []})
    assert headers(out) == 'R-1 p. [PAGE]', headers(out)


def test_two_tokens_in_one_run_and_a_repeated_token():
    d = Document()
    p = d.sections[0].header.paragraphs[0]
    p.add_run('{{A}}/{{B}}/{{A}}')
    out, *_ = render(d, {'substitutions': {'{{A}}': 'x', '{{B}}': 'yy'}, 'body': []})
    assert headers(out) == 'x/yy/x', headers(out)


def test_newline_in_a_value_becomes_a_line_break_and_null_blanks():
    d = Document()
    p = d.sections[0].header.paragraphs[0]
    p.add_run('[{{A}}]{{B}}')
    out, *_ = render(d, {'substitutions': {'{{A}}': 'one\ntwo', '{{B}}': None}, 'body': []})
    assert headers(out) == '[one\ntwo]', repr(headers(out))


def test_text_after_a_multi_line_value_stays_in_order():
    d = Document()
    p = d.sections[0].header.paragraphs[0]
    run = p.add_run('{{A}} x')
    run.add_break()
    run.add_text('line2')
    out, *_ = render(d, {'substitutions': {'{{A}}': '1\n2'}, 'body': []})
    assert headers(out) == '1\n2 x\nline2', repr(headers(out))


def test_two_multi_line_values_in_one_node():
    d = Document()
    d.sections[0].header.paragraphs[0].add_run('{{A}}-{{B}}!')
    out, *_ = render(d, {'substitutions': {'{{A}}': '1\n2', '{{B}}': 'x\ny'}, 'body': []})
    assert headers(out) == '1\n2-x\ny!', repr(headers(out))


def test_tab_in_a_value_is_a_real_tab():
    d = Document()
    d.sections[0].header.paragraphs[0].add_run('{{A}}')
    out, *_ = render(d, {'substitutions': {'{{A}}': 'left\tright'}, 'body': []})
    assert headers(out) == 'left\tright', repr(headers(out))
    assert '<w:tab/>' in ''.join(parts(out, r'word/header\d*\.xml').values())


def test_substitution_adds_no_header_or_footer_parts():
    d = Document()
    d.sections[0].header.paragraphs[0].add_run('{{REF}}')
    t = os.path.join(TMP, 'plain.docx')
    d.save(t)
    before = set(parts(t, r'word/(header|footer)\d*\.xml'))
    out, _, err, _ = render(d, {'substitutions': {'{{REF}}': 'R-1'}, 'body': []})
    assert set(parts(out, r'word/(header|footer)\d*\.xml')) == before
    assert 'WARNING' not in err


def test_leftover_and_unused_tokens_are_reported():
    d = Document()
    d.sections[0].header.paragraphs[0].add_run('{{REF}} {{DATE}}')
    out, _, err, _ = render(d, {'substitutions': {'{{REF}}': 'R-1', '{{TYPO}}': 'x'}, 'body': []})
    assert '{{DATE}}' in err and '{{TYPO}}' in err, err


def test_key_matching_only_the_cleared_body_is_reported_unused():
    d = Document()
    d.add_paragraph('sample {{OLD}}')
    out, _, err, _ = render(d, {'substitutions': {'{{OLD}}': 'x'}, 'body': []})
    assert '{{OLD}}' in err, err


# ---------------------------------------------------------------- the body

def test_body_is_cleared_and_page_setup_survives():
    d = Document()
    d.add_paragraph('sample text')
    d.add_table(rows=1, cols=1).cell(0, 0).text = 'sample cell'
    out, *_ = render(d, {'body': [{'type': 'paragraph', 'text': 'new'}]})
    assert body(out) == 'new', body(out)
    assert parts(out, r'word/document\.xml')['word/document.xml'].count('<w:sectPr') == 1


def cover_template(extra_after_marker=None, marker_in_table=False):
    d = Document()
    d.add_paragraph('COVER')
    if marker_in_table:
        d.add_table(rows=1, cols=1).cell(0, 0).text = '{{TITLE}}'
    else:
        d.add_paragraph('{{TITLE}}')
    if extra_after_marker:
        d.add_paragraph(extra_after_marker)
    d.add_section(WD_SECTION.NEW_PAGE)
    d.add_paragraph('sample body')
    return d


def test_cover_is_kept_with_its_section_break():
    out, *_ = render(cover_template(), {'preserve_body_through': '{{TITLE}}',
                                        'substitutions': {'{{TITLE}}': 'Report'},
                                        'body': [{'type': 'paragraph', 'text': 'new'}]})
    assert body(out) == 'COVERReportnew', body(out)
    assert parts(out, r'word/document\.xml')['word/document.xml'].count('<w:sectPr') == 2


def test_marker_inside_a_table_is_found():
    out, *_ = render(cover_template(marker_in_table=True),
                     {'preserve_body_through': '{{TITLE}}', 'substitutions': {'{{TITLE}}': 'Report'},
                      'body': [{'type': 'paragraph', 'text': 'new'}]})
    assert body(out) == 'COVERReportnew', body(out)
    assert parts(out, r'word/document\.xml')['word/document.xml'].count('<w:sectPr') == 2


def test_empty_table_after_the_marker_does_not_end_the_cover():
    d = Document()
    d.add_paragraph('{{TITLE}}')
    d.add_table(rows=1, cols=1)
    d.add_section(WD_SECTION.NEW_PAGE)
    d.add_paragraph('sample body')
    out, *_ = render(d, {'preserve_body_through': '{{TITLE}}', 'substitutions': {'{{TITLE}}': 'Report'},
                         'body': [{'type': 'paragraph', 'text': 'new'}]})
    assert body(out) == 'Reportnew', body(out)
    assert parts(out, r'word/document\.xml')['word/document.xml'].count('<w:sectPr') == 2


def test_text_after_the_marker_ends_the_cover():
    out, *_ = render(cover_template(extra_after_marker='a date line'),
                     {'preserve_body_through': '{{TITLE}}', 'substitutions': {'{{TITLE}}': 'Report'},
                      'body': [{'type': 'paragraph', 'text': 'new'}]})
    assert body(out) == 'COVERReportnew', body(out)
    # documented cost: the cover's own section break went with it
    assert parts(out, r'word/document\.xml')['word/document.xml'].count('<w:sectPr') == 1


def test_missing_marker_renders_nothing():
    out, _, err, rc = render(cover_template(), {'preserve_body_through': '{{NOPE}}', 'body': []}, expect_ok=False)
    assert rc != 0 and 'was not found' in err and not os.path.exists(out), err


def test_block_level_content_control_is_cleared():
    d = Document()
    d.add_paragraph('sample')
    sdt = d.element.body.makeelement(qn('w:sdt'), {})
    content = sdt.makeelement(qn('w:sdtContent'), {})
    p = d.add_paragraph('inside a content control')._p
    content.append(p)
    sdt.append(content)
    d.element.body.insert(0, sdt)
    out, *_ = render(d, {'body': [{'type': 'paragraph', 'text': 'new'}]})
    assert body(out) == 'new', body(out)


def test_keep_flags_are_single_and_tabs_are_tabs():
    d = Document()
    out, *_ = render(d, {'body': [{'type': 'keep_together', 'blocks': [
        {'type': 'paragraph', 'text': 'a\n\tb', 'keep_lines': True, 'keep_with_next': True, 'tab_stops_in': [2.0]},
        {'type': 'table', 'rows': [['x', 'y']]},
        {'type': 'paragraph', 'text': 'last'}]}]})
    xml = parts(out, r'word/document\.xml')['word/document.xml']
    first = xml[xml.index('<w:p>'):xml.index('</w:p>')]
    assert first.count('<w:keepNext/>') == 1 and first.count('<w:keepLines/>') == 1, first
    assert body(out) == 'a\n\tbxylast', repr(body(out))
    assert xml.count('<w:keepNext/>') == 3, xml.count('<w:keepNext/>')   # all but the last paragraph


def test_ragged_rows_are_padded():
    out, *_ = render(Document(), {'body': [{'type': 'table', 'rows': [['a', 'b', 'c'], ['d']]}]})
    assert parts(out, r'word/document\.xml')['word/document.xml'].count('<w:tc>') == 6


# ---------------------------------------------------------------- bad content

def bad(content, expect):
    out, _, err, rc = render(Document(), content, expect_ok=False)
    assert rc != 0, f'accepted: {content}'
    assert 'Traceback' not in err, err
    assert expect in err, err
    assert not os.path.exists(out), 'wrote a file despite the error'


def test_bad_content_is_reported_plainly():
    bad({'body': [{'type': 'heading', 'text': 'x'}]}, "unknown block type 'heading'")
    bad({'body': [{'type': 'paragraph', 'text': 'x', 'style': 'No Such Style'}]}, 'not a paragraph style')
    bad({'body': [{'type': 'paragraph', 'text': 'x', 'style': 'Table Grid'}]}, 'not a paragraph style')
    bad({'body': [{'type': 'table', 'rows': [['a']], 'style': 'Nope'}]}, 'not a table style')
    bad({'body': [{'type': 'table', 'rows': [[], []]}]}, 'at least one cell')
    bad({'body': [{'type': 'table'}]}, 'needs "rows"')
    bad({'body': [{'type': 'table', 'rows': [['a', 'b']], 'widths_in': [1, 2, 3]}]}, 'widths_in')
    bad({'body': [{'type': 'list'}]}, 'needs "items"')
    bad({'body': [{'type': 'paragraph', 'text': 'x', 'align': 'centre'}]}, '"align" must be one of')
    bad({'body': ['just a string']}, 'a block must be an object')
    bad({'body': [{'type': 'keep_together', 'blocks': [{'type': 'nope'}]}]}, 'body[0].blocks[0]')
    bad(['a', 'list'], 'must be a JSON object')


def test_wrong_kinds_of_value_are_reported_plainly():
    bad({'body': [{'type': 'paragraph', 'text': 'x', 'size_pt': '12'}]}, '"size_pt" must be a number')
    bad({'body': [{'type': 'paragraph', 'text': 'x', 'indent_left_in': 'half'}]}, '"indent_left_in" must be a number')
    bad({'body': [{'type': 'paragraph', 'text': 'x', 'tab_stops_in': 3.0}]}, '"tab_stops_in" must be a list of numbers')
    bad({'body': [{'type': 'paragraph', 'text': 'x', 'bold': 'yes'}]}, '"bold" must be true or false')
    bad({'body': [{'type': 'blank', 'count': '2'}]}, '"count" must be a whole number')
    bad({'body': [{'type': 'table', 'rows': [['a']], 'widths_in': 2}]}, '"widths_in" must be a list of numbers')
    bad({'body': [], 'default_font': 5}, '"default_font" must be a font name')
    bad({'body': [], 'preserve_body_through': 5}, '"preserve_body_through" must be')
    bad({'body': [], 'substitutions': {'': 'Z'}}, 'empty key')


def test_zero_is_text():
    out, *_ = render(Document(), {'body': [{'type': 'paragraph', 'text': 0},
                                           {'type': 'paragraph', 'runs': [{'text': 0}]}]})
    assert body(out) == '00', body(out)


def test_output_into_a_missing_folder_is_reported_plainly():
    t = os.path.join(TMP, 'template.docx')
    Document().save(t)
    c = os.path.join(TMP, 'content.json')
    with open(c, 'w', encoding='utf-8') as fh:
        json.dump({'body': []}, fh)
    r = subprocess.run([sys.executable, RENDER, '--template', t, '--content', c,
                        '--output', os.path.join(TMP, 'no-such-folder', 'out.docx')], capture_output=True, text=True)
    assert r.returncode != 0 and 'Traceback' not in r.stderr and 'cannot write' in r.stderr, r.stderr


# ---------------------------------------------------------------- the inspector

def inspect(template):
    t = os.path.join(TMP, 'inspect.docx')
    template.save(t)
    r = subprocess.run([sys.executable, INSPECT, t], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    return r.stdout


def test_inspector_reports_roles_fields_split_tokens_and_style_names():
    d = Document()
    s = d.sections[0]
    s.different_first_page_header_footer = True
    s.first_page_header.paragraphs[0].add_run('LETTERHEAD')
    p = s.header.paragraphs[0]
    p.add_run('{{RE')
    p.add_run('F}} page ')
    run = p.add_run()
    for kind, attrs, text_ in (('fldChar', {qn('w:fldCharType'): 'begin'}, None),
                               ('instrText', {}, ' NUMPAGES '), ('instrText', {}, ' \\* MERGEFORMAT '),
                               ('fldChar', {qn('w:fldCharType'): 'end'}, None)):
        el = run._r.makeelement(qn(f'w:{kind}'), attrs)
        if text_ is not None:
            el.text = text_
        run._r.append(el)
    d.add_paragraph('A heading', style='Heading 1')
    d.core_properties.author = 'Planted Author'
    out = inspect(d)
    assert 'section 0, first page' in out and 'section 0, other pages' in out, out
    assert '[fields: NUMPAGES ' in out and 'MERGEFORMAT' not in out and '\\*' not in out, out
    assert 'split across runs by Word: {{REF}}' in out, out
    assert '[Heading 1] A heading' in out, out
    assert "author='Planted Author'" in out, out


if __name__ == '__main__':
    tests = [(n, f) for n, f in sorted(globals().items()) if n.startswith('test_') and callable(f)]
    import shutil
    failed = 0
    try:
        for name, fn in tests:
            try:
                fn()
                print(f'ok    {name}')
            except AssertionError as e:
                failed += 1
                print(f'FAIL  {name}: {str(e)[:300]}')
        print(f'{len(tests) - failed} passed, {failed} failed')
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    sys.exit(1 if failed else 0)
