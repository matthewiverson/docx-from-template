---
name: docx-from-template
description: Generate Word documents that match an existing template exactly — letterhead, fonts, margins, headers, footers and page numbering all preserved — by cloning a hand-made .docx and replacing only its body. Use whenever a .docx deliverable has to look like the organization's standard document (letters, memos, reports, forms) rather than like generic Word output, or when previous attempts at generating a .docx came out with formatting that drifted from the house style.
---

# Word documents from a fixed template

## The idea

Building a `.docx` from scratch means deciding the fonts, margins, spacing and
header layout in code — and every one of those decisions is a chance to drift
from the house style. The output looks *almost* right, which is worse than
looking obviously wrong.

Instead, clone a template:

1. A person makes **one** real `.docx` in Word, with the letterhead, styles,
   margins, header and footer exactly as they should be.
2. The generator opens that file, **deletes only the body content**, and
   writes new paragraphs, lists and tables in its place.
3. Everything else — logo images, footers, page-number fields, style
   definitions, theme fonts, section setup — is left as it was, apart from
   the `{{TOKENS}}` you ask it to fill in.

The only thing generated is text. Every visual decision was made once, by a
human, in Word.

## Workflow

Paths below are relative to this skill's folder; run the scripts from there,
or give full paths.

**1. Get or make the template.** Look in `templates/` first: the
organization's templates live there, each with a `<name>.NOTES.md` beside it.
**Read the NOTES file before writing content.json.** It carries that
template's required substitutions, body shape, closing block and spacing
rules. Template nuances live there, never in this file.

If there is no template yet: ask for a representative finished document — a
real letter or memo someone sent. That *is* the template; its body content
gets cleared anyway. To add it properly, follow
`reference/adding-a-template.md`. To build one from nothing, see
`reference/making-a-template.md`. To try the skill with no template at all,
build the demo ones in `example/`.

**2. Inspect it** before writing any content, so you use styles that exist
(`<name>` stands for your template):

```bash
python3 scripts/inspect_template.py templates/<name>.docx
```

This lists the paragraph and table styles you may name, the `{{TOKENS}}` in
the headers, footers and body, the page setup, the current body in order,
and what in the file will travel into every rendered document. Naming a style
the template doesn't define is the most common failure.

**3. Write `content.json`** describing the body (schema below).

**4. Render:**

```bash
python3 scripts/render_docx.py \
    --template templates/<name>.docx \
    --content content.json \
    --output letter.docx
```

`--content -` reads the JSON from standard input. The script prints a warning
(and still writes the file) if any `{{TOKEN}}` in a header, footer or kept
body region was left unfilled, or if a substitution matched nothing. Treat
either as an error to fix before the document goes anywhere. Text you write
in `body` is not scanned: a `{{TOKEN}}` typed there prints as it is.

**5. Tell the user to open it in Word before sending it.** Page-number fields
and page-break behaviour can only be judged in Word, and a generated document
that goes out unreviewed is how a bad one reaches an outside party.

Requires `python-docx` (`pip install python-docx`, or your distribution's
`python3-docx` package). Nothing else.

## content.json

```json
{
  "substitutions": {"{{REF}}": "Order 0000-A"},
  "body": [
    {"type": "paragraph", "text": "January 15, 2030"},
    {"type": "blank"},
    {"type": "paragraph", "text": "Pat Sample\nNorthside Community Garden"},
    {"type": "blank"},
    {"type": "paragraph", "text": "Dear Pat Sample:"},
    {"type": "blank"},
    {"type": "paragraph", "text": "What we will deliver", "bold": true, "keep_with_next": true},
    {"type": "blank", "keep_with_next": true},
    {"type": "table", "rows": [
      [{"text": "Item", "bold": true}, {"text": "Quantity", "bold": true}],
      ["Raised bed kits", "12"]
    ]},
    {"type": "blank"},
    {"type": "paragraph", "runs": [
      {"text": "Delivery: ", "bold": true}, {"text": "the week of February 4."}
    ], "keep_lines": true},
    {"type": "blank"},
    {"type": "keep_together", "blocks": [
      {"type": "paragraph", "text": "Sincerely,"},
      {"type": "blank"},
      {"type": "paragraph", "text": "A. Signer"},
      {"type": "paragraph", "text": "Customer Service"}
    ]}
  ]
}
```

Top level:

| key | meaning |
|---|---|
| `body` | the blocks to write (below) |
| `substitutions` | `{{TOKEN}}` → text, applied in headers, footers, and any kept body region. `""` (or `null`) blanks a token; in the value a `\n` becomes a line break and a `\t` a tab |
| `default_font` | optional; applied to every run that doesn't set its own. Usually only needed if table cells render in the wrong face |
| `preserve_body_through` | optional; keep the start of the template's body, such as a cover page (see below) |
| `template` | optional; the template path, if not given with `--template` |

### Blocks

| type | fields |
|---|---|
| `paragraph` | `text` or `runs`; `style`, `align` (left/center/right/justify), `bold`, `italic`, `underline`, `font`, `size_pt`, `space_before_pt`, `space_after_pt`, `indent_left_in`, `indent_first_line_in`, `keep_lines`, `keep_with_next`, `tab_stops_in` (list of inch positions) |
| `blank` | an empty paragraph, the normal way to space a letter. `count` (default 1); may carry `keep_with_next`, `keep_lines`, `style` |
| `list` | `items` (strings or paragraph specs), `style` (default `List Bullet`; use `List Number` for numbered) |
| `table` | `rows` (list of rows; each cell a string, or an object with `text` or `runs`, `align`, and the character formats), `style` (default `Table Grid`), `autofit` (default true), `widths_in` (one width per column, instead of autofit). Short rows are padded with empty cells |
| `page_break` | — |
| `keep_together` | `blocks` — renders them, then keeps the whole group, table cells included, on one page |

`runs` lets one paragraph mix formatting: a list of `{text, bold, italic,
underline, font, size_pt}` (a bare string is a run with no formatting). When
`runs` is given, the paragraph's own `text`
and character formats are ignored. Inside any text, a `\n` becomes a line
break within the same paragraph (right for address blocks and multi-line
table cells) and a `\t` becomes a tab.

A mistake in the content file — an unknown block type, a style the template
lacks, a number given as a string — stops the render with a message naming
the block (`body[7] (table): ...`); nothing is written.

### Keeping a cover page: `preserve_body_through`

Some documents open with a page that is layout, not text: a report cover, a
title block set in a ruled table. Rebuilding that from JSON would lose its
geometry. Instead, leave it in the template and name the last thing on it:

```json
"preserve_body_through": "{{REPORT_DATE}}"
```

The generator keeps every body-level element up to and including the first
one whose text contains that marker (a paragraph, or a table or content
control with the marker inside). After it, anything without text is kept
(empty paragraphs, an empty table), and so is the paragraph carrying the
section break that closes the cover. The rest
is cleared. Tokens inside the kept region are substituted like header tokens.

Two rules:

- **The marker must be the last text on the cover.** The first paragraph,
  table or content control with text after the marker ends the kept region,
  and it and everything after it — including the cover's section break — is
  cleared.
- **The marker is matched against the template as written**: name the token,
  not its replacement.

If the marker is not found, nothing is rendered and the script says so.
`example/content-report.json` is a working case.

## The things that actually matter

**Let the template supply the font.** Don't set `font` or `size_pt` on ordinary
body paragraphs — a new paragraph inherits the template's `Normal` style,
which is the whole point. Set them only where the template genuinely can't help.

**Use styles, not ad-hoc formatting.** If the template defines a `Heading 1`,
say `"style": "Heading 1"` rather than bolding text at 14pt. The style carries
spacing and outline level too. A style can only be named if the template
defines it: Word templates often lack `List Bullet` or `List Number` until
someone has used them once, and the inspector says when they are missing.

**Match the template's spacing method.** House letter formats are almost always
built on empty paragraphs: use `blank` blocks, not `space_after_pt`, so the
document stays editable the way its readers expect. Formats that put spacing
in the styles (double-spaced body text, headings with space after) want no
`blank` blocks at all. The template's NOTES file says which it is. One source
of spacing, never two.

**Control page breaks explicitly.** Word will happily split a heading from the
text under it, or strand a signature block alone on the last page.
`keep_lines` stops a paragraph splitting mid-way; `keep_with_next` binds it
to what follows; `keep_together` does both across a group. Use
`keep_together` for every signature block, and pair `keep_with_next` on a
heading with the body under it (and on the blank line between them).

**Put variable header/footer text in `{{TOKENS}}`.** Substitution edits the
token's text where it sits and touches nothing else in the paragraph, so
`PAGE`/`NUMPAGES` fields, images and the formatting around the token survive,
even when the token shares a line with a page number. If Word has split a
token across runs (it does this after an edit), it is still replaced; the
replacement takes the formatting of the run the token starts in. Supply every
token the template has, or the raw `{{TOKEN}}` prints (and the script warns).

**What the body clear removes:** every body paragraph, table and content
control, including any in the template you wanted to keep — rebuild those in
`content.json`, or keep them with `preserve_body_through`. **What survives:**
headers, footers, images in them, styles, numbering, theme, and the section
properties (page size and margins live in a trailing `sectPr` that is not
body content).

**The template's leftovers travel.** Clearing the body does not clear the
file. Document properties (author, company, title, last modified by),
comments, a saved thumbnail, and images that only the old body used all go
into every document rendered from the template, and from there to everyone
who receives one. The inspector lists them under "travels into every rendered
document". Clean them in Word (File > Info > Inspect Document) before a
template is adopted.

**Check page 2.** Templates commonly differ on first page vs. the rest — a
logo header on page 1, a running header with a page number after. That's
invisible in a one-page test. Generate something long enough to spill over.

**Not handled:** tables of contents and other Word fields in the body,
footnotes, images in the body, tracked changes. A numbered list does not
restart: a second `List Number` list continues the first one's numbers.
Generate the text, then finish those in Word.

## A recipe: a signature rule

A line to sign on, with the typed name beneath. Underlining applies to tab
characters, so an underlined tab against a tab stop draws the rule:

```json
{"type": "keep_together", "blocks": [
  {"type": "paragraph", "text": "Sincerely,"},
  {"type": "blank", "count": 2},
  {"type": "paragraph", "tab_stops_in": [3.0], "runs": [{"text": "\t", "underline": true}]},
  {"type": "paragraph", "text": "A. Signer"}
]}
```

Recipes that belong to one template go in its NOTES file.
