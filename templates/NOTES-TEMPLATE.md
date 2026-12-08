# <name>.docx — template conventions

One or two lines: what this template is for, and what is distinctive about it
(logo in the first-page header, a different running header from page 2, a
cover page).

## Required substitutions
- `{{TOKEN_ONE}}` — where it appears and an example value.
- `{{TOKEN_TWO}}` — ...

Always supply all of them (use "" to blank one), or the raw token prints.

## Spacing
Say which it is:
- blank-line spacing: the styles carry zero space after; all vertical spacing
  comes from `blank` blocks; or
- style spacing: paragraphs simply follow one another, no `blank` blocks.

## Body shape
The order of parts in a normal document of this kind, and the style for each:
date / recipient block / subject line / salutation / body / closing.

## Closing — always exactly this block
```json
{"type": "keep_together", "blocks": [
  {"type": "paragraph", "text": "Sincerely,"},
  {"type": "blank"},
  {"type": "paragraph", "text": "Name"},
  {"type": "paragraph", "text": "Title"}
]}
```

## Styles available
The paragraph and table styles worth naming (from `inspect_template.py`).

## Cover page (only if the template has one)
`"preserve_body_through": "{{LAST_TOKEN_ON_THE_COVER}}"` — and a reminder that
nothing with text may follow the marker before the cover's section break: the
first paragraph, table or content control that has text ends the kept region.

## Quirks
Anything that cost time once: a style that looks unused but is not, a table
that must keep fixed widths, a header that only shows from page 2.
