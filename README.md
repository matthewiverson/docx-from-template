# docx-from-template

A Claude skill for producing Word documents that look exactly like your
organization's own: the letterhead, fonts, margins, headers, footers and page
numbering are never generated. They come from a `.docx` a person made in Word,
and the skill replaces only the body.

## Why

Ask an AI for a Word document and it builds one from scratch, choosing the
fonts, spacing and header layout in code. The result looks almost like your
letterhead, which is worse than looking nothing like it: someone has to notice
the differences and fix them by hand, every time.

This skill takes the decisions away from the generator. One real document is
the template. The generator opens it, clears the body, and writes new
paragraphs, lists and tables. Everything else in the file stays as it was,
apart from the `{{TOKENS}}` you ask it to fill in, so it cannot drift.

## Install

The repository is the skill folder. Clone it into a skills directory:

```bash
git clone https://github.com/matthewiverson/docx-from-template.git ~/.claude/skills/docx-from-template
pip install python-docx        # or your distribution's python3-docx package
```

- `~/.claude/skills/` makes it available to you in every project.
- `<repo>/.claude/skills/` shares it with one project.
- For claude.ai, zip the folder and upload it as a skill.

Claude picks it up on the next session and loads it when a `.docx`
deliverable comes up.

## Try it

```bash
cd example
python3 make_example_template.py          # builds two demo templates
python3 ../scripts/render_docx.py --template example-template.docx \
    --content content.json --output demo.docx
python3 ../scripts/render_docx.py --template example-report-template.docx \
    --content content-report.json --output demo-report.docx
```

Open `demo.docx` in Word. Page 1 carries the letterhead; page 2 carries the
running header, with the order reference filled in and a live `Page 2 of 2`.
All of that, and the footer, came from the template; only the body text came
from `content.json`. `demo-report.docx` shows a cover page that was kept from
the template, with the generated report starting on page 2.

## Use it with your own documents

1. Take a real document in your house format, one that was actually sent.
2. Follow `reference/adding-a-template.md`: move anything that identifies you
   out of the body and into the header or footer, mark the variable header
   text with `{{TOKENS}}`, replace any real names in the sample body, and
   clear the file's properties and comments.
3. Save it as `templates/<name>.docx` and write `templates/<name>.NOTES.md`
   beside it, from `templates/NOTES-TEMPLATE.md`. The notes are what let
   Claude write for that template without guessing: its closing block, its
   spacing method, the tokens it needs.
4. Ask Claude for a letter. It inspects the template, writes a content file,
   renders, and tells you to check the result in Word.

Your templates are yours. This repository's `.gitignore` excludes `.docx` files
and NOTES files in `templates/`, so a letterhead is not pushed by accident; if
you keep a private copy and want your templates under version control in it,
delete those lines there (`templates/README.md` says the same).

## Contents

| path | what it is |
|---|---|
| `SKILL.md` | the skill: method, workflow, the content-file schema, what to watch for |
| `scripts/render_docx.py` | the generator |
| `scripts/inspect_template.py` | reports a template's styles, tokens, page setup and sample body |
| `reference/making-a-template.md` | how to make a template in Word |
| `reference/adding-a-template.md` | the checklist for adding one to the skill |
| `templates/` | where your templates and their notes go |
| `example/` | two demo templates (built by a script) and content files for them |
| `tests/test_render.py` | tests for the generator; run with `python3 tests/test_render.py` |

## Limits

- It writes text, tables and lists into the body. It does not generate tables
  of contents, footnotes, images in the body, or tracked changes, and a
  numbered list does not restart its numbers; finish those in Word.
- A template's sample body is cleared at render but is still inside the
  template file. Do not leave real names or numbers in it.
- Everything else in the template file goes into every document made from it:
  the author and company in its properties, comments, a saved thumbnail.
  `inspect_template.py` lists them; clear them in Word before you adopt a
  template.
- Page breaks and page-number fields can only be judged in Word. Open the
  result before it goes anywhere.

## License

MIT.
