# Making the template

The template is an ordinary Word document. There is no special format and no
markup to learn — that is the point of the approach.

## Easiest route: use a document you already sent

Take a real, finished example of the document you want to generate — a letter
that actually went out, a memo in the house format. Save a copy as
`templates/<name>.docx`. The generator clears the body before writing its
own, so the body does not have to be emptied.

Keeping a sample body in is useful, because `inspect_template.py` prints it,
which shows the structure you are meant to reproduce. But it stays inside the
template file, and the template goes wherever the skill goes: replace real
names, numbers and addresses in it with invented ones first. The checklist in
`adding-a-template.md` covers this and the rest of what a sent document needs
before it is a good template.

## Building one from scratch

In Word:

1. **Page setup** — margins, paper size. These live in the section properties
   and carry over untouched.
2. **Header and footer** — insert the logo, address line, page numbering
   (`Insert > Page Number`, or a `Page X of Y` field). Use real fields, not
   typed numbers; they survive and stay live.
3. **First page differs?** If page 1 has a big letterhead and later pages a
   slim running header, tick *Different First Page* in Header & Footer
   options and set both.
4. **Styles** — set `Normal` to the house body font and size. Define any
   heading or block styles you'll want to name from the content file. Modify
   the *styles*; don't format sample text directly, or there's nothing to
   name later. If documents will contain lists, apply the `List Bullet` and
   `List Number` styles to a line once each (from the Styles pane, not the
   bullet buttons, which use a different style), so the template defines
   them. The inspector says when they are missing.
5. **Placeholders** — anywhere header or footer text changes per document
   (a date, a reference number), type a token like `{{DATE}}` or `{{REF}}`.
   Typing each one in a single pass keeps it in one run, which keeps its
   formatting simple; a token Word has split is still replaced.
6. **Table style** — if the document uses a table, insert one and apply the
   table style you want. `Table Grid` is the common built-in; any style you
   apply once becomes nameable.
7. Save as `templates/<name>.docx`, and write its `<name>.NOTES.md` beside it.

Then run `inspect_template.py` against it to confirm the styles and
placeholders came out the way you expect.

## Keeping it right

- **The template is the source of truth for appearance.** When the letterhead
  changes, edit the template in Word and re-render. Never patch appearance in
  the content file or the script.
- **Keep it with the skill**, in `templates/`, and under version control in a
  private copy if you have one. A template that drifts from the documents it
  produces is the one failure this approach can't catch.
- **Save templates as `.docx`**, not `.dotx`. The library this skill uses does
  not open Word's template format; an ordinary document is the template here.
