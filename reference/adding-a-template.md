# Adding a template to the skill

A checklist for turning one of your organization's documents into a template
the skill can use.

1. **Source a representative real document** — an actual letter or report
   someone sent. Multi-page if the format has a distinct first page.

2. **Inspect it:** `python3 scripts/inspect_template.py <file>` — styles, page
   setup, headers and footers, tokens, the body in order, and what would
   travel into every rendered document.

3. **Find where the identity lives.** Header and footer content survives the
   body clear; body content does not. A logo sitting in the *body* (common in
   hand-made letters) must be moved into the first-page header in Word, or it
   disappears at render.

4. **Tokenize the variable header and footer text** as `{{TOKENS}}`: a
   reference line, a date. A token may share a line with a `Page X of Y`
   field; substitution leaves the field alone. Never retype a page number as
   text. If you script against a template yourself, note that header text
   often sits inside content controls or text boxes, where python-docx's
   `part.paragraphs` does not look; the renderer and the inspector walk every
   paragraph in the part.

5. **Settle the spacing.** If the house format uses blank lines between
   paragraphs (letters usually do), set the styles it uses to zero space
   after, so blank paragraphs are the only source of spacing:

   ```python
   from docx import Document
   from docx.shared import Pt
   doc = Document("template.docx")
   doc.styles["Normal"].paragraph_format.space_after = Pt(0)
   doc.save("template.docx")
   ```

   `Normal` can report no space-after and still render with some: the value
   comes from the document defaults, and an explicit zero on `Normal`
   overrides it.

6. **Sanitize it.** Two different things leak, and the second is easy to miss.
   - *The sample body* is cleared at render but stays inside the template
     file, and the template travels with the skill to everyone who has the
     skill. Replace real names, reference numbers and addresses in it with
     invented ones. A filled-in *fictional* sample body is useful, because it
     documents the format.
   - *Everything outside the body* goes into every document rendered from the
     template, and so to every recipient: the file's properties (author,
     company, title, last modified by), comments, a saved thumbnail, and
     images that only the old body used. The inspector lists these. Clear
     them in Word with File > Info > Inspect Document.

7. **Save it as `templates/<name>.docx` and write `templates/<name>.NOTES.md`**
   (start from `templates/NOTES-TEMPLATE.md`): required substitutions, body
   shape, the exact closing block, the styles to use, quirks. Template
   nuances go there, never in SKILL.md.

8. **Do an acceptance render.** Write a content file long enough to reach
   page 2, render it, and check: no warning about unfilled tokens, page
   numbers still live, the closing block together on one page. Then have a
   person open it in Word. Word is the only judge of page breaks and fields.

## Changing the renderer

- Flow in `scripts/render_docx.py`: `clear_body()` → `substitute()` (every
  header and footer part the file has, plus any kept body region) →
  `render_blocks()`. Clearing comes first, so a `preserve_body_through`
  marker is matched against the token as written, and text generated from
  `content.json` is never scanned for tokens.
- Substitution edits `<w:t>` text nodes in place, right to left. It never
  assigns to a run, because that would replace the run's whole content, and a
  run may also hold a field.
- A new paragraph feature goes in `add_paragraph()`; document the new field in
  SKILL.md's block table and use it in a NOTES recipe.
- Run `python3 tests/test_render.py` after any change. Add a case for
  whatever went wrong.
- `inspect_template.py` works on rendered output too, which is the quickest
  way to see what a render produced.
