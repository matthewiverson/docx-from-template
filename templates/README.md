# Your templates go here

This folder ships empty on purpose: a template is your organization's own
document, and it does not belong in a public repository.

For each template, keep two files side by side:

```
templates/
  letterhead.docx          the hand-made Word file
  letterhead.NOTES.md      what Claude must know to write for it
```

The NOTES file is what makes a template usable without guesswork. Copy
`NOTES-TEMPLATE.md` and fill it in. The skill tells Claude to read it before
writing any content.

To add one properly, follow `../reference/adding-a-template.md`. To try the
skill before you have a template, build the two demo templates in
`../example/`.

## Templates and git

The repository's `.gitignore` excludes `.docx` files and NOTES files in this
folder, so that a clone of the public repository can never push a house
letterhead, or the signer's name in its notes, by accident. Git will simply
not see what you put here.

If you keep a private copy of the skill and want your templates under version
control in it, delete the `templates/` lines from that copy's `.gitignore`.
