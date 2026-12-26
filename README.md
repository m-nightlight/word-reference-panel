# Reference panel for Word

A plain Word add-in (Mac, Windows, web) that shows the title, authors and year of the Zotero references in the
paragraph you are writing in, and a searchable list of all references in the document. Helpful with numbered
styles such as IEEE. It reads what Zotero's Word plugin stores in the document, so co-authors do not need Zotero.

**Install:** see `index.html`, published at https://m-nightlight.github.io/word-reference-panel/

**Open on click (optional):** switch on *Open when I click a citation* in the panel, and save the document. From then on the panel opens by itself in that document when the cursor lands in a citation. It needs the
shared runtime (Word 16.61 on Mac, version 2205 on Windows) and `manifest.xml` 1.1 or later. Word stores the choice in the document.

## Limits

- Citations must be Zotero *fields* (the default) and still linked. Citations stored as bookmarks are not read.
- Citations in footnotes, endnotes and text boxes are not read.
- The number of a source only cited in a group, such as [3]–[5], comes from the Zotero bibliography. Without one in
  the document it is a guess, shown as [4]?

## Files

- `cites.js` reads the citations; `panel.html`, `panel.js` and `style.css` are the panel; `manifest.xml` tells Word where it is.
- No build step. GitHub Pages serves the `main` branch as it is. To host it elsewhere, change the addresses in `manifest.xml`.
- Tests: `node --test`
- `fonts/` holds Newsreader, under the SIL Open Font License (`fonts/OFL.txt`).
