# Reference panel for Word

A plain Word add-in (Mac, Windows, web) that shows the title, authors and year of the Zotero references in the
paragraph you are writing in, and a searchable list of all references in the document. Helpful with numbered
styles such as IEEE. It reads what Zotero's Word plugin stores in the document, so co-authors do not need Zotero.

**Install:** see `index.html`, published at https://m-nightlight.github.io/word-reference-panel/

**References in the margin of a printout:** *Print…* adds a Word comment beside each paragraph that cites something. A source
has its title the first time and only number, author and year after that. Use a copy of the document. *Remove* takes away
only these comments.

**Installers:** `install/install-windows.cmd` and `install/install-mac.sh` (the same script is in `install-mac.zip`; make it anew when
the script changes). They fetch `manifest.xml` and register it for the current user, update it when run again, and can remove it.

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
