# LibreOffice-CSV-Editor-Viewer

An Obsidian plugin for viewing and editing CSV and TSV files, LibreOffice spreadsheets (`.ods`) and LibreOffice Writer documents (`.odt`) without leaving your vault.

**Status:** early release (0.2.0). Desktop only. Microsoft Office formats are not planned.

## Features

### CSV and TSV (`.csv`, `.tsv`)

- View and edit as a table. Saves automatically.
- Comma, semicolon and tab separators. The separator is detected automatically, or set it in the plugin settings. `.tsv` files always use tabs.
- Quotes and line breaks inside cells are handled correctly.

### Spreadsheets (`.ods`)

- View and edit cells across sheets, with sheet tabs.
- Only the cells you change are rewritten on save, so formulas and formatting elsewhere in the file are kept.
- Column widths, row heights and text wrap are saved into the file.
- Cell formatting: bold, italic, text color, fill color, and number formats (0.00, percent, currency). Type `50%` or `$1,234.50` and it is stored as a number.
- Add, rename and delete sheets (right-click a sheet tab). Sheets that formulas refer to can't be renamed or deleted here, because the formulas would break.
- Manual save (button or Ctrl+S). A temporary backup is kept until the new file has been written and checked.

### CSV and spreadsheets

- Undo and redo (Ctrl+Z / Ctrl+Y), right-click menu, range, row and column selection.
- Copy, cut and paste (including blocks), sort by column, fill by dragging the corner handle.
- Resize columns and rows by dragging; double-click a column edge to fit its contents.
- Search with next/previous and highlighted matches.
- Freeze the first row and/or column while scrolling.
- Copy the selection, or the whole sheet, as a Markdown table.

### Documents (`.odt`)

- Edit text in a continuous, note-like column.
- Toolbar: paragraph and headings 1–3, bold, italic, underline, strikethrough, **text color and highlight** (palette, custom color, or remove), bullet and numbered lists, alignment, undo and redo.
- Paragraphs you don't change are saved exactly as they were.
- Tables, images, footnotes and fields are shown read-only and kept on save.
- Add, change and remove links. Ctrl+click (Cmd+click on Mac) a link to open it in your browser.
- Insert images from your vault. They are stored inside the `.odt` file when you save.
- Word and character count.
- Export the document to a new Markdown note.
- Paste is plain text only, so formatting from web pages doesn't end up in the file.
- Manual save with a temporary backup, like spreadsheets.

### Embed in notes

Show a sheet or a document inside any note with a `libreoffice` code block. It works in reading view and Live Preview, and updates when the file changes:

````markdown
```libreoffice
file: Budget.ods
sheet: Sheet1
range: A1:D10
```
````

`sheet` and `range` are optional. Without a range, the first 200 rows and 26 columns are shown. In reading view, `![[Budget.ods]]` and `![[Budget.ods#Sheet1]]` also work.

### Search inside files

Obsidian's search doesn't read inside spreadsheets and documents. Run **Search in spreadsheets and documents** from the command palette to find text in all `.csv`, `.tsv`, `.ods` and `.odt` files.

### Settings

- Auto-save for `.ods` and `.odt` (off, or after 1–10 minutes).
- CSV separator (auto-detect, comma, semicolon or tab).
- Whether the first CSV row is a header, and whether it is frozen when a file opens.
- Font size for the editors.

### Everywhere

- Right-click a folder: **New CSV**, **New spreadsheet (.ods)**, **New document (.odt)**.

## Known limitations

- Rows and columns can't be added, removed or sorted on a sheet that has formulas, because the formulas would point at the wrong cells.
- Formulas you type are saved as text and are not calculated.
- Formatting on empty cells outside the data area may be lost on save.
- Undo history clears when you save, switch sheets or reopen a file.
- Closing a tab with unsaved changes keeps them in memory until you reopen the file. They are lost if Obsidian restarts, and quitting Obsidian does not warn about them.
- `.odt`: text inside tables can't be edited yet.
- Sheet changes (add, rename, delete) can't be undone with Ctrl+Z; use Discard to go back to the saved file.

## Privacy and safety

- Everything happens locally. The plugin makes no network requests.
- Links and images inside documents are never loaded from the internet. Only pictures stored inside the file are shown.
- Formatting values from files are checked before they are displayed, so a document can't inject styles that load outside content.
- The clipboard is only used when you copy or paste.
- The document editor uses the browser's built-in editing commands (`execCommand`). They are marked as deprecated, but browsers have no replacement for rich-text editing yet, and Obsidian's own desktop app supports them.

## Verifying a release

From 0.2.0, releases are built on GitHub from the tagged source, and `main.js` and `styles.css` carry a build provenance attestation. To check a download:

```sh
gh attestation verify main.js --repo Valerian-arch/LibreOffice-CSV-Editor-Viewer
```

## Installing (manual)

1. Download `main.js`, `manifest.json` and `styles.css` from the latest release.
2. Put them in `<your vault>/.obsidian/plugins/office-csv-editor-viewer/`.
3. Enable the plugin under **Settings → Community plugins**.

## Building from source

```sh
npm install
npm run build      # production build (type-checks first)
npm run dev        # rebuilds on change
```

Then copy `main.js`, `manifest.json` and `styles.css` into the plugin folder as above.

## Dependencies

- [fflate](https://github.com/101arrowz/fflate) (MIT): reads and writes the zip container of `.ods` and `.odt` files.

## License

MIT. See the `LICENSE` file in this repository.
