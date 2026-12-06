# LibreOffice-CSV-Editor-Viewer

An Obsidian plugin for viewing and editing CSV files, LibreOffice spreadsheets (`.ods`) and LibreOffice Writer documents (`.odt`) without leaving your vault.

**Status:** early release (0.1.2). Desktop only. Microsoft Office formats are not planned.

## Features

### CSV (`.csv`)

- View and edit as a table. Saves automatically.
- Commas, quotes and line breaks inside cells are handled correctly.

### Spreadsheets (`.ods`)

- View and edit cells across sheets, with sheet tabs.
- Only the cells you change are rewritten on save, so formulas and formatting elsewhere in the file are kept.
- Column widths, row heights and text wrap are saved into the file.
- Manual save (button or Ctrl+S). A temporary backup is kept until the new file has been written and checked.

### CSV and spreadsheets

- Undo and redo (Ctrl+Z / Ctrl+Y), right-click menu, range, row and column selection.
- Copy, cut and paste (including blocks), sort by column, fill by dragging the corner handle.
- Resize columns and rows by dragging; double-click a column edge to fit its contents.
- Search with next/previous and highlighted matches.

### Documents (`.odt`)

- Edit text in a continuous, note-like column.
- Toolbar: paragraph and headings 1–3, bold, italic, underline, strikethrough, **text color and highlight** (palette, custom color, or remove), bullet and numbered lists, alignment, undo and redo.
- Paragraphs you don't change are saved exactly as they were.
- Tables, images, footnotes and fields are shown read-only and kept on save.
- Paste is plain text only, so formatting from web pages doesn't end up in the file.
- Manual save with a temporary backup, like spreadsheets.

### Everywhere

- Right-click a folder: **New CSV**, **New spreadsheet (.ods)**, **New document (.odt)**.

## Known limitations

- Rows and columns can't be added, removed or sorted on a sheet that has formulas, because the formulas would point at the wrong cells.
- Formulas you type are saved as text and are not calculated.
- Formatting on empty cells outside the data area may be lost on save.
- Undo history clears when you save, switch sheets or reopen a file.
- Closing a tab with unsaved changes keeps them in memory until you reopen the file. They are lost if Obsidian restarts, and quitting Obsidian does not warn about them.
- `.odt`: text inside tables can't be edited yet, and images can't be inserted.

## Privacy and safety

- Everything happens locally. The plugin makes no network requests.
- Links and images inside documents are never loaded from the internet. Only pictures stored inside the file are shown.
- Formatting values from files are checked before they are displayed, so a document can't inject styles that load outside content.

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
