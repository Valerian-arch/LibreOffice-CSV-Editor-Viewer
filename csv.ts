import { TextFileView } from "obsidian";
import { GridEditor } from "./grid-editor";

export const VIEW_TYPE_CSV = "office-csv-editor-viewer-csv";

/** Parses CSV text into rows of fields. Handles quoted fields, escaped quotes and newlines in quotes. */
export function parseCsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ",") {
      row.push(field);
      field = "";
    } else if (ch === "\r") {
      // Ignored; the "\n" that follows ends the row.
    } else if (ch === "\n") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else {
      field += ch;
    }
  }

  if (field !== "" || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

function escapeCsvField(value: string): string {
  return /[",\r\n]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
}

/** Turns rows back into CSV text using the given line ending and trailing-newline setting. */
export function serializeCsv(rows: string[][], eol: string, trailingNewline: boolean): string {
  const body = rows.map((row) => row.map(escapeCsvField).join(",")).join(eol);
  return trailingNewline && rows.length > 0 ? body + eol : body;
}

/** CSV files autosave through Obsidian, so every change just asks for a save. */
export class CsvView extends TextFileView {
  private eol = "\n";
  private trailingNewline = false;
  private readonly grid = new GridEditor({
    headerRow: true,
    parse: (text: string) => text,
    onChange: () => this.requestSave(),
  });

  getViewType(): string {
    return VIEW_TYPE_CSV;
  }

  getDisplayText(): string {
    return this.file?.name ?? "CSV";
  }

  async onOpen(): Promise<void> {
    this.contentEl.addClass("ocsv-root");
    this.grid.mount(this.contentEl.createDiv());
  }

  async onClose(): Promise<void> {
    this.grid.destroy();
  }

  getViewData(): string {
    return serializeCsv(this.grid.rows as string[][], this.eol, this.trailingNewline);
  }

  setViewData(data: string, _clear: boolean): void {
    this.eol = data.includes("\r\n") ? "\r\n" : "\n";
    this.trailingNewline = data.endsWith("\n");
    const rows = parseCsv(data);
    this.grid.setRows(rows.length > 0 ? rows : [[""]]);
    this.grid.render();
  }

  clear(): void {
    this.grid.setRows([[""]]);
    this.grid.render();
  }
}
