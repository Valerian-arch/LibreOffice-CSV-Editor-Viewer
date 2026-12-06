import { TextFileView } from "obsidian";
import { GridEditor } from "./grid-editor";
import { settings } from "./settings";

export const VIEW_TYPE_CSV = "office-csv-editor-viewer-csv";

/** Parses delimited text into rows of fields. Handles quoted fields, escaped quotes and newlines in quotes. */
export function parseCsv(text: string, delimiter = ","): string[][] {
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
    } else if (ch === delimiter) {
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

/**
 * Guesses the separator from the first lines: the character among comma, semicolon and tab that appears
 * most often outside quotes, preferring one that gives the same count on every line.
 */
export function detectDelimiter(text: string): string {
  const candidates = [",", ";", "\t"];
  const lines: Record<string, number[]> = { ",": [], ";": [], "\t": [] };
  let counts: Record<string, number> = { ",": 0, ";": 0, "\t": 0 };
  let inQuotes = false;
  let lineCount = 0;
  for (let i = 0; i < text.length && lineCount < 20; i++) {
    const ch = text[i];
    if (ch === '"') inQuotes = !inQuotes;
    else if (!inQuotes && ch === "\n") {
      candidates.forEach((d) => lines[d].push(counts[d]));
      counts = { ",": 0, ";": 0, "\t": 0 };
      lineCount++;
    } else if (!inQuotes && ch in counts) counts[ch]++;
  }
  if (lineCount < 20) candidates.forEach((d) => lines[d].push(counts[d]));
  let best = ",";
  let bestScore = 0;
  for (const d of candidates) {
    const nonEmpty = lines[d].filter((n) => n > 0);
    if (nonEmpty.length === 0) continue;
    const consistent = nonEmpty.every((n) => n === nonEmpty[0]);
    const score = nonEmpty.reduce((a, b) => a + b, 0) * (consistent ? 2 : 1);
    if (score > bestScore) {
      best = d;
      bestScore = score;
    }
  }
  return best;
}

function escapeField(value: string, delimiter: string): string {
  const needsQuotes = value.includes(delimiter) || /["\r\n]/.test(value);
  return needsQuotes ? `"${value.replace(/"/g, '""')}"` : value;
}

/** Turns rows back into text using the given separator, line ending and trailing-newline setting. */
export function serializeCsv(rows: string[][], eol: string, trailingNewline: boolean, delimiter = ","): string {
  const body = rows.map((row) => row.map((v) => escapeField(v, delimiter)).join(delimiter)).join(eol);
  return trailingNewline && rows.length > 0 ? body + eol : body;
}

/** The separator to use for a file: tabs for .tsv, otherwise the setting (or a guess from the text). */
export function delimiterFor(extension: string | undefined, text: string): string {
  if (extension === "tsv") return "\t";
  return settings.csvDelimiter === "auto" ? detectDelimiter(text) : settings.csvDelimiter;
}

/** CSV and TSV files autosave through Obsidian, so every change just asks for a save. */
export class CsvView extends TextFileView {
  private eol = "\n";
  private trailingNewline = false;
  private delimiter = ",";
  private readonly grid = new GridEditor({
    headerRow: () => settings.csvHeaderRow,
    freezeRowDefault: () => settings.csvFreezeHeader,
    parse: (text: string) => text,
    onChange: () => this.requestSave(),
  });

  getViewType(): string {
    return VIEW_TYPE_CSV;
  }

  getDisplayText(): string {
    return this.file?.name ?? "CSV";
  }

  getIcon(): string {
    return "table";
  }

  async onOpen(): Promise<void> {
    this.contentEl.addClass("ocsv-root");
    this.grid.mount(this.contentEl.createDiv());
  }

  async onClose(): Promise<void> {
    this.grid.destroy();
  }

  getViewData(): string {
    return serializeCsv(this.grid.rows as string[][], this.eol, this.trailingNewline, this.delimiter);
  }

  setViewData(data: string, _clear: boolean): void {
    this.eol = data.includes("\r\n") ? "\r\n" : "\n";
    this.trailingNewline = data.endsWith("\n");
    this.delimiter = delimiterFor(this.file?.extension, data);
    const rows = parseCsv(data, this.delimiter);
    this.grid.setRows(rows.length > 0 ? rows : [[""]]);
    this.grid.render();
  }

  clear(): void {
    this.grid.setRows([[""]]);
    this.grid.render();
  }
}
