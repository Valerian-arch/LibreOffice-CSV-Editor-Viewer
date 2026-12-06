import { Menu, Notice, setIcon } from "obsidian";
import { CellActions, History, pasteText, showCellMenu } from "./grid";
import { CellFormat, displayValue, editValue, NumFormat, normalizeFormat, sameFormat } from "./odf";

export type Cell = string | number | boolean;

interface Point {
  r: number;
  c: number;
}

interface Rect {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

type SelectionKind = "cells" | "rows" | "columns";
type DragMode = "cells" | "rows" | "columns" | "fill" | "resize" | "rowresize";

/** Everything that undo and redo restore: the values, the references to the original XML, and the layout. */
export interface GridState {
  rows: Cell[][];
  cellRefs: (number | null)[][];
  rowRefs: (number | null)[];
  colWidths: (number | null)[];
  rowHeights: (number | null)[];
  wraps: boolean[][];
  formats: (CellFormat | null)[][];
}

export interface GridOptions {
  /** CSV: the first row is a header, and sorting keeps it on top. */
  headerRow: () => boolean;
  /** Freeze the first row when a file opens. */
  freezeRowDefault?: () => boolean;
  /** Shows the cell formatting tools (bold, colors, number formats). Used for .ods. */
  formatting?: boolean;
  /** Turns typed or pasted text into a cell value. The cell's format is passed when there is one. */
  parse: (text: string, format?: CellFormat | null) => Cell;
  /** Called after every change, so the view can save or mark the file as changed. */
  onChange: () => void;
  /** Lets the view add its own buttons (such as Save) at the start of the toolbar. */
  extraTools?: (toolbar: HTMLElement) => void;
  /** Returns false when rows or columns must not move (for example, a sheet with formulas). */
  allowStructure?: () => boolean;
}

/** Column letters: 0 is "A", 26 is "AA". */
export function columnName(c: number): string {
  let name = "";
  let n = c + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    name = String.fromCharCode(65 + rem) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

function cellName(r: number, c: number): string {
  return `${columnName(c)}${r + 1}`;
}

/** Compares two cell values: numbers as numbers, everything else as text. Empty cells sort first. */
export function compareCells(a: string, b: string): number {
  const numeric = a.trim() !== "" && b.trim() !== "" && !isNaN(Number(a)) && !isNaN(Number(b));
  if (numeric) return Number(a) - Number(b);
  return a.localeCompare(b, undefined, { numeric: true, sensitivity: "base" });
}

/**
 * A spreadsheet-style grid used by both the CSV and the .ods views.
 * Handles selection (cells, whole rows, whole columns, ranges), the right-click menu,
 * undo and redo, copy/cut/paste, row and column changes, sorting, wrapped text, search,
 * and fill-down by dragging the corner handle.
 * It also carries, for each cell, a reference to the original XML cell it came from (see odf.ts).
 */
export class GridEditor {
  rows: Cell[][] = [[""]];
  cellRefs: (number | null)[][] = [[null]];
  rowRefs: (number | null)[] = [null];
  /** Column widths in pixels (null = default). */
  colWidths: (number | null)[] = [];
  /** Row heights in pixels (null = automatic). */
  rowHeights: (number | null)[] = [];
  /** True for cells whose text wraps onto several lines. */
  wraps: boolean[][] = [[false]];
  /** Formatting for each cell (null = plain). Only used when the formatting option is on. */
  formats: (CellFormat | null)[][] = [[null]];
  private freezeRow = false;
  private freezeCol = false;
  private resizeRow = -1;
  private resizeStartY = 0;
  private resizeStartHeight = 0;
  private resizeCol = -1;
  private resizeStartX = 0;
  private resizeStartWidth = 0;
  private resizeMoved = false;
  private engaged = false;

  private readonly history = new History<GridState>();
  private anchor: Point = { r: 0, c: 0 };
  private end: Point = { r: 0, c: 0 };
  private kind: SelectionKind = "cells";
  private dragMode: DragMode | null = null;
  private pointerDown = false;
  private fillTarget: Point | null = null;
  private editKey: string | null = null;
  private sortAscending = true;
  private sortColumn = 0;
  private searchQuery = "";
  private searchMatches: Point[] = [];
  private searchIndex = -1;
  private searchInput: HTMLInputElement | null = null;
  private searchCount: HTMLElement | null = null;

  private container: HTMLElement | null = null;
  private inputs: HTMLTextAreaElement[][] = [];
  private tds: HTMLElement[][] = [];
  private rowHeaders: HTMLElement[] = [];
  private colHeaders: HTMLElement[] = [];
  private nameBox: HTMLElement | null = null;
  private formulaInput: HTMLInputElement | null = null;
  private undoButton: HTMLButtonElement | null = null;
  private redoButton: HTMLButtonElement | null = null;

  // Listen before the rest of Obsidian does, so Ctrl+Z reaches the grid even when focus is not in a cell.
  private readonly handleWindowKey = (evt: KeyboardEvent) => {
    if (!this.container) return;
    const active = document.activeElement;
    const inside = this.container.contains(active);
    const idle = !active || active === document.body;
    if (!inside && !(idle && this.engaged)) return;
    this.onKey(evt);
  };
  private readonly handleMouseUp = () => this.endPointer();
  private readonly handleMouseMove = (evt: MouseEvent) => this.onPointerMove(evt);

  constructor(private readonly options: GridOptions) {}

  /** Replaces the data (a new file or sheet). Clears undo history and the selection. */
  setRows(
    rows: Cell[][],
    cellRefs?: (number | null)[][],
    rowRefs?: (number | null)[],
    colWidths?: (number | null)[],
    rowHeights?: (number | null)[],
    wraps?: boolean[][],
    formats?: (CellFormat | null)[][],
  ): void {
    this.rows = rows.length > 0 ? rows : [[""]];
    this.cellRefs = cellRefs ?? this.rows.map((row) => row.map(() => null));
    this.rowRefs = rowRefs ?? this.rows.map(() => null);
    this.colWidths = colWidths ? [...colWidths] : [];
    this.rowHeights = rowHeights ? [...rowHeights] : [];
    this.wraps = wraps ? wraps.map((row) => [...row]) : this.rows.map((row) => row.map(() => false));
    this.formats = formats ? formats.map((row) => [...row]) : this.rows.map((row) => row.map(() => null));
    this.freezeRow = this.options.freezeRowDefault?.() ?? false;
    this.freezeCol = false;
    this.syncRefs();
    this.history.clear();
    this.anchor = { r: 0, c: 0 };
    this.end = { r: 0, c: 0 };
    this.kind = "cells";
    this.editKey = null;
  }

  /** Attaches the grid to an element. Call once when the view opens. */
  mount(container: HTMLElement): void {
    this.container = container;
    // Focusable, so clicks inside the grid keep keyboard shortcuts (Ctrl+Z) working.
    container.tabIndex = -1;
    container.addEventListener("pointerdown", () => (this.engaged = true), true);
    window.addEventListener("keydown", this.handleWindowKey, true);
    document.addEventListener("mouseup", this.handleMouseUp);
    document.addEventListener("mousemove", this.handleMouseMove);
  }

  /** Removes the listeners added by mount. Call when the view closes. */
  destroy(): void {
    window.removeEventListener("keydown", this.handleWindowKey, true);
    document.removeEventListener("mouseup", this.handleMouseUp);
    document.removeEventListener("mousemove", this.handleMouseMove);
  }

  /** Draws the toolbar, formula bar and table into the mounted element. */
  render(): void {
    const root = this.container;
    if (!root) return;
    // Redrawing removes the focused element, so remember whether the grid had focus and give it back.
    const hadFocus = root.contains(document.activeElement);
    this.computeMatches();
    root.empty();
    root.addClass("ocsv-grid");

    const toolbar = root.createDiv({ cls: "ocsv-toolbar" });
    this.options.extraTools?.(toolbar);
    this.undoButton = this.addTool(toolbar, "undo-2", "", "Undo (Ctrl+Z)", () => this.undo());
    this.redoButton = this.addTool(toolbar, "redo-2", "", "Redo (Ctrl+Y)", () => this.redo());
    const sortColumn = toolbar.createEl("select", { cls: "ocsv-select", attr: { title: "Sort by column" } });
    for (let c = 0; c < this.width(); c++) {
      sortColumn.createEl("option", { text: this.headerLabel(c), attr: { value: String(c) } });
    }
    sortColumn.value = String(Math.min(this.sortColumn, this.width() - 1));
    sortColumn.addEventListener("change", () => {
      this.sortColumn = Number(sortColumn.value);
      this.sort();
    });
    const sortDirection = toolbar.createEl("select", { cls: "ocsv-select", attr: { title: "Sort direction" } });
    sortDirection.createEl("option", { text: "A → Z", attr: { value: "asc" } });
    sortDirection.createEl("option", { text: "Z → A", attr: { value: "desc" } });
    sortDirection.value = this.sortAscending ? "asc" : "desc";
    sortDirection.addEventListener("change", () => {
      this.sortAscending = sortDirection.value === "asc";
      this.sort();
    });
    this.addTool(toolbar, "plus", "Row", "Insert rows below the selection", () => this.actions().insertRowBelow());
    this.addTool(toolbar, "minus", "Row", "Delete the selected rows", () => this.actions().deleteRow());
    this.addTool(toolbar, "plus", "Column", "Insert columns right of the selection", () =>
      this.actions().insertColumnRight(),
    );
    this.addTool(toolbar, "minus", "Column", "Delete the selected columns", () => this.actions().deleteColumn());
    this.addTool(toolbar, "wrap-text", "Wrap", "Wrap text in the selected cells", () => this.toggleWrap());
    const freeze = this.addTool(toolbar, "lock", "Freeze", "Keep the first row or column visible while scrolling", () => {
      const menu = new Menu();
      menu.addItem((item) =>
        item
          .setTitle("Freeze first row")
          .setChecked(this.freezeRow)
          .onClick(() => {
            this.freezeRow = !this.freezeRow;
            this.render();
          }),
      );
      menu.addItem((item) =>
        item
          .setTitle("Freeze first column")
          .setChecked(this.freezeCol)
          .onClick(() => {
            this.freezeCol = !this.freezeCol;
            this.render();
          }),
      );
      const rect = freeze.getBoundingClientRect();
      menu.showAtPosition({ x: rect.left, y: rect.bottom });
    });
    freeze.toggleClass("is-active", this.freezeRow || this.freezeCol);
    this.addTool(toolbar, "clipboard-copy", "Markdown", "Copy the selection (or the whole sheet) as a Markdown table", () =>
      void this.copyAsMarkdown(),
    );
    if (this.options.formatting) this.buildFormatTools(toolbar);

    this.buildSearchBar(root);
    const formulaBar = root.createDiv({ cls: "ocsv-formula-bar" });
    this.nameBox = formulaBar.createDiv({ cls: "ocsv-name-box" });
    formulaBar.createSpan({ cls: "ocsv-fx", text: "fx" });
    this.formulaInput = formulaBar.createEl("input", { type: "text", cls: "ocsv-formula-input" });
    this.formulaInput.addEventListener("input", () => {
      const { r, c } = this.anchor;
      const input = this.inputs[r]?.[c];
      if (!input || !this.formulaInput) return;
      input.value = this.formulaInput.value;
      this.setCell(r, c, input.value);
      this.fitCell(r, c);
    });
    this.formulaInput.addEventListener("keydown", (evt: KeyboardEvent) => {
      if (evt.key === "Enter") {
        evt.preventDefault();
        this.moveTo(this.anchor.r + 1, this.anchor.c);
      }
    });

    const wrapper = root.createDiv({ cls: "ocsv-table-wrapper" });
    const table = wrapper.createEl("table", { cls: "ocsv-table" });
    table.toggleClass("ocsv-freeze-row", this.freezeRow);
    table.toggleClass("ocsv-freeze-col", this.freezeCol);
    const width = this.width();
    const colgroup = table.createEl("colgroup");
    colgroup.createEl("col").setCssStyles({ width: "44px" });
    for (let c = 0; c < width; c++) {
      colgroup.createEl("col").setCssStyles({ width: `${this.widthOf(c)}px` });
    }

    const header = table.createEl("tr");
    header.createEl("th", { cls: "ocsv-corner" });
    this.colHeaders = [];
    for (let c = 0; c < width; c++) {
      const th = header.createEl("th", { text: columnName(c) });
      th.addEventListener("mousedown", (evt: MouseEvent) => {
        if (evt.button !== 0) return;
        this.pointerDown = true;
        this.dragMode = "columns";
        this.selectColumns(c, evt.shiftKey);
      });
      // A handle inside this column's header, so it can only resize this column.
      const handle = th.createDiv({ cls: "ocsv-col-resize", attr: { title: "Drag to resize. Double-click to fit." } });
      handle.addEventListener("mousedown", (evt: MouseEvent) => {
        evt.stopPropagation();
        if (evt.button === 0) this.startResize(c, evt);
      });
      handle.addEventListener("dblclick", (evt: MouseEvent) => {
        evt.stopPropagation();
        this.autoFitColumn(c);
      });
      th.addEventListener("mouseenter", () => {
        if (this.dragMode === "columns") this.selectColumns(c, true);
      });
      th.addEventListener("contextmenu", (evt: MouseEvent) => {
        evt.preventDefault();
        if (!this.inRect(0, c)) this.selectColumns(c, false);
        showCellMenu(evt, this.actions());
      });
      this.colHeaders.push(th);
    }

    this.rowHeaders = [];
    this.inputs = [];
    this.tds = [];
    this.rows.forEach((row, r) => {
      const tr = table.createEl("tr");
      const rowHeader = tr.createEl("th", { text: String(r + 1) });
      if (this.rowHeights[r]) tr.setCssStyles({ height: this.rowHeights[r] + "px" });
      const rowHandle = rowHeader.createDiv({ cls: "ocsv-row-resize", attr: { title: "Drag to change the row height" } });
      rowHandle.addEventListener("mousedown", (evt: MouseEvent) => {
        evt.stopPropagation();
        if (evt.button === 0) this.startRowResize(r, evt);
      });
      rowHeader.addEventListener("mousedown", (evt: MouseEvent) => {
        if (evt.button !== 0) return;
        this.pointerDown = true;
        this.dragMode = "rows";
        this.selectRows(r, evt.shiftKey);
      });
      rowHeader.addEventListener("mouseenter", () => {
        if (this.dragMode === "rows") this.selectRows(r, true);
      });
      rowHeader.addEventListener("contextmenu", (evt: MouseEvent) => {
        evt.preventDefault();
        if (!this.inRect(r, 0)) this.selectRows(r, false);
        showCellMenu(evt, this.actions());
      });
      this.rowHeaders.push(rowHeader);

      const inputRow: HTMLTextAreaElement[] = [];
      const tdRow: HTMLElement[] = [];
      for (let c = 0; c < width; c++) {
        const td = tr.createEl("td");
        const input = td.createEl("textarea", { attr: { rows: "1" } });
        input.value = this.displayText(r, c);
        this.applyCellFormat(td, input, r, c);
        td.addEventListener("mousedown", (evt: MouseEvent) => {
          if (evt.button !== 0) return;
          this.pointerDown = true;
          this.dragMode = "cells";
          this.selectCell(r, c, evt.shiftKey);
        });
        td.addEventListener("mouseenter", () => {
          if (this.dragMode === "cells") this.selectCell(r, c, true);
          else if (this.dragMode === "fill") this.fillTarget = { r, c };
        });
        td.addEventListener("contextmenu", (evt: MouseEvent) => {
          evt.preventDefault();
          if (!this.inRect(r, c)) this.selectCell(r, c, false);
          showCellMenu(evt, this.actions());
        });
        input.addEventListener("focus", () => {
          if (!this.pointerDown) this.selectCell(r, c, false);
          // Formatted numbers (like 50% or $1.00) are edited in a form that reads back the same value.
          const edit = this.editText(r, c);
          if (input.value !== edit) input.value = edit;
        });
        input.addEventListener("blur", () => {
          const shown = this.displayText(r, c);
          if (input.value !== shown) input.value = shown;
        });
        input.addEventListener("input", () => {
          this.setCell(r, c, input.value);
          this.fitCell(r, c);
          if (r === this.anchor.r && c === this.anchor.c && this.formulaInput) {
            this.formulaInput.value = input.value;
          }
        });
        input.addEventListener("keydown", (evt: KeyboardEvent) => this.onCellKey(evt, r, c));
        td.toggleClass("ocsv-wrap", this.isWrapped(r, c));
        inputRow.push(input);
        tdRow.push(td);
      }
      this.inputs.push(inputRow);
      this.tds.push(tdRow);
    });
    this.inputs.forEach((row, r) => row.forEach((_input, c) => this.fitCell(r, c)));
    if (this.freezeRow) table.setCssProps({ "--ocsv-head-h": `${header.getBoundingClientRect().height}px` });

    this.refreshSelection();
    this.updateButtons();
    if (hadFocus) root.focus({ preventScroll: true });
  }

  // ---------- formatting ----------

  private formatOf(r: number, c: number): CellFormat | null {
    return this.formats[r]?.[c] ?? null;
  }

  /** The text a cell shows when it isn't being edited (numbers in their format, like 50% or $1.00). */
  private displayText(r: number, c: number): string {
    return displayValue(this.rows[r]?.[c] ?? "", this.formatOf(r, c));
  }

  /** The text a cell shows while being edited. Typing it back gives the same value. */
  private editText(r: number, c: number): string {
    return editValue(this.rows[r]?.[c] ?? "", this.formatOf(r, c));
  }

  /** Shows bold, italic and colors on a cell. Colors are only used when they are plain #rrggbb values. */
  private applyCellFormat(td: HTMLElement, input: HTMLTextAreaElement, r: number, c: number): void {
    const f = normalizeFormat(this.formatOf(r, c));
    const hex = (v: string | null) => (v && /^#[0-9a-fA-F]{3}([0-9a-fA-F]{3})?$/.test(v) ? v : "");
    input.setCssStyles({
      fontWeight: f.bold ? "bold" : "",
      fontStyle: f.italic ? "italic" : "",
      color: hex(f.color),
    });
    td.setCssStyles({ backgroundColor: hex(f.bg) });
  }

  private buildFormatTools(toolbar: HTMLElement): void {
    toolbar.createSpan({ cls: "ocsv-tool-sep" });
    this.addTool(toolbar, "bold", "", "Bold", () => this.toggleFormat("bold"));
    this.addTool(toolbar, "italic", "", "Italic", () => this.toggleFormat("italic"));

    const textColor = toolbar.createEl("label", { cls: "ocsv-tool ocsv-color-tool", attr: { title: "Text color" } });
    setIcon(textColor, "baseline");
    const textInput = textColor.createEl("input", { type: "color" });
    textInput.value = normalizeFormat(this.formatOf(this.anchor.r, this.anchor.c)).color ?? "#e03131";
    textInput.addEventListener("change", () => this.setFormat({ color: textInput.value }));

    const fillColor = toolbar.createEl("label", { cls: "ocsv-tool ocsv-color-tool", attr: { title: "Fill color" } });
    setIcon(fillColor, "paint-bucket");
    const fillInput = fillColor.createEl("input", { type: "color" });
    fillInput.value = normalizeFormat(this.formatOf(this.anchor.r, this.anchor.c)).bg ?? "#fff3a3";
    fillInput.addEventListener("change", () => this.setFormat({ bg: fillInput.value }));

    const number = toolbar.createEl("select", { cls: "ocsv-select", attr: { title: "Number format" } });
    const options: [NumFormat, string][] = [
      ["general", "General"],
      ["number2", "0.00"],
      ["percent", "Percent"],
      ["currency", "Currency ($)"],
      ["other", "Other (from file)"],
    ];
    for (const [value, label] of options) number.createEl("option", { text: label, attr: { value } });
    const otherOption = number.querySelector('option[value="other"]') as HTMLOptionElement;
    otherOption.disabled = true;
    number.value = normalizeFormat(this.formatOf(this.anchor.r, this.anchor.c)).num;
    number.addEventListener("change", () => this.setFormat({ num: number.value as NumFormat }));

    this.addTool(toolbar, "eraser", "", "Clear formatting", () =>
      this.setFormat({ bold: false, italic: false, color: null, bg: null, num: "general" }),
    );
  }

  /** Bold or italic on for the selection, or off when every selected cell already has it. */
  private toggleFormat(key: "bold" | "italic"): void {
    const q = this.rect();
    let all = true;
    for (let r = q.r1; r <= q.r2; r++) {
      for (let c = q.c1; c <= q.c2; c++) if (!normalizeFormat(this.formatOf(r, c))[key]) all = false;
    }
    this.setFormat({ [key]: !all });
  }

  /** Changes formatting for every selected cell. */
  private setFormat(patch: Partial<CellFormat>): void {
    const q = this.rect();
    this.recordHistory();
    for (let r = q.r1; r <= q.r2; r++) {
      for (let c = q.c1; c <= q.c2; c++) {
        this.setCellValue(r, c, this.rows[r]?.[c] ?? "");
        const next = { ...normalizeFormat(this.formatOf(r, c)), ...patch };
        this.formats[r][c] = sameFormat(next, normalizeFormat(null)) ? null : next;
      }
    }
    this.afterChange();
  }

  // ---------- Markdown ----------

  /** The selection as a Markdown table, or the whole sheet when only one cell is selected. */
  markdownTable(): string {
    let q = this.rect();
    if (q.r1 === q.r2 && q.c1 === q.c2) q = { r1: 0, c1: 0, r2: this.rows.length - 1, c2: this.width() - 1 };
    const cell = (r: number, c: number) =>
      this.displayText(r, c).replace(/\\/g, "\\\\").replace(/\|/g, "\\|").replace(/\r?\n/g, "<br>");
    const lines: string[] = [];
    for (let r = q.r1; r <= q.r2; r++) {
      const cells: string[] = [];
      for (let c = q.c1; c <= q.c2; c++) cells.push(cell(r, c));
      lines.push(`| ${cells.join(" | ")} |`);
      if (r === q.r1) lines.push(`|${" --- |".repeat(q.c2 - q.c1 + 1)}`);
    }
    return lines.join("\n");
  }

  private async copyAsMarkdown(): Promise<void> {
    try {
      await navigator.clipboard.writeText(this.markdownTable());
      new Notice("Copied as a Markdown table.");
    } catch {
      new Notice("Could not access the clipboard.");
    }
  }

  // ---------- state ----------

  private snapshot(): GridState {
    return {
      rows: this.rows,
      cellRefs: this.cellRefs,
      rowRefs: this.rowRefs,
      colWidths: this.colWidths,
      rowHeights: this.rowHeights,
      wraps: this.wraps,
      formats: this.formats,
    };
  }

  /** Keeps the reference and wrap arrays the same shape as the values. */
  private syncRefs(): void {
    while (this.cellRefs.length < this.rows.length) this.cellRefs.push([]);
    while (this.rowRefs.length < this.rows.length) this.rowRefs.push(null);
    while (this.wraps.length < this.rows.length) this.wraps.push([]);
    while (this.formats.length < this.rows.length) this.formats.push([]);
    this.cellRefs.length = this.rows.length;
    this.rowRefs.length = this.rows.length;
    this.wraps.length = this.rows.length;
    this.formats.length = this.rows.length;
    this.cellRefs.forEach((row, r) => {
      const width = this.rows[r].length;
      while (row.length < width) row.push(null);
      while (this.wraps[r].length < width) this.wraps[r].push(false);
      while (this.formats[r].length < width) this.formats[r].push(null);
    });
  }

  // ---------- selection ----------

  private rect(): Rect {
    const { anchor: a, end: e } = this;
    let r1 = Math.min(a.r, e.r);
    let r2 = Math.max(a.r, e.r);
    let c1 = Math.min(a.c, e.c);
    let c2 = Math.max(a.c, e.c);
    if (this.kind === "rows") {
      c1 = 0;
      c2 = this.width() - 1;
    }
    if (this.kind === "columns") {
      r1 = 0;
      r2 = this.rows.length - 1;
    }
    return { r1, c1, r2, c2 };
  }

  /** Rows the row tools act on. A column selection counts as the active row only. */
  private rowSpan(): [number, number] {
    if (this.kind === "columns") return [this.anchor.r, this.anchor.r];
    const q = this.rect();
    return [q.r1, q.r2];
  }

  /** Columns the column tools act on. A row selection counts as the active column only. */
  private colSpan(): [number, number] {
    if (this.kind === "rows") return [this.anchor.c, this.anchor.c];
    const q = this.rect();
    return [q.c1, q.c2];
  }

  private inRect(r: number, c: number): boolean {
    const q = this.rect();
    return r >= q.r1 && r <= q.r2 && c >= q.c1 && c <= q.c2;
  }

  private selectCell(r: number, c: number, extend: boolean): void {
    if (extend) {
      this.end = { r, c };
    } else {
      this.anchor = { r, c };
      this.end = { r, c };
    }
    this.kind = "cells";
    this.editKey = null;
    this.refreshSelection();
  }

  private selectRows(r: number, extend: boolean): void {
    if (extend) {
      this.end = { r, c: this.end.c };
    } else {
      this.anchor = { r, c: 0 };
      this.end = { r, c: 0 };
    }
    this.kind = "rows";
    this.editKey = null;
    this.refreshSelection();
  }

  private selectColumns(c: number, extend: boolean): void {
    if (extend) {
      this.end = { r: this.end.r, c };
    } else {
      this.anchor = { r: 0, c };
      this.end = { r: 0, c };
    }
    this.kind = "columns";
    this.editKey = null;
    this.refreshSelection();
  }

  private moveTo(r: number, c: number): void {
    const row = Math.min(Math.max(r, 0), this.rows.length - 1);
    const col = Math.min(Math.max(c, 0), this.width() - 1);
    this.selectCell(row, col, false);
    this.inputs[row]?.[col]?.focus();
  }

  private refreshSelection(): void {
    this.updateHighlight();
    this.updateFormulaBar();
    this.updateMatchHighlight();
  }

  private updateHighlight(): void {
    const q = this.rect();
    this.tds.forEach((row, r) =>
      row.forEach((td, c) => {
        td.toggleClass("ocsv-in-range", r >= q.r1 && r <= q.r2 && c >= q.c1 && c <= q.c2);
        td.toggleClass("ocsv-active", r === this.anchor.r && c === this.anchor.c);
      }),
    );
    const [rs, re] = this.rowSpan();
    this.rowHeaders.forEach((th, r) => th.toggleClass("ocsv-sel-head", r >= rs && r <= re));
    const [cs, ce] = this.colSpan();
    this.colHeaders.forEach((th, c) => th.toggleClass("ocsv-sel-head", c >= cs && c <= ce));

    // The fill handle sits on the bottom-right cell of the selection.
    this.container?.querySelectorAll(".ocsv-fill-handle").forEach((el) => el.remove());
    const corner = this.tds[q.r2]?.[q.c2];
    if (corner) {
      const handle = corner.createDiv({ cls: "ocsv-fill-handle", attr: { title: "Drag to fill" } });
      handle.addEventListener("mousedown", (evt: MouseEvent) => {
        evt.stopPropagation();
        evt.preventDefault();
        this.pointerDown = true;
        this.dragMode = "fill";
        this.fillTarget = null;
      });
    }
  }

  private updateFormulaBar(): void {
    const q = this.rect();
    let label: string;
    if (this.kind === "rows") {
      label = `${q.r1 + 1}:${q.r2 + 1}`;
    } else if (this.kind === "columns") {
      label = `${columnName(q.c1)}:${columnName(q.c2)}`;
    } else if (q.r1 === q.r2 && q.c1 === q.c2) {
      label = cellName(q.r1, q.c1);
    } else {
      label = `${cellName(q.r1, q.c1)}:${cellName(q.r2, q.c2)}`;
    }
    this.nameBox?.setText(label);
    if (this.formulaInput) {
      this.formulaInput.value = this.editText(this.anchor.r, this.anchor.c);
    }
  }

  // ---------- editing ----------

  /** Column letter, or the header text for CSV files that have a header row. */
  private headerLabel(c: number): string {
    const header = this.options.headerRow() ? this.rows[0]?.[c] : undefined;
    return header !== undefined && String(header) !== "" ? String(header) : columnName(c);
  }

  private buildSearchBar(root: HTMLElement): void {
    const bar = root.createDiv({ cls: "ocsv-search" });
    this.searchInput = bar.createEl("input", {
      type: "text",
      cls: "ocsv-search-input",
      attr: { placeholder: "Find in sheet" },
    });
    this.searchInput.value = this.searchQuery;
    this.searchCount = bar.createSpan({ cls: "ocsv-search-count" });
    const addSearchTool = (icon: string, title: string, action: () => void) => {
      const btn = bar.createEl("button", { cls: "ocsv-tool", attr: { title, "aria-label": title } });
      setIcon(btn, icon);
      btn.addEventListener("click", action);
    };
    addSearchTool("chevron-up", "Previous match (Shift+Enter)", () => this.stepSearch(-1));
    addSearchTool("chevron-down", "Next match (Enter)", () => this.stepSearch(1));
    addSearchTool("x", "Clear search (Esc)", () => this.clearSearch());
    this.searchInput.addEventListener("input", () => {
      this.searchQuery = this.searchInput?.value ?? "";
      this.computeMatches();
      this.searchIndex = this.searchMatches.length > 0 ? 0 : -1;
      this.showMatch();
    });
    this.searchInput.addEventListener("keydown", (evt: KeyboardEvent) => {
      if (evt.key === "Enter") {
        evt.preventDefault();
        this.stepSearch(evt.shiftKey ? -1 : 1);
      } else if (evt.key === "Escape") {
        evt.preventDefault();
        this.clearSearch();
      }
    });
    this.updateSearchCount();
  }

  /** Clears the search text and highlights. The search box stays visible. */
  private clearSearch(): void {
    this.searchQuery = "";
    if (this.searchInput) this.searchInput.value = "";
    this.computeMatches();
    this.searchIndex = -1;
    this.showMatch();
  }

  /** Finds every cell whose text or number contains the search text (not case-sensitive). */
  private computeMatches(): void {
    const q = this.searchQuery.toLowerCase();
    this.searchMatches = [];
    if (q !== "") {
      this.rows.forEach((row, r) =>
        row.forEach((value, c) => {
          if (String(value).toLowerCase().includes(q)) this.searchMatches.push({ r, c });
        }),
      );
    }
    if (this.searchIndex >= this.searchMatches.length) this.searchIndex = this.searchMatches.length - 1;
  }

  private stepSearch(dir: number): void {
    const n = this.searchMatches.length;
    if (n === 0) return;
    if (this.searchIndex < 0) {
      this.searchIndex = dir > 0 ? 0 : n - 1;
    } else {
      this.searchIndex = (this.searchIndex + dir + n) % n;
    }
    this.showMatch();
  }

  /** Moves the selection to the current match. Focus stays in the search box. */
  private showMatch(): void {
    if (this.searchIndex >= 0) {
      const m = this.searchMatches[this.searchIndex];
      this.selectCell(m.r, m.c, false);
      this.tds[m.r]?.[m.c]?.scrollIntoView({ block: "nearest", inline: "nearest" });
    }
    this.updateSearchCount();
    this.updateMatchHighlight();
  }

  private updateSearchCount(): void {
    if (!this.searchCount) return;
    const n = this.searchMatches.length;
    if (this.searchQuery === "") this.searchCount.setText("");
    else if (n === 0) this.searchCount.setText("No matches");
    else this.searchCount.setText(`${this.searchIndex + 1} of ${n}`);
  }

  private updateMatchHighlight(): void {
    const keys = new Set(this.searchMatches.map((m) => `${m.r},${m.c}`));
    const current = this.searchIndex >= 0 ? this.searchMatches[this.searchIndex] : null;
    this.tds.forEach((row, r) =>
      row.forEach((td, c) => {
        td.toggleClass("ocsv-match", keys.has(`${r},${c}`));
        td.toggleClass("ocsv-match-current", current !== null && current.r === r && current.c === c);
      }),
    );
  }

  private widthOf(c: number): number {
    return this.colWidths[c] ?? 100;
  }

  private isWrapped(r: number, c: number): boolean {
    return this.wraps[r]?.[c] === true;
  }

  /** Wrapped cells grow to show all their text. Other cells stay one line high. */
  private fitCell(r: number, c: number): void {
    const input = this.inputs[r]?.[c];
    if (!input) return;
    if (this.isWrapped(r, c)) {
      input.setCssStyles({ height: "auto" });
      input.setCssStyles({ height: input.scrollHeight + "px" });
    } else {
      input.setCssStyles({ height: "" });
    }
    this.tds[r]?.[c]?.toggleClass("ocsv-wrap", this.isWrapped(r, c));
  }

  /** Turns wrapping on for the selection, or off if every selected cell already wraps. */
  private toggleWrap(): void {
    const q = this.rect();
    let allWrapped = true;
    for (let r = q.r1; r <= q.r2; r++) {
      for (let c = q.c1; c <= q.c2; c++) {
        if (!this.isWrapped(r, c)) allWrapped = false;
      }
    }
    this.recordHistory();
    for (let r = q.r1; r <= q.r2; r++) {
      for (let c = q.c1; c <= q.c2; c++) {
        this.setWrap(r, c, !allWrapped);
      }
    }
    this.afterChange();
  }

  private setWrap(r: number, c: number, value: boolean): void {
    while (this.wraps.length <= r) this.wraps.push([]);
    const row = this.wraps[r];
    while (row.length <= c) row.push(false);
    row[c] = value;
  }

  private startResize(c: number, evt: MouseEvent): void {
    evt.preventDefault();
    this.dragMode = "resize";
    this.pointerDown = true;
    this.resizeCol = c;
    this.resizeStartX = evt.clientX;
    this.resizeStartWidth = this.widthOf(c);
    this.resizeMoved = false;
  }

  private onPointerMove(evt: MouseEvent): void {
    if (this.dragMode === "rowresize") {
      if (!this.resizeMoved) this.recordHistory();
      this.resizeMoved = true;
      this.setRowHeight(this.resizeRow, Math.max(16, Math.round(this.resizeStartHeight + evt.clientY - this.resizeStartY)));
      return;
    }
    if (this.dragMode !== "resize") return;
    if (!this.resizeMoved) this.recordHistory();
    this.resizeMoved = true;
    this.setColumnWidth(this.resizeCol, Math.max(24, Math.round(this.resizeStartWidth + evt.clientX - this.resizeStartX)));
  }

  private startRowResize(r: number, evt: MouseEvent): void {
    evt.preventDefault();
    this.dragMode = "rowresize";
    this.pointerDown = true;
    this.resizeRow = r;
    this.resizeStartY = evt.clientY;
    this.resizeStartHeight = this.rowHeights[r] ?? (this.rowHeaders[r]?.parentElement?.getBoundingClientRect().height ?? 24);
    this.resizeMoved = false;
  }

  private setRowHeight(r: number, px: number): void {
    while (this.rowHeights.length <= r) this.rowHeights.push(null);
    this.rowHeights[r] = px;
    const tr = this.rowHeaders[r]?.parentElement;
    if (tr) tr.setCssStyles({ height: px + "px" });
  }

  private setColumnWidth(c: number, px: number): void {
    while (this.colWidths.length <= c) this.colWidths.push(null);
    this.colWidths[c] = px;
    const col = this.container?.querySelectorAll("colgroup col")[c + 1] as HTMLElement | undefined;
    if (col) col.setCssStyles({ width: `${px}px` });
  }

  /** Sets the column to fit its longest text (roughly, by character count). */
  private autoFitColumn(c: number): void {
    let longest = String(columnName(c)).length;
    this.rows.forEach((row) => {
      longest = Math.max(longest, String(row[c] ?? "").length);
    });
    this.recordHistory();
    this.setColumnWidth(c, Math.min(600, Math.max(40, longest * 8 + 16)));
    this.options.onChange();
  }

  private width(): number {
    return Math.max(1, ...this.rows.map((row) => row.length));
  }

  private setCell(r: number, c: number, text: string): void {
    const key = `${r},${c}`;
    if (this.editKey !== key) {
      this.history.record(this.snapshot());
      this.editKey = key;
    }
    this.setCellValue(r, c, this.options.parse(text, this.formats[r]?.[c] ?? null));
    this.updateButtons();
    this.options.onChange();
  }

  private setCellValue(r: number, c: number, value: Cell): void {
    while (this.rows.length <= r) this.rows.push([]);
    const row = this.rows[r];
    while (row.length <= c) row.push("");
    row[c] = value;
    while (this.cellRefs.length <= r) this.cellRefs.push([]);
    const refs = this.cellRefs[r];
    while (refs.length <= c) refs.push(null);
    while (this.rowRefs.length <= r) this.rowRefs.push(null);
    while (this.wraps.length <= r) this.wraps.push([]);
    const wrapRow = this.wraps[r];
    while (wrapRow.length <= c) wrapRow.push(false);
    while (this.formats.length <= r) this.formats.push([]);
    const formatRow = this.formats[r];
    while (formatRow.length <= c) formatRow.push(null);
  }

  /** Saves a snapshot before a change that isn't part of typing. */
  private recordHistory(): void {
    this.history.record(this.snapshot());
    this.editKey = null;
  }

  private afterChange(): void {
    this.syncRefs();
    this.render();
    this.focusGrid();
    this.options.onChange();
  }

  private focusGrid(): void {
    this.engaged = true;
    this.container?.focus({ preventScroll: true });
  }

  /** Shows a notice and returns false when this sheet's rows or columns can't move. */
  private structureAllowed(): boolean {
    if (this.options.allowStructure && !this.options.allowStructure()) {
      new Notice(
        "Rows and columns can't be added, removed, or sorted on a sheet that has formulas. Formulas would point at the wrong cells.",
      );
      return false;
    }
    return true;
  }

  private insertRows(at: number, count: number): void {
    if (!this.structureAllowed()) return;
    this.recordHistory();
    const width = this.width();
    for (let i = 0; i < count; i++) {
      this.rows.splice(at + i, 0, new Array<Cell>(width).fill(""));
      this.cellRefs.splice(at + i, 0, new Array<number | null>(width).fill(null));
      this.rowRefs.splice(at + i, 0, null);
      this.rowHeights.splice(at + i, 0, null);
      this.wraps.splice(at + i, 0, new Array<boolean>(width).fill(false));
      this.formats.splice(at + i, 0, new Array<CellFormat | null>(width).fill(null));
    }
    this.anchor = { r: at, c: 0 };
    this.end = { r: at + count - 1, c: 0 };
    this.kind = "rows";
    this.afterChange();
  }

  private deleteRowRange(r1: number, r2: number): void {
    if (!this.structureAllowed()) return;
    const count = r2 - r1 + 1;
    if (this.rows.length - count < 1) {
      new Notice("A sheet needs at least one row.");
      return;
    }
    this.recordHistory();
    this.rows.splice(r1, count);
    this.cellRefs.splice(r1, count);
    this.rowRefs.splice(r1, count);
    this.rowHeights.splice(r1, count);
    this.wraps.splice(r1, count);
    this.formats.splice(r1, count);
    const r = Math.min(r1, this.rows.length - 1);
    this.anchor = { r, c: Math.min(this.anchor.c, this.width() - 1) };
    this.end = { ...this.anchor };
    this.kind = "cells";
    this.afterChange();
  }

  private insertColumns(at: number, count: number): void {
    if (!this.structureAllowed()) return;
    this.recordHistory();
    this.rows.forEach((row, r) => {
      while (row.length < at) row.push("");
      row.splice(at, 0, ...new Array<Cell>(count).fill(""));
      const refs = this.cellRefs[r];
      while (refs.length < at) refs.push(null);
      refs.splice(at, 0, ...new Array<number | null>(count).fill(null));
      const wrapRow = this.wraps[r];
      while (wrapRow.length < at) wrapRow.push(false);
      wrapRow.splice(at, 0, ...new Array<boolean>(count).fill(false));
      const formatRow = this.formats[r];
      while (formatRow.length < at) formatRow.push(null);
      formatRow.splice(at, 0, ...new Array<CellFormat | null>(count).fill(null));
    });
    this.colWidths.splice(at, 0, ...new Array<number | null>(count).fill(null));
    this.anchor = { r: 0, c: at };
    this.end = { r: 0, c: at + count - 1 };
    this.kind = "columns";
    this.afterChange();
  }

  private deleteColumnRange(c1: number, c2: number): void {
    if (!this.structureAllowed()) return;
    const count = c2 - c1 + 1;
    if (this.width() - count < 1) {
      new Notice("A sheet needs at least one column.");
      return;
    }
    this.recordHistory();
    this.rows.forEach((row, r) => {
      if (c1 < row.length) row.splice(c1, count);
      const refs = this.cellRefs[r];
      if (c1 < refs.length) refs.splice(c1, count);
      const wrapRow = this.wraps[r];
      if (c1 < wrapRow.length) wrapRow.splice(c1, count);
      const formatRow = this.formats[r];
      if (c1 < formatRow.length) formatRow.splice(c1, count);
    });
    this.colWidths.splice(c1, count);
    const c = Math.min(c1, this.width() - 1);
    this.anchor = { r: Math.min(this.anchor.r, this.rows.length - 1), c };
    this.end = { ...this.anchor };
    this.kind = "cells";
    this.afterChange();
  }

  private clearRange(): void {
    const q = this.rect();
    this.recordHistory();
    for (let r = q.r1; r <= q.r2; r++) {
      for (let c = q.c1; c <= q.c2; c++) this.setCellValue(r, c, "");
    }
    this.afterChange();
  }

  /** Fills the selection down or to the right by repeating it, when the corner handle is dragged. */
  private applyFill(): void {
    const q = this.rect();
    const target = this.fillTarget;
    if (!target) return;
    const dRow = target.r - q.r2;
    const dCol = target.c - q.c2;
    if (dRow <= 0 && dCol <= 0) return;

    this.recordHistory();
    if (dRow > 0 && dRow >= dCol) {
      const height = q.r2 - q.r1 + 1;
      for (let r = q.r2 + 1; r <= target.r; r++) {
        for (let c = q.c1; c <= q.c2; c++) {
          this.setCellValue(r, c, this.rows[q.r1 + ((r - q.r1) % height)]?.[c] ?? "");
        }
      }
      this.end = { r: target.r, c: q.c2 };
    } else {
      const width = q.c2 - q.c1 + 1;
      for (let c = q.c2 + 1; c <= target.c; c++) {
        for (let r = q.r1; r <= q.r2; r++) {
          this.setCellValue(r, c, this.rows[r]?.[q.c1 + ((c - q.c1) % width)] ?? "");
        }
      }
      this.end = { r: q.r2, c: target.c };
    }
    this.kind = "cells";
    this.afterChange();
  }

  private sort(): void {
    if (this.rows.length < 2 || !this.structureAllowed()) return;
    const c = Math.min(this.sortColumn, this.width() - 1);
    const direction = this.sortAscending ? 1 : -1;
    this.recordHistory();

    const first = this.options.headerRow() ? 1 : 0;
    const order = this.rows.map((_row, i) => i).slice(first);
    order.sort((a, b) => compareCells(String(this.rows[a][c] ?? ""), String(this.rows[b][c] ?? "")) * direction);
    const all = this.rows.map((_row, i) => i).slice(0, first).concat(order);
    this.rows = all.map((i) => this.rows[i]);
    this.cellRefs = all.map((i) => this.cellRefs[i]);
    this.rowRefs = all.map((i) => this.rowRefs[i]);
    this.rowHeights = all.map((i) => this.rowHeights[i]);
    this.wraps = all.map((i) => this.wraps[i]);
    this.formats = all.map((i) => this.formats[i]);
    this.afterChange();
  }

  // ---------- clipboard ----------

  private rangeText(q: Rect): string {
    const lines: string[] = [];
    for (let r = q.r1; r <= q.r2; r++) {
      const cells: string[] = [];
      for (let c = q.c1; c <= q.c2; c++) cells.push(String(this.rows[r]?.[c] ?? ""));
      lines.push(cells.join("\t"));
    }
    return lines.join("\n");
  }

  private async copyRange(): Promise<void> {
    const text = this.rangeText(this.rect());
    try {
      await navigator.clipboard.writeText(text);
    } catch {
      new Notice("Could not access the clipboard.");
    }
  }

  private cutRange(): void {
    void this.copyRange();
    this.clearRange();
  }

  private async pasteAtAnchor(): Promise<void> {
    let text: string;
    try {
      text = await navigator.clipboard.readText();
    } catch {
      new Notice("Could not paste from the clipboard.");
      return;
    }
    this.recordHistory();
    pasteText<Cell>(this.rows, this.anchor.r, this.anchor.c, text, this.options.parse, "");
    this.end = { ...this.anchor };
    this.kind = "cells";
    this.afterChange();
  }

  // ---------- undo ----------

  private undo(): void {
    const restored = this.history.undo(this.snapshot());
    if (restored) this.restore(restored);
  }

  private redo(): void {
    const restored = this.history.redo(this.snapshot());
    if (restored) this.restore(restored);
  }

  private restore(state: GridState): void {
    this.rows = state.rows;
    this.cellRefs = state.cellRefs;
    this.rowRefs = state.rowRefs;
    this.colWidths = state.colWidths;
    this.rowHeights = state.rowHeights;
    this.wraps = state.wraps;
    this.formats = state.formats ?? this.rows.map((row) => row.map(() => null));
    this.syncRefs();
    const r = Math.min(this.anchor.r, this.rows.length - 1);
    const c = Math.min(this.anchor.c, this.width() - 1);
    this.anchor = { r, c };
    this.end = { r, c };
    this.kind = "cells";
    this.editKey = null;
    this.render();
    this.focusGrid();
    this.options.onChange();
  }

  private updateButtons(): void {
    if (this.undoButton) this.undoButton.disabled = !this.history.canUndo();
    if (this.redoButton) this.redoButton.disabled = !this.history.canRedo();
  }

  // ---------- menus and keys ----------

  /** The actions for the current selection, used by the toolbar and the right-click menu. */
  private actions(): CellActions {
    return {
      insertRowAbove: () => {
        const [r1, r2] = this.rowSpan();
        this.insertRows(r1, r2 - r1 + 1);
      },
      insertRowBelow: () => {
        const [r1, r2] = this.rowSpan();
        this.insertRows(r2 + 1, r2 - r1 + 1);
      },
      deleteRow: () => {
        const [r1, r2] = this.rowSpan();
        this.deleteRowRange(r1, r2);
      },
      insertColumnLeft: () => {
        const [c1, c2] = this.colSpan();
        this.insertColumns(c1, c2 - c1 + 1);
      },
      insertColumnRight: () => {
        const [c1, c2] = this.colSpan();
        this.insertColumns(c2 + 1, c2 - c1 + 1);
      },
      deleteColumn: () => {
        const [c1, c2] = this.colSpan();
        this.deleteColumnRange(c1, c2);
      },
      cut: () => this.cutRange(),
      copy: () => void this.copyRange(),
      paste: () => void this.pasteAtAnchor(),
      clear: () => this.clearRange(),
    };
  }

  private addTool(
    toolbar: HTMLElement,
    icon: string,
    label: string,
    title: string,
    action: () => void,
  ): HTMLButtonElement {
    const btn = toolbar.createEl("button", { cls: "ocsv-tool", attr: { title, "aria-label": title } });
    setIcon(btn, icon);
    if (label) btn.createSpan({ text: label });
    btn.addEventListener("click", action);
    return btn;
  }

  /** Keys that work anywhere in the grid, including while a cell is being edited. */
  private onKey(evt: KeyboardEvent): void {
    if (!(evt.ctrlKey || evt.metaKey)) return;
    const key = evt.key.toLowerCase();
    const q = this.rect();
    const multi = q.r1 !== q.r2 || q.c1 !== q.c2;

    if (key === "z" && !evt.shiftKey) {
      evt.preventDefault();
      evt.stopPropagation();
      this.undo();
    } else if (key === "y" || (key === "z" && evt.shiftKey)) {
      evt.preventDefault();
      evt.stopPropagation();
      this.redo();
    } else if (key === "f") {
      evt.preventDefault();
      evt.stopPropagation();
      this.searchInput?.focus();
    } else if (key === "a") {
      evt.preventDefault();
      evt.stopPropagation();
      this.anchor = { r: 0, c: 0 };
      this.end = { r: this.rows.length - 1, c: this.width() - 1 };
      this.kind = "cells";
      this.refreshSelection();
    } else if ((key === "c" || key === "x") && multi) {
      evt.preventDefault();
      evt.stopPropagation();
      if (key === "c") void this.copyRange();
      else this.cutRange();
    } else if (key === "v") {
      evt.preventDefault();
      evt.stopPropagation();
      void this.pasteAtAnchor();
    }
  }

  private onCellKey(evt: KeyboardEvent, r: number, c: number): void {
    if (evt.key === "Enter") {
      evt.preventDefault();
      this.moveTo(evt.shiftKey ? r - 1 : r + 1, c);
      return;
    }
    const dr = evt.key === "ArrowUp" ? -1 : evt.key === "ArrowDown" ? 1 : 0;
    if (dr === 0) return;
    evt.preventDefault();
    if (evt.shiftKey) {
      // Shift+arrow grows the selection from the active cell.
      const row = Math.min(Math.max(this.end.r + dr, 0), this.rows.length - 1);
      this.end = { r: row, c: this.end.c };
      this.kind = "cells";
      this.editKey = null;
      this.refreshSelection();
    } else {
      this.moveTo(r + dr, c);
    }
  }

  private endPointer(): void {
    if ((this.dragMode === "resize" || this.dragMode === "rowresize") && this.resizeMoved) this.options.onChange();
    if (this.dragMode === "fill") this.applyFill();
    this.dragMode = null;
    this.fillTarget = null;
    this.pointerDown = false;
  }
}
