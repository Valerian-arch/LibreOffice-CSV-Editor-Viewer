import { App, FileView, Menu, Modal, normalizePath, Notice, setIcon, TFile } from "obsidian";
import { Cell, GridEditor } from "./grid-editor";
import {
  CellFormat,
  ElementRegistry,
  NS,
  findSheetTables,
  OdfFiles,
  packOdf,
  parseXml,
  readSheet,
  readXmlPart,
  serializeXml,
  unpackOdf,
  writeSheet,
  writeXmlPart,
} from "./odf";
import { settings } from "./settings";

export const VIEW_TYPE_ODS = "office-csv-editor-viewer-ods";

/** One sheet's grid state. The references point into the registry built from the file's content.xml. */
interface SheetState {
  name: string;
  rows: Cell[][];
  cellRefs: (number | null)[][];
  rowRefs: (number | null)[];
  hasFormulas: boolean;
  colWidths: (number | null)[];
  rowHeights: (number | null)[];
  wraps: boolean[][];
  formats: (CellFormat | null)[][];
  /** Position of this sheet's table in the original file, or null for a sheet added in the editor. */
  sourceIndex: number | null;
}

interface Draft {
  base: OdfFiles;
  originalBytes: ArrayBuffer;
  states: SheetState[];
  activeSheet: number;
}

/** Unsaved edits from spreadsheets that were closed. Kept in memory until saved or discarded. */
const drafts = new Map<string, Draft>();

/** Paths with unsaved changes, open or closed. The plugin warns when Obsidian quits while this is not empty. */
export const unsavedPaths = new Set<string>();

/**
 * Turns text typed into a cell back into a number when it is a plain number, so numbers stay numbers.
 * "50%" becomes 0.5 and "$1,234.50" becomes 1234.5. In a percent cell, a plain 50 also means 50%.
 */
export function parseCellInput(raw: string, format?: CellFormat | null): Cell {
  const text = raw.trim();
  if (/^-?\d+(\.\d+)?$/.test(text) && String(Number(text)) === text) {
    const n = Number(text);
    return format?.num === "percent" ? n / 100 : n;
  }
  const pct = /^(-?\d+(?:\.\d+)?)\s*%$/.exec(text);
  if (pct) return Number(pct[1]) / 100;
  const money = /^(-)?\$\s*(\d{1,3}(?:,\d{3})*|\d+)(\.\d+)?$/.exec(text);
  if (money) return Number(`${money[1] ?? ""}${money[2].replace(/,/g, "")}${money[3] ?? ""}`);
  return raw;
}

/** A backup name in the same folder, e.g. "budget.backup-1765000000000.ods". */
export function backupPathFor(file: TFile): string {
  const folder = file.parent && file.parent.path !== "/" ? `${file.parent.path}/` : "";
  return normalizePath(`${folder}${file.basename}.backup-${Date.now()}.${file.extension}`);
}

/** Reads every sheet's grid state from a file's content. Used on open and after each save. */
function readStates(files: OdfFiles): SheetState[] {
  const doc = parseXml(readXmlPart(files, "content.xml"));
  const registry = new ElementRegistry();
  return findSheetTables(doc).map((table, index) => {
    const name = table.getAttributeNS(NS.table, "name") ?? "Sheet";
    const model = readSheet(name, table, registry);
    return {
      formats: model.formats,
      sourceIndex: index,
      name,
      rows: model.rows,
      cellRefs: model.cellRefs,
      rowRefs: model.rowRefs,
      hasFormulas: model.hasFormulas,
      colWidths: model.colWidths,
      rowHeights: model.rowHeights,
      wraps: model.wraps,
    };
  });
}

export class ConfirmModal extends Modal {
  constructor(
    app: App,
    private readonly message: string,
    private readonly confirmLabel: string,
    private readonly onConfirm: () => void,
  ) {
    super(app);
  }

  onOpen(): void {
    this.contentEl.createEl("p", { text: this.message });
    const buttons = this.contentEl.createDiv({ cls: "modal-button-container" });
    buttons.createEl("button", { text: "Cancel" }).addEventListener("click", () => this.close());
    buttons.createEl("button", { text: this.confirmLabel, cls: "mod-warning" }).addEventListener("click", () => {
      this.close();
      this.onConfirm();
    });
  }

  onClose(): void {
    this.contentEl.empty();
  }
}

/** Asks for a line of text, such as a sheet name or a link address. */
export class PromptModal extends Modal {
  constructor(
    app: App,
    private readonly title: string,
    private readonly initial: string,
    private readonly onSubmit: (value: string) => void,
  ) {
    super(app);
  }

  onOpen(): void {
    this.titleEl.setText(this.title);
    const input = this.contentEl.createEl("input", { type: "text", cls: "ocsv-prompt-input" });
    input.value = this.initial;
    const submit = () => {
      this.close();
      this.onSubmit(input.value);
    };
    input.addEventListener("keydown", (evt: KeyboardEvent) => {
      if (evt.key === "Enter") {
        evt.preventDefault();
        submit();
      }
    });
    const buttons = this.contentEl.createDiv({ cls: "modal-button-container" });
    buttons.createEl("button", { text: "Cancel" }).addEventListener("click", () => this.close());
    buttons.createEl("button", { text: "OK", cls: "mod-cta" }).addEventListener("click", submit);
    window.setTimeout(() => {
      input.focus();
      input.select();
    }, 0);
  }

  onClose(): void {
    this.contentEl.empty();
  }
}

/** True when any formula in the file refers to the sheet by name. */
function sheetUsedInFormulas(contentXml: string, name: string): boolean {
  const escaped = name.replace(/&/g, "&amp;").replace(/'/g, "&apos;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
  const re = /table:formula="([^"]*)"/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(contentXml)) !== null) {
    const f = m[1];
    if (f.includes(`$${escaped}.`) || f.includes(`[${escaped}.`) || f.includes(`&apos;${escaped}&apos;.`) || f.includes(`'${name}'.`)) {
      return true;
    }
  }
  return false;
}

/** Checks a new sheet name. Returns a message, or null when the name is fine. */
function sheetNameProblem(name: string, others: string[]): string | null {
  if (name.trim() === "") return "A sheet name can't be empty.";
  if (/[\[\]*?:\/\\]/.test(name)) return "A sheet name can't contain [ ] * ? : / or \\.";
  if (name.startsWith("'") || name.endsWith("'")) return "A sheet name can't start or end with an apostrophe.";
  if (others.some((o) => o.toLowerCase() === name.toLowerCase())) return "Another sheet already has that name.";
  return null;
}

/**
 * Viewer and editor for .ods (LibreOffice Calc) files.
 * Only the cells you change are rewritten on save; formulas and formatting in the rest of the file are kept.
 * Edits stay in the editor until Save. Save keeps a backup until the new file is written and checked,
 * then moves the backup to the trash, so no duplicate is left in the folder.
 * Closing with unsaved edits keeps them in memory; reopening the file restores them.
 */
export class OdsView extends FileView {
  private base: OdfFiles | null = null;
  private originalBytes: ArrayBuffer | null = null;
  private states: SheetState[] = [];
  private activeSheet = 0;
  private dirty = false;
  private saving = false;
  private saveButton: HTMLButtonElement | null = null;
  private discardButton: HTMLButtonElement | null = null;
  private gridBox: HTMLElement | null = null;
  private tabsBox: HTMLElement | null = null;
  private loadedFile: TFile | null = null;
  private dirtySince = 0;

  private readonly grid = new GridEditor({
    headerRow: () => false,
    formatting: true,
    parse: parseCellInput,
    onChange: () => this.markDirty(),
    extraTools: (toolbar) => this.buildFileTools(toolbar),
    allowStructure: () => !this.states[this.activeSheet]?.hasFormulas,
  });

  getViewType(): string {
    return VIEW_TYPE_ODS;
  }

  getDisplayText(): string {
    return this.file?.name ?? "Spreadsheet";
  }

  async onOpen(): Promise<void> {
    this.contentEl.addClass("ocsv-root");
    this.gridBox = this.contentEl.createDiv();
    this.grid.mount(this.gridBox);
    this.tabsBox = this.contentEl.createDiv({ cls: "ocsv-sheet-tabs" });
    this.contentEl.createDiv({
      cls: "ocsv-save-note",
      text: "Saving rewrites only the cells you changed. Formulas and formatting elsewhere are kept. Undo history is cleared after each save.",
    });

    this.registerDomEvent(this.contentEl, "keydown", (evt: KeyboardEvent) => {
      if ((evt.ctrlKey || evt.metaKey) && evt.key.toLowerCase() === "s") {
        evt.preventDefault();
        void this.save();
      }
    });
    this.registerInterval(window.setInterval(() => this.autoSave(), 15000));
  }

  /** Saves when auto-save is on and the oldest unsaved change is old enough. */
  private autoSave(): void {
    const minutes = settings.autoSaveMinutes;
    if (minutes <= 0 || !this.dirty || this.saving || this.dirtySince === 0) return;
    if (Date.now() - this.dirtySince >= minutes * 60000) void this.save();
  }

  async onClose(): Promise<void> {
    this.keepDraft();
    this.loadedFile = null;
    this.grid.destroy();
  }

  async onLoadFile(file: TFile): Promise<void> {
    this.loadedFile = file;
    const draft = drafts.get(file.path);
    try {
      if (draft) {
        this.base = draft.base;
        this.originalBytes = draft.originalBytes;
        this.states = draft.states;
        this.dirty = true;
        new Notice(`Restored unsaved changes to ${file.name}.`);
        this.showSheet(draft.activeSheet);
      } else {
        const bytes = await this.app.vault.readBinary(file);
        this.loadBytes(bytes);
        this.dirty = false;
        this.showSheet(0);
      }
    } catch (err) {
      this.base = null;
      this.originalBytes = null;
      this.showMessage(`Could not open ${file.name}: ${String(err)}`);
      return;
    }
    this.updateFileButtons();
  }

  async onUnloadFile(_file: TFile): Promise<void> {
    this.keepDraft();
    this.base = null;
    this.originalBytes = null;
    this.states = [];
    this.dirty = false;
    this.showMessage("");
    this.tabsBox?.empty();
  }

  /** Keeps unsaved edits in memory so they come back when the file is reopened. */
  private keepDraft(): void {
    const file = this.loadedFile;
    if (!file || !this.dirty || !this.base || !this.originalBytes) return;
    this.commitActiveSheet();
    drafts.set(file.path, {
      base: this.base,
      originalBytes: this.originalBytes,
      states: this.states,
      activeSheet: this.activeSheet,
    });
    this.dirty = false;
    new Notice(`${file.name} has unsaved changes. They will be restored when you reopen it.`);
  }

  /** Opens a file's bytes as the base for editing. */
  private loadBytes(bytes: ArrayBuffer): void {
    this.originalBytes = bytes;
    this.base = unpackOdf(bytes);
    this.states = readStates(this.base);
    if (this.states.length === 0) throw new Error("This spreadsheet has no sheets.");
  }

  private showSheet(index: number): void {
    this.activeSheet = Math.min(Math.max(index, 0), this.states.length - 1);
    const state = this.states[this.activeSheet];
    this.grid.setRows(state.rows, state.cellRefs, state.rowRefs, state.colWidths, state.rowHeights, state.wraps, state.formats);
    this.renderSheet();
  }

  private showMessage(text: string): void {
    this.gridBox?.empty();
    if (text) this.gridBox?.createEl("p", { text });
  }

  /** Copies the grid's state back into the sheet list before switching or saving. */
  private commitActiveSheet(): void {
    const state = this.states[this.activeSheet];
    if (!state) return;
    state.rows = this.grid.rows;
    state.cellRefs = this.grid.cellRefs;
    state.rowRefs = this.grid.rowRefs;
    state.colWidths = this.grid.colWidths;
    state.rowHeights = this.grid.rowHeights;
    state.wraps = this.grid.wraps;
    state.formats = this.grid.formats;
  }

  private switchSheet(index: number): void {
    this.commitActiveSheet();
    this.showSheet(index);
  }

  private renderSheet(): void {
    this.grid.render();
    this.tabsBox?.empty();
    const box = this.tabsBox;
    if (!box) return;
    this.states.forEach((state, i) => {
      const tab = box.createEl("button", {
        text: state.name,
        cls: i === this.activeSheet ? "is-active" : "",
        attr: { title: "Right-click to rename or delete" },
      });
      tab.addEventListener("click", () => this.switchSheet(i));
      tab.addEventListener("contextmenu", (evt: MouseEvent) => {
        evt.preventDefault();
        const menu = new Menu();
        menu.addItem((item) => item.setTitle("Rename sheet").setIcon("pencil").onClick(() => this.renameSheet(i)));
        menu.addItem((item) =>
          item
            .setTitle("Delete sheet")
            .setIcon("trash-2")
            .setDisabled(this.states.length < 2)
            .onClick(() => this.confirmDeleteSheet(i)),
        );
        menu.showAtMouseEvent(evt);
      });
    });
    const add = box.createEl("button", { cls: "ocsv-tool", attr: { title: "Add a sheet", "aria-label": "Add a sheet" } });
    setIcon(add, "plus");
    add.addEventListener("click", () => this.addSheet());
  }

  /** Blocks renaming or deleting a sheet that formulas refer to, since they would break. */
  private sheetLocked(index: number): boolean {
    const state = this.states[index];
    if (!state || state.sourceIndex === null || !this.base) return false;
    if (sheetUsedInFormulas(readXmlPart(this.base, "content.xml"), state.name)) {
      new Notice(`Formulas refer to "${state.name}", so it can't be renamed or deleted here. Use LibreOffice for this sheet.`);
      return true;
    }
    return false;
  }

  private addSheet(): void {
    this.commitActiveSheet();
    const names = this.states.map((s) => s.name);
    let n = this.states.length + 1;
    while (names.some((name) => name.toLowerCase() === `sheet${n}`)) n++;
    this.states.push({
      name: `Sheet${n}`,
      rows: [[""]],
      cellRefs: [[null]],
      rowRefs: [null],
      hasFormulas: false,
      colWidths: [],
      rowHeights: [],
      wraps: [[false]],
      formats: [[null]],
      sourceIndex: null,
    });
    this.markDirty();
    this.showSheet(this.states.length - 1);
  }

  private renameSheet(index: number): void {
    if (this.sheetLocked(index)) return;
    const state = this.states[index];
    new PromptModal(this.app, "Rename sheet", state.name, (value) => {
      const name = value.trim();
      if (name === state.name) return;
      const problem = sheetNameProblem(name, this.states.filter((_s, i) => i !== index).map((s) => s.name));
      if (problem) {
        new Notice(problem);
        return;
      }
      state.name = name;
      this.markDirty();
      this.renderSheet();
    }).open();
  }

  private confirmDeleteSheet(index: number): void {
    if (this.states.length < 2 || this.sheetLocked(index)) return;
    const state = this.states[index];
    new ConfirmModal(this.app, `Delete the sheet "${state.name}"? It is removed from the file when you save.`, "Delete", () => {
      this.commitActiveSheet();
      this.states.splice(index, 1);
      this.markDirty();
      this.showSheet(Math.min(this.activeSheet >= index ? this.activeSheet - 1 : this.activeSheet, this.states.length - 1));
    }).open();
  }

  /** Save and Discard at the start of the grid toolbar. Rebuilt with the grid. */
  private buildFileTools(toolbar: HTMLElement): void {
    this.saveButton = toolbar.createEl("button", {
      cls: "mod-cta ocsv-tool",
      attr: { title: "Save changes (Ctrl+S)", "aria-label": "Save changes" },
    });
    setIcon(this.saveButton, "save");
    this.saveButton.createSpan({ text: "Save" });
    this.saveButton.addEventListener("click", () => void this.save());

    this.discardButton = toolbar.createEl("button", {
      cls: "ocsv-tool",
      attr: { title: "Discard unsaved changes", "aria-label": "Discard unsaved changes" },
    });
    setIcon(this.discardButton, "rotate-ccw");
    this.discardButton.createSpan({ text: "Discard" });
    this.discardButton.addEventListener("click", () => this.confirmDiscard());

    this.updateFileButtons();
  }

  private updateFileButtons(): void {
    if (this.saveButton) this.saveButton.disabled = !this.dirty || this.saving;
    if (this.discardButton) this.discardButton.disabled = !this.dirty;
  }

  private markDirty(): void {
    if (!this.dirty) this.dirtySince = Date.now();
    this.dirty = true;
    if (this.file) unsavedPaths.add(this.file.path);
    this.updateFileButtons();
  }

  private confirmDiscard(): void {
    new ConfirmModal(
      this.app,
      "Discard the unsaved changes and reload the file from disk?",
      "Discard",
      () => void this.discard(),
    ).open();
  }

  private async discard(): Promise<void> {
    const file = this.file;
    if (!file) return;
    drafts.delete(file.path);
    unsavedPaths.delete(file.path);
    await this.onLoadFile(file);
  }

  /**
   * Builds the new file. Every sheet is rewritten from its grid state, in the order of the tabs.
   * Renamed sheets get their new name, added sheets get a new table, and deleted sheets are left out.
   * Everything else in the file is copied as it was.
   */
  private buildNewFile(): ArrayBuffer {
    if (!this.base) throw new Error("No file is open.");
    const files: OdfFiles = { ...this.base };
    const doc = parseXml(readXmlPart(this.base, "content.xml"));
    const registry = new ElementRegistry();
    const tables = findSheetTables(doc);
    // Read every original sheet in file order first, so the registry ids match the ones the grid holds.
    const models = tables.map((table) => readSheet(table.getAttributeNS(NS.table, "name") ?? "Sheet", table, registry));
    const parent = tables[0]?.parentNode ?? null;
    const after = tables.length > 0 ? tables[tables.length - 1].nextSibling : null;
    const ordered: Element[] = [];

    for (const state of this.states) {
      let model;
      if (state.sourceIndex !== null && models[state.sourceIndex]) {
        model = models[state.sourceIndex];
      } else {
        const table = doc.createElementNS(NS.table, "table:table");
        const look = tables[0]?.getAttributeNS(NS.table, "style-name");
        if (look) table.setAttributeNS(NS.table, "table:style-name", look);
        table.appendChild(doc.createElementNS(NS.table, "table:table-column"));
        const row = doc.createElementNS(NS.table, "table:table-row");
        row.appendChild(doc.createElementNS(NS.table, "table:table-cell"));
        table.appendChild(row);
        model = readSheet(state.name, table, registry);
      }
      writeSheet(
        doc,
        {
          ...model,
          rows: state.rows,
          cellRefs: state.cellRefs,
          rowRefs: state.rowRefs,
          colWidths: state.colWidths,
          rowHeights: state.rowHeights,
          wraps: state.wraps,
          formats: state.formats,
        },
        registry,
      );
      model.table.setAttributeNS(NS.table, "table:name", state.name);
      ordered.push(model.table);
    }

    if (parent) {
      for (const table of tables) parent.removeChild(table);
      for (const table of ordered) parent.insertBefore(table, after);
    }
    writeXmlPart(files, "content.xml", serializeXml(doc));
    return packOdf(files);
  }

  /**
   * Writes the edited spreadsheet over the file.
   * 1. Build the new file in memory and check that its sheets read back the same way.
   * 2. Copy the original to a backup in the same folder.
   * 3. Write the new file and read it back to check it.
   * 4. On success, move the backup to the trash. On failure, restore the original and trash the backup.
   */
  async save(): Promise<void> {
    const file = this.file;
    if (!file || !this.base || !this.originalBytes || !this.dirty || this.saving) return;

    this.saving = true;
    this.updateFileButtons();
    try {
      this.commitActiveSheet();
      const expectedNames = this.states.map((state) => state.name);
      let newBytes: ArrayBuffer;
      try {
        newBytes = this.buildNewFile();
        const check = readStates(unpackOdf(newBytes)).map((state) => state.name);
        if (check.join("\u0000") !== expectedNames.join("\u0000")) {
          throw new Error("the sheets in the new file do not match");
        }
      } catch (err) {
        new Notice(`Could not save. Your file was not changed. ${String(err)}`);
        return;
      }

      const original = this.originalBytes;
      const backup = await this.app.vault.createBinary(backupPathFor(file), original);
      try {
        await this.app.vault.modifyBinary(file, newBytes);
        readStates(unpackOdf(await this.app.vault.readBinary(file)));
      } catch (err) {
        try {
          await this.app.vault.modifyBinary(file, original);
          await this.app.fileManager.trashFile(backup);
          new Notice(`Save failed. The original file was restored. ${String(err)}`);
        } catch {
          new Notice(`Save failed and the original could not be restored. Your backup is at ${backup.path}`);
        }
        return;
      }

      drafts.delete(file.path);
      unsavedPaths.delete(file.path);
      this.dirty = false;
      this.dirtySince = 0;
      // Reload from the saved file so the grid's references match the new content.
      this.loadBytes(newBytes);
      this.showSheet(this.activeSheet);
      try {
        await this.app.fileManager.trashFile(backup);
        new Notice("Saved.");
      } catch {
        new Notice(`Saved, but the backup could not be moved to the trash: ${backup.path}`);
      }
    } catch (err) {
      new Notice(`Could not save: ${String(err)}`);
    } finally {
      this.saving = false;
      this.updateFileButtons();
    }
  }
}
