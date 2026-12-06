import { App, FileView, Modal, normalizePath, Notice, setIcon, TFile } from "obsidian";
import { Cell, GridEditor } from "./grid-editor";
import {
  ElementRegistry,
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

/** Turns text typed into a cell back into a number when it is a plain number, so numbers stay numbers. */
export function parseCellInput(raw: string): Cell {
  if (/^-?\d+(\.\d+)?$/.test(raw) && String(Number(raw)) === raw) return Number(raw);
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
  return findSheetTables(doc).map((table) => {
    const name = table.getAttributeNS("urn:oasis:names:tc:opendocument:xmlns:table:1.0", "name") ?? "Sheet";
    const model = readSheet(name, table, registry);
    return {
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

  private readonly grid = new GridEditor({
    headerRow: false,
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
    this.grid.setRows(state.rows, state.cellRefs, state.rowRefs, state.colWidths, state.rowHeights, state.wraps);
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
  }

  private switchSheet(index: number): void {
    this.commitActiveSheet();
    this.showSheet(index);
  }

  private renderSheet(): void {
    this.grid.render();
    this.tabsBox?.empty();
    this.states.forEach((state, i) => {
      const tab = this.tabsBox?.createEl("button", { text: state.name, cls: i === this.activeSheet ? "is-active" : "" });
      tab?.addEventListener("click", () => this.switchSheet(i));
    });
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

  /** Builds the new file: every sheet is rewritten from the grid state, everything else is copied as it was. */
  private buildNewFile(): ArrayBuffer {
    if (!this.base) throw new Error("No file is open.");
    const files: OdfFiles = { ...this.base };
    const doc = parseXml(readXmlPart(this.base, "content.xml"));
    const registry = new ElementRegistry();
    const tables = findSheetTables(doc);
    tables.forEach((table, i) => {
      const state = this.states[i];
      const fresh = readSheet(state.name, table, registry);
      writeSheet(
        doc,
        { ...fresh, rows: state.rows, cellRefs: state.cellRefs, rowRefs: state.rowRefs, colWidths: state.colWidths, rowHeights: state.rowHeights, wraps: state.wraps },
        registry,
      );
    });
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
