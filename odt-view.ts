import { FileView, Notice, setIcon, TFile } from "obsidian";
import { OdfFiles, packOdf, serializeXml, unpackOdf, writeXmlPart } from "./odf";
import {
  imageType,
  NO_COLOR_SENTINEL,
  NO_HIGHLIGHT_SENTINEL,
  OdtModel,
  readOdt,
  rebuildOdt,
  renderOdt,
} from "./odt";
import { backupPathFor, ConfirmModal, unsavedPaths } from "./ods";

export const VIEW_TYPE_ODT = "office-csv-editor-viewer-odt";

const TEXT_COLORS = ["#e03131", "#f08c00", "#2f9e44", "#1971c2", "#9c36b5", "#868e96", "#000000"];
const HIGHLIGHT_COLORS = ["#fff3a3", "#ffd8a8", "#c3fae8", "#d0ebff", "#ffd6e7", "#e5dbff", "#e9ecef"];

interface OdtDraft {
  base: OdfFiles;
  originalBytes: ArrayBuffer;
  model: OdtModel;
  nodes: DocumentFragment;
  snapshots: Map<number, string>;
}

/** Unsaved edits from documents that were closed. Kept in memory until saved or discarded. */
const drafts = new Map<string, OdtDraft>();

/** The HTML of an element as it was rendered, without the image sources (they change on every load). */
function signature(el: Element): string {
  const copy = el.cloneNode(true) as Element;
  copy.querySelectorAll("img[data-pic]").forEach((img) => img.removeAttribute("src"));
  return copy.outerHTML;
}

/**
 * Viewer and editor for .odt (LibreOffice Writer) files.
 * Paragraphs you don't change are saved exactly as they were. Tables, images, fields and notes are shown
 * read-only and kept. Save works like the spreadsheet view: manual, with a temporary backup.
 */
export class OdtView extends FileView {
  private base: OdfFiles | null = null;
  private originalBytes: ArrayBuffer | null = null;
  private model: OdtModel | null = null;
  private snapshots = new Map<number, string>();
  private dirty = false;
  private saving = false;
  private loadedFile: TFile | null = null;

  private editor!: HTMLElement;
  private saveButton: HTMLButtonElement | null = null;
  private discardButton: HTMLButtonElement | null = null;
  private blockSelect: HTMLSelectElement | null = null;
  private palette: HTMLElement | null = null;
  private savedRange: Range | null = null;
  private pictureUrls = new Map<string, string>();

  getViewType(): string {
    return VIEW_TYPE_ODT;
  }

  getDisplayText(): string {
    return this.file?.name ?? "Document";
  }

  getIcon(): string {
    return "file-text";
  }

  async onOpen(): Promise<void> {
    this.contentEl.addClass("ocsv-root", "ocsv-odt-root");
    this.buildToolbar(this.contentEl.createDiv({ cls: "ocsv-toolbar" }));
    const scroller = this.contentEl.createDiv({ cls: "ocsv-odt-scroller" });
    this.editor = scroller.createDiv({ cls: "ocsv-odt-editor", attr: { contenteditable: "true", spellcheck: "true" } });
    this.contentEl.createDiv({
      cls: "ocsv-save-note",
      text: "Paragraphs you don't change are saved exactly as they were. Grey boxes (tables, images, fields) are kept but can't be edited here.",
    });

    this.registerDomEvent(this.editor, "input", () => this.markDirty());
    this.registerDomEvent(this.editor, "paste", (evt: ClipboardEvent) => this.onPaste(evt));
    this.registerDomEvent(this.editor, "click", (evt: MouseEvent) => {
      if ((evt.target as HTMLElement).closest("a")) evt.preventDefault();
    });
    this.registerDomEvent(this.editor, "focus", () => {
      const doc = this.editor.ownerDocument;
      doc.execCommand("defaultParagraphSeparator", false, "p");
    });
    this.registerDomEvent(this.editor.ownerDocument, "selectionchange", () => this.rememberSelection());
    this.registerDomEvent(this.contentEl, "keydown", (evt: KeyboardEvent) => {
      if ((evt.ctrlKey || evt.metaKey) && evt.key.toLowerCase() === "s") {
        evt.preventDefault();
        void this.save();
      }
    });
    this.registerDomEvent(this.editor.ownerDocument, "mousedown", (evt: MouseEvent) => {
      if (this.palette && !this.palette.contains(evt.target as Node)) this.closePalette();
    });
  }

  async onClose(): Promise<void> {
    this.keepDraft();
    this.closePalette();
    this.revokePictures();
    this.loadedFile = null;
  }

  async onLoadFile(file: TFile): Promise<void> {
    this.loadedFile = file;
    const draft = drafts.get(file.path);
    try {
      if (draft) {
        drafts.delete(file.path);
        this.base = draft.base;
        this.originalBytes = draft.originalBytes;
        this.model = draft.model;
        this.snapshots = draft.snapshots;
        this.editor.empty();
        this.editor.appendChild(draft.nodes);
        this.fillPictures();
        this.dirty = true;
        new Notice(`Restored unsaved changes to ${file.name}.`);
      } else {
        this.loadBytes(await this.app.vault.readBinary(file));
        this.dirty = false;
      }
    } catch (err) {
      this.base = null;
      this.originalBytes = null;
      this.model = null;
      this.editor.empty();
      this.editor.setAttr("contenteditable", "false");
      this.editor.createEl("p", { text: `Could not open ${file.name}: ${String(err)}` });
      return;
    }
    this.editor.setAttr("contenteditable", "true");
    this.updateFileButtons();
  }

  async onUnloadFile(_file: TFile): Promise<void> {
    this.keepDraft();
    this.base = null;
    this.originalBytes = null;
    this.model = null;
    this.snapshots = new Map();
    this.dirty = false;
    this.editor.empty();
    this.revokePictures();
  }

  /** Keeps unsaved edits in memory so they come back when the file is reopened. */
  private keepDraft(): void {
    const file = this.loadedFile;
    if (!file || !this.dirty || !this.base || !this.originalBytes || !this.model) return;
    const nodes = this.editor.ownerDocument.createDocumentFragment();
    while (this.editor.firstChild) nodes.appendChild(this.editor.firstChild);
    drafts.set(file.path, {
      base: this.base,
      originalBytes: this.originalBytes,
      model: this.model,
      nodes,
      snapshots: this.snapshots,
    });
    this.dirty = false;
    new Notice(`${file.name} has unsaved changes. They will be restored when you reopen it.`);
  }

  /** Opens a file's bytes and shows the document. */
  private loadBytes(bytes: ArrayBuffer): void {
    const base = unpackOdf(bytes);
    const model = readOdt(base);
    const fragment = renderOdt(model, this.editor.ownerDocument);
    this.originalBytes = bytes;
    this.base = base;
    this.model = model;
    this.revokePictures();
    this.editor.empty();
    this.editor.appendChild(fragment);
    this.fillPictures();
    this.snapshots = new Map();
    this.editor.querySelectorAll("[data-ref]").forEach((el) => {
      const id = parseInt(el.getAttribute("data-ref") ?? "", 10);
      if (!isNaN(id)) this.snapshots.set(id, signature(el));
    });
  }

  /** Points image previews at the pictures inside the file. */
  private fillPictures(): void {
    const base = this.base;
    if (!base) return;
    this.editor.querySelectorAll("img[data-pic]").forEach((img) => {
      const path = img.getAttribute("data-pic") ?? "";
      let url = this.pictureUrls.get(path);
      if (!url && base[path]) {
        const type = imageType(path) ?? "application/octet-stream";
        url = URL.createObjectURL(new Blob([base[path].slice()], { type }));
        this.pictureUrls.set(path, url);
      }
      if (url) img.setAttribute("src", url);
    });
  }

  private revokePictures(): void {
    this.pictureUrls.forEach((url) => URL.revokeObjectURL(url));
    this.pictureUrls.clear();
  }

  // --- toolbar ---

  private buildToolbar(toolbar: HTMLElement): void {
    this.saveButton = this.addTool(toolbar, "save", "Save", "Save changes (Ctrl+S)", () => void this.save(), "mod-cta");
    this.discardButton = this.addTool(toolbar, "rotate-ccw", "Discard", "Discard unsaved changes", () => this.confirmDiscard());
    this.addSeparator(toolbar);
    this.addTool(toolbar, "undo-2", "", "Undo (Ctrl+Z)", () => this.exec("undo"));
    this.addTool(toolbar, "redo-2", "", "Redo (Ctrl+Y)", () => this.exec("redo"));
    this.addSeparator(toolbar);

    this.blockSelect = toolbar.createEl("select", { cls: "ocsv-select", attr: { title: "Paragraph style" } });
    for (const [value, label] of [
      ["p", "Paragraph"],
      ["h1", "Heading 1"],
      ["h2", "Heading 2"],
      ["h3", "Heading 3"],
    ]) {
      this.blockSelect.createEl("option", { value, text: label });
    }
    this.blockSelect.addEventListener("change", () => {
      this.exec("formatBlock", `<${this.blockSelect?.value ?? "p"}>`);
    });

    this.addSeparator(toolbar);
    this.addTool(toolbar, "bold", "", "Bold (Ctrl+B)", () => this.exec("bold"));
    this.addTool(toolbar, "italic", "", "Italic (Ctrl+I)", () => this.exec("italic"));
    this.addTool(toolbar, "underline", "", "Underline (Ctrl+U)", () => this.exec("underline"));
    this.addTool(toolbar, "strikethrough", "", "Strikethrough", () => this.exec("strikeThrough"));
    const colorButton = this.addTool(toolbar, "baseline", "", "Text color", () =>
      this.openPalette(colorButton, TEXT_COLORS, "Text color", (c) => this.applyColor(c)),
    );
    const highlightButton = this.addTool(toolbar, "highlighter", "", "Highlight", () =>
      this.openPalette(highlightButton, HIGHLIGHT_COLORS, "Highlight", (c) => this.applyHighlight(c)),
    );
    this.addSeparator(toolbar);
    this.addTool(toolbar, "list", "", "Bullet list", () => this.exec("insertUnorderedList"));
    this.addTool(toolbar, "list-ordered", "", "Numbered list", () => this.exec("insertOrderedList"));
    this.addSeparator(toolbar);
    this.addTool(toolbar, "align-left", "", "Align left", () => this.exec("justifyLeft"));
    this.addTool(toolbar, "align-center", "", "Center", () => this.exec("justifyCenter"));
    this.addTool(toolbar, "align-right", "", "Align right", () => this.exec("justifyRight"));
    this.addTool(toolbar, "align-justify", "", "Justify", () => this.exec("justifyFull"));
    this.updateFileButtons();
  }

  private addTool(
    toolbar: HTMLElement,
    icon: string,
    label: string,
    title: string,
    onClick: () => void,
    extraCls = "",
  ): HTMLButtonElement {
    const btn = toolbar.createEl("button", { cls: `ocsv-tool ${extraCls}`.trim(), attr: { title, "aria-label": title } });
    setIcon(btn, icon);
    if (label) btn.createSpan({ text: label });
    // Keep the text selection in the editor when a button is pressed.
    btn.addEventListener("mousedown", (evt) => evt.preventDefault());
    btn.addEventListener("click", onClick);
    return btn;
  }

  private addSeparator(toolbar: HTMLElement): void {
    toolbar.createSpan({ cls: "ocsv-tool-sep" });
  }

  private rememberSelection(): void {
    const sel = this.editor.ownerDocument.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);
    if (!this.editor.contains(range.commonAncestorContainer)) return;
    this.savedRange = range.cloneRange();
    this.updateBlockSelect(range.startContainer);
  }

  private restoreSelection(): void {
    const sel = this.editor.ownerDocument.getSelection();
    if (!sel) return;
    const inEditor = sel.rangeCount > 0 && this.editor.contains(sel.getRangeAt(0).commonAncestorContainer);
    this.editor.focus();
    if (!inEditor && this.savedRange) {
      sel.removeAllRanges();
      sel.addRange(this.savedRange);
    }
  }

  private updateBlockSelect(node: Node): void {
    if (!this.blockSelect) return;
    let el: Node | null = node;
    while (el && el !== this.editor) {
      if (el.nodeType === 1) {
        const tag = (el as Element).tagName.toLowerCase();
        if (/^h[1-6]$/.test(tag)) {
          this.blockSelect.value = ["h1", "h2", "h3"].includes(tag) ? tag : "h3";
          return;
        }
        if (tag === "p" || tag === "li" || tag === "div") break;
      }
      el = el.parentNode;
    }
    this.blockSelect.value = "p";
  }

  /** Runs an editing command on the current selection. */
  private exec(command: string, value?: string): void {
    if (!this.model) return;
    this.restoreSelection();
    const doc = this.editor.ownerDocument;
    doc.execCommand("styleWithCSS", false, "true");
    doc.execCommand(command, false, value);
  }

  private applyColor(color: string | null): void {
    this.exec("foreColor", color ?? NO_COLOR_SENTINEL);
    if (color === null) this.markSentinels();
  }

  private applyHighlight(color: string | null): void {
    this.exec("hiliteColor", color ?? NO_HIGHLIGHT_SENTINEL);
    if (color === null) this.markSentinels();
  }

  /** Swaps the "no color" placeholder colors for markers that show the normal text color. */
  private markSentinels(): void {
    this.editor.querySelectorAll<HTMLElement>("[style]").forEach((el) => {
      if (el.style.color === "rgb(1, 2, 3)") {
        el.style.removeProperty("color");
        el.setAttribute("data-ocsv-nocolor", "");
      }
      if (el.style.backgroundColor === "rgb(3, 2, 1)") {
        el.style.removeProperty("background-color");
        el.setAttribute("data-ocsv-nobg", "");
      }
      if (el.getAttribute("style") === "") el.removeAttribute("style");
    });
    this.markDirty();
  }

  private openPalette(anchor: HTMLElement, colors: string[], title: string, apply: (c: string | null) => void): void {
    const wasOpen = this.palette?.getAttribute("data-title") === title;
    this.closePalette();
    if (wasOpen) return;
    const palette = this.contentEl.createDiv({ cls: "ocsv-odt-palette", attr: { "data-title": title } });
    const rootRect = this.contentEl.getBoundingClientRect();
    const rect = anchor.getBoundingClientRect();
    palette.style.left = `${rect.left - rootRect.left}px`;
    palette.style.top = `${rect.bottom - rootRect.top + 4}px`;
    palette.createDiv({ cls: "ocsv-odt-palette-title", text: title });
    const swatches = palette.createDiv({ cls: "ocsv-odt-swatches" });
    for (const color of colors) {
      const swatch = swatches.createEl("button", { cls: "ocsv-odt-swatch", attr: { title: color, "aria-label": color } });
      swatch.style.backgroundColor = color;
      swatch.addEventListener("mousedown", (evt) => evt.preventDefault());
      swatch.addEventListener("click", () => {
        this.closePalette();
        apply(color);
      });
    }
    const row = palette.createDiv({ cls: "ocsv-odt-palette-row" });
    const custom = row.createEl("input", { attr: { type: "color", title: "Custom color" } });
    custom.value = colors[0];
    row.createSpan({ text: "Custom" });
    custom.addEventListener("change", () => {
      this.closePalette();
      apply(custom.value);
    });
    const none = palette.createEl("button", { cls: "ocsv-tool", text: title === "Highlight" ? "No highlight" : "Default color" });
    none.addEventListener("mousedown", (evt) => evt.preventDefault());
    none.addEventListener("click", () => {
      this.closePalette();
      apply(null);
    });
    this.palette = palette;
  }

  private closePalette(): void {
    this.palette?.remove();
    this.palette = null;
  }

  /** Pastes plain text only, so formatting from web pages can't end up in the file. */
  private onPaste(evt: ClipboardEvent): void {
    evt.preventDefault();
    const text = evt.clipboardData?.getData("text/plain") ?? "";
    if (text) this.editor.ownerDocument.execCommand("insertText", false, text);
  }

  // --- saving ---

  private updateFileButtons(): void {
    if (this.saveButton) this.saveButton.disabled = !this.dirty || this.saving;
    if (this.discardButton) this.discardButton.disabled = !this.dirty;
  }

  private markDirty(): void {
    if (!this.model) return;
    this.dirty = true;
    if (this.file) unsavedPaths.add(this.file.path);
    this.updateFileButtons();
  }

  private confirmDiscard(): void {
    new ConfirmModal(this.app, "Discard the unsaved changes and reload the file from disk?", "Discard", () => void this.discard()).open();
  }

  private async discard(): Promise<void> {
    const file = this.file;
    if (!file) return;
    drafts.delete(file.path);
    unsavedPaths.delete(file.path);
    this.dirty = false;
    await this.onLoadFile(file);
  }

  /** Builds the new file from the editor. Parts of the file other than the text are copied as they were. */
  private buildNewFile(): ArrayBuffer {
    if (!this.base || !this.model) throw new Error("No file is open.");
    // Work on a fresh copy so a failed save leaves the open document untouched.
    const model = readOdt(this.base);
    renderOdt(model, this.editor.ownerDocument); // registers elements in the same order as the open view
    rebuildOdt(model, this.editor, {
      unchanged: (el, id) => this.snapshots.get(id) === signature(el),
    });
    const files: OdfFiles = { ...this.base };
    writeXmlPart(files, "content.xml", serializeXml(model.content));
    if (model.stylesChanged && model.styles) writeXmlPart(files, "styles.xml", serializeXml(model.styles));
    return packOdf(files);
  }

  /**
   * Writes the edited document over the file: build and check in memory, keep a backup, write, read back,
   * then move the backup to the trash. On failure the original is restored.
   */
  async save(): Promise<void> {
    const file = this.file;
    if (!file || !this.base || !this.originalBytes || !this.dirty || this.saving) return;
    this.saving = true;
    this.updateFileButtons();
    try {
      let newBytes: ArrayBuffer;
      try {
        newBytes = this.buildNewFile();
        readOdt(unpackOdf(newBytes));
      } catch (err) {
        new Notice(`Could not save. Your file was not changed. ${String(err)}`);
        return;
      }

      const original = this.originalBytes;
      const backup = await this.app.vault.createBinary(backupPathFor(file), original);
      try {
        await this.app.vault.modifyBinary(file, newBytes);
        readOdt(unpackOdf(await this.app.vault.readBinary(file)));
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
      const scroller = this.editor.parentElement;
      const scrollTop = scroller?.scrollTop ?? 0;
      this.loadBytes(newBytes);
      if (scroller) scroller.scrollTop = scrollTop;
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
