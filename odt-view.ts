import { App, FileView, FuzzySuggestModal, normalizePath, Notice, setIcon, TFile } from "obsidian";
import { editorToMarkdown } from "./markdown";
import { OdfFiles, packOdf, serializeXml, unpackOdf, writeXmlPart } from "./odf";
import {
  addManifestEntries,
  imageType,
  NO_COLOR_SENTINEL,
  NO_HIGHLIGHT_SENTINEL,
  OdtModel,
  readOdt,
  rebuildOdt,
  renderOdt,
} from "./odt";
import { backupPathFor, ConfirmModal, PromptModal, unsavedPaths } from "./ods";
import { settings } from "./settings";

const IMAGE_EXTENSIONS = ["png", "jpg", "jpeg", "gif", "svg", "webp", "bmp"];

/** Lets the user pick an image from the vault. */
class ImagePickerModal extends FuzzySuggestModal<TFile> {
  constructor(
    app: App,
    private readonly onPick: (file: TFile) => void,
  ) {
    super(app);
    this.setPlaceholder("Pick an image from your vault");
  }

  getItems(): TFile[] {
    return this.app.vault.getFiles().filter((f) => IMAGE_EXTENSIONS.includes(f.extension.toLowerCase()));
  }

  getItemText(file: TFile): string {
    return file.path;
  }

  onChooseItem(file: TFile): void {
    this.onPick(file);
  }
}

/** Only these link addresses are opened by Ctrl+click. */
function openableLink(href: string): boolean {
  return /^(https?:|mailto:)/i.test(href.trim());
}

export const VIEW_TYPE_ODT = "office-csv-editor-viewer-odt";

const TEXT_COLORS = ["#e03131", "#f08c00", "#2f9e44", "#1971c2", "#9c36b5", "#868e96", "#000000"];
const HIGHLIGHT_COLORS = ["#fff3a3", "#ffd8a8", "#c3fae8", "#d0ebff", "#ffd6e7", "#e5dbff", "#e9ecef"];

interface OdtDraft {
  base: OdfFiles;
  originalBytes: ArrayBuffer;
  model: OdtModel;
  nodes: DocumentFragment;
  snapshots: Map<number, string>;
  newPictures: Map<string, Uint8Array>;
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
  /** Images inserted since the last save, by their path inside the file. */
  private newPictures = new Map<string, Uint8Array>();
  private wordCount: HTMLElement | null = null;
  private wordCountTimer = 0;
  private dirtySince = 0;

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
    this.wordCount = this.contentEl.createDiv({ cls: "ocsv-odt-wordcount" });
    this.contentEl.createDiv({
      cls: "ocsv-save-note",
      text: "Paragraphs you don't change are saved exactly as they were. Grey boxes (tables, images, fields) are kept but can't be edited here.",
    });

    this.registerDomEvent(this.editor, "input", () => {
      this.markDirty();
      this.scheduleWordCount();
    });
    this.registerInterval(window.setInterval(() => this.autoSave(), 15000));
    this.registerDomEvent(this.editor, "paste", (evt: ClipboardEvent) => this.onPaste(evt));
    this.registerDomEvent(this.editor, "click", (evt: MouseEvent) => {
      const link = (evt.target as HTMLElement).closest("a");
      if (!link) return;
      evt.preventDefault();
      // Ctrl+click (Cmd+click on Mac) opens web and email links in the browser.
      const href = link.getAttribute("data-href") ?? "";
      if ((evt.ctrlKey || evt.metaKey) && openableLink(href)) window.open(href.trim());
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
        this.newPictures = draft.newPictures;
        this.dirtySince = Date.now();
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
    this.updateWordCount();
  }

  async onUnloadFile(_file: TFile): Promise<void> {
    this.keepDraft();
    this.base = null;
    this.originalBytes = null;
    this.model = null;
    this.snapshots = new Map();
    this.newPictures = new Map();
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
      newPictures: this.newPictures,
    });
    this.newPictures = new Map();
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
      const bytes = base[path] ?? this.newPictures.get(path);
      if (!url && bytes) {
        const type = imageType(path) ?? "application/octet-stream";
        url = URL.createObjectURL(new Blob([bytes.slice()], { type }));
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
    this.addSeparator(toolbar);
    this.addTool(toolbar, "link", "", "Add or change a link", () => this.editLink());
    this.addTool(toolbar, "unlink", "", "Remove link", () => this.removeLink());
    this.addTool(toolbar, "image-plus", "", "Insert an image from your vault", () => this.pickImage());
    this.addSeparator(toolbar);
    this.addTool(toolbar, "file-down", "Markdown", "Export to a new Markdown note", () => void this.exportMarkdown());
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
        el.setCssStyles({ color: "" });
        el.setAttribute("data-ocsv-nocolor", "");
      }
      if (el.style.backgroundColor === "rgb(3, 2, 1)") {
        el.setCssStyles({ backgroundColor: "" });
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
    palette.setCssStyles({ left: `${rect.left - rootRect.left}px`, top: `${rect.bottom - rootRect.top + 4}px` });
    palette.createDiv({ cls: "ocsv-odt-palette-title", text: title });
    const swatches = palette.createDiv({ cls: "ocsv-odt-swatches" });
    for (const color of colors) {
      const swatch = swatches.createEl("button", { cls: "ocsv-odt-swatch", attr: { title: color, "aria-label": color } });
      swatch.setCssStyles({ backgroundColor: color });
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

  // --- links, images, word count, export ---

  /** The link element around the current selection, if any. */
  private selectedLink(): HTMLElement | null {
    const range = this.savedRange;
    if (!range) return null;
    let node: Node | null = range.startContainer;
    while (node && node !== this.editor) {
      if (node.nodeType === 1 && (node as Element).tagName === "A") return node as HTMLElement;
      node = node.parentNode;
    }
    return null;
  }

  private editLink(): void {
    if (!this.model) return;
    const existing = this.selectedLink();
    const range = this.savedRange?.cloneRange() ?? null;
    new PromptModal(this.app, existing ? "Change link" : "Add link", existing?.getAttribute("data-href") ?? "https://", (value) => {
      const href = value.trim();
      if (!href) return;
      if (existing) {
        existing.setAttribute("data-href", href);
        existing.setAttribute("title", href);
        this.markDirty();
        return;
      }
      this.savedRange = range;
      this.restoreSelection();
      const sel = this.editor.ownerDocument.getSelection();
      if (!sel || sel.rangeCount === 0) return;
      if (sel.isCollapsed) {
        const a = createEl("a", { text: href, attr: { "data-href": href, title: href } });
        const r = sel.getRangeAt(0);
        r.insertNode(a);
        r.setStartAfter(a);
        r.collapse(true);
        sel.removeAllRanges();
        sel.addRange(r);
      } else {
        this.editor.ownerDocument.execCommand("createLink", false, href);
        // The browser adds a real href; keep the address only as data, like links read from files.
        this.editor.querySelectorAll("a[href]").forEach((a) => {
          a.setAttribute("data-href", a.getAttribute("href") ?? href);
          a.setAttribute("title", a.getAttribute("href") ?? href);
          a.removeAttribute("href");
        });
      }
      this.markDirty();
    }).open();
  }

  private removeLink(): void {
    const link = this.selectedLink();
    if (!link) {
      new Notice("Put the cursor inside a link first.");
      return;
    }
    const parent = link.parentNode;
    if (!parent) return;
    while (link.firstChild) parent.insertBefore(link.firstChild, link);
    parent.removeChild(link);
    this.markDirty();
  }

  private pickImage(): void {
    if (!this.model) return;
    const range = this.savedRange?.cloneRange() ?? null;
    new ImagePickerModal(this.app, (file) => void this.insertImage(file, range)).open();
  }

  /** Inserts a picture at the cursor. It is stored inside the .odt file when you save. */
  private async insertImage(file: TFile, range: Range | null): Promise<void> {
    const bytes = new Uint8Array(await this.app.vault.readBinary(file));
    const ext = file.extension.toLowerCase() === "jpeg" ? "jpg" : file.extension.toLowerCase();
    const path = `Pictures/ocsv-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}.${ext}`;
    this.newPictures.set(path, bytes);
    const url = URL.createObjectURL(new Blob([bytes.slice()], { type: imageType(path) ?? "application/octet-stream" }));
    this.pictureUrls.set(path, url);

    // Size: the picture's own size at 96 dpi, at most 6 inches wide.
    const size = await new Promise<{ w: number; h: number }>((resolve) => {
      const probe = new Image();
      probe.onload = () => resolve({ w: probe.naturalWidth || 300, h: probe.naturalHeight || 200 });
      probe.onerror = () => resolve({ w: 300, h: 200 });
      probe.src = url;
    });
    const scale = Math.min(1, 576 / size.w);
    const widthIn = `${((size.w * scale) / 96).toFixed(3)}in`;
    const heightIn = `${((size.h * scale) / 96).toFixed(3)}in`;

    const frame = createSpan({
      cls: "ocsv-odt-atom ocsv-odt-frame",
      attr: { contenteditable: "false", "data-newpic": path, "data-w": widthIn, "data-h": heightIn },
    });
    frame.createEl("img", { attr: { "data-pic": path, src: url, alt: file.basename } });

    this.savedRange = range;
    this.restoreSelection();
    const sel = this.editor.ownerDocument.getSelection();
    if (sel && sel.rangeCount > 0 && this.editor.contains(sel.getRangeAt(0).commonAncestorContainer)) {
      const r = sel.getRangeAt(0);
      r.deleteContents();
      r.insertNode(frame);
      r.setStartAfter(frame);
      r.collapse(true);
      sel.removeAllRanges();
      sel.addRange(r);
    } else {
      const p = this.editor.createEl("p");
      p.appendChild(frame);
    }
    this.markDirty();
  }

  private scheduleWordCount(): void {
    window.clearTimeout(this.wordCountTimer);
    this.wordCountTimer = window.setTimeout(() => this.updateWordCount(), 300);
  }

  /** Words and characters in the editable text (grey boxes are not counted). */
  private updateWordCount(): void {
    if (!this.wordCount) return;
    let text = "";
    const walk = (node: Node) => {
      if (node.nodeType === 3) text += node.nodeValue ?? "";
      else if (node.nodeType === 1) {
        const el = node as Element;
        if (el.getAttribute("contenteditable") === "false") return;
        if (/^(P|H[1-6]|LI|DIV|BR)$/.test(el.tagName)) text += " ";
        el.childNodes.forEach(walk);
      }
    };
    this.editor.childNodes.forEach(walk);
    const words = (text.match(/\S+/g) ?? []).length;
    const chars = text.replace(/\s+/g, " ").trim().length;
    this.wordCount.setText(`${words} ${words === 1 ? "word" : "words"} · ${chars} characters`);
  }

  /** Writes the document (including unsaved edits) to a new Markdown note next to the file, then opens it. */
  private async exportMarkdown(): Promise<void> {
    const file = this.file;
    if (!file || !this.model) return;
    const folder = file.parent && !file.parent.isRoot() ? `${file.parent.path}/` : "";
    let path = normalizePath(`${folder}${file.basename}.md`);
    let n = 1;
    while (this.app.vault.getAbstractFileByPath(path)) path = normalizePath(`${folder}${file.basename} ${n++}.md`);
    try {
      const note = await this.app.vault.create(path, editorToMarkdown(this.editor));
      await this.app.workspace.getLeaf(true).openFile(note);
      new Notice(`Exported to ${note.path}`);
    } catch (err) {
      new Notice(`Could not export: ${String(err)}`);
    }
  }

  /** Saves when auto-save is on and the oldest unsaved change is old enough. */
  private autoSave(): void {
    const minutes = settings.autoSaveMinutes;
    if (minutes <= 0 || !this.dirty || this.saving || this.dirtySince === 0) return;
    if (Date.now() - this.dirtySince >= minutes * 60000) void this.save();
  }

  // --- saving ---

  private updateFileButtons(): void {
    if (this.saveButton) this.saveButton.disabled = !this.dirty || this.saving;
    if (this.discardButton) this.discardButton.disabled = !this.dirty;
  }

  private markDirty(): void {
    if (!this.model) return;
    if (!this.dirty) this.dirtySince = Date.now();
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
    // Pictures inserted in the editor that are still in the document go into the file.
    const added: { path: string; type: string }[] = [];
    for (const path of model.usedPictures) {
      const bytes = this.newPictures.get(path);
      if (!bytes) continue;
      files[path] = bytes;
      added.push({ path, type: imageType(path) ?? "application/octet-stream" });
    }
    addManifestEntries(files, added);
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
      this.dirtySince = 0;
      this.newPictures = new Map();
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
