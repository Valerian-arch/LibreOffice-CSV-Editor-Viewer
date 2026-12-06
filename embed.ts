import { App, MarkdownPostProcessorContext, MarkdownRenderChild, Plugin, TFile } from "obsidian";
import { delimiterFor, parseCsv } from "./csv";
import { columnName } from "./grid-editor";
import {
  CellFormat,
  displayValue,
  ElementRegistry,
  findSheetTables,
  normalizeFormat,
  NS,
  parseXml,
  readSheet,
  readXmlPart,
  SheetCell,
  unpackOdf,
} from "./odf";
import { imageType, readOdt, renderOdt } from "./odt";

const EMBED_EXTENSIONS = ["csv", "tsv", "ods", "odt"];
/** Rows shown when no range is given, so a huge sheet doesn't slow the note down. */
const DEFAULT_ROW_LIMIT = 200;
const DEFAULT_COL_LIMIT = 26;

interface EmbedSpec {
  file: string;
  sheet?: string;
  range?: string;
}

interface Range {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** Column letters to a 0-based index: "A" is 0, "AA" is 26. */
function columnIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** Reads "A1:D10" (or a single cell like "B2") into 0-based bounds. */
export function parseRange(text: string | undefined): Range | null {
  if (!text) return null;
  const m = /^\s*([A-Za-z]{1,3})(\d{1,7})\s*(?::\s*([A-Za-z]{1,3})(\d{1,7}))?\s*$/.exec(text);
  if (!m) return null;
  const a = { r: parseInt(m[2], 10) - 1, c: columnIndex(m[1]) };
  const b = m[3] ? { r: parseInt(m[4], 10) - 1, c: columnIndex(m[3]) } : a;
  return { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
}

/** Reads the code block: "file: Budget.ods", "sheet: Sheet1", "range: A1:D10", one per line. */
export function parseSpec(source: string): EmbedSpec | null {
  const spec: Partial<EmbedSpec> = {};
  for (const line of source.split(/\r?\n/)) {
    const m = /^\s*(file|sheet|range)\s*:\s*(.+?)\s*$/i.exec(line);
    if (!m) continue;
    let value = m[2];
    // Allow [[wikilinks]] for the file.
    const link = /^\[\[([^\]|#]+)(?:#[^\]|]*)?(?:\|[^\]]*)?\]\]$/.exec(value);
    if (link) value = link[1];
    spec[m[1].toLowerCase() as keyof EmbedSpec] = value;
  }
  return spec.file ? (spec as EmbedSpec) : null;
}

function safeHex(value: string | null): string {
  return value && /^#[0-9a-fA-F]{6}$/.test(value) ? value : "";
}

/** One rendered embed. Re-renders when the file changes, and frees image previews when removed. */
class EmbedChild extends MarkdownRenderChild {
  private urls: string[] = [];

  constructor(
    containerEl: HTMLElement,
    private readonly app: App,
    private readonly spec: EmbedSpec,
    private readonly sourcePath: string,
  ) {
    super(containerEl);
  }

  onload(): void {
    void this.render();
    this.registerEvent(
      this.app.vault.on("modify", (file) => {
        if (file instanceof TFile && file.path === this.resolve()?.path) void this.render();
      }),
    );
  }

  onunload(): void {
    this.freeUrls();
  }

  private freeUrls(): void {
    this.urls.forEach((u) => URL.revokeObjectURL(u));
    this.urls = [];
  }

  private resolve(): TFile | null {
    return this.app.metadataCache.getFirstLinkpathDest(this.spec.file, this.sourcePath);
  }

  private async render(): Promise<void> {
    const el = this.containerEl;
    el.empty();
    el.addClass("ocsv-embed");
    const file = this.resolve();
    if (!file || !EMBED_EXTENSIONS.includes(file.extension)) {
      el.createDiv({ cls: "ocsv-embed-error", text: `Can't embed "${this.spec.file}": file not found, or not a .csv, .tsv, .ods or .odt file.` });
      return;
    }
    const header = el.createDiv({ cls: "ocsv-embed-title" });
    const link = header.createEl("a", { cls: "internal-link", text: file.name, attr: { "data-href": file.path, href: file.path } });
    link.addEventListener("click", (evt) => {
      evt.preventDefault();
      void this.app.workspace.getLeaf(evt.ctrlKey || evt.metaKey).openFile(file);
    });
    try {
      if (file.extension === "odt") await this.renderDocument(file, el.createDiv({ cls: "ocsv-embed-doc" }));
      else await this.renderSheet(file, el, header);
    } catch (err) {
      el.createDiv({ cls: "ocsv-embed-error", text: `Could not read ${file.name}: ${String(err)}` });
    }
  }

  private async renderSheet(file: TFile, el: HTMLElement, header: HTMLElement): Promise<void> {
    let rows: SheetCell[][];
    let formats: (CellFormat | null)[][] = [];
    if (file.extension === "ods") {
      const files = unpackOdf(await this.app.vault.readBinary(file));
      const doc = parseXml(readXmlPart(files, "content.xml"));
      const tables = findSheetTables(doc);
      const wanted = this.spec.sheet?.trim().toLowerCase();
      const table = (wanted ? tables.find((t) => (t.getAttributeNS(NS.table, "name") ?? "").toLowerCase() === wanted) : tables[0]) ?? null;
      if (!table) throw new Error(`there is no sheet named "${this.spec.sheet ?? ""}"`);
      const name = table.getAttributeNS(NS.table, "name") ?? "";
      header.createSpan({ cls: "ocsv-embed-sheet", text: ` · ${name}` });
      const model = readSheet(name, table, new ElementRegistry());
      rows = model.rows;
      formats = model.formats;
    } else {
      const text = await this.app.vault.cachedRead(file);
      rows = parseCsv(text, delimiterFor(file.extension, text));
    }

    const range = parseRange(this.spec.range);
    if (this.spec.range && !range) throw new Error(`"${this.spec.range}" is not a range like A1:D10`);
    const width = Math.max(1, ...rows.map((r) => r.length));
    const q: Range = range ?? { r1: 0, c1: 0, r2: Math.min(rows.length, DEFAULT_ROW_LIMIT) - 1, c2: Math.min(width, DEFAULT_COL_LIMIT) - 1 };

    const wrapper = el.createDiv({ cls: "ocsv-embed-table-wrapper" });
    const table = wrapper.createEl("table", { cls: "ocsv-embed-table" });
    const head = table.createEl("tr");
    head.createEl("th");
    for (let c = q.c1; c <= q.c2; c++) head.createEl("th", { text: columnName(c) });
    for (let r = q.r1; r <= q.r2; r++) {
      const tr = table.createEl("tr");
      tr.createEl("th", { text: String(r + 1) });
      for (let c = q.c1; c <= q.c2; c++) {
        const f = formats[r]?.[c] ?? null;
        const td = tr.createEl("td", { text: displayValue(rows[r]?.[c] ?? "", f) });
        if (f) {
          const n = normalizeFormat(f);
          td.setCssStyles({
            fontWeight: n.bold ? "bold" : "",
            fontStyle: n.italic ? "italic" : "",
            color: safeHex(n.color),
            backgroundColor: safeHex(n.bg),
          });
        }
        if (typeof rows[r]?.[c] === "number") td.addClass("ocsv-num");
      }
    }
    if (!range && (rows.length > DEFAULT_ROW_LIMIT || width > DEFAULT_COL_LIMIT)) {
      el.createDiv({
        cls: "ocsv-embed-note",
        text: `Showing the first ${Math.min(rows.length, DEFAULT_ROW_LIMIT)} rows and ${Math.min(width, DEFAULT_COL_LIMIT)} columns. Add "range: A1:Z500" to show a different part.`,
      });
    }
  }

  private async renderDocument(file: TFile, el: HTMLElement): Promise<void> {
    this.freeUrls();
    const files = unpackOdf(await this.app.vault.readBinary(file));
    const model = readOdt(files);
    el.appendChild(renderOdt(model, el.ownerDocument));
    el.querySelectorAll("[contenteditable]").forEach((n) => n.removeAttribute("contenteditable"));
    el.querySelectorAll("img[data-pic]").forEach((img) => {
      const path = img.getAttribute("data-pic") ?? "";
      const bytes = files[path];
      if (!bytes) return;
      const url = URL.createObjectURL(new Blob([bytes.slice()], { type: imageType(path) ?? "application/octet-stream" }));
      this.urls.push(url);
      img.setAttribute("src", url);
    });
  }
}

/**
 * Embeds in notes:
 * - a code block that works in reading view and Live Preview:
 *   ```libreoffice
 *   file: Budget.ods
 *   sheet: Sheet1
 *   range: A1:D10
 *   ```
 * - ![[Budget.ods]] (or ![[Budget.ods#Sheet1]]) in reading view.
 */
export function registerEmbeds(plugin: Plugin): void {
  plugin.registerMarkdownCodeBlockProcessor("libreoffice", (source: string, el: HTMLElement, ctx: MarkdownPostProcessorContext) => {
    const spec = parseSpec(source);
    if (!spec) {
      el.createDiv({ cls: "ocsv-embed-error", text: 'Add a line like "file: Budget.ods" to this block.' });
      return;
    }
    ctx.addChild(new EmbedChild(el.createDiv(), plugin.app, spec, ctx.sourcePath));
  });

  plugin.registerMarkdownPostProcessor((el: HTMLElement, ctx: MarkdownPostProcessorContext) => {
    el.querySelectorAll<HTMLElement>("span.internal-embed").forEach((span) => {
      const src = span.getAttribute("src") ?? "";
      const [path, sub] = src.split("#");
      const ext = path.split(".").pop()?.toLowerCase() ?? "";
      if (!EMBED_EXTENSIONS.includes(ext)) return;
      span.empty();
      span.addClass("ocsv-embed-host");
      ctx.addChild(new EmbedChild(span.createDiv(), plugin.app, { file: path, sheet: sub || undefined }, ctx.sourcePath));
    });
  });
}
