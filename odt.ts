import { childrenOf, ElementRegistry, intAttr, NS, OdfFiles, parseXml, readXmlPart, serializeXml, writeXmlPart } from "./odf";

/**
 * Reads and writes the text of .odt (LibreOffice Writer) documents.
 *
 * The document is shown as HTML in an editable box. Every paragraph, heading, list and list item carries the id
 * of its original XML element. On save, anything whose HTML is unchanged is copied from the original XML exactly,
 * so formatting the editor doesn't understand is kept. Only changed parts are rebuilt from the HTML.
 *
 * Things the editor can't edit (tables, frames, sections' settings, fields, notes, images) are shown read-only
 * and copied back as they were.
 *
 * Only plain DOM calls are used (no .style, .dataset or .closest), so the same code runs in Node for testing.
 */

const DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const XLINK = "http://www.w3.org/1999/xlink";
const SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";

/** Colors used to mark "remove color" and "remove highlight" while editing. Replaced by data attributes. */
export const NO_COLOR_SENTINEL = "#010203";
export const NO_HIGHLIGHT_SENTINEL = "#030201";

export interface OdtModel {
  content: Document;
  styles: Document | null;
  /** The office:text element. */
  body: Element;
  registry: ElementRegistry;
  /** True when styles.xml was changed (a heading style was added) and must be written back. */
  stylesChanged: boolean;
  /** Pictures added in the editor that the rebuilt document uses (paths inside the zip, like "Pictures/x.png"). */
  usedPictures: string[];
}

/** Paths for pictures added in the editor. Only these may be created by an insert. */
export function isNewPicturePath(path: string): boolean {
  return /^Pictures\/ocsv-[A-Za-z0-9_-]+\.(png|jpe?g|gif|svg|webp|bmp)$/.test(path);
}

export function readOdt(files: OdfFiles): OdtModel {
  const content = parseXml(readXmlPart(files, "content.xml"));
  const styles = files["styles.xml"] ? parseXml(readXmlPart(files, "styles.xml")) : null;
  const officeBody = childrenOf(content.documentElement, NS.office, "body")[0];
  const body = officeBody ? childrenOf(officeBody, NS.office, "text")[0] : undefined;
  if (!body) throw new Error("This file is not a text document.");
  return { content, styles, body, registry: new ElementRegistry(), stylesChanged: false, usedPictures: [] };
}

/** Text formatting. undefined means "not set here, inherit". null color/bg means "explicitly removed". */
export interface TextFormat {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string | null;
  bg?: string | null;
}

const FORMAT_KEYS: (keyof TextFormat)[] = ["bold", "italic", "underline", "strike", "color", "bg"];

function sameFormat(a: TextFormat, b: TextFormat): boolean {
  return FORMAT_KEYS.every((k) => (a[k] === undefined ? undefined : a[k]) === (b[k] === undefined ? undefined : b[k]));
}

function isEmptyFormat(f: TextFormat): boolean {
  return FORMAT_KEYS.every((k) => f[k] === undefined);
}

function elementChildren(el: Element): Element[] {
  const out: Element[] = [];
  Array.from(el.childNodes).forEach((n) => {
    if (n.nodeType === 1) out.push(n as Element);
  });
  return out;
}

function isOdf(el: Element, ns: string, local: string): boolean {
  return el.namespaceURI === ns && el.localName === local;
}

// ---------------------------------------------------------------------------------------------------------------
// Styles
// ---------------------------------------------------------------------------------------------------------------

/** Looks up styles in content.xml (automatic) and styles.xml (named), following parent styles. */
export class StyleBook {
  constructor(
    private readonly content: Document,
    private readonly styles: Document | null,
  ) {}

  private section(doc: Document | null, local: string): Element | null {
    if (!doc) return null;
    return childrenOf(doc.documentElement, NS.office, local)[0] ?? null;
  }

  automaticSection(): Element {
    let auto = this.section(this.content, "automatic-styles");
    if (!auto) {
      auto = this.content.createElementNS(NS.office, "office:automatic-styles");
      const body = childrenOf(this.content.documentElement, NS.office, "body")[0] ?? null;
      this.content.documentElement.insertBefore(auto, body);
    }
    return auto;
  }

  /** The office:styles section of styles.xml, or null if the file has none. */
  namedSection(): Element | null {
    return this.section(this.styles, "styles");
  }

  private findIn(section: Element | null, local: string, family: string | null, name: string): Element | null {
    if (!section) return null;
    for (const el of childrenOf(section, local === "list-style" ? NS.text : NS.style, local)) {
      if (el.getAttributeNS(NS.style, "name") !== name) continue;
      if (family && el.getAttributeNS(NS.style, "family") !== family) continue;
      return el;
    }
    return null;
  }

  isAutomatic(family: string, name: string): boolean {
    return this.findIn(this.section(this.content, "automatic-styles"), "style", family, name) !== null;
  }

  find(family: string, name: string): Element | null {
    return (
      this.findIn(this.section(this.content, "automatic-styles"), "style", family, name) ??
      this.findIn(this.namedSection(), "style", family, name) ??
      this.findIn(this.section(this.content, "styles"), "style", family, name)
    );
  }

  /** True if a style of any family already uses this name. */
  nameTaken(name: string): boolean {
    for (const section of [this.section(this.content, "automatic-styles"), this.namedSection()]) {
      if (!section) continue;
      for (const el of elementChildren(section)) {
        if (el.getAttributeNS(NS.style, "name") === name) return true;
      }
    }
    return false;
  }

  /** Text formatting of a style, including what it inherits from its parents. */
  textFormat(family: string, name: string | null, depth = 0): TextFormat {
    if (!name || depth > 20) return {};
    const style = this.find(family, name);
    if (!style) return {};
    const parent = style.getAttributeNS(NS.style, "parent-style-name");
    const inherited = parent ? this.textFormat(family, parent, depth + 1) : {};
    const props = childrenOf(style, NS.style, "text-properties")[0];
    return props ? { ...inherited, ...readTextProps(props) } : inherited;
  }

  /** Paragraph alignment as left, center, right or justify, or undefined if not set. */
  paraAlign(name: string | null, depth = 0): string | undefined {
    if (!name || depth > 20) return undefined;
    const style = this.find("paragraph", name);
    if (!style) return undefined;
    const props = childrenOf(style, NS.style, "paragraph-properties")[0];
    const own = props ? normalizeAlign(props.getAttributeNS(NS.fo, "text-align")) : undefined;
    if (own) return own;
    return this.paraAlign(style.getAttributeNS(NS.style, "parent-style-name"), depth + 1);
  }

  /** The list style a paragraph style attaches (style:list-style-name), if any. */
  listStyleOfPara(name: string | null): string | null {
    if (!name) return null;
    const style = this.find("paragraph", name);
    return style?.getAttributeNS(NS.style, "list-style-name") || null;
  }

  listStyle(name: string): Element | null {
    return (
      this.findIn(this.section(this.content, "automatic-styles"), "list-style", null, name) ??
      this.findIn(this.namedSection(), "list-style", null, name)
    );
  }

  /** True when the list style numbers its items at this level (1-based). */
  listNumbered(name: string | null, level: number): boolean {
    if (!name) return false;
    const style = this.listStyle(name);
    if (!style) return false;
    for (const el of elementChildren(style)) {
      if (intAttr(el, NS.text, "level", 0) !== level) continue;
      if (el.localName === "list-level-style-number") {
        const fmt = el.getAttributeNS(NS.style, "num-format");
        return fmt !== null && fmt !== "";
      }
      return false;
    }
    return false;
  }
}

function readTextProps(props: Element): TextFormat {
  const f: TextFormat = {};
  const weight = props.getAttributeNS(NS.fo, "font-weight");
  if (weight) f.bold = weight === "bold" || (/^\d+$/.test(weight) && parseInt(weight, 10) >= 600);
  const style = props.getAttributeNS(NS.fo, "font-style");
  if (style) f.italic = style === "italic" || style === "oblique";
  const underline = props.getAttributeNS(NS.style, "text-underline-style");
  if (underline) f.underline = underline !== "none";
  const strike = props.getAttributeNS(NS.style, "text-line-through-style");
  if (strike) f.strike = strike !== "none";
  const color = props.getAttributeNS(NS.fo, "color");
  if (color) f.color = color;
  const bg = props.getAttributeNS(NS.fo, "background-color");
  if (bg) f.bg = bg === "transparent" ? null : bg;
  return f;
}

function normalizeAlign(value: string | null | undefined): string | undefined {
  switch ((value ?? "").trim().toLowerCase()) {
    case "start":
    case "left":
      return "left";
    case "end":
    case "right":
      return "right";
    case "center":
      return "center";
    case "justify":
      return "justify";
    default:
      return undefined;
  }
}

/** A color from a file, only if it is a plain #rgb or #rrggbb value. Anything else could inject CSS. */
function safeColor(value: string | null | undefined): string | null {
  if (!value) return null;
  const v = value.trim();
  return /^#[0-9a-fA-F]{3}([0-9a-fA-F]{3})?$/.test(v) ? v : null;
}

/** A length from a file (like "2.5in"), only if it is a plain number and unit. */
function safeLength(value: string | null | undefined): string | null {
  if (!value) return null;
  const v = value.trim();
  return /^\d+(\.\d+)?(in|cm|mm|pt|pc|px|em|%)$/.test(v) ? v : null;
}

/** CSS for showing a format in the editor. Only safe values are written. */
function formatCss(f: TextFormat): string {
  const parts: string[] = [];
  if (f.bold !== undefined) parts.push(`font-weight: ${f.bold ? "bold" : "normal"}`);
  if (f.italic !== undefined) parts.push(`font-style: ${f.italic ? "italic" : "normal"}`);
  const lines: string[] = [];
  if (f.underline) lines.push("underline");
  if (f.strike) lines.push("line-through");
  if (lines.length) parts.push(`text-decoration-line: ${lines.join(" ")}`);
  const color = safeColor(f.color);
  if (color) parts.push(`color: ${color}`);
  const bg = safeColor(f.bg);
  if (bg) parts.push(`background-color: ${bg}`);
  return parts.join("; ");
}

// ---------------------------------------------------------------------------------------------------------------
// ODF -> HTML
// ---------------------------------------------------------------------------------------------------------------

/** Elements at the start of office:text that hold settings, not visible content. They are kept as they are. */
function isHiddenBlock(el: Element): boolean {
  if (isOdf(el, NS.office, "forms")) return true;
  if (el.namespaceURI === NS.text && (el.localName.endsWith("-decls") || el.localName === "tracked-changes")) return true;
  if (el.namespaceURI === NS.table && el.localName.endsWith("-decls")) return true;
  return false;
}

/** Inline elements that show nothing. Kept as invisible markers. */
const INVISIBLE_INLINE = new Set([
  "bookmark",
  "bookmark-start",
  "bookmark-end",
  "reference-mark",
  "reference-mark-start",
  "reference-mark-end",
  "change",
  "change-start",
  "change-end",
  "alphabetical-index-mark",
  "alphabetical-index-mark-start",
  "alphabetical-index-mark-end",
  "toc-mark",
  "toc-mark-start",
  "toc-mark-end",
]);

const IMAGE_TYPES: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  svg: "image/svg+xml",
  webp: "image/webp",
  bmp: "image/bmp",
};

export function imageType(path: string): string | null {
  const ext = path.split(".").pop()?.toLowerCase() ?? "";
  return IMAGE_TYPES[ext] ?? null;
}

class Renderer {
  private readonly book: StyleBook;

  constructor(
    private readonly model: OdtModel,
    private readonly html: Document,
  ) {
    this.book = new StyleBook(model.content, model.styles);
  }

  private reg(el: Element): string {
    return String(this.model.registry.add(el));
  }

  blocks(src: Element, out: Node, listStyle: string | null, level: number): void {
    for (const el of elementChildren(src)) {
      if (isHiddenBlock(el)) continue;
      if (isOdf(el, NS.text, "soft-page-break")) continue;
      if (isOdf(el, NS.text, "p")) out.appendChild(this.paragraph(el, "p"));
      else if (isOdf(el, NS.text, "h")) {
        const lvl = Math.min(Math.max(intAttr(el, NS.text, "outline-level", 1), 1), 6);
        out.appendChild(this.paragraph(el, `h${lvl}`));
      } else if (isOdf(el, NS.text, "list")) out.appendChild(this.list(el, listStyle, level));
      else if (isOdf(el, NS.text, "section")) {
        const section = this.html.createElement("section");
        section.setAttribute("data-ref", this.reg(el));
        section.setAttribute("class", "ocsv-odt-section");
        this.blocks(el, section, listStyle, level);
        out.appendChild(section);
      } else out.appendChild(this.locked(el));
    }
  }

  private paragraph(el: Element, tag: string): Element {
    const p = this.html.createElement(tag);
    p.setAttribute("data-ref", this.reg(el));
    const styleName = el.getAttributeNS(NS.text, "style-name");
    const css: string[] = [];
    const align = this.book.paraAlign(styleName);
    if (align && align !== "left") css.push(`text-align: ${align}`);
    const fmt = formatCss(this.book.textFormat("paragraph", styleName));
    if (fmt) css.push(fmt);
    if (css.length) p.setAttribute("style", css.join("; "));
    this.inline(el, p);
    // An empty block needs a <br> to have height, and a trailing line break needs a second <br> to show.
    const last = p.lastChild;
    if (!last || (last.nodeType === 1 && (last as Element).nodeName.toLowerCase() === "br")) {
      p.appendChild(this.html.createElement("br"));
    }
    return p;
  }

  private inline(src: Element, out: Node): void {
    Array.from(src.childNodes).forEach((node) => {
      if (node.nodeType === 3) {
        const text = (node.nodeValue ?? "").replace(/[ \t\r\n]+/g, " ");
        if (text) out.appendChild(this.html.createTextNode(text));
        return;
      }
      if (node.nodeType !== 1) return;
      const el = node as Element;
      if (el.namespaceURI === NS.text) {
        switch (el.localName) {
          case "span": {
            const span = this.html.createElement("span");
            const name = el.getAttributeNS(NS.text, "style-name");
            if (name) {
              span.setAttribute("data-tstyle", name);
              const css = formatCss(this.book.textFormat("text", name));
              if (css) span.setAttribute("style", css);
            }
            this.inline(el, span);
            out.appendChild(span);
            return;
          }
          case "a": {
            const a = this.html.createElement("a");
            a.setAttribute("data-ref", this.reg(el));
            const href = el.getAttributeNS(XLINK, "href");
            // The address is kept only as data, never as a real href, so the editor can't open or load it.
            if (href) {
              a.setAttribute("data-href", href);
              a.setAttribute("title", href);
            }
            this.inline(el, a);
            out.appendChild(a);
            return;
          }
          case "s":
            out.appendChild(this.html.createTextNode(" ".repeat(intAttr(el, NS.text, "c", 1))));
            return;
          case "tab":
            out.appendChild(this.html.createTextNode("\t"));
            return;
          case "line-break":
            out.appendChild(this.html.createElement("br"));
            return;
          case "soft-page-break":
            return;
        }
        if (INVISIBLE_INLINE.has(el.localName)) {
          out.appendChild(this.atom(el, "", true));
          return;
        }
        if (el.localName === "note") {
          const citation = childrenOf(el, NS.text, "note-citation")[0];
          const body = childrenOf(el, NS.text, "note-body")[0];
          const atom = this.atom(el, citation?.textContent ?? "*", false);
          atom.setAttribute("title", (body?.textContent ?? "").trim());
          atom.setAttribute("class", "ocsv-odt-atom ocsv-odt-note");
          out.appendChild(atom);
          return;
        }
      }
      if (isOdf(el, DRAW, "frame") || isOdf(el, DRAW, "a")) {
        out.appendChild(this.frame(el));
        return;
      }
      // Fields (page numbers, dates, ...) and anything else: shown with their current text, kept as they are.
      const label = (el.textContent ?? "").replace(/\s+/g, " ").trim() || `[${el.localName}]`;
      out.appendChild(this.atom(el, label, false));
    });
  }

  private atom(el: Element, label: string, hidden: boolean): Element {
    const span = this.html.createElement("span");
    span.setAttribute("contenteditable", "false");
    span.setAttribute("data-atom", this.reg(el));
    span.setAttribute("class", hidden ? "ocsv-odt-atom ocsv-odt-hidden" : "ocsv-odt-atom");
    if (label) span.appendChild(this.html.createTextNode(label));
    return span;
  }

  /** An image frame. The picture path is put in data-pic; the view fills in the src. */
  private frame(el: Element): Element {
    const atom = this.atom(el, "", false);
    atom.setAttribute("class", "ocsv-odt-atom ocsv-odt-frame");
    const image = el.getElementsByTagNameNS(DRAW, "image")[0] as Element | undefined;
    const href = image?.getAttributeNS(XLINK, "href") ?? "";
    if (href && !/^[a-z]+:/i.test(href) && imageType(href)) {
      const img = this.html.createElement("img");
      img.setAttribute("data-pic", href.replace(/^\.\//, ""));
      img.setAttribute("alt", el.getAttributeNS(DRAW, "name") ?? "image");
      const width = safeLength(el.getAttributeNS(SVG, "width"));
      if (width) img.setAttribute("style", `width: ${width}`);
      atom.appendChild(img);
    } else {
      const text = (el.textContent ?? "").replace(/\s+/g, " ").trim();
      atom.appendChild(this.html.createTextNode(text ? `[frame: ${text}]` : "[object]"));
    }
    return atom;
  }

  private list(el: Element, inheritedStyle: string | null, level: number): Element {
    const styleName = el.getAttributeNS(NS.text, "style-name") || inheritedStyle;
    const list = this.html.createElement(this.book.listNumbered(styleName, level) ? "ol" : "ul");
    list.setAttribute("data-ref", this.reg(el));
    for (const item of elementChildren(el)) {
      if (isOdf(item, NS.text, "list-item") || isOdf(item, NS.text, "list-header")) {
        const li = this.html.createElement("li");
        li.setAttribute("data-ref", this.reg(item));
        this.blocks(item, li, styleName, level + 1);
        list.appendChild(li);
      } else if (!isOdf(item, NS.text, "soft-page-break")) {
        // Unknown child of a list: keep it via a locked item.
        const li = this.html.createElement("li");
        li.appendChild(this.locked(item));
        list.appendChild(li);
      }
    }
    return list;
  }

  /** A read-only block: tables, tables of contents, and anything else the editor can't edit. */
  private locked(el: Element): Element {
    const div = this.html.createElement("div");
    div.setAttribute("contenteditable", "false");
    div.setAttribute("data-locked", this.reg(el));
    div.setAttribute("class", "ocsv-odt-locked");
    if (isOdf(el, NS.table, "table")) {
      const table = this.html.createElement("table");
      const rows = el.getElementsByTagNameNS(NS.table, "table-row");
      for (let r = 0; r < rows.length && r < 500; r++) {
        const tr = this.html.createElement("tr");
        for (const cell of elementChildren(rows[r])) {
          if (cell.namespaceURI !== NS.table) continue;
          if (cell.localName !== "table-cell" && cell.localName !== "covered-table-cell") continue;
          if (cell.localName === "covered-table-cell") continue;
          const td = this.html.createElement("td");
          const span = cell.getAttributeNS(NS.table, "number-columns-spanned");
          if (span) td.setAttribute("colspan", span);
          const paras = elementChildren(cell).map((p) => (p.textContent ?? "").replace(/\s+/g, " ").trim());
          paras.forEach((text, i) => {
            if (i > 0) td.appendChild(this.html.createElement("br"));
            td.appendChild(this.html.createTextNode(text));
          });
          tr.appendChild(td);
        }
        table.appendChild(tr);
      }
      div.appendChild(table);
    } else {
      const label = this.html.createElement("div");
      label.setAttribute("class", "ocsv-odt-locked-label");
      label.appendChild(this.html.createTextNode(`${el.localName.replace(/-/g, " ")} (kept as is, not editable here)`));
      div.appendChild(label);
      const text = (el.textContent ?? "").replace(/\s+/g, " ").trim();
      if (text) {
        const body = this.html.createElement("div");
        body.appendChild(this.html.createTextNode(text.length > 400 ? `${text.slice(0, 400)}…` : text));
        div.appendChild(body);
      }
    }
    return div;
  }
}

/**
 * Renders the document body as HTML nodes inside a fragment, created with the given HTML document.
 * Registers the original elements in model.registry; the data-ref, data-atom and data-locked ids point there.
 */
export function renderOdt(model: OdtModel, html: Document): DocumentFragment {
  const fragment = html.createDocumentFragment();
  new Renderer(model, html).blocks(model.body, fragment, null, 1);
  if (!fragment.firstChild) {
    const p = html.createElement("p");
    p.appendChild(html.createElement("br"));
    fragment.appendChild(p);
  }
  return fragment;
}

// ---------------------------------------------------------------------------------------------------------------
// HTML -> ODF
// ---------------------------------------------------------------------------------------------------------------

const BLOCK_TAGS = new Set([
  "p",
  "div",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "ul",
  "ol",
  "li",
  "section",
  "blockquote",
  "pre",
  "table",
]);

function tagOf(el: Element): string {
  return el.nodeName.toLowerCase();
}

function isBlockEl(node: Node): boolean {
  if (node.nodeType !== 1) return false;
  const el = node as Element;
  return BLOCK_TAGS.has(tagOf(el)) || el.hasAttribute("data-locked");
}

function idAttr(el: Element, name: string): number | null {
  const v = el.getAttribute(name);
  if (v === null || v === "") return null;
  const n = parseInt(v, 10);
  return isNaN(n) ? null : n;
}

/** Reads "a: b; c: d" into a map. */
function parseStyleAttr(value: string | null): Map<string, string> {
  const map = new Map<string, string>();
  if (!value) return map;
  for (const part of value.split(";")) {
    const i = part.indexOf(":");
    if (i < 0) continue;
    map.set(part.slice(0, i).trim().toLowerCase(), part.slice(i + 1).trim());
  }
  return map;
}

/** Turns a CSS color into #rrggbb. Returns null for colors it doesn't understand. */
export function cssColorToHex(value: string): string | null {
  const v = value.trim().toLowerCase();
  if (/^#[0-9a-f]{6}$/.test(v)) return v;
  if (/^#[0-9a-f]{3}$/.test(v)) return `#${v[1]}${v[1]}${v[2]}${v[2]}${v[3]}${v[3]}`;
  const m = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:,\s*([\d.]+)\s*)?\)$/.exec(v);
  if (m) {
    if (m[4] !== undefined && parseFloat(m[4]) === 0) return "transparent";
    return `#${[m[1], m[2], m[3]].map((x) => ("0" + Math.min(255, parseInt(x, 10)).toString(16)).slice(-2)).join("")}`;
  }
  if (v === "transparent") return "transparent";
  return null;
}

interface InlineCtx {
  base: string | null;
  baseFmt: TextFormat;
  eff: TextFormat;
  href: string | null;
  linkRef: number | null;
}

type InlineItem =
  | { kind: "text"; text: string; ctx: InlineCtx }
  | { kind: "br"; ctx: InlineCtx }
  | { kind: "atom"; id: number; ctx: InlineCtx }
  | { kind: "newpic"; path: string; width: string; height: string; ctx: InlineCtx };

export interface RebuildOptions {
  /** True when the HTML element still matches what was rendered for registry element id. */
  unchanged: (el: Element, id: number) => boolean;
}

class Builder {
  private readonly book: StyleBook;
  private readonly d: Document;
  private readonly textStyles = new Map<string, string>();
  private readonly paraStyles = new Map<string, string>();
  private counter = 0;

  constructor(
    private readonly model: OdtModel,
    private readonly opts: RebuildOptions,
  ) {
    this.d = model.content;
    this.book = new StyleBook(model.content, model.styles);
  }

  private orig(id: number | null): Element | null {
    return this.model.registry.get(id);
  }

  private clone(el: Element): Element {
    return this.d.importNode(el, true);
  }

  private unchangedRef(el: Element): Element | null {
    const id = idAttr(el, "data-ref");
    if (id === null) return null;
    const original = this.orig(id);
    if (original && this.opts.unchanged(el, id)) return original;
    return null;
  }

  private newName(prefix: string): string {
    let name: string;
    do {
      this.counter++;
      name = `${prefix}${this.counter}`;
    } while (this.book.nameTaken(name));
    return name;
  }

  /** Builds ODF blocks from the children of an HTML element. */
  blocks(parent: Node, out: Element[], listStyle: string | null, level: number): void {
    let run: Node[] = [];
    const flush = () => {
      if (run.some((n) => n.nodeType === 1 || (n.nodeValue ?? "").trim() !== "")) {
        out.push(this.paragraphFrom(run, null, "p"));
      }
      run = [];
    };
    Array.from(parent.childNodes).forEach((node) => {
      if (!isBlockEl(node)) {
        run.push(node);
        return;
      }
      flush();
      const el = node as Element;
      const tag = tagOf(el);
      const lockedId = idAttr(el, "data-locked");
      if (lockedId !== null) {
        const original = this.orig(lockedId);
        if (original) out.push(this.clone(original));
        return;
      }
      if (tag === "ul" || tag === "ol") {
        out.push(this.list(el, listStyle, level));
        return;
      }
      if (tag === "li") {
        // A list item outside a list: treat its contents as plain blocks.
        this.blocks(el, out, listStyle, level);
        return;
      }
      if (tag === "section") {
        const same = this.unchangedRef(el);
        if (same) {
          out.push(this.clone(same));
          return;
        }
        const original = this.orig(idAttr(el, "data-ref"));
        if (original && isOdf(original, NS.text, "section")) {
          const section = this.d.importNode(original, false);
          const inner: Element[] = [];
          this.blocks(el, inner, listStyle, level);
          inner.forEach((b) => section.appendChild(b));
          out.push(section);
        } else {
          this.blocks(el, out, listStyle, level);
        }
        return;
      }
      // p, div, h1-h6, blockquote, pre, table (a table typed in by the browser is flattened to text).
      if (Array.from(el.childNodes).some((c) => isBlockEl(c))) {
        this.blocks(el, out, listStyle, level);
        return;
      }
      const same = this.unchangedRef(el);
      if (same) {
        out.push(this.clone(same));
        return;
      }
      out.push(this.paragraphFrom(Array.from(el.childNodes), el, /^h[1-6]$/.test(tag) ? tag : "p"));
    });
    flush();
  }

  /** Builds a text:p or text:h. el is the HTML block (for its ref and alignment), or null for loose inline content. */
  private paragraphFrom(nodes: Node[], el: Element | null, tag: string): Element {
    const original = el ? this.orig(idAttr(el, "data-ref")) : null;
    const heading = tag[0] === "h" ? parseInt(tag.slice(1), 10) : 0;
    let para: Element;
    let styleName: string | null;
    if (heading) {
      const sameKind =
        original && isOdf(original, NS.text, "h") && intAttr(original, NS.text, "outline-level", 1) === heading;
      if (sameKind && original) {
        para = this.d.importNode(original, false);
        styleName = original.getAttributeNS(NS.text, "style-name");
      } else {
        para = this.d.createElementNS(NS.text, "text:h");
        styleName = this.headingStyle(heading);
      }
      para.setAttributeNS(NS.text, "text:outline-level", String(heading));
    } else if (original && isOdf(original, NS.text, "p")) {
      para = this.d.importNode(original, false);
      styleName = original.getAttributeNS(NS.text, "style-name");
    } else {
      para = this.d.createElementNS(NS.text, "text:p");
      styleName = this.book.find("paragraph", "Standard") ? "Standard" : null;
    }
    para.removeAttributeNS("http://www.w3.org/XML/1998/namespace", "id");

    const wanted = el ? this.alignOf(el) : undefined;
    if (wanted && wanted !== (this.book.paraAlign(styleName) ?? "left")) {
      styleName = this.paraVariant(styleName, wanted);
    }
    if (styleName) para.setAttributeNS(NS.text, "text:style-name", styleName);
    else para.removeAttributeNS(NS.text, "style-name");

    this.inline(nodes, para);
    return para;
  }

  private alignOf(el: Element): string | undefined {
    const css = parseStyleAttr(el.getAttribute("style")).get("text-align");
    return normalizeAlign(css ?? el.getAttribute("align"));
  }

  private list(el: Element, inheritedStyle: string | null, level: number): Element {
    const same = this.unchangedRef(el);
    if (same) return this.clone(same);
    const original = this.orig(idAttr(el, "data-ref"));
    const numbered = tagOf(el) === "ol";
    const list = this.d.createElementNS(NS.text, "text:list");
    const originalStyle = original && isOdf(original, NS.text, "list") ? original.getAttributeNS(NS.text, "style-name") : null;
    let styleName: string | null = inheritedStyle;
    if (originalStyle && this.book.listNumbered(originalStyle, level) === numbered) {
      styleName = originalStyle;
      list.setAttributeNS(NS.text, "text:style-name", originalStyle);
    } else if (!inheritedStyle || this.book.listNumbered(inheritedStyle, level) !== numbered) {
      styleName = this.listStyle(numbered);
      list.setAttributeNS(NS.text, "text:style-name", styleName);
    }

    let lastItem: Element | null = null;
    Array.from(el.childNodes).forEach((node) => {
      if (node.nodeType !== 1) {
        if ((node.nodeValue ?? "").trim() === "") return;
      }
      const child = node as Element;
      const tag = node.nodeType === 1 ? tagOf(child) : "";
      if (tag === "ul" || tag === "ol") {
        // A list directly inside a list (how browsers indent): attach it to the previous item.
        if (!lastItem) {
          lastItem = this.d.createElementNS(NS.text, "text:list-item");
          list.appendChild(lastItem);
        }
        lastItem.appendChild(this.list(child, styleName, level + 1));
        return;
      }
      if (tag === "li") {
        lastItem = this.item(child, styleName, level);
      } else {
        lastItem = this.d.createElementNS(NS.text, "text:list-item");
        lastItem.appendChild(this.paragraphFrom([node], null, "p"));
      }
      list.appendChild(lastItem);
    });
    if (!list.firstChild) {
      const item = this.d.createElementNS(NS.text, "text:list-item");
      item.appendChild(this.d.createElementNS(NS.text, "text:p"));
      list.appendChild(item);
    }
    return list;
  }

  private item(li: Element, listStyle: string | null, level: number): Element {
    const same = this.unchangedRef(li);
    if (same) return this.clone(same);
    const original = this.orig(idAttr(li, "data-ref"));
    const item =
      original && (isOdf(original, NS.text, "list-item") || isOdf(original, NS.text, "list-header"))
        ? this.d.importNode(original, false)
        : this.d.createElementNS(NS.text, "text:list-item");
    item.removeAttributeNS("http://www.w3.org/XML/1998/namespace", "id");
    const inner: Element[] = [];
    this.blocks(li, inner, listStyle, level + 1);
    if (inner.length === 0) inner.push(this.d.createElementNS(NS.text, "text:p"));
    inner.forEach((b) => item.appendChild(b));
    return item;
  }

  // --- inline content ---

  private inline(nodes: Node[], para: Element): void {
    const items: InlineItem[] = [];
    const root: InlineCtx = { base: null, baseFmt: {}, eff: {}, href: null, linkRef: null };
    nodes.forEach((n) => this.collect(n, root, items));

    // The last <br> of a block is only there to give it height in the browser.
    let end = items.length;
    while (end > 0 && items[end - 1].kind === "text" && (items[end - 1] as { text: string }).text === "") end--;
    if (end > 0 && items[end - 1].kind === "br") items.splice(end - 1, 1);

    // Group by link, then by format.
    let i = 0;
    let atStart = true;
    while (i < items.length) {
      const href = items[i].ctx.href;
      const linkRef = items[i].ctx.linkRef;
      let j = i;
      while (j < items.length && items[j].ctx.href === href && items[j].ctx.linkRef === linkRef) j++;
      let container = para;
      if (href !== null) {
        const original = this.orig(linkRef);
        container =
          original && isOdf(original, NS.text, "a")
            ? this.d.importNode(original, false)
            : this.d.createElementNS(NS.text, "text:a");
        container.setAttributeNS(XLINK, "xlink:href", href);
        if (!container.getAttributeNS(XLINK, "type")) container.setAttributeNS(XLINK, "xlink:type", "simple");
        para.appendChild(container);
      }
      atStart = this.emitRuns(items.slice(i, j), container, atStart);
      i = j;
    }
  }

  /** Writes runs of text with the same format as one span. Returns whether the next text starts a line. */
  private emitRuns(items: InlineItem[], container: Element, atStart: boolean): boolean {
    let k = 0;
    while (k < items.length) {
      const item = items[k];
      if (item.kind === "atom") {
        const original = this.orig(item.id);
        if (original) container.appendChild(this.clone(original));
        atStart = false;
        k++;
        continue;
      }
      if (item.kind === "br") {
        container.appendChild(this.d.createElementNS(NS.text, "text:line-break"));
        atStart = true;
        k++;
        continue;
      }
      if (item.kind === "newpic") {
        container.appendChild(this.pictureFrame(item.path, item.width, item.height));
        atStart = false;
        k++;
        continue;
      }
      const style = this.textStyleFor(item.ctx);
      let text = "";
      while (k < items.length && items[k].kind === "text" && this.textStyleFor(items[k].ctx) === style) {
        text += (items[k] as { text: string }).text;
        k++;
      }
      if (!text) continue;
      const target = style ? this.d.createElementNS(NS.text, "text:span") : container;
      if (style) {
        target.setAttributeNS(NS.text, "text:style-name", style);
        container.appendChild(target);
      }
      atStart = this.appendText(target, text, atStart);
    }
    return atStart;
  }

  /** Appends text using ODF's rules: tabs, and repeated or leading spaces written as text:s. */
  private appendText(target: Element, text: string, atStart: boolean): boolean {
    let buffer = "";
    const flush = () => {
      if (buffer) target.appendChild(this.d.createTextNode(buffer));
      buffer = "";
    };
    let i = 0;
    while (i < text.length) {
      const ch = text[i];
      if (ch === "\t") {
        flush();
        target.appendChild(this.d.createElementNS(NS.text, "text:tab"));
        atStart = false;
        i++;
      } else if (ch === "\n") {
        flush();
        target.appendChild(this.d.createElementNS(NS.text, "text:line-break"));
        atStart = true;
        i++;
      } else if (ch === " ") {
        let j = i;
        while (j < text.length && text[j] === " ") j++;
        let count = j - i;
        if (!atStart) {
          buffer += " ";
          count--;
        }
        if (count > 0) {
          flush();
          const s = this.d.createElementNS(NS.text, "text:s");
          if (count > 1) s.setAttributeNS(NS.text, "text:c", String(count));
          target.appendChild(s);
        }
        atStart = false;
        i = j;
      } else {
        buffer += ch;
        atStart = false;
        i++;
      }
    }
    flush();
    return atStart;
  }

  private collect(node: Node, ctx: InlineCtx, items: InlineItem[]): void {
    if (node.nodeType === 3) {
      items.push({ kind: "text", text: (node.nodeValue ?? "").replace(/[\r\n]/g, " "), ctx });
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as Element;
    const atomId = idAttr(el, "data-atom");
    if (atomId !== null) {
      items.push({ kind: "atom", id: atomId, ctx });
      return;
    }
    const newPicture = el.getAttribute("data-newpic");
    if (newPicture !== null) {
      const len = (v: string | null) => (v && /^\d+(\.\d+)?in$/.test(v) ? v : "2in");
      if (isNewPicturePath(newPicture)) {
        items.push({ kind: "newpic", path: newPicture, width: len(el.getAttribute("data-w")), height: len(el.getAttribute("data-h")), ctx });
      }
      return;
    }
    if (el.getAttribute("contenteditable") === "false") return;
    const tag = tagOf(el);
    if (tag === "br") {
      items.push({ kind: "br", ctx });
      return;
    }
    if (tag === "img" || tag === "script" || tag === "style") return;

    const next: InlineCtx = { ...ctx, eff: { ...ctx.eff } };
    const tstyle = el.getAttribute("data-tstyle");
    if (tstyle) {
      next.base = tstyle;
      next.baseFmt = this.book.textFormat("text", tstyle);
      next.eff = { ...next.eff, ...next.baseFmt };
    }
    if (tag === "b" || tag === "strong") next.eff.bold = true;
    if (tag === "i" || tag === "em") next.eff.italic = true;
    if (tag === "u" || tag === "ins") next.eff.underline = true;
    if (tag === "s" || tag === "strike" || tag === "del") next.eff.strike = true;
    if (tag === "font") {
      const color = el.getAttribute("color");
      const hex = color ? cssColorToHex(color) : null;
      if (hex && hex !== "transparent") next.eff.color = hex;
    }
    if (tag === "a") {
      next.href = el.getAttribute("data-href") ?? el.getAttribute("href") ?? "";
      next.linkRef = idAttr(el, "data-ref");
    }
    if (el.hasAttribute("data-ocsv-nocolor")) next.eff.color = null;
    if (el.hasAttribute("data-ocsv-nobg")) next.eff.bg = null;

    const css = parseStyleAttr(el.getAttribute("style"));
    const weight = css.get("font-weight");
    if (weight) next.eff.bold = weight === "bold" || weight === "bolder" || (/^\d+$/.test(weight) && parseInt(weight, 10) >= 600);
    const fstyle = css.get("font-style");
    if (fstyle) next.eff.italic = fstyle === "italic" || fstyle === "oblique";
    const deco = css.get("text-decoration-line") ?? css.get("text-decoration");
    if (deco) {
      if (/\bnone\b/.test(deco)) {
        next.eff.underline = false;
        next.eff.strike = false;
      } else {
        if (/underline/.test(deco)) next.eff.underline = true;
        if (/line-through/.test(deco)) next.eff.strike = true;
      }
    }
    const color = css.get("color");
    if (color) {
      const hex = cssColorToHex(color);
      if (hex === NO_COLOR_SENTINEL) next.eff.color = null;
      else if (hex && hex !== "transparent") next.eff.color = hex;
    }
    const bg = css.get("background-color") ?? css.get("background");
    if (bg) {
      const hex = cssColorToHex(bg);
      if (hex === NO_HIGHLIGHT_SENTINEL || hex === "transparent") next.eff.bg = null;
      else if (hex) next.eff.bg = hex;
    }
    Array.from(el.childNodes).forEach((c) => this.collect(c, next, items));
  }

  /** A picture frame for an image added in the editor, placed in the text like a character. */
  private pictureFrame(path: string, width: string, height: string): Element {
    const frame = this.d.createElementNS(DRAW, "draw:frame");
    frame.setAttributeNS(DRAW, "draw:name", path.replace(/^Pictures\//, "").replace(/\.[a-z]+$/, ""));
    frame.setAttributeNS(NS.text, "text:anchor-type", "as-char");
    frame.setAttributeNS(SVG, "svg:width", width);
    frame.setAttributeNS(SVG, "svg:height", height);
    frame.setAttributeNS(DRAW, "draw:z-index", "0");
    const image = this.d.createElementNS(DRAW, "draw:image");
    image.setAttributeNS(XLINK, "xlink:href", path);
    image.setAttributeNS(XLINK, "xlink:type", "simple");
    image.setAttributeNS(XLINK, "xlink:show", "embed");
    image.setAttributeNS(XLINK, "xlink:actuate", "onLoad");
    const type = imageType(path);
    if (type) image.setAttributeNS(DRAW, "draw:mime-type", type);
    frame.appendChild(image);
    if (!this.model.usedPictures.includes(path)) this.model.usedPictures.push(path);
    return frame;
  }

  /** The text style name for a run, or null for plain text. Creates automatic styles as needed. */
  private textStyleFor(ctx: InlineCtx): string | null {
    // Drop "removed" color/bg when nothing underneath sets one.
    const eff: TextFormat = { ...ctx.eff };
    if (eff.color === null && !ctx.baseFmt.color) delete eff.color;
    if (eff.bg === null && !ctx.baseFmt.bg) delete eff.bg;
    if (ctx.base && sameFormat(eff, ctx.baseFmt)) return ctx.base;
    if (!ctx.base && isEmptyFormat(eff)) return null;
    const key = `${ctx.base ?? ""}|${JSON.stringify(FORMAT_KEYS.map((k) => (eff[k] === undefined ? "u" : eff[k])))}`;
    const known = this.textStyles.get(key);
    if (known) return known;

    const name = this.newName("ocsvT");
    let style: Element;
    if (ctx.base && this.book.isAutomatic("text", ctx.base)) {
      style = this.book.find("text", ctx.base)!.cloneNode(true) as Element;
    } else {
      style = this.d.createElementNS(NS.style, "style:style");
      style.setAttributeNS(NS.style, "style:family", "text");
      if (ctx.base && this.book.find("text", ctx.base)) style.setAttributeNS(NS.style, "style:parent-style-name", ctx.base);
    }
    style.setAttributeNS(NS.style, "style:name", name);
    let props = childrenOf(style, NS.style, "text-properties")[0];
    if (!props) {
      props = this.d.createElementNS(NS.style, "style:text-properties");
      style.appendChild(props);
    }
    writeTextProps(props, eff);
    this.book.automaticSection().appendChild(style);
    this.textStyles.set(key, name);
    return name;
  }

  /** A paragraph style like base but with a different alignment. */
  private paraVariant(base: string | null, align: string): string {
    const key = `${base ?? ""}|${align}`;
    const known = this.paraStyles.get(key);
    if (known) return known;
    const name = this.newName("ocsvP");
    let style: Element;
    if (base && this.book.isAutomatic("paragraph", base)) {
      style = this.book.find("paragraph", base)!.cloneNode(true) as Element;
    } else {
      style = this.d.createElementNS(NS.style, "style:style");
      style.setAttributeNS(NS.style, "style:family", "paragraph");
      if (base) style.setAttributeNS(NS.style, "style:parent-style-name", base);
    }
    style.setAttributeNS(NS.style, "style:name", name);
    let props = childrenOf(style, NS.style, "paragraph-properties")[0];
    if (!props) {
      props = this.d.createElementNS(NS.style, "style:paragraph-properties");
      style.insertBefore(props, style.firstChild);
    }
    const odfAlign = align === "left" ? "start" : align === "right" ? "end" : align;
    props.setAttributeNS(NS.fo, "fo:text-align", odfAlign);
    props.setAttributeNS(NS.style, "style:justify-single-word", "false");
    this.book.automaticSection().appendChild(style);
    this.paraStyles.set(key, name);
    return name;
  }

  /** The named heading style for a level, added to styles.xml if the document doesn't have it. */
  private headingStyle(level: number): string {
    const name = `Heading_20_${level}`;
    if (this.book.find("paragraph", name)) return name;
    const section = this.book.namedSection();
    const owner = section ? (this.model.styles as Document) : this.d;
    const style = owner.createElementNS(NS.style, "style:style");
    style.setAttributeNS(NS.style, "style:name", name);
    style.setAttributeNS(NS.style, "style:display-name", `Heading ${level}`);
    style.setAttributeNS(NS.style, "style:family", "paragraph");
    if (this.book.find("paragraph", "Heading")) style.setAttributeNS(NS.style, "style:parent-style-name", "Heading");
    style.setAttributeNS(NS.style, "style:default-outline-level", String(level));
    style.setAttributeNS(NS.style, "style:class", "text");
    const props = owner.createElementNS(NS.style, "style:text-properties");
    const sizes = ["130%", "115%", "101%", "95%", "85%", "85%"];
    props.setAttributeNS(NS.fo, "fo:font-size", sizes[level - 1] ?? "100%");
    props.setAttributeNS(NS.fo, "fo:font-weight", "bold");
    style.appendChild(props);
    if (section) {
      section.appendChild(style);
      this.model.stylesChanged = true;
    } else {
      this.book.automaticSection().appendChild(style);
    }
    return name;
  }

  /** An automatic list style for new bullet or numbered lists. */
  private listStyle(numbered: boolean): string {
    const name = numbered ? "ocsvListNumber" : "ocsvListBullet";
    if (this.book.listStyle(name)) return name;
    const style = this.d.createElementNS(NS.text, "text:list-style");
    style.setAttributeNS(NS.style, "style:name", name);
    const bullets = ["•", "◦", "▪"];
    for (let level = 1; level <= 10; level++) {
      const lvl = this.d.createElementNS(NS.text, numbered ? "text:list-level-style-number" : "text:list-level-style-bullet");
      lvl.setAttributeNS(NS.text, "text:level", String(level));
      if (numbered) {
        lvl.setAttributeNS(NS.style, "style:num-suffix", ".");
        lvl.setAttributeNS(NS.style, "style:num-format", "1");
      } else {
        lvl.setAttributeNS(NS.text, "text:bullet-char", bullets[(level - 1) % bullets.length]);
      }
      const props = this.d.createElementNS(NS.style, "style:list-level-properties");
      props.setAttributeNS(NS.text, "text:list-level-position-and-space-mode", "label-alignment");
      const label = this.d.createElementNS(NS.style, "style:list-level-label-alignment");
      label.setAttributeNS(NS.text, "text:label-followed-by", "listtab");
      label.setAttributeNS(NS.text, "text:list-tab-stop-position", `${(0.25 + 0.25 * level).toFixed(2)}in`);
      label.setAttributeNS(NS.fo, "fo:text-indent", "-0.25in");
      label.setAttributeNS(NS.fo, "fo:margin-left", `${(0.25 + 0.25 * level).toFixed(2)}in`);
      props.appendChild(label);
      lvl.appendChild(props);
      style.appendChild(lvl);
    }
    this.book.automaticSection().appendChild(style);
    return name;
  }
}

function writeTextProps(props: Element, f: TextFormat): void {
  const set = (ns: string, qname: string, value: string) => props.setAttributeNS(ns, qname, value);
  if (f.bold !== undefined) {
    const w = f.bold ? "bold" : "normal";
    set(NS.fo, "fo:font-weight", w);
    set(NS.style, "style:font-weight-asian", w);
    set(NS.style, "style:font-weight-complex", w);
  }
  if (f.italic !== undefined) {
    const s = f.italic ? "italic" : "normal";
    set(NS.fo, "fo:font-style", s);
    set(NS.style, "style:font-style-asian", s);
    set(NS.style, "style:font-style-complex", s);
  }
  if (f.underline !== undefined) {
    if (f.underline) {
      set(NS.style, "style:text-underline-style", "solid");
      set(NS.style, "style:text-underline-width", "auto");
      set(NS.style, "style:text-underline-color", "font-color");
    } else {
      set(NS.style, "style:text-underline-style", "none");
    }
  }
  if (f.strike !== undefined) {
    if (f.strike) {
      set(NS.style, "style:text-line-through-style", "solid");
      set(NS.style, "style:text-line-through-type", "single");
    } else {
      set(NS.style, "style:text-line-through-style", "none");
    }
  }
  if (f.color === null) props.removeAttributeNS(NS.fo, "color");
  else if (f.color) set(NS.fo, "fo:color", f.color);
  if (f.bg === null) set(NS.fo, "fo:background-color", "transparent");
  else if (f.bg) set(NS.fo, "fo:background-color", f.bg);
}

/**
 * Replaces the document body with the content of the editor.
 * Settings elements at the start of the body (declarations, forms, tracked changes) are kept in place.
 */
export function rebuildOdt(model: OdtModel, editor: Node, opts: RebuildOptions): void {
  const builder = new Builder(model, opts);
  const blocks: Element[] = [];
  builder.blocks(editor, blocks, null, 1);
  if (blocks.length === 0) {
    const p = model.content.createElementNS(NS.text, "text:p");
    blocks.push(p);
  }
  const hidden = elementChildren(model.body).filter((el) => isHiddenBlock(el));
  while (model.body.firstChild) model.body.removeChild(model.body.firstChild);
  hidden.forEach((el) => model.body.appendChild(el));
  blocks.forEach((el) => model.body.appendChild(el));
}

/** Plain text of the document body, one line per paragraph. Used to check a save. */
export function odtPlainText(model: OdtModel): string {
  const lines: string[] = [];
  const walk = (el: Element) => {
    for (const child of elementChildren(el)) {
      if (isHiddenBlock(child)) continue;
      if (isOdf(child, NS.text, "p") || isOdf(child, NS.text, "h")) lines.push(inlineText(child));
      else walk(child);
    }
  };
  walk(model.body);
  return lines.join("\n");
}

function inlineText(el: Element): string {
  let out = "";
  Array.from(el.childNodes).forEach((node) => {
    if (node.nodeType === 3) out += (node.nodeValue ?? "").replace(/[ \t\r\n]+/g, " ");
    else if (node.nodeType === 1) {
      const child = node as Element;
      if (isOdf(child, NS.text, "s")) out += " ".repeat(intAttr(child, NS.text, "c", 1));
      else if (isOdf(child, NS.text, "tab")) out += "\t";
      else if (isOdf(child, NS.text, "line-break")) out += "\n";
      else if (isOdf(child, NS.text, "note")) out += "";
      else out += inlineText(child);
    }
  });
  return out;
}

const MANIFEST = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";

/** Adds file entries to META-INF/manifest.xml for files added to the zip (skips ones already listed). */
export function addManifestEntries(files: OdfFiles, entries: { path: string; type: string }[]): void {
  if (entries.length === 0) return;
  const doc = parseXml(readXmlPart(files, "META-INF/manifest.xml"));
  const root = doc.documentElement;
  const listed = new Set<string>();
  for (const el of elementChildren(root)) {
    const path = el.getAttributeNS(MANIFEST, "full-path");
    if (path) listed.add(path);
  }
  for (const entry of entries) {
    if (listed.has(entry.path)) continue;
    const el = doc.createElementNS(MANIFEST, "manifest:file-entry");
    el.setAttributeNS(MANIFEST, "manifest:full-path", entry.path);
    el.setAttributeNS(MANIFEST, "manifest:media-type", entry.type);
    root.appendChild(el);
  }
  writeXmlPart(files, "META-INF/manifest.xml", serializeXml(doc));
}
