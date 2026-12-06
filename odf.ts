import { strFromU8, strToU8, unzipSync, zipSync, Zippable } from "fflate";

/**
 * Reads and writes OpenDocument files (.ods, .odt) at the XML level.
 * Only the parts that were changed are rewritten. Everything else in the zip is copied byte for byte,
 * and unchanged spreadsheet cells keep their original XML, so formulas and formatting survive a save.
 */

export const NS = {
  office: "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
  table: "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
  text: "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
  style: "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
  fo: "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
  number: "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
};

// ---------------------------------------------------------------------------------------------------------------
// Cell formatting (bold, italic, colors, number formats)
// ---------------------------------------------------------------------------------------------------------------

/** "other" is a number format from the file that the editor doesn't offer; it is kept as it is. */
export type NumFormat = "general" | "number2" | "percent" | "currency" | "other";

export interface CellFormat {
  bold: boolean;
  italic: boolean;
  /** #rrggbb, or null for the default color. */
  color: string | null;
  /** #rrggbb, or null for no fill. */
  bg: string | null;
  num: NumFormat;
}

const PLAIN: CellFormat = { bold: false, italic: false, color: null, bg: null, num: "general" };

export function normalizeFormat(f: Partial<CellFormat> | null | undefined): CellFormat {
  return { ...PLAIN, ...(f ?? {}) };
}

export function sameFormat(a: Partial<CellFormat> | null, b: Partial<CellFormat> | null): boolean {
  const x = normalizeFormat(a);
  const y = normalizeFormat(b);
  return (
    x.bold === y.bold &&
    x.italic === y.italic &&
    (x.color ?? "").toLowerCase() === (y.color ?? "").toLowerCase() &&
    (x.bg ?? "").toLowerCase() === (y.bg ?? "").toLowerCase() &&
    x.num === y.num
  );
}

function fixed2(n: number): string {
  return n.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

/** How a value is shown in its number format. Text and booleans are shown as they are. */
export function displayValue(value: SheetCell, f: Partial<CellFormat> | null): string {
  if (typeof value !== "number") return String(value);
  switch (normalizeFormat(f).num) {
    case "number2":
      return fixed2(value);
    case "percent":
      return `${parseFloat((value * 100).toFixed(4))}%`;
    case "currency":
      return value < 0 ? `-$${fixed2(-value)}` : `$${fixed2(value)}`;
    default:
      return String(value);
  }
}

/** The text used while editing a value, which reads back to the same value (percent cells keep their % sign). */
export function editValue(value: SheetCell, f: Partial<CellFormat> | null): string {
  if (typeof value === "number" && normalizeFormat(f).num === "percent") return `${parseFloat((value * 100).toFixed(10))}%`;
  return String(value);
}

export type OdfFiles = Record<string, Uint8Array>;

export function unpackOdf(bytes: ArrayBuffer): OdfFiles {
  return unzipSync(new Uint8Array(bytes));
}

/** Writes the zip back. The "mimetype" entry must come first and must not be compressed. */
export function packOdf(files: OdfFiles): ArrayBuffer {
  const entries: Zippable = {};
  if (files["mimetype"]) entries["mimetype"] = [files["mimetype"], { level: 0 }];
  for (const name of Object.keys(files)) {
    if (name !== "mimetype") entries[name] = files[name];
  }
  const out = zipSync(entries);
  return out.slice().buffer;
}

export function readXmlPart(files: OdfFiles, name: string): string {
  const data = files[name];
  if (!data) throw new Error(`The file is missing ${name}.`);
  return strFromU8(data);
}

export function writeXmlPart(files: OdfFiles, name: string, text: string): void {
  files[name] = strToU8(text);
}

export function parseXml(text: string): Document {
  const doc = new DOMParser().parseFromString(text, "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) {
    throw new Error("The spreadsheet's content could not be read.");
  }
  return doc;
}

export function serializeXml(doc: Document): string {
  return `<?xml version="1.0" encoding="UTF-8"?>\n${new XMLSerializer().serializeToString(doc.documentElement)}`;
}

/** Child elements with the given namespace and local name, in order. */
export function childrenOf(el: Element, ns: string, local: string): Element[] {
  const out: Element[] = [];
  Array.from(el.childNodes).forEach((node) => {
    if (node.nodeType === 1) {
      const child = node as Element;
      if (child.localName === local && child.namespaceURI === ns) out.push(child);
    }
  });
  return out;
}

function elementChildren(el: Element): Element[] {
  const out: Element[] = [];
  Array.from(el.childNodes).forEach((node) => {
    if (node.nodeType === 1) out.push(node as Element);
  });
  return out;
}

export function intAttr(el: Element, ns: string, local: string, fallback: number): number {
  const value = el.getAttributeNS(ns, local);
  if (value === null) return fallback;
  const n = parseInt(value, 10);
  return isNaN(n) ? fallback : n;
}

export type SheetCell = string | number | boolean;

/** Keeps the original XML elements, so a list of numbers can stand in for them in undo history. */
export class ElementRegistry {
  readonly list: Element[] = [];
  private readonly index = new Map<Element, number>();

  add(el: Element): number {
    const known = this.index.get(el);
    if (known !== undefined) return known;
    this.list.push(el);
    this.index.set(el, this.list.length - 1);
    return this.list.length - 1;
  }

  get(id: number | null): Element | null {
    return id === null ? null : this.list[id] ?? null;
  }
}

/** Text of a cell or paragraph, with line breaks and repeated spaces. */
function textOf(el: Element): string {
  const parts: string[] = [];
  Array.from(el.childNodes).forEach((node) => {
    if (node.nodeType === 3) {
      parts.push(node.nodeValue ?? "");
    } else if (node.nodeType === 1) {
      const child = node as Element;
      if (child.namespaceURI === NS.text && child.localName === "line-break") {
        parts.push("\n");
      } else if (child.namespaceURI === NS.text && child.localName === "s") {
        parts.push(" ".repeat(intAttr(child, NS.text, "c", 1)));
      } else {
        parts.push(textOf(child));
      }
    }
  });
  return parts.join("");
}

/** The value a cell shows, as the editor sees it. Numbers stay numbers. */
export function cellValue(el: Element | null): SheetCell {
  if (!el) return "";
  if (el.localName === "covered-table-cell") return "";
  const type = el.getAttributeNS(NS.office, "value-type");
  if (type === "float" || type === "percentage" || type === "currency") {
    const raw = el.getAttributeNS(NS.office, "value");
    const n = raw === null ? NaN : Number(raw);
    if (!isNaN(n)) return n;
  }
  if (type === "boolean") {
    return el.getAttributeNS(NS.office, "boolean-value") === "true";
  }
  const paragraphs = elementChildren(el).filter(
    (child) => child.namespaceURI === NS.text && (child.localName === "p" || child.localName === "h"),
  );
  if (paragraphs.length === 0) return textOf(el);
  return paragraphs.map((p) => textOf(p)).join("\n");
}

function cellHasContent(el: Element): boolean {
  return cellValue(el) !== "" || el.getAttributeNS(NS.table, "formula") !== null;
}

export interface SheetModel {
  name: string;
  table: Element;
  rows: SheetCell[][];
  /** For each cell, the registry id of its original XML element, or null for a new cell. */
  cellRefs: (number | null)[][];
  /** For each row, the registry id of its original row element, or null for a new row. */
  rowRefs: (number | null)[];
  /** The original row elements this sheet's rows replace when it is written. */
  consumed: Element[];
  /** True if any cell in the sheet's rows holds a formula. */
  hasFormulas: boolean;
  /** Width in pixels of each column (null where the file sets no width). Written back only if changed. */
  colWidths: (number | null)[];
  /** Height in pixels of each row (null where the file sets none). Written back only if changed. */
  rowHeights: (number | null)[];
  /** True for cells whose text wraps. Written back only if changed. */
  wraps: boolean[][];
  /** Each cell's formatting (null = plain). Written back only if changed. */
  formats: (CellFormat | null)[][];
}

/** Table rows, including rows inside header and row groups, in document order. */
function rowElements(parent: Element): Element[] {
  const out: Element[] = [];
  for (const child of elementChildren(parent)) {
    if (child.namespaceURI !== NS.table) continue;
    if (child.localName === "table-row") out.push(child);
    else if (["table-header-rows", "table-row-group", "table-rows"].includes(child.localName)) {
      out.push(...rowElements(child));
    }
  }
  return out;
}

function cellElements(row: Element): Element[] {
  return elementChildren(row).filter(
    (child) =>
      child.namespaceURI === NS.table &&
      (child.localName === "table-cell" || child.localName === "covered-table-cell"),
  );
}

/** Length in CSS pixels (96 per inch). Returns null for values it doesn't understand. */
function lengthToPx(value: string): number | null {
  const m = /^([\d.]+)\s*(in|cm|mm|pt|px)?$/.exec(value.trim());
  if (!m) return null;
  const n = parseFloat(m[1]);
  switch (m[2] ?? "in") {
    case "in":
      return n * 96;
    case "cm":
      return (n * 96) / 2.54;
    case "mm":
      return (n * 96) / 25.4;
    case "pt":
      return (n * 96) / 72;
    default:
      return n;
  }
}

/** Column widths (in pixels) of every named table-column style in the document. */
function styleWidthsIn(doc: Document): Map<string, number> {
  const map = new Map<string, number>();
  const styles = doc.getElementsByTagNameNS(NS.style, "style");
  for (let i = 0; i < styles.length; i++) {
    const style = styles[i];
    const name = style.getAttributeNS(NS.style, "name");
    if (!name) continue;
    const props = style.getElementsByTagNameNS(NS.style, "table-column-properties")[0] as Element | undefined;
    if (!props) continue;
    const px = lengthToPx(props.getAttributeNS(NS.style, "column-width") ?? "");
    if (px !== null) map.set(name, px);
  }
  return map;
}

function columnElements(table: Element): Element[] {
  return childrenOf(table, NS.table, "table-column");
}

/** The table-column element for each column, expanded from repeats, up to limit columns. */
function expandColumns(table: Element, limit: number): Element[] {
  const out: Element[] = [];
  for (const el of columnElements(table)) {
    const reps = intAttr(el, NS.table, "number-columns-repeated", 1);
    for (let j = 0; j < reps && out.length < limit; j++) out.push(el);
    if (out.length >= limit) break;
  }
  return out;
}

/** The width in pixels of each of the first count columns (null where the file sets no width). */
export function columnWidths(table: Element, count: number): (number | null)[] {
  const sw = styleWidthsIn(table.ownerDocument);
  const widths: (number | null)[] = expandColumns(table, count).map((el) => {
    const style = el.getAttributeNS(NS.table, "style-name");
    return style ? sw.get(style) ?? null : null;
  });
  while (widths.length < count) widths.push(null);
  return widths;
}

/** Returns the name of a table-column style with this width, creating it in the document if needed. */
function widthStyle(doc: Document, px: number): string {
  const name = `ocsvcol${Math.round(px)}`;
  if (styleWidthsIn(doc).has(name)) return name;
  const style = doc.createElementNS(NS.style, "style:style");
  style.setAttributeNS(NS.style, "style:name", name);
  style.setAttributeNS(NS.style, "style:family", "table-column");
  const props = doc.createElementNS(NS.style, "style:table-column-properties");
  props.setAttributeNS(NS.style, "style:column-width", `${(px / 96).toFixed(4)}in`);
  style.appendChild(props);
  const automatic = doc.getElementsByTagNameNS(NS.office, "automatic-styles")[0] as Element | undefined;
  if (!automatic) throw new Error("This file has no automatic styles section.");
  automatic.appendChild(style);
  return name;
}

/**
 * Writes changed column widths. Only runs when a width was changed, so other files are not touched.
 * Columns are regrouped into table-column elements, with the original style and default cell style kept.
 */
function rewriteColumns(doc: Document, model: SheetModel, width: number): void {
  const wanted = model.colWidths;
  const current = columnWidths(model.table, width);
  const changed = (c: number): boolean => {
    const w = wanted[c];
    if (w === null || w === undefined) return false;
    const old = current[c];
    return old === null || old === undefined || Math.abs(old - w) >= 0.5;
  };
  let any = false;
  for (let c = 0; c < width; c++) if (changed(c)) any = true;
  if (!any) return;

  const cols = columnElements(model.table);
  const total = cols.reduce((sum, el) => sum + intAttr(el, NS.table, "number-columns-repeated", 1), 0);
  const count = Math.max(width, total);
  const originals = expandColumns(model.table, count);

  const plan: { src: Element | null; style: string | null; count: number }[] = [];
  for (let c = 0; c < count; c++) {
    const src = originals[c] ?? null;
    let style = src ? src.getAttributeNS(NS.table, "style-name") || null : null;
    if (c < width && changed(c)) style = widthStyle(doc, wanted[c] as number);
    const last = plan[plan.length - 1];
    if (last && last.src === src && last.style === style) {
      last.count++;
    } else {
      plan.push({ src, style, count: 1 });
    }
  }

  const anchor = cols[0] ?? model.consumed[0] ?? null;
  const parent = anchor ? (anchor.parentNode as Element) : model.table;
  for (const p of plan) {
    const el = p.src
      ? (p.src.cloneNode(false) as Element)
      : doc.createElementNS(NS.table, "table:table-column");
    el.removeAttributeNS(NS.table, "number-columns-repeated");
    if (p.style) el.setAttributeNS(NS.table, "table:style-name", p.style);
    else el.removeAttributeNS(NS.table, "style-name");
    if (p.count > 1) el.setAttributeNS(NS.table, "table:number-columns-repeated", String(p.count));
    parent.insertBefore(el, anchor);
  }
  for (const old of cols) old.parentNode?.removeChild(old);
}

/** Row heights (in pixels) of every named table-row style in the document. */
function styleRowHeightsIn(doc: Document): Map<string, number> {
  const map = new Map<string, number>();
  const styles = doc.getElementsByTagNameNS(NS.style, "style");
  for (let i = 0; i < styles.length; i++) {
    const style = styles[i];
    const name = style.getAttributeNS(NS.style, "name");
    if (!name) continue;
    const props = style.getElementsByTagNameNS(NS.style, "table-row-properties")[0] as Element | undefined;
    if (!props) continue;
    const px = lengthToPx(props.getAttributeNS(NS.style, "row-height") ?? "");
    if (px !== null) map.set(name, px);
  }
  return map;
}

function heightOf(row: Element, map: Map<string, number>): number | null {
  const style = row.getAttributeNS(NS.table, "style-name");
  return style ? map.get(style) ?? null : null;
}

/** Adds a style to the document's automatic styles. */
function addAutomaticStyle(
  doc: Document,
  name: string,
  family: string,
  propsName: string,
  attrs: [string, string][],
): void {
  const style = doc.createElementNS(NS.style, "style:style");
  style.setAttributeNS(NS.style, "style:name", name);
  style.setAttributeNS(NS.style, "style:family", family);
  const props = doc.createElementNS(NS.style, "style:" + propsName);
  for (const [key, value] of attrs) props.setAttributeNS(NS.style, "style:" + key, value);
  style.appendChild(props);
  const automatic = doc.getElementsByTagNameNS(NS.office, "automatic-styles")[0] as Element | undefined;
  if (!automatic) throw new Error("This file has no automatic styles section.");
  automatic.appendChild(style);
}

/** Returns the name of a table-row style with this height, creating it if needed. */
function rowStyle(doc: Document, px: number): string {
  const name = "ocsvrow" + Math.round(px);
  if (styleRowHeightsIn(doc).has(name)) return name;
  addAutomaticStyle(doc, name, "table-row", "table-row-properties", [
    ["row-height", (px / 96).toFixed(4) + "in"],
    ["use-optimal-row-height", "false"],
  ]);
  return name;
}

/** Sets the row's style to the wanted height, only if it differs from the original row. */
function applyRowHeight(doc: Document, row: Element, original: Element | null, wanted: number | null): void {
  if (wanted === null || wanted === undefined) return;
  const old = original ? heightOf(original, styleRowHeightsIn(doc)) : null;
  if (old !== null && Math.abs(old - wanted) < 0.5) return;
  row.setAttributeNS(NS.table, "table:style-name", rowStyle(doc, wanted));
}

/** Names of the table-cell styles that wrap text. */
function wrappedStyleNames(doc: Document): Set<string> {
  const set = new Set<string>();
  const styles = doc.getElementsByTagNameNS(NS.style, "style");
  for (let i = 0; i < styles.length; i++) {
    const style = styles[i];
    const name = style.getAttributeNS(NS.style, "name");
    if (!name) continue;
    const props = style.getElementsByTagNameNS(NS.style, "table-cell-properties")[0] as Element | undefined;
    if (props && props.getAttributeNS(NS.fo, "wrap-option") === "wrap") set.add(name);
  }
  return set;
}

function findStyle(doc: Document, name: string): Element | null {
  const styles = doc.getElementsByTagNameNS(NS.style, "style");
  for (let i = 0; i < styles.length; i++) {
    const style = styles[i];
    if (style.getAttributeNS(NS.style, "name") === name) return style;
  }
  return null;
}

function automaticStyles(doc: Document): Element {
  const automatic = doc.getElementsByTagNameNS(NS.office, "automatic-styles")[0];
  if (!automatic) throw new Error("This file has no automatic styles section.");
  return automatic;
}

/** A data (number) style by name, from the automatic styles. */
function findDataStyle(doc: Document, name: string): Element | null {
  const auto = doc.getElementsByTagNameNS(NS.office, "automatic-styles")[0];
  if (!auto) return null;
  for (const el of elementChildren(auto)) {
    if (el.namespaceURI === NS.number && el.getAttributeNS(NS.style, "name") === name) return el;
  }
  return null;
}

function numFormatOf(doc: Document, dataStyle: string | null): NumFormat {
  if (!dataStyle) return "general";
  const el = findDataStyle(doc, dataStyle);
  if (!el) return "other";
  if (el.localName === "percentage-style") return "percent";
  if (el.localName === "currency-style") return "currency";
  if (el.localName === "number-style") {
    const number = el.getElementsByTagNameNS(NS.number, "number")[0];
    if (number && number.getAttributeNS(NS.number, "decimal-places") === "2" && elementChildren(el).length === 1) return "number2";
  }
  return "other";
}

function hexOrNull(value: string | null): string | null {
  return value && /^#[0-9a-fA-F]{6}$/.test(value) ? value.toLowerCase() : null;
}

/** The formatting a cell has in the file. */
export function cellFormatOf(doc: Document, cell: Element | null, cache?: Map<string, CellFormat>): CellFormat {
  const name = cell?.getAttributeNS(NS.table, "style-name") || "";
  if (!name) return normalizeFormat(null);
  const known = cache?.get(name);
  if (known) return known;
  const style = findStyle(doc, name);
  const f = normalizeFormat(null);
  if (style) {
    const text = style.getElementsByTagNameNS(NS.style, "text-properties")[0];
    if (text) {
      const weight = text.getAttributeNS(NS.fo, "font-weight");
      f.bold = weight === "bold" || (!!weight && /^\d+$/.test(weight) && parseInt(weight, 10) >= 600);
      const fstyle = text.getAttributeNS(NS.fo, "font-style");
      f.italic = fstyle === "italic" || fstyle === "oblique";
      f.color = hexOrNull(text.getAttributeNS(NS.fo, "color"));
    }
    const cellProps = style.getElementsByTagNameNS(NS.style, "table-cell-properties")[0];
    if (cellProps) f.bg = hexOrNull(cellProps.getAttributeNS(NS.fo, "background-color"));
    f.num = numFormatOf(doc, style.getAttributeNS(NS.style, "data-style-name"));
  }
  cache?.set(name, f);
  return f;
}

/** Adds (once) the data style for one of the editor's number formats, and returns its name. */
function ensureDataStyle(doc: Document, num: NumFormat): string | null {
  const names: Partial<Record<NumFormat, string>> = { number2: "ocsvN2", percent: "ocsvNP", currency: "ocsvNC" };
  const name = names[num];
  if (!name) return null;
  if (findDataStyle(doc, name)) return name;
  const tag = num === "percent" ? "number:percentage-style" : num === "currency" ? "number:currency-style" : "number:number-style";
  const style = doc.createElementNS(NS.number, tag);
  style.setAttributeNS(NS.style, "style:name", name);
  if (num === "currency") {
    const symbol = doc.createElementNS(NS.number, "number:currency-symbol");
    symbol.setAttributeNS(NS.number, "number:language", "en");
    symbol.setAttributeNS(NS.number, "number:country", "US");
    symbol.appendChild(doc.createTextNode("$"));
    style.appendChild(symbol);
  }
  const number = doc.createElementNS(NS.number, "number:number");
  const places = num === "percent" ? "0" : "2";
  number.setAttributeNS(NS.number, "number:decimal-places", places);
  number.setAttributeNS(NS.number, "number:min-decimal-places", places);
  number.setAttributeNS(NS.number, "number:min-integer-digits", "1");
  if (num !== "percent") number.setAttributeNS(NS.number, "number:grouping", "true");
  style.appendChild(number);
  if (num === "percent") {
    const pct = doc.createElementNS(NS.number, "number:text");
    pct.appendChild(doc.createTextNode("%"));
    style.appendChild(pct);
  }
  automaticStyles(doc).appendChild(style);
  return name;
}

const formatStyleNames = new WeakMap<Document, Map<string, string>>();

/**
 * Gives a cell the wanted formatting by switching it to a copy of its current style with the changes made.
 * Number cells also get the matching value type, and their shown text is updated.
 */
function applyCellFormat(doc: Document, cell: Element, f: CellFormat): void {
  const base = cell.getAttributeNS(NS.table, "style-name") || "";
  const key = `${base}|${f.bold}|${f.italic}|${f.color}|${f.bg}|${f.num}`;
  let cache = formatStyleNames.get(doc);
  if (!cache) {
    cache = new Map();
    formatStyleNames.set(doc, cache);
  }
  let name = cache.get(key);
  if (!name) {
    let n = cache.size + 1;
    while (findStyle(doc, `ocsvfmt${n}`)) n++;
    name = `ocsvfmt${n}`;
    const src = base ? findStyle(doc, base) : null;
    const style = src ? (src.cloneNode(true) as Element) : doc.createElementNS(NS.style, "style:style");
    style.setAttributeNS(NS.style, "style:name", name);
    if (!src) style.setAttributeNS(NS.style, "style:family", "table-cell");
    const child = (local: string): Element => {
      let el = style.getElementsByTagNameNS(NS.style, local)[0];
      if (!el) {
        el = doc.createElementNS(NS.style, `style:${local}`);
        style.appendChild(el);
      }
      return el;
    };
    const cellProps = child("table-cell-properties");
    cellProps.setAttributeNS(NS.fo, "fo:background-color", f.bg ?? "transparent");
    const text = child("text-properties");
    for (const [ns, q] of [
      [NS.fo, "fo:font-weight"],
      [NS.style, "style:font-weight-asian"],
      [NS.style, "style:font-weight-complex"],
    ]) text.setAttributeNS(ns, q, f.bold ? "bold" : "normal");
    for (const [ns, q] of [
      [NS.fo, "fo:font-style"],
      [NS.style, "style:font-style-asian"],
      [NS.style, "style:font-style-complex"],
    ]) text.setAttributeNS(ns, q, f.italic ? "italic" : "normal");
    if (f.color) text.setAttributeNS(NS.fo, "fo:color", f.color);
    else text.removeAttributeNS(NS.fo, "color");
    if (f.num !== "other") {
      const data = ensureDataStyle(doc, f.num);
      if (data) style.setAttributeNS(NS.style, "style:data-style-name", data);
      else style.removeAttributeNS(NS.style, "data-style-name");
    }
    automaticStyles(doc).appendChild(style);
    cache.set(key, name);
  }
  cell.setAttributeNS(NS.table, "table:style-name", name);

  const value = cellValue(cell);
  if (typeof value === "number" && f.num !== "other") {
    const type = f.num === "percent" ? "percentage" : f.num === "currency" ? "currency" : "float";
    cell.setAttributeNS(NS.office, "office:value-type", type);
    if (type === "currency") cell.setAttributeNS(NS.office, "office:currency", "USD");
    else cell.removeAttributeNS(NS.office, "currency");
    if (cell.getAttributeNS(NS.table, "formula") === null) {
      while (cell.firstChild) cell.removeChild(cell.firstChild);
      appendParagraph(doc, cell, displayValue(value, f));
    }
  }
}

/**
 * Makes a cell wrap (or stop wrapping). A wrapping style is a copy of the cell's own style with wrap turned on,
 * named "ocsvwrap-<original style>", so the original formatting is kept and can be restored.
 */
function setCellWrap(doc: Document, cell: Element, wrap: boolean): void {
  const current = cell.getAttributeNS(NS.table, "style-name") || null;
  const wrapped = current !== null && wrappedStyleNames(doc).has(current);
  if (wrap === wrapped) return;
  const prefix = "ocsvwrap-";
  if (!wrap) {
    if (current !== null && current.indexOf(prefix) === 0) {
      const base = current.slice(prefix.length);
      if (base) cell.setAttributeNS(NS.table, "table:style-name", base);
      else cell.removeAttributeNS(NS.table, "style-name");
      return;
    }
    // A wrapping style from the file (or from formatting): use a copy with wrapping turned off.
    const name = `ocsvnowrap-${current ?? ""}`;
    if (!findStyle(doc, name) && current) {
      const style = (findStyle(doc, current) as Element).cloneNode(true) as Element;
      style.setAttributeNS(NS.style, "style:name", name);
      const props = style.getElementsByTagNameNS(NS.style, "table-cell-properties")[0];
      if (props) props.setAttributeNS(NS.fo, "fo:wrap-option", "no-wrap");
      automaticStyles(doc).appendChild(style);
    }
    cell.setAttributeNS(NS.table, "table:style-name", name);
    return;
  }
  const name = prefix + (current ?? "");
  if (!findStyle(doc, name)) {
    const src = current ? findStyle(doc, current) : null;
    const style = src ? (src.cloneNode(true) as Element) : doc.createElementNS(NS.style, "style:style");
    style.setAttributeNS(NS.style, "style:name", name);
    if (!src) style.setAttributeNS(NS.style, "style:family", "table-cell");
    let props = style.getElementsByTagNameNS(NS.style, "table-cell-properties")[0] as Element | undefined;
    if (!props) {
      props = doc.createElementNS(NS.style, "style:table-cell-properties");
      style.appendChild(props);
    }
    props.setAttributeNS(NS.fo, "fo:wrap-option", "wrap");
    const automatic = doc.getElementsByTagNameNS(NS.office, "automatic-styles")[0] as Element | undefined;
    if (!automatic) throw new Error("This file has no automatic styles section.");
    automatic.appendChild(style);
  }
  cell.setAttributeNS(NS.table, "table:style-name", name);
}

/**
 * Reads a sheet into a grid. Rows and columns after the last one with content are not expanded,
 * so large empty areas in a file stay as they are.
 */
export function readSheet(name: string, table: Element, registry: ElementRegistry): SheetModel {
  const allRows = rowElements(table);
  let lastContent = -1;
  allRows.forEach((row, i) => {
    if (cellElements(row).some((cell) => cellHasContent(cell))) lastContent = i;
  });
  const consumedCount = lastContent >= 0 ? lastContent + 1 : Math.min(1, allRows.length);
  const consumed = allRows.slice(0, consumedCount);

  // Find the width: the last column with content in any consumed row.
  let width = 1;
  for (const row of consumed) {
    let col = 0;
    for (const cell of cellElements(row)) {
      const reps = intAttr(cell, NS.table, "number-columns-repeated", 1);
      if (cellHasContent(cell)) width = Math.max(width, col + reps);
      col += reps;
    }
  }

  let hasFormulas = false;
  const rows: SheetCell[][] = [];
  const cellRefs: (number | null)[][] = [];
  const rowRefs: (number | null)[] = [];
  const rowHeights: (number | null)[] = [];
  const wraps: boolean[][] = [];
  const formats: (CellFormat | null)[][] = [];
  const formatCache = new Map<string, CellFormat>();
  const wrapStyles = wrappedStyleNames(table.ownerDocument);
  const heightMap = styleRowHeightsIn(table.ownerDocument);
  for (const row of consumed) {
    const reps = Math.min(intAttr(row, NS.table, "number-rows-repeated", 1), 10000);
    const values: SheetCell[] = new Array<SheetCell>(width).fill("");
    const refs: (number | null)[] = new Array<number | null>(width).fill(null);
    const wrapRow: boolean[] = new Array<boolean>(width).fill(false);
    const formatRow: (CellFormat | null)[] = new Array<CellFormat | null>(width).fill(null);
    let col = 0;
    for (const cell of cellElements(row)) {
      const colReps = intAttr(cell, NS.table, "number-columns-repeated", 1);
      for (let j = 0; j < colReps && col < width; j++, col++) {
        values[col] = cellValue(cell);
        refs[col] = registry.add(cell);
        wrapRow[col] = !!cell.getAttributeNS(NS.table, "style-name") && wrapStyles.has(cell.getAttributeNS(NS.table, "style-name") as string);
        if (cell.getAttributeNS(NS.table, "formula") !== null) hasFormulas = true;
        const fmt = cellFormatOf(table.ownerDocument, cell, formatCache);
        formatRow[col] = sameFormat(fmt, null) ? null : fmt;
      }
      if (col >= width) break;
    }
    const rowId = registry.add(row);
    for (let k = 0; k < reps; k++) {
      rows.push([...values]);
      cellRefs.push([...refs]);
      rowRefs.push(rowId);
      rowHeights.push(heightOf(row, heightMap));
      wraps.push([...wrapRow]);
      formats.push([...formatRow]);
    }
  }
  if (rows.length === 0) {
    rows.push(new Array<SheetCell>(width).fill(""));
    cellRefs.push(new Array<number | null>(width).fill(null));
    rowRefs.push(null);
    rowHeights.push(null);
    wraps.push(new Array<boolean>(width).fill(false));
    formats.push(new Array<CellFormat | null>(width).fill(null));
  }

  const colWidths = columnWidths(table, width);
  return { name, table, rows, cellRefs, rowRefs, consumed, hasFormulas, colWidths, rowHeights, wraps, formats };
}

/** Finds the spreadsheet tables (sheets) in a parsed content.xml. */
export function findSheetTables(doc: Document): Element[] {
  const root = doc.documentElement;
  const body = childrenOf(root, NS.office, "body")[0];
  const spreadsheet = body ? childrenOf(body, NS.office, "spreadsheet")[0] : undefined;
  if (!spreadsheet) throw new Error("This file is not a spreadsheet.");
  return childrenOf(spreadsheet, NS.table, "table");
}

function emitCell(doc: Document, ref: Element | null, value: SheetCell, wrap: boolean, format: CellFormat | null): Element {
  const cell = emitCellValue(doc, ref, value, wrap);
  if (!sameFormat(format, cellFormatOf(doc, ref))) applyCellFormat(doc, cell, normalizeFormat(format));
  return cell;
}

function emitCellValue(doc: Document, ref: Element | null, value: SheetCell, wrap: boolean): Element {
  if (ref && value === cellValue(ref)) {
    // Unchanged: keep the original cell exactly, including its formula and rich text.
    const copy = ref.cloneNode(true) as Element;
    copy.removeAttributeNS(NS.table, "number-columns-repeated");
    setCellWrap(doc, copy, wrap);
    return copy;
  }

  const cell = doc.createElementNS(NS.table, "table:table-cell");
  if (ref) {
    const style = ref.getAttributeNS(NS.table, "style-name");
    if (style) cell.setAttributeNS(NS.table, "table:style-name", style);
  }
  setCellWrap(doc, cell, wrap);
  if (value === "") return cell;

  if (typeof value === "number") {
    // Keep a percent or currency cell's type when only its number changes.
    const oldType = ref?.getAttributeNS(NS.office, "value-type") ?? null;
    const type = oldType === "percentage" || oldType === "currency" ? oldType : "float";
    cell.setAttributeNS(NS.office, "office:value-type", type);
    const currency = ref?.getAttributeNS(NS.office, "currency");
    if (type === "currency" && currency) cell.setAttributeNS(NS.office, "office:currency", currency);
    cell.setAttributeNS(NS.office, "office:value", String(value));
    appendParagraph(doc, cell, displayValue(value, ref ? cellFormatOf(doc, ref) : null));
  } else if (typeof value === "boolean") {
    cell.setAttributeNS(NS.office, "office:value-type", "boolean");
    cell.setAttributeNS(NS.office, "office:boolean-value", value ? "true" : "false");
    appendParagraph(doc, cell, value ? "TRUE" : "FALSE");
  } else {
    cell.setAttributeNS(NS.office, "office:value-type", "string");
    appendParagraph(doc, cell, value);
  }
  return cell;
}

function appendParagraph(doc: Document, cell: Element, text: string): void {
  const p = doc.createElementNS(NS.text, "text:p");
  text.split("\n").forEach((line, i) => {
    if (i > 0) p.appendChild(doc.createElementNS(NS.text, "text:line-break"));
    if (line) p.appendChild(doc.createTextNode(line));
  });
  cell.appendChild(p);
}

/**
 * Replaces the sheet's rows in the document with the rows in the model.
 * Call once per save; afterwards the model's consumed rows are the new ones.
 */
export function writeSheet(doc: Document, model: SheetModel, registry: ElementRegistry): void {
  const width = Math.max(1, ...model.rows.map((row) => row.length));
  const newRows: Element[] = [];

  model.rows.forEach((values, r) => {
    const rowRef = registry.get(model.rowRefs[r] ?? null);
    const row = rowRef
      ? (rowRef.cloneNode(false) as Element)
      : doc.createElementNS(NS.table, "table:table-row");
    row.removeAttributeNS(NS.table, "number-rows-repeated");
    applyRowHeight(doc, row, rowRef, model.rowHeights[r] ?? null);
    for (let c = 0; c < width; c++) {
      const ref = registry.get(model.cellRefs[r]?.[c] ?? null);
      row.appendChild(emitCell(doc, ref, values[c] ?? "", model.wraps[r]?.[c] === true, model.formats?.[r]?.[c] ?? null));
    }
    newRows.push(row);
  });

  rewriteColumns(doc, model, width);
  const anchor = model.consumed[0] ?? null;
  const parent = anchor ? (anchor.parentNode as Element) : model.table;
  for (const row of newRows) {
    parent.insertBefore(row, anchor);
  }
  for (const old of model.consumed) {
    old.parentNode?.removeChild(old);
  }
  model.consumed = newRows;
}
