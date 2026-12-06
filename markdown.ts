import { htmlToMarkdown } from "obsidian";

/**
 * Turns the document editor's content into Markdown.
 * Works on a copy: formatting shown through CSS (bold, italic, strikethrough, highlight) is turned into tags that
 * Obsidian's converter understands, links get their address back, and read-only boxes become text.
 */
export function editorToMarkdown(editor: HTMLElement): string {
  const copy = editor.cloneNode(true) as HTMLElement;
  const doc = copy.ownerDocument;

  // Hidden markers, images and notes: drop markers, keep a short placeholder for images, cite notes.
  copy.querySelectorAll(".ocsv-odt-hidden").forEach((el) => el.remove());
  copy.querySelectorAll(".ocsv-odt-frame").forEach((el) => el.replaceWith(doc.createTextNode("(image)")));
  copy.querySelectorAll(".ocsv-odt-note").forEach((el) => el.replaceWith(doc.createTextNode(`[^${el.textContent ?? ""}]`)));
  copy.querySelectorAll(".ocsv-odt-atom").forEach((el) => el.replaceWith(doc.createTextNode(el.textContent ?? "")));

  // Read-only blocks: tables stay tables, anything else becomes a paragraph of its text.
  copy.querySelectorAll(".ocsv-odt-locked").forEach((el) => {
    const table = el.querySelector("table");
    if (table) {
      el.replaceWith(table);
    } else {
      const p = createEl("p");
      const body = el.lastElementChild;
      p.textContent = body && !body.classList.contains("ocsv-odt-locked-label") ? body.textContent ?? "" : "";
      el.replaceWith(p);
    }
  });

  copy.querySelectorAll("a[data-href]").forEach((a) => a.setAttribute("href", a.getAttribute("data-href") ?? ""));

  // Spans styled as bold/italic/struck/highlighted: wrap their content in the matching tags.
  copy.querySelectorAll<HTMLElement>("[style]").forEach((el) => {
    const css = el.style;
    const wrap = (tag: string) => {
      const w = createEl(tag as keyof HTMLElementTagNameMap);
      while (el.firstChild) w.appendChild(el.firstChild);
      el.appendChild(w);
    };
    if (/^h[1-6]$/i.test(el.tagName)) return;
    if (css.fontWeight === "bold" || Number(css.fontWeight) >= 600) wrap("strong");
    if (css.fontStyle === "italic") wrap("em");
    if (css.textDecorationLine.includes("line-through")) wrap("del");
    if (css.backgroundColor && !el.hasAttribute("data-ocsv-nobg") && css.backgroundColor !== "transparent") wrap("mark");
  });

  let md = htmlToMarkdown(copy);
  // Obsidian's highlight syntax.
  md = md.replace(/<mark>([\s\S]*?)<\/mark>/g, "==$1==");
  return md.replace(/\n{3,}/g, "\n\n").trim() + "\n";
}
