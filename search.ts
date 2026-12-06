import { App, Modal, TFile } from "obsidian";
import { unzipSync, strFromU8 } from "fflate";

const SEARCH_EXTENSIONS = ["csv", "tsv", "ods", "odt"];
const MAX_FILES_SHOWN = 50;
const SNIPPETS_PER_FILE = 3;

/** Text of each file, kept until the file changes. */
const textCache = new Map<string, { mtime: number; text: string }>();

function decodeEntities(text: string): string {
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_m, n: string) => String.fromCodePoint(parseInt(n, 10)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, n: string) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/&amp;/g, "&");
}

/** The visible text of an .ods or .odt file's content.xml: one line per paragraph or cell. */
export function odfText(contentXml: string): string {
  const text = contentXml
    .replace(/<text:s(?:\s+text:c="(\d+)")?\s*\/>/g, (_m, c?: string) => " ".repeat(c ? parseInt(c, 10) : 1))
    .replace(/<text:tab\s*\/>/g, "\t")
    .replace(/<text:line-break\s*\/>/g, "\n")
    .replace(/<\/text:(p|h)>/g, "\n")
    .replace(/<[^>]+>/g, "");
  return decodeEntities(text);
}

async function fileText(app: App, file: TFile): Promise<string> {
  const known = textCache.get(file.path);
  if (known && known.mtime === file.stat.mtime) return known.text;
  let text: string;
  if (file.extension === "ods" || file.extension === "odt") {
    const zip = unzipSync(new Uint8Array(await app.vault.readBinary(file)), { filter: (f) => f.name === "content.xml" });
    text = zip["content.xml"] ? odfText(strFromU8(zip["content.xml"])) : "";
  } else {
    text = await app.vault.cachedRead(file);
  }
  textCache.set(file.path, { mtime: file.stat.mtime, text });
  return text;
}

/** Finds the query (not case-sensitive) in the text and returns short snippets around each match. */
export function snippets(text: string, query: string, limit: number): { before: string; match: string; after: string }[] {
  const out: { before: string; match: string; after: string }[] = [];
  const lower = text.toLowerCase();
  const q = query.toLowerCase();
  let from = 0;
  while (out.length < limit) {
    const i = lower.indexOf(q, from);
    if (i < 0) break;
    const clean = (s: string) => s.replace(/\s+/g, " ");
    out.push({
      before: clean(text.slice(Math.max(0, i - 40), i)),
      match: text.slice(i, i + q.length),
      after: clean(text.slice(i + q.length, i + q.length + 40)),
    });
    from = i + q.length;
  }
  return out;
}

/** Search box for the text inside .csv, .tsv, .ods and .odt files, which Obsidian's own search doesn't read. */
export class FileSearchModal extends Modal {
  private runId = 0;
  private timer = 0;

  onOpen(): void {
    this.titleEl.setText("Search in spreadsheets and documents");
    const input = this.contentEl.createEl("input", {
      type: "text",
      cls: "ocsv-prompt-input",
      attr: { placeholder: "Text to find in .csv, .tsv, .ods and .odt files" },
    });
    const status = this.contentEl.createDiv({ cls: "ocsv-search-status" });
    const results = this.contentEl.createDiv({ cls: "ocsv-search-results" });
    input.addEventListener("input", () => {
      window.clearTimeout(this.timer);
      this.timer = window.setTimeout(() => void this.run(input.value.trim(), status, results), 300);
    });
    window.setTimeout(() => input.focus(), 0);
  }

  onClose(): void {
    window.clearTimeout(this.timer);
    this.runId++;
    this.contentEl.empty();
  }

  private async run(query: string, status: HTMLElement, results: HTMLElement): Promise<void> {
    const id = ++this.runId;
    results.empty();
    if (query.length < 2) {
      status.setText(query ? "Type at least 2 characters." : "");
      return;
    }
    const files = this.app.vault.getFiles().filter((f) => SEARCH_EXTENSIONS.includes(f.extension.toLowerCase()));
    status.setText(`Searching ${files.length} files…`);
    let found = 0;
    for (const file of files) {
      let text: string;
      try {
        text = await fileText(this.app, file);
      } catch {
        continue;
      }
      if (id !== this.runId) return; // a newer search started
      const hits = snippets(text, query, SNIPPETS_PER_FILE);
      if (hits.length === 0) continue;
      found++;
      const item = results.createDiv({ cls: "ocsv-search-result" });
      item.createDiv({ cls: "ocsv-search-file", text: file.path });
      for (const hit of hits) {
        const line = item.createDiv({ cls: "ocsv-search-snippet" });
        line.createSpan({ text: hit.before });
        line.createEl("mark", { text: hit.match });
        line.createSpan({ text: hit.after });
      }
      item.addEventListener("click", () => {
        this.close();
        void this.app.workspace.getLeaf(false).openFile(file);
      });
      if (found >= MAX_FILES_SHOWN) break;
    }
    if (id !== this.runId) return;
    status.setText(found === 0 ? "No matches." : found >= MAX_FILES_SHOWN ? `Showing the first ${MAX_FILES_SHOWN} files.` : `${found} ${found === 1 ? "file" : "files"}`);
  }
}
