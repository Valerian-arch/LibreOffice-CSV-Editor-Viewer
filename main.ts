import { normalizePath, Notice, Plugin, TFolder, WorkspaceLeaf } from "obsidian";
import blankOds from "./templates/blank.ods";
import blankOdt from "./templates/blank.odt";
import { CsvView, VIEW_TYPE_CSV } from "./csv";
import { OdsView, unsavedPaths, VIEW_TYPE_ODS } from "./ods";
import { OdtView, VIEW_TYPE_ODT } from "./odt-view";
import { registerEmbeds } from "./embed";
import { FileSearchModal } from "./search";
import { applyFontSize, DEFAULT_SETTINGS, OcsvSettings, OcsvSettingTab, settings } from "./settings";

export default class LibreOfficeCsvEditorViewerPlugin extends Plugin {
  async onload() {
    Object.assign(settings, DEFAULT_SETTINGS, ((await this.loadData()) ?? {}) as Partial<OcsvSettings>);
    applyFontSize();
    this.addSettingTab(new OcsvSettingTab(this.app, this));

    this.registerView(VIEW_TYPE_CSV, (leaf: WorkspaceLeaf) => new CsvView(leaf));
    this.registerExtensions(["csv", "tsv"], VIEW_TYPE_CSV);

    this.registerView(VIEW_TYPE_ODS, (leaf: WorkspaceLeaf) => new OdsView(leaf));
    this.registerExtensions(["ods"], VIEW_TYPE_ODS);

    this.registerView(VIEW_TYPE_ODT, (leaf: WorkspaceLeaf) => new OdtView(leaf));
    this.registerExtensions(["odt"], VIEW_TYPE_ODT);

    // Warn before Obsidian quits while spreadsheet or document edits are unsaved. Closing a single tab can't be blocked
    // by a plugin, so closed tabs keep their edits in memory instead (see ods.ts).
    this.registerDomEvent(window, "beforeunload", (evt: BeforeUnloadEvent) => {
      if (unsavedPaths.size === 0) return;
      evt.preventDefault();
    });

    registerEmbeds(this);

    this.addCommand({
      id: "search-in-files",
      name: "Search in spreadsheets and documents",
      callback: () => new FileSearchModal(this.app).open(),
    });

    this.registerEvent(
      this.app.workspace.on("file-menu", (menu, file) => {
        if (!(file instanceof TFolder)) return;
        menu.addItem((item) =>
          item
            .setTitle("New CSV")
            .setIcon("table")
            .onClick(() => this.createFileIn(file, "Untitled", "csv", "")),
        );
        menu.addItem((item) =>
          item
            .setTitle("New spreadsheet (.ods)")
            .setIcon("sheet")
            .onClick(() => this.createFileIn(file, "Untitled", "ods", blankOds)),
        );
        menu.addItem((item) =>
          item
            .setTitle("New document (.odt)")
            .setIcon("file-text")
            .onClick(() => this.createFileIn(file, "Untitled", "odt", blankOdt)),
        );
      }),
    );
  }

  onunload(): void {
    activeDocument.body.setCssProps({ "--ocsv-font-size": "" });
  }

  async saveSettings(): Promise<void> {
    await this.saveData(settings);
  }

  /** Creates a new file in the folder, then opens it. Text content uses vault.create, bytes use createBinary. */
  private async createFileIn(folder: TFolder, base: string, ext: string, content: string | Uint8Array): Promise<void> {
    const path = this.uniquePath(folder, base, ext);
    try {
      const file =
        typeof content === "string"
          ? await this.app.vault.create(path, content)
          : await this.app.vault.createBinary(path, content.slice().buffer);
      await this.app.workspace.getLeaf(true).openFile(file);
    } catch (err) {
      new Notice(`Could not create ${ext.toUpperCase()} file: ${String(err)}`);
    }
  }

  /** Returns a path in the folder that does not exist yet, e.g. "Untitled.csv", "Untitled 1.csv". */
  private uniquePath(folder: TFolder, base: string, ext: string): string {
    const join = (name: string) => normalizePath(folder.isRoot() ? name : `${folder.path}/${name}`);
    let candidate = join(`${base}.${ext}`);
    let n = 1;
    while (this.app.vault.getAbstractFileByPath(candidate)) {
      candidate = join(`${base} ${n}.${ext}`);
      n++;
    }
    return candidate;
  }
}
