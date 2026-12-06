import { App, Plugin, PluginSettingTab, Setting } from "obsidian";

export type CsvDelimiterSetting = "auto" | "," | ";" | "\t";

export interface OcsvSettings {
  /** Minutes before unsaved .ods/.odt changes are saved automatically. 0 = off. */
  autoSaveMinutes: number;
  /** Separator for .csv files. .tsv files always use tabs. */
  csvDelimiter: CsvDelimiterSetting;
  /** The first CSV row is a header: sorting keeps it on top, and it labels the sort menu. */
  csvHeaderRow: boolean;
  /** Freeze the first row of CSV files when they open. */
  csvFreezeHeader: boolean;
  /** Font size in pixels for the editors. 0 = the theme's size. */
  fontSize: number;
}

export const DEFAULT_SETTINGS: OcsvSettings = {
  autoSaveMinutes: 0,
  csvDelimiter: "auto",
  csvHeaderRow: true,
  csvFreezeHeader: false,
  fontSize: 0,
};

/** The current settings, shared by every view. Loaded by the plugin on start. */
export const settings: OcsvSettings = { ...DEFAULT_SETTINGS };

/** Applies the font size to the editors through a CSS variable. */
export function applyFontSize(): void {
  activeDocument.body.setCssProps({ "--ocsv-font-size": settings.fontSize > 0 ? `${settings.fontSize}px` : "" });
}

export class OcsvSettingTab extends PluginSettingTab {
  constructor(
    app: App,
    private readonly plugin: Plugin & { saveSettings(): Promise<void> },
  ) {
    super(app, plugin);
  }

  display(): void {
    const { containerEl } = this;
    containerEl.empty();

    new Setting(containerEl)
      .setName("Auto-save spreadsheets and documents")
      .setDesc("Saves .ods and .odt files automatically once changes are this old. CSV files always save automatically.")
      .addDropdown((dropdown) => {
        dropdown
          .addOption("0", "Off")
          .addOption("1", "After 1 minute")
          .addOption("2", "After 2 minutes")
          .addOption("5", "After 5 minutes")
          .addOption("10", "After 10 minutes")
          .setValue(String(settings.autoSaveMinutes))
          .onChange(async (value) => {
            settings.autoSaveMinutes = Number(value);
            await this.plugin.saveSettings();
          });
      });

    new Setting(containerEl)
      .setName("CSV separator")
      .setDesc("The character between columns in .csv files. Auto-detect looks at the first lines of the file. .tsv files always use tabs.")
      .addDropdown((dropdown) => {
        dropdown
          .addOption("auto", "Auto-detect")
          .addOption(",", "Comma")
          .addOption(";", "Semicolon")
          .addOption("\t", "Tab")
          .setValue(settings.csvDelimiter)
          .onChange(async (value) => {
            settings.csvDelimiter = value as CsvDelimiterSetting;
            await this.plugin.saveSettings();
          });
      });

    new Setting(containerEl)
      .setName("First CSV row is a header")
      .setDesc("Sorting keeps the first row at the top, and its text names the columns in the sort menu.")
      .addToggle((toggle) =>
        toggle.setValue(settings.csvHeaderRow).onChange(async (value) => {
          settings.csvHeaderRow = value;
          await this.plugin.saveSettings();
        }),
      );

    new Setting(containerEl)
      .setName("Freeze the first CSV row")
      .setDesc("Keeps the first row visible while scrolling when a CSV file opens. You can change it per file from the Freeze button.")
      .addToggle((toggle) =>
        toggle.setValue(settings.csvFreezeHeader).onChange(async (value) => {
          settings.csvFreezeHeader = value;
          await this.plugin.saveSettings();
        }),
      );

    new Setting(containerEl)
      .setName("Font size")
      .setDesc("Text size in the table and document editors.")
      .addDropdown((dropdown) => {
        dropdown.addOption("0", "Theme default");
        for (const px of [12, 13, 14, 15, 16, 18, 20]) dropdown.addOption(String(px), `${px} px`);
        dropdown.setValue(String(settings.fontSize)).onChange(async (value) => {
          settings.fontSize = Number(value);
          applyFontSize();
          await this.plugin.saveSettings();
        });
      });
  }
}
