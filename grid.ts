import { Menu } from "obsidian";

/** The actions the right-click menu on a table cell can run. */
export interface CellActions {
  insertRowAbove: () => void;
  insertRowBelow: () => void;
  deleteRow: () => void;
  insertColumnLeft: () => void;
  insertColumnRight: () => void;
  deleteColumn: () => void;
  cut: () => void;
  copy: () => void;
  paste: () => void;
  clear: () => void;
}

/** Shows the cell menu at the mouse position. Used by both the CSV and spreadsheet views. */
export function showCellMenu(evt: MouseEvent, actions: CellActions): void {
  const menu = new Menu();
  const add = (title: string, icon: string, action: () => void) => {
    menu.addItem((item) => {
      item.setTitle(title).setIcon(icon).onClick(action);
    });
  };
  add("Insert row above", "arrow-up", actions.insertRowAbove);
  add("Insert row below", "arrow-down", actions.insertRowBelow);
  add("Delete row", "trash-2", actions.deleteRow);
  menu.addSeparator();
  add("Insert column left", "arrow-left", actions.insertColumnLeft);
  add("Insert column right", "arrow-right", actions.insertColumnRight);
  add("Delete column", "trash-2", actions.deleteColumn);
  menu.addSeparator();
  add("Cut", "scissors", actions.cut);
  add("Copy", "copy", actions.copy);
  add("Paste", "clipboard", actions.paste);
  add("Clear contents", "eraser", actions.clear);
  menu.showAtMouseEvent(evt);
}

/**
 * Writes clipboard text into the grid starting at (r, c).
 * Tabs move to the next column and new lines move to the next row, so a copied block from a
 * spreadsheet pastes as a block. Rows and columns are added when the paste goes past the edge.
 */
export function pasteText<T>(rows: T[][], r: number, c: number, text: string, toCell: (s: string) => T, fill: T): void {
  const lines = text.replace(/\r\n?/g, "\n").replace(/\n$/, "").split("\n");
  lines.forEach((line, dr) => {
    line.split("\t").forEach((value, dc) => {
      while (rows.length <= r + dr) rows.push([]);
      const row = rows[r + dr];
      while (row.length <= c + dc) row.push(fill);
      row[c + dc] = toCell(value);
    });
  });
}

/**
 * Undo and redo for a table. Each entry is a full copy of the table state taken before a change
 * (values, and the references to original cells), which keeps every kind of change undoable the same way.
 */
export class History<S> {
  private undoStack: string[] = [];
  private redoStack: string[] = [];

  constructor(private readonly limit = 200) {}

  /** Call before changing the table. */
  record(state: S): void {
    this.undoStack.push(JSON.stringify(state));
    if (this.undoStack.length > this.limit) this.undoStack.shift();
    this.redoStack = [];
  }

  undo(current: S): S | null {
    const previous = this.undoStack.pop();
    if (previous === undefined) return null;
    this.redoStack.push(JSON.stringify(current));
    return JSON.parse(previous) as S;
  }

  redo(current: S): S | null {
    const next = this.redoStack.pop();
    if (next === undefined) return null;
    this.undoStack.push(JSON.stringify(current));
    return JSON.parse(next) as S;
  }

  canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  clear(): void {
    this.undoStack = [];
    this.redoStack = [];
  }
}
