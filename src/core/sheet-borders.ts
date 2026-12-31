import type { CellData, CellRange, SheetData } from "../../vendor/office-suite/src/domain/spreadsheet";

export const borderChoices = [
  ["none", "sheetBorderNone", "x"],
  ["all", "sheetBorderAll", "grid"],
  ["outside", "sheetBorderOutside", "square"],
  ["thick", "sheetBorderThick", "box-select"],
  ["table", "sheetBorderTable", "table"],
] as const;
export type BorderChoice = typeof borderChoices[number][0];

export function borderRange(sheet: SheetData, selection: CellRange, choice: BorderChoice) {
  let top = Math.min(selection.startRow, selection.endRow), bottom = Math.max(selection.startRow, selection.endRow);
  let left = Math.min(selection.startCol, selection.endCol), right = Math.max(selection.startCol, selection.endCol);
  if (choice === "table") {
    top = left = Infinity;
    bottom = right = -1;
    for (const key in sheet.cells) {
      const cell = sheet.cells[key];
      if (!cell.formula && (cell.value == null || cell.value === "")) continue;
      const [r, c] = key.split(",").map(Number);
      top = Math.min(top, r); bottom = Math.max(bottom, r);
      left = Math.min(left, c); right = Math.max(right, c);
    }
    if (bottom < 0) return;
  }
  // Include complete merged cells even when the selection hits only their anchor.
  let expanded;
  do {
    expanded = false;
    for (const m of sheet.merges ?? []) {
      if (m.endRow < top || m.endCol < left || m.startRow > bottom || m.startCol > right) continue;
      if (m.startRow >= top && m.startCol >= left && m.endRow <= bottom && m.endCol <= right) continue;
      top = Math.min(top, m.startRow); bottom = Math.max(bottom, m.endRow);
      left = Math.min(left, m.startCol); right = Math.max(right, m.endCol);
      expanded = true;
    }
  } while (expanded);
  return { top, bottom, left, right };
}

const sides = ["borderTop", "borderRight", "borderBottom", "borderLeft"] as const;
export function borderChanges(sheet: SheetData, range: NonNullable<ReturnType<typeof borderRange>>, choice: BorderChoice) {
  const { top, bottom, left, right } = range;
  const changes = new Map<string, CellData>();
  const line = choice === "thick" ? "3px solid #000000" : "1px solid #000000";
  const grid = choice === "all" || choice === "table";
  const anchors = new Map((sheet.merges ?? []).map(m => [`${m.startRow},${m.startCol}`, m]));
  function update(key: string, edges: boolean[] | typeof sides[number]) {
    const cell = sheet.cells[key];
    const style = { ...cell?.style };
    let changed = false;
    sides.forEach((side, i) => {
      if (typeof edges === "string" && side !== edges) return;
      const value = typeof edges !== "string" && edges[i] ? line : undefined;
      if (value === style[side]) return;
      changed = true;
      if (value) style[side] = value;
      else delete style[side];
    });
    if (!changed) return;
    const next: CellData = { ...cell, style };
    // An empty style would otherwise reuse the original bordered XLSX style index.
    if (!Object.keys(style).length) {
      delete next.rawStyleIndex;
      delete next.style;
    }
    changes.set(key, next);
  }
  for (let r = top; r <= bottom; r++) {
    for (let c = left; c <= right; c++) {
      const key = `${r},${c}`, merge = anchors.get(key);
      update(key, [r === top, (merge?.endCol ?? c) === right, (merge?.endRow ?? r) === bottom, c === left]
        .map(edge => choice !== "none" && (edge || grid)));
    }
  }
  // A shared edge may also be stored on the cell across the selection boundary.
  for (let r = top; r <= bottom; r++) {
    update(`${r},${left - 1}`, "borderRight");
    update(`${r},${right + 1}`, "borderLeft");
  }
  for (let c = left; c <= right; c++) {
    update(`${top - 1},${c}`, "borderBottom");
    update(`${bottom + 1},${c}`, "borderTop");
  }
  return changes;
}

/** An explicit leading edge replaces the preceding gridline. Keep the wider
 * source stroke when both cells define the shared edge. */
export function joinCellBorder(cell: HTMLElement, neighbor: HTMLElement | null | undefined, side: "left" | "top") {
  if (!neighbor) return;
  const opposite = side === "left" ? "right" : "bottom";
  const prop = `--omni-cell-border-${side}`;
  const otherProp = `--omni-cell-border-${opposite}`;
  const line = cell.style.getPropertyValue(prop);
  if (!line) return;
  const other = neighbor.style.getPropertyValue(otherProp);
  if (other && parseFloat(other) >= parseFloat(line)) cell.setCssProps({ [prop]: "none" });
  else neighbor.setCssProps({ [otherProp]: "none" });
}
