/**
 * worksheetFormatting.ts
 * Reusable ExcelJS worksheet formatting layer.
 *
 * Usage:
 *   import { applyWorksheetFormatting, SheetFormatting } from "../lib/worksheetFormatting";
 *   applyWorksheetFormatting(ws, spec);
 */

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

export type WrapTextEntry = string | { range: string; setWrap?: boolean };
export type MergeEntry = string | { range: string };

export interface SheetFormatting {
  /** Map of column letter → width (in ExcelJS character units, NOT points) */
  columnWidths?: Record<string, number>;
  /**
   * Entries can be:
   *   - A single column letter, e.g. "A"  → wrap all used cells in that column
   *   - An object { range: "A5:H5" }      → wrap every cell in that range
   */
  wrapText?: WrapTextEntry[];
  /**
   * Cell ranges to merge. Entries can be:
   *   - A string "A5:H5"
   *   - An object { range: "A5:H5" }
   * Already-merged ranges are silently skipped.
   */
  mergedRanges?: MergeEntry[];
  /** Map of row number (as string key) → height in Excel points */
  rowHeights?: Record<string, number>;
  /**
   * Map of column letter → alignment keyword OR the special key "vertical".
   * Supported keywords (case-insensitive):
   *   LEFT, RIGHT, CENTER, JUSTIFY, TOP, MIDDLE, BOTTOM
   */
  alignment?: Record<string, string>;
}

// ─────────────────────────────────────────────────────────────────────────────
// Internal helpers
// ─────────────────────────────────────────────────────────────────────────────

const ALIGN_MAP: Record<string, string> = {
  LEFT: "left",
  RIGHT: "right",
  CENTER: "center",
  JUSTIFY: "justify",
  TOP: "top",
  MIDDLE: "middle",
  BOTTOM: "bottom",
};

/** Convert a column letter (A–ZZ) to a 1-based column number. */
function colLetterToNumber(col: string): number {
  const upper = col.toUpperCase().trim();
  let n = 0;
  for (let i = 0; i < upper.length; i++) {
    n = n * 26 + (upper.charCodeAt(i) - 64);
  }
  return n;
}

/**
 * Expand an A1-style range string like "A5:H5" into an array of
 * { row, col } objects covering every cell in the rectangle.
 */
function expandRange(range: string): Array<{ row: number; col: number }> {
  const match = range.match(
    /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i
  );
  if (!match) return [];
  const [, startCol, startRowStr, endCol, endRowStr] = match;
  const startColNum = colLetterToNumber(startCol);
  const endColNum = colLetterToNumber(endCol);
  const startRow = parseInt(startRowStr, 10);
  const endRow = parseInt(endRowStr, 10);
  const cells: Array<{ row: number; col: number }> = [];
  for (let r = startRow; r <= endRow; r++) {
    for (let c = startColNum; c <= endColNum; c++) {
      cells.push({ row: r, col: c });
    }
  }
  return cells;
}

// ─────────────────────────────────────────────────────────────────────────────
// Public API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Apply a SheetFormatting spec to an ExcelJS Worksheet object.
 * Safe to call on template worksheets AND on freshly-created worksheets.
 *
 * @param ws   - ExcelJS worksheet (typed as `any` because ExcelJS may lack strict types)
 * @param spec - Formatting specification
 */
export function applyWorksheetFormatting(ws: any, spec: SheetFormatting): void {
  if (!ws || !spec) return;

  // ── 1. Column widths ──────────────────────────────────────────────────────
  if (spec.columnWidths) {
    for (const [col, width] of Object.entries(spec.columnWidths)) {
      const colNum = colLetterToNumber(col);
      if (colNum >= 1) {
        ws.getColumn(colNum).width = width;
      }
    }
  }

  // ── 2. Row heights ────────────────────────────────────────────────────────
  if (spec.rowHeights) {
    for (const [rowNumStr, height] of Object.entries(spec.rowHeights)) {
      const rowNum = parseInt(rowNumStr, 10);
      if (!isNaN(rowNum) && rowNum >= 1) {
        ws.getRow(rowNum).height = height;
      }
    }
  }

  // ── 3. Merged ranges ──────────────────────────────────────────────────────
  if (spec.mergedRanges) {
    for (const entry of spec.mergedRanges) {
      const range = typeof entry === "string" ? entry : entry.range;
      if (!range) continue;
      try {
        ws.mergeCells(range);
      } catch {
        // Already merged or invalid – silently skip
      }
    }
  }

  // ── 4. Resolve vertical alignment ─────────────────────────────────────────
  const rawVertical = spec.alignment?.vertical;
  const verticalAlign: string | undefined = rawVertical
    ? (ALIGN_MAP[rawVertical.toUpperCase()] ?? rawVertical.toLowerCase())
    : undefined;

  // ── 5. wrapText per column (full-column entries, e.g. "A") ────────────────
  const wrapColumns = new Set<number>();
  if (spec.wrapText) {
    for (const entry of spec.wrapText) {
      if (typeof entry === "string" && !entry.includes(":")) {
        // Plain column letter
        const colNum = colLetterToNumber(entry);
        if (colNum >= 1) wrapColumns.add(colNum);
      }
    }
  }

  // ── 6. Horizontal alignment per column ───────────────────────────────────
  // Build a map: colNum → ExcelJS horizontal alignment string
  const hAlignByCol = new Map<number, string>();
  if (spec.alignment) {
    for (const [col, value] of Object.entries(spec.alignment)) {
      if (col === "vertical") continue;
      const colNum = colLetterToNumber(col);
      if (colNum >= 1) {
        const mapped = ALIGN_MAP[value.toUpperCase()];
        if (mapped) hAlignByCol.set(colNum, mapped);
      }
    }
  }

  // ── 7. Walk all rows – apply column-level wrapText + alignment ────────────
  if (wrapColumns.size > 0 || hAlignByCol.size > 0) {
    ws.eachRow((row: any) => {
      const colsToVisit = new Set([...wrapColumns, ...hAlignByCol.keys()]);
      for (const colNum of colsToVisit) {
        const cell = row.getCell(colNum);
        const shouldWrap = wrapColumns.has(colNum);
        const hAlign = hAlignByCol.get(colNum);

        // Only touch alignment if we have something to set
        if (!shouldWrap && !hAlign && !verticalAlign) continue;

        const existing: Record<string, any> = cell.alignment ?? {};
        cell.alignment = {
          ...existing,
          ...(shouldWrap ? { wrapText: true } : {}),
          ...(hAlign ? { horizontal: hAlign } : {}),
          ...(verticalAlign ? { vertical: verticalAlign } : {}),
        };
      }
    });
  }

  // ── 8. wrapText for explicit ranges (e.g. { range: "A5:H5" }) ────────────
  if (spec.wrapText) {
    for (const entry of spec.wrapText) {
      if (typeof entry === "object" && entry.range && entry.range.includes(":")) {
        const doWrap = entry.setWrap !== false; // default true
        for (const { row, col } of expandRange(entry.range)) {
          try {
            const cell = ws.getRow(row).getCell(col);
            const existing: Record<string, any> = cell.alignment ?? {};
            cell.alignment = {
              ...existing,
              wrapText: doWrap,
              ...(verticalAlign ? { vertical: verticalAlign } : {}),
            };
          } catch {
            // Skip cells that can't be accessed
          }
        }
      }
    }
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Pre-defined formatting map used by the audit report workbook
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Column widths here are in ExcelJS character units (NOT pts).
 * The existing applyWorkbookFormatting in ReportingStep.tsx was dividing
 * its pt values by 7 before passing to ExcelJS. This map stores the values
 * already converted to character units so no division is needed.
 *
 * Formula used: excelJsWidth = ptWidth / 7
 *
 * If you are seeding these values yourself, use pts / 7 ≈ character units.
 */
export const sheetFormattingMap: Record<string, SheetFormatting> = {
  "Directors Report": {
    columnWidths: { A: 75, F: 80, G: 63, H: 94 },
    wrapText: ["A"],
    mergedRanges: ["A5:H5", "A9:H9", "A17:H17", "A21:H21", "A25:H25"],
    rowHeights: { "5": 39, "9": 45, "17": 46, "21": 20, "25": 62 },
    alignment: { A: "JUSTIFY", vertical: "TOP" },
  },
  "Dir Responsibility": {
    columnWidths: { A: 26, B: 77, C: 68, D: 112, E: 80, F: 74, G: 80, H: 89, I: 65 },
    wrapText: ["A", "B"],
    mergedRanges: ["A4:H4", "A6:H6", "B7:H7", "B8:H8", "B9:H9", "A11:H11", "A12:H12"],
    rowHeights: { "4": 126, "6": 41, "7": 40, "11": 84, "12": 52 },
    alignment: { A: "JUSTIFY", B: "JUSTIFY", vertical: "TOP" },
  },
  "Auditors Report 1": {
    columnWidths: { A: 65, C: 273, D: 65, G: 13, H: 65 },
    wrapText: ["A"],
    mergedRanges: ["A4:G4", "A5:G5", "A7:G7", "A9:G9", "A10:G10", "A11:G11", "A13:G13", "A14:G14", "A16:G16"],
    rowHeights: { "4": 75, "5": 74, "7": 150, "9": 61, "10": 34, "11": 95, "13": 97, "14": 75, "16": 129, "17": 139 },
    alignment: { A: "JUSTIFY", vertical: "TOP" },
  },
  "Auditors Report 2": {
    columnWidths: { A: 19, B: 75, F: 67, G: 51, H: 80, I: 93, J: 61 },
    wrapText: ["A", "B"],
    mergedRanges: ["A6:I6", "B7:I7", "B8:I8", "B9:I9", "B10:I10", "B11:I11", "A12:I12", "A15:I15"],
    rowHeights: { "6": 37, "7": 94, "8": 58, "9": 41, "10": 130, "11": 61, "12": 57, "15": 39, "21": 41 },
    alignment: { A: "JUSTIFY", B: "JUSTIFY", vertical: "TOP" },
  },
  BS: {
    columnWidths: { A: 80, B: 105, C: 38, D: 65, E: 54, F: 93, G: 68, H: 93, I: 93, J: 81, K: 65 },
    wrapText: ["A"],
    mergedRanges: ["A36:H36"],
    rowHeights: { "4": 26, "10": 22, "11": 22, "12": 22, "13": 22, "24": 23, "29": 22, "30": 22, "34": 22, "35": 22, "36": 63 },
    alignment: { A: "LEFT", E: "CENTER", F: "RIGHT", H: "RIGHT", vertical: "MIDDLE" },
  },
  "Note 1": {
    columnWidths: { A: 18, C: 19, D: 450, E: 80, F: 23, G: 65 },
    wrapText: ["B"],
    mergedRanges: ["B7:F7", "B10:F10", "B13:F13", "B15:F15", "B18:F18", "B20:F20", "B22:F22", "B23:F23", "B24:F24"],
    rowHeights: { "7": 103, "10": 122, "13": 81, "18": 21, "20": 83, "22": 44, "23": 61, "24": 79, "25": 100, "26": 62 },
    alignment: { B: "JUSTIFY", vertical: "TOP" },
  },
  "Note 2.": {
    columnWidths: { A: 18, C: 114, D: 74, E: 96, F: 103, G: 180, H: 65 },
    wrapText: ["B"],
    mergedRanges: ["B7:G7", "B8:G8", "B10:G10", "B13:G13", "B16:G16", "B17:G17", "B22:G22", "B23:G23", "B26:G26", "B27:G27", "B29:G29"],
    rowHeights: { "7": 108, "8": 65, "10": 105, "13": 103, "16": 45, "17": 60, "22": 61, "23": 46, "27": 64, "29": 80 },
    alignment: { A: "LEFT", B: "JUSTIFY", vertical: "MIDDLE" },
  },
  "TB Axum ": {
    columnWidths: {
      A: 51, B: 226, C: 102, D: 137, E: 117, F: 110, G: 73,
      H: 110, I: 124, J: 124, K: 107, L: 115, M: 65, N: 117,
      P: 107, Q: 98, S: 115, T: 110, U: 67,
    },
    wrapText: ["C", "D", "E", "F", "G"],
    mergedRanges: [],
    rowHeights: { "74": 20, "75": 20 },
    alignment: { C: "CENTER", D: "CENTER", E: "CENTER", F: "CENTER", G: "CENTER", H: "CENTER", I: "CENTER", J: "CENTER", vertical: "TOP" },
  },
  POT: {
    columnWidths: { G: 88, H: 86, I: 105, K: 105, O: 82, P: 79, Q: 82, R: 74 },
    wrapText: ["O", "P", "Q"],
    mergedRanges: [],
    rowHeights: { "3": 36, "29": 20, "30": 20 },
    alignment: { B: "LEFT", O: "CENTER", P: "CENTER", Q: "CENTER", vertical: "MIDDLE" },
  },
};