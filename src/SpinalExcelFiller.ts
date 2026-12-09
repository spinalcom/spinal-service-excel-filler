/// <reference types="node" preserve="true" />
import ExcelJS from "exceljs";
import JSZip from "jszip";

/**
 * A cell comment (Excel "note"). Either a plain string or a rich
 * ExcelJS comment object (styled runs, margins, protection, editAs).
 */
export type CellComment = string | ExcelJS.Comment;

/**
 * Map of cell references to comments.
 * Keys use the format "SheetName!CellRef" (e.g. "Sheet1!B3").
 */
export type CommentMap = Record<string, CellComment>;

/**
 * A cell value with optional conditional coloring.
 */
export interface CellEntry {
  value: ExcelJS.CellValue;
  /**
   * Either a static hex color (e.g. "4CAF50")
   * or a function that receives the value and returns a hex color.
   */
  color?: string | ((value: ExcelJS.CellValue) => string | undefined);
  /**
   * Optional comment (Excel "note") attached to the cell. Either a plain
   * string or a rich ExcelJS comment object, or a function that receives the
   * value and returns one (return undefined to skip).
   */
  comment?:
    | CellComment
    | ((value: ExcelJS.CellValue) => CellComment | undefined);
}

/**
 * A cell value, either raw or wrapped in a CellEntry for conditional coloring.
 */
export type CellValueOrEntry = ExcelJS.CellValue | CellEntry;

/**
 * Map of cell references to values.
 * Keys use the format "SheetName!CellRef" (e.g. "Sheet1!B3").
 */
export type CellMap = Record<string, CellValueOrEntry>;

export interface FillOptions {
  /** If true, returns a Buffer instead of writing to a file. */
  asBuffer?: boolean;
}

export interface SpinalExcelFillerConfig {
  /** Optional default background color (hex without #) to apply to all filled cells. */
  defaultColor?: string;
}

export type RangeDirection = "row" | "column";

export interface SetRangeOptions {
  /** Axis for 1D arrays. Ignored for 2D arrays. Default: "column" (fills downward). */
  direction?: RangeDirection;
}

export interface GetColumnOptions {
  /** First row to read (1-based). Default 1. */
  startRow?: number;
  /** Last row to read (1-based, inclusive). Default: the sheet's last used row. */
  endRow?: number;
  /** Skip the first row in range as a header. Default false. */
  skipHeader?: boolean;
}

/**
 * A value assigned to a template variable.
 * Arrays are filled from the variable's anchor cell (downward by default) and
 * only work when the cell contains the token by itself.
 */
export type VariableValue = CellValueOrEntry | CellValueOrEntry[];
export type VariableMap = Record<string, VariableValue>;

export interface AddSheetOptions {
  /**
   * Name of an existing sheet to duplicate (including cell values, styles,
   * column widths, row heights, and merged ranges). Images are not copied.
   */
  copyFrom?: string;
}

const TOKEN_RE = /\{\{\s*([A-Za-z_][\w.]*)\s*\}\}/g;
const SOLE_TOKEN_RE = /^\s*\{\{\s*([A-Za-z_][\w.]*)\s*\}\}\s*$/;

function isCellEntry(v: unknown): v is CellEntry {
  return (
    typeof v === "object" &&
    v !== null &&
    !Array.isArray(v) &&
    "value" in v
  );
}

function parseCellRef(ref: string): { sheet: string; cell: string } {
  const idx = ref.indexOf("!");
  if (idx === -1) {
    throw new Error(
      `Invalid cell reference "${ref}". Expected format: "SheetName!CellRef" (e.g. "Sheet1!B3").`
    );
  }
  return { sheet: ref.slice(0, idx), cell: ref.slice(idx + 1) };
}

function a1ToRowCol(a1: string): { row: number; col: number } {
  const m = /^([A-Za-z]+)(\d+)$/.exec(a1);
  if (!m) throw new Error(`Invalid A1 cell reference "${a1}".`);
  const letters = m[1].toUpperCase();
  const rowStr = m[2];
  let col = 0;
  for (const ch of letters) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: parseInt(rowStr, 10), col };
}

function applyFill(cell: ExcelJS.Cell, hex: string): void {
  // Assign a full new style object to avoid mutating a shared internal style reference,
  // which causes ExcelJS to apply the wrong color to cells that share the same style.
  cell.style = {
    ...cell.style,
    fill: {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: `FF${hex.replace(/^#/, "")}` },
    },
  };
}

function applyComment(cell: ExcelJS.Cell, comment: CellComment): void {
  cell.note = comment;
}

function cloneWorksheetContent(
  src: ExcelJS.Worksheet,
  dst: ExcelJS.Worksheet
): void {
  const srcCols = src.columns;
  if (srcCols && srcCols.length > 0) {
    dst.columns = srcCols.map((col) => ({
      width: col.width,
      style: col.style ? { ...col.style } : undefined,
      hidden: col.hidden,
      outlineLevel: col.outlineLevel,
    })) as ExcelJS.Column[];
  }

  src.eachRow({ includeEmpty: true }, (srcRow, rowNumber) => {
    const dstRow = dst.getRow(rowNumber);
    if (srcRow.height !== undefined) dstRow.height = srcRow.height;
    if (srcRow.hidden) dstRow.hidden = srcRow.hidden;
    if (srcRow.outlineLevel !== undefined) {
      dstRow.outlineLevel = srcRow.outlineLevel;
    }
    srcRow.eachCell({ includeEmpty: true }, (srcCell) => {
      const dstCell = dst.getCell(srcCell.address);
      dstCell.value = srcCell.value;
      if (srcCell.style) dstCell.style = { ...srcCell.style };
    });
  });

  const merges = (src.model as { merges?: string[] }).merges;
  if (merges) {
    for (const range of merges) dst.mergeCells(range);
  }

  if (src.views) dst.views = src.views.map((v) => ({ ...v }));
  if (src.pageSetup) dst.pageSetup = { ...src.pageSetup };
}

function readPlainString(value: ExcelJS.CellValue): string | null {
  if (typeof value === "string") return value;
  if (value && typeof value === "object" && "richText" in value) {
    const runs = (value as { richText: { text: string }[] }).richText;
    return runs.map((r) => r.text).join("");
  }
  return null;
}

/**
 * A value extracted from a cell when reading. Formula cells resolve to their computed
 * result, rich text collapses to a plain string, and empty cells read as `null`.
 */
export type ExtractedValue = string | number | boolean | Date | null;

/** Converts a column reference — a letter like "B" or a 1-based index — to a 1-based number. */
function columnRefToNumber(column: string | number): number {
  if (typeof column === "number") {
    if (!Number.isInteger(column) || column < 1) {
      throw new Error(`Invalid column index "${column}". Expected a 1-based integer.`);
    }
    return column;
  }
  const letters = String(column).trim().toUpperCase();
  if (!/^[A-Z]+$/.test(letters)) {
    throw new Error(
      `Invalid column "${column}". Expected a letter (e.g. "B") or a 1-based index.`
    );
  }
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

/** Normalises an ExcelJS cell value into a plain JS value (see ExtractedValue). */
function normalizeCellValue(value: ExcelJS.CellValue): ExtractedValue {
  if (value === null || value === undefined) return null;
  if (value instanceof Date) return value;
  const t = typeof value;
  if (t === "number" || t === "string" || t === "boolean") {
    return value as ExtractedValue;
  }
  if (typeof value === "object") {
    const obj = value as unknown as Record<string, unknown>;
    // Formula / shared-formula cell → its computed result.
    if ("result" in obj) return normalizeCellValue(obj.result as ExcelJS.CellValue);
    // Rich text → concatenated plain string.
    if ("richText" in obj) return readPlainString(value);
    // Hyperlink cell → its display text.
    if ("text" in obj) {
      const text = (obj as { text?: unknown }).text;
      return typeof text === "string" ? text : null;
    }
    // Error cell (e.g. #DIV/0!) → null.
    if ("error" in obj) return null;
  }
  return null;
}

interface TemplateCell {
  sheet: string;
  cell: string;
  template: string;
  tokens: string[];
  soleToken: string | null;
}

export class SpinalExcelFiller {
  private workbook: ExcelJS.Workbook | null = null;
  private config: SpinalExcelFillerConfig;

  private templateCells = new Map<string, TemplateCell>();
  private variableIndex = new Map<string, Set<string>>();
  private resolvedScalars = new Map<string, string>();

  constructor(config: SpinalExcelFillerConfig = {}) {
    this.config = config;
  }

  /**
   * Load an Excel template from a file path.
   */
  async loadTemplate(filePath: string): Promise<void> {
    this.workbook = new ExcelJS.Workbook();
    await this.workbook.xlsx.readFile(filePath);
    this.resolvedScalars.clear();
    this.scanVariables();
  }

  /**
   * Load an Excel template from a Buffer.
   */
  async loadTemplateFromBuffer(buffer: Buffer): Promise<void> {
    this.workbook = new ExcelJS.Workbook();
    await this.workbook.xlsx.load(
      buffer.buffer.slice(
        buffer.byteOffset,
        buffer.byteOffset + buffer.byteLength
      ) as ArrayBuffer
    );
    this.resolvedScalars.clear();
    this.scanVariables();
  }

  private scanVariables(): void {
    this.templateCells.clear();
    this.variableIndex.clear();
    if (!this.workbook) return;

    this.workbook.eachSheet((ws) => {
      ws.eachRow({ includeEmpty: false }, (row) => {
        row.eachCell({ includeEmpty: false }, (cell) => {
          const text = readPlainString(cell.value);
          if (!text) return;

          TOKEN_RE.lastIndex = 0;
          const tokens: string[] = [];
          let m: RegExpExecArray | null;
          while ((m = TOKEN_RE.exec(text)) !== null) tokens.push(m[1]);
          if (tokens.length === 0) return;

          const soleMatch = SOLE_TOKEN_RE.exec(text);
          const key = `${ws.name}!${cell.address}`;
          this.templateCells.set(key, {
            sheet: ws.name,
            cell: cell.address,
            template: text,
            tokens,
            soleToken: soleMatch ? soleMatch[1] : null,
          });

          for (const name of tokens) {
            let set = this.variableIndex.get(name);
            if (!set) {
              set = new Set();
              this.variableIndex.set(name, set);
            }
            set.add(key);
          }
        });
      });
    });
  }

  /**
   * Returns the list of variable names discovered in the template
   * (tokens written as `{{name}}`).
   */
  getVariables(): string[] {
    return Array.from(this.variableIndex.keys());
  }

  /**
   * Returns the cell references where each variable appears.
   */
  getVariableLocations(): Record<string, string[]> {
    const out: Record<string, string[]> = {};
    for (const [name, refs] of this.variableIndex) {
      out[name] = Array.from(refs);
    }
    return out;
  }

  // ── Reading / extraction ──────────────────────────────────────────────
  // Read data back out of the workbook (the write-side is setVariables/setCells/…).
  // Useful to pull columns/ranges out of a data workbook — e.g. two columns turned
  // into a timeseries for injection. Reads the same live workbook, so no re-parse.

  /** Names of every worksheet in the loaded workbook, in tab order. */
  getSheetNames(): string[] {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }
    const names: string[] = [];
    this.workbook.eachSheet((ws) => names.push(ws.name));
    return names;
  }

  private requireWorksheet(sheet: string): ExcelJS.Worksheet {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }
    const ws = this.workbook.getWorksheet(sheet);
    if (!ws) {
      throw new Error(`Worksheet "${sheet}" not found in the workbook.`);
    }
    return ws;
  }

  /**
   * Read a single cell's value.
   *
   * @param ref cell reference like "Sheet1!B3"
   */
  getCell(ref: string): ExtractedValue {
    const { sheet, cell } = parseCellRef(ref);
    const ws = this.requireWorksheet(sheet);
    return normalizeCellValue(ws.getCell(cell).value);
  }

  /**
   * Read a column's values, top-to-bottom.
   *
   * @param sheet worksheet name
   * @param column column letter ("B") or 1-based index (2)
   * @param options.startRow   first row to read (1-based, default 1)
   * @param options.endRow     last row to read (1-based inclusive, default: the sheet's last used row)
   * @param options.skipHeader skip the first row in range as a header (default false)
   *
   * @example
   * filler.getColumn("Sheet1", "B", { skipHeader: true });
   */
  getColumn(
    sheet: string,
    column: string | number,
    options: GetColumnOptions = {}
  ): ExtractedValue[] {
    const ws = this.requireWorksheet(sheet);
    const col = columnRefToNumber(column);
    const startRow = Math.max(1, Math.floor(options.startRow ?? 1));
    const firstRow = options.skipHeader ? startRow + 1 : startRow;
    const lastRow =
      options.endRow != null ? Math.floor(options.endRow) : ws.rowCount;
    const out: ExtractedValue[] = [];
    for (let r = firstRow; r <= lastRow; r++) {
      out.push(normalizeCellValue(ws.getCell(r, col).value));
    }
    return out;
  }

  /**
   * Read a rectangular range as a row-major 2D array.
   *
   * @param ref range reference like "Sheet1!A2:C100" (a single-cell ref returns a 1×1 array)
   */
  getRange(ref: string): ExtractedValue[][] {
    const { sheet, cell } = parseCellRef(ref);
    const ws = this.requireWorksheet(sheet);
    const [fromA1, toA1] = cell.split(":");
    const from = a1ToRowCol(fromA1);
    const to = toA1 ? a1ToRowCol(toA1) : from;
    const r0 = Math.min(from.row, to.row);
    const r1 = Math.max(from.row, to.row);
    const c0 = Math.min(from.col, to.col);
    const c1 = Math.max(from.col, to.col);
    const out: ExtractedValue[][] = [];
    for (let r = r0; r <= r1; r++) {
      const row: ExtractedValue[] = [];
      for (let c = c0; c <= c1; c++) {
        row.push(normalizeCellValue(ws.getCell(r, c).value));
      }
      out.push(row);
    }
    return out;
  }

  /**
   * Assign values to template variables by name.
   *
   * - If a cell contains the token by itself (`{{name}}`), the raw value
   *   is written, preserving its type (number, Date, etc.) and any
   *   CellEntry coloring.
   * - If the token is embedded in text (`"Hello {{name}}"`), the value
   *   is stringified and substituted.
   * - Array values are supported only on sole-token cells and are filled
   *   downward from the anchor.
   *
   * May be called multiple times; previously assigned scalars are remembered
   * so later calls to a cell with multiple tokens still resolve cleanly.
   */
  setVariables(vars: VariableMap): void {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }

    for (const [name, val] of Object.entries(vars)) {
      if (Array.isArray(val)) continue;
      const raw = isCellEntry(val) ? val.value : val;
      this.resolvedScalars.set(name, raw == null ? "" : String(raw));
    }

    const affected = new Set<string>();
    for (const name of Object.keys(vars)) {
      const refs = this.variableIndex.get(name);
      if (refs) for (const k of refs) affected.add(k);
    }

    for (const key of affected) {
      const tpl = this.templateCells.get(key);
      if (!tpl) continue;
      const ws = this.workbook.getWorksheet(tpl.sheet);
      if (!ws) continue;
      const cell = ws.getCell(tpl.cell);

      if (tpl.soleToken && tpl.soleToken in vars) {
        const val = vars[tpl.soleToken];
        if (Array.isArray(val)) {
          this.setRange(`${tpl.sheet}!${tpl.cell}`, val, {
            direction: "column",
          });
          continue;
        }
        this.writeCell(cell, val);
        continue;
      }

      const substituted = tpl.template.replace(TOKEN_RE, (full, name) => {
        const resolved = this.resolvedScalars.get(name);
        return resolved !== undefined ? resolved : full;
      });
      cell.value = substituted;
      if (this.config.defaultColor) applyFill(cell, this.config.defaultColor);
    }
  }

  /**
   * Fill cells in the loaded template.
   *
   * @example
   * filler.setCells({ "Sheet1!B3": "Hello", "Sheet1!C5": 42 });
   *
   * @example
   * filler.setCells({
   *   "Sheet1!B3": {
   *     value: 85,
   *     color: (v) => (v as number) >= 80 ? "4CAF50" : "F44336",
   *   },
   * });
   */
  setCells(cells: CellMap): void {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }

    for (const [ref, entry] of Object.entries(cells)) {
      const { sheet, cell: cellRef } = parseCellRef(ref);
      const ws = this.workbook.getWorksheet(sheet);
      if (!ws) {
        throw new Error(`Worksheet "${sheet}" not found in the template.`);
      }
      this.writeCell(ws.getCell(cellRef), entry);
    }
  }

  /**
   * Attach comments (Excel "notes") to cells without touching their values.
   *
   * @example
   * // Plain text comment
   * filler.setComments({ "Sheet1!B3": "Reviewed on 2026-06-09" });
   *
   * @example
   * // Rich, styled comment
   * filler.setComments({
   *   "Sheet1!C5": {
   *     texts: [
   *       { font: { bold: true, color: { argb: "FFFF0000" } }, text: "Warning: " },
   *       { text: "value exceeds threshold" },
   *     ],
   *     editAs: "twoCells",
   *   },
   * });
   */
  setComments(comments: CommentMap): void {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }

    for (const [ref, comment] of Object.entries(comments)) {
      const { sheet, cell: cellRef } = parseCellRef(ref);
      const ws = this.workbook.getWorksheet(sheet);
      if (!ws) {
        throw new Error(`Worksheet "${sheet}" not found in the template.`);
      }
      applyComment(ws.getCell(cellRef), comment);
    }
  }

  /**
   * Fill a range of cells from an array.
   *
   * @param anchor single-cell reference like "Sheet1!B3"
   * @param values 1D array (uses `options.direction`) or 2D array (row-major block)
   *
   * @example
   * // Column downward from B3
   * filler.setRange("Sheet1!B3", [1, 2, 3]);
   *
   * @example
   * // Row rightward from B3
   * filler.setRange("Sheet1!B3", ["a", "b", "c"], { direction: "row" });
   *
   * @example
   * // 2D block
   * filler.setRange("Sheet1!B3", [
   *   ["name", "score"],
   *   ["Alice", 92],
   *   ["Bob",   71],
   * ]);
   */
  setRange(
    anchor: string,
    values: CellValueOrEntry[] | CellValueOrEntry[][],
    options: SetRangeOptions = {}
  ): void {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }

    const { sheet, cell: cellRef } = parseCellRef(anchor);
    const ws = this.workbook.getWorksheet(sheet);
    if (!ws) {
      throw new Error(`Worksheet "${sheet}" not found in the template.`);
    }

    const { row: startRow, col: startCol } = a1ToRowCol(cellRef);
    const is2D = values.length > 0 && Array.isArray(values[0]);

    if (is2D) {
      const rows = values as CellValueOrEntry[][];
      for (let r = 0; r < rows.length; r++) {
        const row = rows[r];
        for (let c = 0; c < row.length; c++) {
          this.writeCell(ws.getCell(startRow + r, startCol + c), row[c]);
        }
      }
    } else {
      const arr = values as CellValueOrEntry[];
      const direction = options.direction ?? "column";
      for (let i = 0; i < arr.length; i++) {
        const target =
          direction === "column"
            ? ws.getCell(startRow + i, startCol)
            : ws.getCell(startRow, startCol + i);
        this.writeCell(target, arr[i]);
      }
    }
  }

  private writeCell(cell: ExcelJS.Cell, entry: CellValueOrEntry): void {
    if (isCellEntry(entry)) {
      cell.value = entry.value;

      let color: string | undefined;
      if (typeof entry.color === "function") {
        color = entry.color(entry.value);
      } else if (typeof entry.color === "string") {
        color = entry.color;
      }

      if (color) applyFill(cell, color);
      else if (this.config.defaultColor) applyFill(cell, this.config.defaultColor);

      let comment: CellComment | undefined;
      if (typeof entry.comment === "function") {
        comment = entry.comment(entry.value);
      } else if (entry.comment !== undefined) {
        comment = entry.comment;
      }
      if (comment !== undefined) applyComment(cell, comment);
    } else {
      cell.value = entry as ExcelJS.CellValue;
      if (this.config.defaultColor) applyFill(cell, this.config.defaultColor);
    }
  }

  /**
   * Rename a sheet. Throws if the source sheet does not exist or the new
   * name is already taken by a different sheet. Re-scans template variables
   * so cached cell keys (which include the sheet name) stay accurate.
   */
  renameSheet(oldName: string, newName: string): void {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }
    if (oldName === newName) return;

    const ws = this.workbook.getWorksheet(oldName);
    if (!ws) {
      throw new Error(`Worksheet "${oldName}" not found in the template.`);
    }
    if (this.workbook.getWorksheet(newName)) {
      throw new Error(`Worksheet "${newName}" already exists.`);
    }

    ws.name = newName;
    this.scanVariables();
  }

  /**
   * Remove a sheet from the workbook. Throws if the sheet does not exist.
   * Re-scans template variables afterwards.
   */
  deleteSheet(name: string): void {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }
    const ws = this.workbook.getWorksheet(name);
    if (!ws) {
      throw new Error(`Worksheet "${name}" not found in the template.`);
    }
    this.workbook.removeWorksheet(ws.id);
    this.scanVariables();
  }

  /**
   * Add a new sheet to the workbook. If `options.copyFrom` is provided,
   * the new sheet is a duplicate of the named source sheet (values, styles,
   * column widths, row heights, merged ranges). Images are not copied.
   *
   * @returns the newly created worksheet.
   *
   * @example
   * // Empty sheet
   * filler.addSheet("Summary");
   *
   * @example
   * // Duplicate an existing template sheet (common "one sheet per client" pattern)
   * filler.addSheet("Client ACME", { copyFrom: "Template" });
   */
  addSheet(name: string, options: AddSheetOptions = {}): ExcelJS.Worksheet {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }
    if (this.workbook.getWorksheet(name)) {
      throw new Error(`Worksheet "${name}" already exists.`);
    }

    if (options.copyFrom !== undefined) {
      const source = this.workbook.getWorksheet(options.copyFrom);
      if (!source) {
        throw new Error(
          `Source worksheet "${options.copyFrom}" not found in the template.`
        );
      }
      const ws = this.workbook.addWorksheet(name);
      cloneWorksheetContent(source, ws);
      this.scanVariables();
      return ws;
    }

    return this.workbook.addWorksheet(name);
  }

  /**
   * Save the filled workbook to a file.
   */
  async save(outputPath: string): Promise<void> {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }
    await this.workbook.xlsx.writeFile(outputPath);
  }

  /**
   * Return the filled workbook as a Buffer.
   */
  async toBuffer(): Promise<Buffer> {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }
    const arrayBuffer = await this.workbook.xlsx.writeBuffer();
    return Buffer.from(arrayBuffer);
  }

  /**
   * Return the filled workbook as a Buffer with charts preserved.
   *
   * ExcelJS does not preserve embedded charts when saving — it drops the
   * drawing files and the <drawing> reference in the sheet XML.
   * This method restores those from the original template buffer so that
   * charts remain visible in the exported file.
   *
   * @param originalBuffer - The original template buffer (before any filling).
   *
   * @example
   * const templateBuffer = await fs.readFile("template.xlsx");
   * const filler = new SpinalExcelFiller();
   * await filler.loadTemplateFromBuffer(templateBuffer);
   * filler.setCells({ "Sheet1!A1": "Hello" });
   * const output = await filler.toBufferWithCharts(templateBuffer);
   */
  async toBufferWithCharts(
    originalBuffer: Buffer | Uint8Array | ArrayBuffer
  ): Promise<Buffer> {
    if (!this.workbook) {
      throw new Error("No template loaded. Call loadTemplate() first.");
    }

    // Normalise vers ArrayBuffer
    const toArrayBuffer = (buf: Buffer | Uint8Array | ArrayBuffer): ArrayBuffer => {
      if (buf instanceof ArrayBuffer) return buf;
      const u8 = buf instanceof Uint8Array ? buf : new Uint8Array(buf as unknown as ArrayBufferLike);
      return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;
    };

    const filledArrayBuffer = await this.workbook.xlsx.writeBuffer();
    const [filledZip, origZip] = await Promise.all([
      JSZip.loadAsync(filledArrayBuffer),
      JSZip.loadAsync(toArrayBuffer(originalBuffer)),
    ]);

    const chartRelatedFiles = Object.keys(origZip.files).filter(
      (name) =>
        /^xl\/(charts|drawings)\//.test(name) ||
        /^xl\/worksheets\/_rels\//.test(name)
    );
    for (const path of chartRelatedFiles) {
      const f = origZip.file(path);
      if (f) filledZip.file(path, await f.async("uint8array"));
    }

    const worksheetPaths = Object.keys(origZip.files).filter(
      (name) => /^xl\/worksheets\/sheet\d+\.xml$/.test(name)
    );
    for (const sheetPath of worksheetPaths) {
      const origSheetFile = origZip.file(sheetPath);
      if (!origSheetFile) continue;
      const origSheetXml = await origSheetFile.async("string");
      const drawingMatch = origSheetXml.match(/<drawing[^/]*\/>/);
      if (!drawingMatch) continue;

      const filledSheetFile = filledZip.file(sheetPath);
      if (!filledSheetFile) continue;
      let sheetXml = await filledSheetFile.async("string");
      if (!sheetXml.includes("<drawing")) {
        sheetXml = sheetXml.replace("</worksheet>", `${drawingMatch[0]}</worksheet>`);
        filledZip.file(sheetPath, sheetXml);
      }
    }

    const filledCTFile = filledZip.file("[Content_Types].xml");
    const origCTFile = origZip.file("[Content_Types].xml");
    if (filledCTFile && origCTFile) {
      const filledCT = await filledCTFile.async("string");
      const origCT = await origCTFile.async("string");
      const missingOverrides = (origCT.match(/<Override[^>]*\/>/g) ?? []).filter(
        (ov) => /drawing|chart/i.test(ov) && !filledCT.includes(ov)
      );
      if (missingOverrides.length > 0) {
        filledZip.file(
          "[Content_Types].xml",
          filledCT.replace("</Types>", missingOverrides.join("") + "</Types>")
        );
      }
    }

    const arrayBuffer = await filledZip.generateAsync({
      type: "arraybuffer",
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
    });
    return Buffer.from(arrayBuffer);
  }
}
