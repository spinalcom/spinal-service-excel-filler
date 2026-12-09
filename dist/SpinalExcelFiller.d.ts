/// <reference types="node" preserve="true" />
import ExcelJS from "exceljs";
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
    comment?: CellComment | ((value: ExcelJS.CellValue) => CellComment | undefined);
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
/**
 * A value extracted from a cell when reading. Formula cells resolve to their computed
 * result, rich text collapses to a plain string, and empty cells read as `null`.
 */
export type ExtractedValue = string | number | boolean | Date | null;
export declare class SpinalExcelFiller {
    private workbook;
    private config;
    private templateCells;
    private variableIndex;
    private resolvedScalars;
    constructor(config?: SpinalExcelFillerConfig);
    /**
     * Load an Excel template from a file path.
     */
    loadTemplate(filePath: string): Promise<void>;
    /**
     * Load an Excel template from a Buffer.
     */
    loadTemplateFromBuffer(buffer: Buffer): Promise<void>;
    private scanVariables;
    /**
     * Returns the list of variable names discovered in the template
     * (tokens written as `{{name}}`).
     */
    getVariables(): string[];
    /**
     * Returns the cell references where each variable appears.
     */
    getVariableLocations(): Record<string, string[]>;
    /** Names of every worksheet in the loaded workbook, in tab order. */
    getSheetNames(): string[];
    private requireWorksheet;
    /**
     * Read a single cell's value.
     *
     * @param ref cell reference like "Sheet1!B3"
     */
    getCell(ref: string): ExtractedValue;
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
    getColumn(sheet: string, column: string | number, options?: GetColumnOptions): ExtractedValue[];
    /**
     * Read a rectangular range as a row-major 2D array.
     *
     * @param ref range reference like "Sheet1!A2:C100" (a single-cell ref returns a 1×1 array)
     */
    getRange(ref: string): ExtractedValue[][];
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
    setVariables(vars: VariableMap): void;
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
    setCells(cells: CellMap): void;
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
    setComments(comments: CommentMap): void;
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
    setRange(anchor: string, values: CellValueOrEntry[] | CellValueOrEntry[][], options?: SetRangeOptions): void;
    private writeCell;
    /**
     * Rename a sheet. Throws if the source sheet does not exist or the new
     * name is already taken by a different sheet. Re-scans template variables
     * so cached cell keys (which include the sheet name) stay accurate.
     */
    renameSheet(oldName: string, newName: string): void;
    /**
     * Remove a sheet from the workbook. Throws if the sheet does not exist.
     * Re-scans template variables afterwards.
     */
    deleteSheet(name: string): void;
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
    addSheet(name: string, options?: AddSheetOptions): ExcelJS.Worksheet;
    /**
     * Save the filled workbook to a file.
     */
    save(outputPath: string): Promise<void>;
    /**
     * Return the filled workbook as a Buffer.
     */
    toBuffer(): Promise<Buffer>;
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
    toBufferWithCharts(originalBuffer: Buffer | Uint8Array | ArrayBuffer): Promise<Buffer>;
}
//# sourceMappingURL=SpinalExcelFiller.d.ts.map