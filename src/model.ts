export type CellDate = { date: string };
export type CellError = { error: string };
export type Cell = string | number | boolean | null | CellDate | CellError;
export type Position = { row: number; col: number };
export type Range = { start: Position; end: Position };
export type Sheet = { name: string; rows: Cell[][]; merges: Range[]; hidden: boolean };
export type Workbook = { sheets: Sheet[] };
export type ReadOptions = { maxCells?: number; maxUnzippedBytes?: number; maxEntries?: number };
export type WriteResult = { bytes: Uint8Array; warnings: string[] };

export const isDate = (cell: Cell): cell is CellDate =>
  typeof cell === "object" && cell !== null && "date" in cell;
export const isError = (cell: Cell): cell is CellError =>
  typeof cell === "object" && cell !== null && "error" in cell;
