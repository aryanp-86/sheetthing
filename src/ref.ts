import type { Position, Range } from "./model.js";

export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

export function colToIndex(col: string): number {
  if (!/^[A-Za-z]{1,3}$/.test(col)) return -1;
  let n = 0;
  for (const ch of col.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n <= MAX_COLS ? n - 1 : -1;
}

export function indexToCol(index: number): string {
  if (!Number.isInteger(index) || index < 0 || index >= MAX_COLS) throw new RangeError(`column index out of range: ${index}`);
  let s = "";
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

export function parseRef(ref: string): Position | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(ref);
  if (!m) return null;
  const col = colToIndex(m[1]!);
  const row = Number(m[2]) - 1;
  return col < 0 || row < 0 || row >= MAX_ROWS ? null : { row, col };
}

export const formatRef = ({ row, col }: Position): string => `${indexToCol(col)}${row + 1}`;

export function parseRange(text: string): Range | null {
  const [a, b, ...rest] = text.split(":");
  if (a === undefined || rest.length) return null;
  const p = parseRef(a);
  const q = b === undefined ? p : parseRef(b);
  if (!p || !q) return null;
  return {
    start: { row: Math.min(p.row, q.row), col: Math.min(p.col, q.col) },
    end: { row: Math.max(p.row, q.row), col: Math.max(p.col, q.col) },
  };
}

export function formatRange({ start, end }: Range): string {
  return start.row === end.row && start.col === end.col ? formatRef(start) : `${formatRef(start)}:${formatRef(end)}`;
}
