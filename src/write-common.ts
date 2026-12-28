import { dateToSerial } from "./dates.js";
import type { DateKind } from "./dates.js";
import { formatCount, SheetError } from "./errors.js";
import type { Cell, Range, Sheet } from "./model.js";
import { MAX_COLS, MAX_ROWS } from "./ref.js";

export const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;
export const ILLEGAL_XML = new RegExp(`[\\u0000-\\u0008\\u000B\\u000C\\u000E-\\u001F\\uFFFE\\uFFFF]|${LONE_SURROGATE.source}`, "g");
const ILLEGAL_TEST = new RegExp(ILLEGAL_XML.source);

export const hasIllegalXml = (s: string): boolean => ILLEGAL_TEST.test(s);
export const stripIllegalXml = (s: string): string => s.replace(ILLEGAL_XML, "");
export const escText = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
export const escAttr = (s: string): string => escText(s).replace(/"/g, "&quot;");

export const ERROR_VALUES = new Set([
  "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA",
  "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#UNKNOWN!", "#BUSY!", "#CONNECT!",
]);

export const cells = (n: number): string => `${n} ${n === 1 ? "cell" : "cells"}`;
export const were = (n: number): string => (n === 1 ? "was" : "were");

export type SheetWarn = (key: string, text: (n: number) => string) => void;

export class Warnings {
  private readonly entries = new Map<string, { count: number; text: (n: number) => string }>();

  add(key: string, text: (n: number) => string): void {
    const entry = this.entries.get(key);
    if (entry) entry.count++;
    else this.entries.set(key, { count: 1, text });
  }

  sheet(index: number, name: string): SheetWarn {
    return (key, text) => this.add(`${index}:${key}`, (n) => `Sheet "${name}": ${text(n)}`);
  }

  list(): string[] {
    return [...this.entries.values()].map((e) => e.text(e.count));
  }
}

export function checkGrid(sheets: Sheet[]): void {
  for (const { name, rows } of sheets) {
    if (rows.length > MAX_ROWS) throw new SheetError("unsupported", `Sheet "${name}" has more than ${formatCount(MAX_ROWS)} rows`);
    if (rows.some((row) => row && row.length > MAX_COLS)) throw new SheetError("unsupported", `Sheet "${name}" has more than ${formatCount(MAX_COLS)} columns`);
  }
}

export function visibility(sheets: Sheet[], w: Warnings): boolean[] {
  const hidden = sheets.map((s) => Boolean(s.hidden));
  if (hidden.every(Boolean)) {
    hidden[0] = false;
    w.add("allHidden", () => `All sheets were hidden, so sheet "${sheets[0]!.name}" was made visible`);
  }
  return hidden;
}

export const MAX_MERGED_CELLS = 5_000_000;

export type MergeBudget = { used: number };

export function normalizeMerges(sheet: Sheet, warn: SheetWarn, budget: MergeBudget): Range[] {
  const kept: Range[] = [];
  const index = new Map<number, [number, number][]>();
  const firstEndingAfter = (list: [number, number][], col: number) => {
    let lo = 0;
    let hi = list.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (list[mid]![1] < col) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  };
  for (const m of sheet.merges ?? []) {
    const ints = [m.start.row, m.start.col, m.end.row, m.end.col];
    if (!ints.every((n) => Number.isInteger(n) && n >= 0)) {
      warn("badMerge", (n) => `${n} invalid merged ${n === 1 ? "range was" : "ranges were"} dropped`);
      continue;
    }
    const top = Math.min(m.start.row, m.end.row);
    const left = Math.min(m.start.col, m.end.col);
    if (top >= MAX_ROWS || left >= MAX_COLS) continue;
    const bottom = Math.min(Math.max(m.start.row, m.end.row), MAX_ROWS - 1);
    const right = Math.min(Math.max(m.start.col, m.end.col), MAX_COLS - 1);
    if (top === bottom && left === right) continue;
    const area = (bottom - top + 1) * (right - left + 1);
    if (budget.used + area > MAX_MERGED_CELLS) {
      warn("bigMerge", (n) => `${n} merged ${n === 1 ? "range was" : "ranges were"} too large and ${n === 1 ? "was" : "were"} removed`);
      continue;
    }
    let overlaps = false;
    for (let r = top; r <= bottom && !overlaps; r++) {
      const list = index.get(r);
      if (!list) continue;
      const i = firstEndingAfter(list, left);
      overlaps = i < list.length && list[i]![0] <= right;
    }
    if (overlaps) {
      warn("overlap", (n) => `${n} overlapping merged ${n === 1 ? "range was" : "ranges were"} dropped`);
      continue;
    }
    for (let r = top; r <= bottom; r++) {
      let list = index.get(r);
      if (!list) index.set(r, (list = []));
      list.splice(firstEndingAfter(list, left), 0, [left, right]);
    }
    budget.used += area;
    kept.push({ start: { row: top, col: left }, end: { row: bottom, col: right } });
  }
  return kept;
}

export function truncateUnits(s: string, max: number): string {
  if (s.length <= max) return s;
  const high = s.charCodeAt(max - 1);
  return s.slice(0, high >= 0xd800 && high <= 0xdbff ? max - 1 : max);
}

export function uniqueNames(names: string[], clean: (name: string, n: number) => string, max: number, w: Warnings): string[] {
  const used = new Set<string>();
  return names.map((original, i) => {
    const base = clean(original, i + 1);
    let name = base;
    for (let n = 2; used.has(name.toLowerCase()); n++) {
      const suffix = ` (${n})`;
      name = truncateUnits(base, max - suffix.length) + suffix;
    }
    used.add(name.toLowerCase());
    if (name !== original) w.add(`rename:${i}`, () => `Sheet "${original}" was renamed to "${name}"`);
    return name;
  });
}

export const cleanSheetName = (name: string, n: number, max: number): string =>
  truncateUnits(stripIllegalXml(name).replace(/[[\]:*?/\\]/g, "_").replace(/^'+|'+$/g, ""), max) || `Sheet${n}`;

export type Prepared =
  | null
  | { t: "s"; v: string }
  | { t: "n"; v: number }
  | { t: "b"; v: boolean }
  | { t: "d"; kind: DateKind; iso: string; serial: number }
  | { t: "e"; v: string };

export function prepare(cell: Cell | undefined, warn: SheetWarn): Prepared {
  if (cell === null || cell === undefined) return null;
  switch (typeof cell) {
    case "string":
      return { t: "s", v: cell };
    case "boolean":
      return { t: "b", v: cell };
    case "number":
      if (Number.isFinite(cell)) return { t: "n", v: cell };
      warn("nan", (n) => `${n} non-finite ${n === 1 ? "number was" : "numbers were"} written as #NUM!`);
      return { t: "e", v: "#NUM!" };
  }
  if ("date" in cell && typeof cell.date === "string") {
    const serial = dateToSerial(cell.date, false);
    if (serial !== null) return { t: "d", kind: cell.date.includes("T") ? "datetime" : cell.date.includes(":") ? "time" : "date", iso: cell.date, serial };
    warn("badDate", (n) => `${cells(n)} with invalid or unsupported dates ${were(n)} written as text`);
    return { t: "s", v: cell.date };
  }
  if ("error" in cell && typeof cell.error === "string") {
    if (ERROR_VALUES.has(cell.error)) return { t: "e", v: cell.error };
    warn("badError", (n) => `${cells(n)} with unknown error values ${were(n)} written as text`);
    return { t: "s", v: cell.error };
  }
  return null;
}
