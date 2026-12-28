import { describe, expect, it } from "vitest";
import type { Cell, Range, Workbook } from "./model.js";
import { readOds } from "./ods-read.js";
import { writeOds } from "./ods-write.js";
import { MAX_COLS, MAX_ROWS } from "./ref.js";
import { readXlsx } from "./xlsx-read.js";
import { writeXlsx } from "./xlsx-write.js";

const book = (rows: Cell[][], merges: Range[] = []): Workbook => ({ sheets: [{ name: "S", rows, merges, hidden: false }] });
const writers = [
  ["xlsx", writeXlsx, readXlsx],
  ["ods", writeOds, readOds],
] as const;

describe.each(writers)("%s writer at scale", (_, write, read) => {
  it("writes a 300k-row sheet", () => {
    const rows: Cell[][] = Array.from({ length: 300_000 }, (_, i) => [i]);
    const { bytes, warnings } = write(book(rows));
    const out = read(bytes).sheets[0]!.rows;
    expect(warnings).toEqual([]);
    expect(out).toHaveLength(300_000);
    expect([out[0], out[149_999], out[299_999]]).toEqual([[0], [149_999], [299_999]]);
  }, 30_000);

  it("drops a huge merge and keeps a normal one", () => {
    const huge = { start: { row: 0, col: 0 }, end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 } };
    const small = { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } };
    const { bytes, warnings } = write(book([["a"]], [huge, small]));
    expect(warnings).toEqual(['Sheet "S": 1 merged range was too large and was removed']);
    expect(read(bytes).sheets[0]!.merges).toEqual([small]);
  });

  it("handles many merges and drops overlapping duplicates", () => {
    const merges: Range[] = [];
    for (let i = 0; i < 50_000; i++) merges.push({ start: { row: i >> 1, col: (i & 1) * 2 }, end: { row: i >> 1, col: (i & 1) * 2 + 1 } });
    const dupes = merges.slice(0, 1000).map((m) => ({ start: { ...m.start }, end: { ...m.end } }));
    const { bytes, warnings } = write(book([["a"]], [...merges, ...dupes]));
    expect(warnings).toEqual(['Sheet "S": 1000 overlapping merged ranges were dropped']);
    expect(read(bytes).sheets[0]!.merges).toHaveLength(50_000);
  });
});
