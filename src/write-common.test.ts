import { describe, expect, it } from "vitest";
import type { Sheet } from "./model.js";
import { MAX_COLS, MAX_ROWS } from "./ref.js";
import {
  MAX_MERGED_CELLS, checkGrid, cleanSheetName, escAttr, escText, hasIllegalXml, normalizeMerges, prepare, stripIllegalXml, truncateUnits, uniqueNames, visibility, Warnings,
} from "./write-common.js";

const range = (r1: number, c1: number, r2: number, c2: number) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const sheet = (merges: Sheet["merges"]): Sheet => ({ name: "S", rows: [], merges, hidden: false });

describe("escaping", () => {
  it("escapes text and attributes", () => {
    expect(escText(`a&b<c>"d"`)).toBe("a&amp;b&lt;c&gt;\"d\"");
    expect(escAttr(`a&b<c>"d"`)).toBe("a&amp;b&lt;c&gt;&quot;d&quot;");
  });

  it("finds illegal XML characters", () => {
    for (const bad of ["\u0000", "\u0001", "\u000B", "\uFFFE", "\uFFFF", "\uD800", "\uDC00", "a\uD83Db"]) expect(hasIllegalXml(bad), bad).toBe(true);
    for (const ok of ["\t\n\r a", "😀", "é", "\uE000"]) expect(hasIllegalXml(ok), ok).toBe(false);
    expect(stripIllegalXml("a\u0001b\uD800c😀")).toBe("abc😀");
  });
});

describe("normalizeMerges", () => {
  it("drops single cells, clips, and drops overlaps with a warning", () => {
    const w = new Warnings();
    const merges = normalizeMerges(
      sheet([range(0, 0, 0, 0), range(0, 0, 1, 1), range(1, 1, 2, 2), range(5, 5, 7, 8), range(MAX_ROWS - 2, MAX_COLS - 2, MAX_ROWS + 5, MAX_COLS + 5), range(MAX_ROWS, 0, MAX_ROWS + 1, 1)]),
      w.sheet(0, "S"),
      { used: 0 },
    );
    expect(merges).toEqual([range(0, 0, 1, 1), range(5, 5, 7, 8), range(MAX_ROWS - 2, MAX_COLS - 2, MAX_ROWS - 1, MAX_COLS - 1)]);
    expect(w.list()).toEqual(['Sheet "S": 1 overlapping merged range was dropped']);
  });

  it("normalizes reversed corners and rejects invalid ranges", () => {
    const w = new Warnings();
    expect(normalizeMerges(sheet([range(2, 2, 0, 0), range(-1, 0, 1, 1)]), w.sheet(0, "S"), { used: 0 })).toEqual([range(0, 0, 2, 2)]);
    expect(w.list()).toEqual(['Sheet "S": 1 invalid merged range was dropped']);
  });
});

describe("merge budget", () => {
  it("drops merges that exceed the shared budget and keeps smaller later ones", () => {
    const w = new Warnings();
    const budget = { used: 0 };
    const merges = normalizeMerges(sheet([range(0, 0, MAX_ROWS - 1, MAX_COLS - 1), range(0, 0, 1, 1)]), w.sheet(0, "S"), budget);
    expect(merges).toEqual([range(0, 0, 1, 1)]);
    expect(budget.used).toBe(4);
    expect(w.list()).toEqual(['Sheet "S": 1 merged range was too large and was removed']);
    expect(normalizeMerges(sheet([range(10, 0, 10, MAX_MERGED_CELLS)]), w.sheet(1, "T"), { used: MAX_MERGED_CELLS - 1 })).toEqual([]);
  });
});

describe("prepare", () => {
  const prep = (cell: Parameters<typeof prepare>[0]) => {
    const w = new Warnings();
    return { p: prepare(cell, w.sheet(0, "S")), warnings: w.list() };
  };

  it("classifies values", () => {
    expect(prep("x").p).toEqual({ t: "s", v: "x" });
    expect(prep(-0).p).toEqual({ t: "n", v: -0 });
    expect(prep(null).p).toBeNull();
    expect(prep({ date: "10:30:00" }).p).toMatchObject({ t: "d", kind: "time" });
    expect(prep({ date: "2026-12-28" }).p).toMatchObject({ t: "d", kind: "date" });
    expect(prep({ date: "2026-12-28T10:30:00.500" }).p).toMatchObject({ t: "d", kind: "datetime" });
    expect(prep({ error: "#N/A" }).p).toEqual({ t: "e", v: "#N/A" });
  });

  it("repairs bad values with warnings", () => {
    expect(prep(NaN)).toEqual({ p: { t: "e", v: "#NUM!" }, warnings: ['Sheet "S": 1 non-finite number was written as #NUM!'] });
    expect(prep({ date: "2023-02-30" })).toEqual({ p: { t: "s", v: "2023-02-30" }, warnings: ['Sheet "S": 1 cell with invalid or unsupported dates was written as text'] });
    expect(prep({ date: "1899-12-30" }).p).toEqual({ t: "s", v: "1899-12-30" });
    expect(prep({ error: "oops" })).toEqual({ p: { t: "s", v: "oops" }, warnings: ['Sheet "S": 1 cell with unknown error values was written as text'] });
  });
});

describe("names and visibility", () => {
  it("cleans names", () => {
    expect(cleanSheetName("a/b[c]:d*e?f\\g", 1, 31)).toBe("a_b_c__d_e_f_g");
    expect(cleanSheetName("'x'", 1, 31)).toBe("x");
    expect(cleanSheetName("", 3, 31)).toBe("Sheet3");
    expect(cleanSheetName("😀".repeat(20), 1, 31)).toBe("😀".repeat(15));
    expect(truncateUnits("ab😀", 3)).toBe("ab");
  });

  it("makes names unique case-insensitively", () => {
    const w = new Warnings();
    expect(uniqueNames(["A", "a", "a", "x".repeat(31), "x".repeat(31)], (n) => n, 31, w)).toEqual(["A", "a (2)", "a (3)", "x".repeat(31), `${"x".repeat(27)} (2)`]);
    expect(w.list()).toEqual(['Sheet "a" was renamed to "a (2)"', 'Sheet "a" was renamed to "a (3)"', `Sheet "${"x".repeat(31)}" was renamed to "${"x".repeat(27)} (2)"`]);
  });

  it("unhides the first sheet when all are hidden", () => {
    const w = new Warnings();
    const sheets = [{ ...sheet([]), hidden: true }, { ...sheet([]), name: "T", hidden: true }];
    expect(visibility(sheets, w)).toEqual([false, true]);
    expect(w.list()).toEqual(['All sheets were hidden, so sheet "S" was made visible']);
  });
});

describe("checkGrid", () => {
  it("rejects oversized sheets", () => {
    expect(() => checkGrid([{ ...sheet([]), rows: new Array(MAX_ROWS + 1).fill([]) }])).toThrowError(expect.objectContaining({ code: "unsupported" }));
    expect(() => checkGrid([{ ...sheet([]), rows: [new Array(MAX_COLS + 1).fill(null)] }])).toThrowError(expect.objectContaining({ code: "unsupported" }));
    expect(() => checkGrid([{ ...sheet([]), rows: [new Array(MAX_COLS).fill(null)] }])).not.toThrow();
  });
});
