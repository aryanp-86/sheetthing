import { describe, expect, it } from "vitest";
import { colToIndex, formatRange, formatRef, indexToCol, parseRange, parseRef } from "./ref.js";

describe("colToIndex / indexToCol", () => {
  it("converts letters", () => {
    expect(colToIndex("A")).toBe(0);
    expect(colToIndex("Z")).toBe(25);
    expect(colToIndex("AA")).toBe(26);
    expect(colToIndex("xfd")).toBe(16383);
    expect(indexToCol(0)).toBe("A");
    expect(indexToCol(25)).toBe("Z");
    expect(indexToCol(26)).toBe("AA");
    expect(indexToCol(16383)).toBe("XFD");
  });

  it("rejects invalid input", () => {
    for (const bad of ["", "A1", "XFE", "ZZZZ", "$A", "é"]) expect(colToIndex(bad)).toBe(-1);
    expect(() => indexToCol(-1)).toThrow(RangeError);
    expect(() => indexToCol(16384)).toThrow(RangeError);
    expect(() => indexToCol(1.5)).toThrow(RangeError);
  });

  it("round trips every column", () => {
    for (let i = 0; i < 16384; i++) expect(colToIndex(indexToCol(i))).toBe(i);
  });
});

describe("parseRef / formatRef", () => {
  it("parses refs", () => {
    expect(parseRef("A1")).toEqual({ row: 0, col: 0 });
    expect(parseRef("B3")).toEqual({ row: 2, col: 1 });
    expect(parseRef("$B$3")).toEqual({ row: 2, col: 1 });
    expect(parseRef("xfd1048576")).toEqual({ row: 1048575, col: 16383 });
  });

  it("returns null for invalid or out of bounds", () => {
    for (const bad of ["", "A", "1", "A0", "XFE1", "A1048577", "A-1", "A1:B2", " A1", "AAAA1"]) expect(parseRef(bad)).toBeNull();
  });

  it("formats", () => {
    expect(formatRef({ row: 2, col: 1 })).toBe("B3");
    expect(parseRef(formatRef({ row: 1048575, col: 16383 }))).toEqual({ row: 1048575, col: 16383 });
  });
});

describe("parseRange / formatRange", () => {
  it("parses ranges", () => {
    expect(parseRange("A1:C3")).toEqual({ start: { row: 0, col: 0 }, end: { row: 2, col: 2 } });
    expect(parseRange("$A$1:$C$3")).toEqual({ start: { row: 0, col: 0 }, end: { row: 2, col: 2 } });
  });

  it("normalizes reversed corners", () => {
    expect(parseRange("C3:A1")).toEqual({ start: { row: 0, col: 0 }, end: { row: 2, col: 2 } });
    expect(parseRange("A3:C1")).toEqual({ start: { row: 0, col: 0 }, end: { row: 2, col: 2 } });
  });

  it("treats a single ref as a one-cell range", () => {
    expect(parseRange("B2")).toEqual({ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } });
  });

  it("returns null when invalid", () => {
    for (const bad of ["", "A1:", ":A1", "A1:B2:C3", "A1:XFE1", "foo"]) expect(parseRange(bad)).toBeNull();
  });

  it("formats and round trips", () => {
    expect(formatRange({ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } })).toBe("B2");
    expect(formatRange({ start: { row: 0, col: 0 }, end: { row: 2, col: 2 } })).toBe("A1:C3");
    for (const r of ["A1:C3", "B2", "AA10:AB20"]) expect(formatRange(parseRange(r)!)).toBe(r);
  });
});
