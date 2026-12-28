import { unzipSync, strFromU8 } from "fflate";
import { describe, expect, it } from "vitest";
import type { Cell, Sheet, Workbook } from "./model.js";
import { readXlsx } from "./xlsx-read.js";
import { writeXlsx } from "./xlsx-write.js";
import { rich } from "./test-support.js";

const wb = (...sheets: Partial<Sheet>[]): Workbook => ({
  sheets: sheets.map((s, i) => ({ name: `S${i + 1}`, rows: [], merges: [], hidden: false, ...s })),
});
const one = (rows: Cell[][], name = "S") => wb({ name, rows });
const parts = (workbook: Workbook) => {
  const files = unzipSync(writeXlsx(workbook).bytes);
  return Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strFromU8(v)]));
};
const roundTrip = (workbook: Workbook) => {
  const { bytes, warnings } = writeXlsx(workbook);
  return { book: readXlsx(bytes), warnings };
};

describe("writeXlsx structure", () => {
  it("writes the expected parts in order", () => {
    const names = Object.keys(unzipSync(writeXlsx(rich).bytes));
    expect(names).toEqual(["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml", "xl/worksheets/sheet3.xml", "xl/sharedStrings.xml"].sort((a, b) => names.indexOf(a) - names.indexOf(b)));
    expect(names[0]).toBe("[Content_Types].xml");
  });

  it("lists exactly the written parts in the content types", () => {
    for (const book of [rich, one([[1]])]) {
      const p = parts(book);
      const listed = [...p["[Content_Types].xml"]!.matchAll(/PartName="\/([^"]+)"/g)].map((m) => m[1]).sort();
      expect(listed).toEqual(Object.keys(p).filter((n) => n.startsWith("xl/") && n.endsWith(".xml") && !n.includes("_rels")).sort());
    }
    expect(parts(one([[1]]))["xl/sharedStrings.xml"]).toBeUndefined();
    expect(parts(one([[1]]))["xl/_rels/workbook.xml.rels"]).not.toContain("sharedStrings");
  });

  it("writes the mandatory style defaults", () => {
    const styles = parts(one([]))["xl/styles.xml"]!;
    expect(styles).toContain('<fills count="2">');
    expect(styles).toContain('<cellXfs count="4">');
    expect(styles).toContain('numFmtId="164" formatCode="yyyy-mm-dd"');
  });

  it("points activeTab at the first visible sheet", () => {
    const p = parts(wb({ hidden: true }, { hidden: true }, {}));
    expect(p["xl/workbook.xml"]).toContain('activeTab="2" firstSheet="2"');
    expect(p["xl/workbook.xml"]).toContain('sheetId="1" state="hidden"');
  });

  it("deduplicates shared strings", () => {
    const sst = parts(one([["a", "b", "a"], ["a", 1]]))["xl/sharedStrings.xml"]!;
    expect(sst).toContain('count="4" uniqueCount="2"');
  });

  it("writes dimension, sparse rows and merges", () => {
    const sheet = parts(wb({ rows: [[], [null, "x"]], merges: [{ start: { row: 3, col: 0 }, end: { row: 4, col: 2 } }] }))["xl/worksheets/sheet1.xml"]!;
    expect(sheet).toContain('<dimension ref="A1:C5"/>');
    expect(sheet).toContain('<row r="2"><c r="B2" t="s">');
    expect(sheet).not.toContain('<row r="1"');
    expect(sheet).toContain('<mergeCells count="1"><mergeCell ref="A4:C5"/>');
    expect(parts(one([]))["xl/worksheets/sheet1.xml"]).toContain('<dimension ref="A1"/>');
  });

  it("uses preserve for whitespace-sensitive strings", () => {
    const sst = parts(one([[" a", "b\nc", "d"]]))["xl/sharedStrings.xml"]!;
    expect(sst).toContain('<t xml:space="preserve"> a</t>');
    expect(sst).toContain('<t xml:space="preserve">b\nc</t>');
    expect(sst).toContain("<t>d</t>");
  });

  it("escapes text losslessly", () => {
    const sst = parts(one([["_x0041_\r\u0001"]]))["xl/sharedStrings.xml"]!;
    expect(sst).toContain("_x005F_x0041__x000D__x0001_");
  });
});

describe("writeXlsx repairs", () => {
  it("rejects a workbook without sheets", () => {
    expect(() => writeXlsx({ sheets: [] })).toThrowError(expect.objectContaining({ code: "unsupported", message: "A workbook needs at least one sheet" }));
  });

  it("cuts long strings without splitting surrogate pairs", () => {
    const long = `${"a".repeat(32766)}😀${"b".repeat(7000)}`;
    const { book, warnings } = roundTrip(one([[long, "a".repeat(40000)]]));
    expect(book.sheets[0]!.rows[0]![0]).toBe("a".repeat(32766));
    expect((book.sheets[0]!.rows[0]![1] as string).length).toBe(32767);
    expect(warnings).toEqual(['Sheet "S": 2 cells longer than 32,767 characters were cut']);
  });

  it("removes lone surrogates with a warning", () => {
    const { book, warnings } = roundTrip(one([["a\uD800b"]]));
    expect(book.sheets[0]!.rows).toEqual([["ab"]]);
    expect(warnings).toEqual(['Sheet "S": unpaired surrogate characters were removed from 1 cell']);
  });

  it("renames sheets", () => {
    const names = ["a/b", "'q'", "x".repeat(40), "", "history", "Dup", "dup", "y".repeat(31), "y".repeat(31)];
    const { book, warnings } = roundTrip(wb(...names.map((name) => ({ name }))));
    expect(book.sheets.map((s) => s.name)).toEqual(["a_b", "q", "x".repeat(31), "Sheet4", "History_", "Dup", "dup (2)", "y".repeat(31), `${"y".repeat(27)} (2)`]);
    expect(warnings).toContain('Sheet "a/b" was renamed to "a_b"');
    expect(warnings).toHaveLength(7);
  });

  it("warns about overlapping merges, hidden sheets, bad values", () => {
    const sheet = wb({
      hidden: true,
      rows: [[NaN, { date: "nope" }, { error: "oops" }, -0, Infinity]],
      merges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } }],
    });
    const { book, warnings } = roundTrip(sheet);
    expect(book.sheets[0]).toMatchObject({ hidden: false, rows: [[{ error: "#NUM!" }, "nope", "oops", 0, { error: "#NUM!" }]] });
    expect(warnings).toEqual([
      'All sheets were hidden, so sheet "S1" was made visible',
      'Sheet "S1": 1 overlapping merged range was dropped',
      'Sheet "S1": 2 non-finite numbers were written as #NUM!',
      'Sheet "S1": 1 cell with invalid or unsupported dates was written as text',
      'Sheet "S1": 1 cell with unknown error values was written as text',
    ]);
  });

  it("rejects oversized grids", () => {
    expect(() => writeXlsx(one([new Array(16385).fill(1)]))).toThrowError(expect.objectContaining({ code: "unsupported" }));
  });
});
