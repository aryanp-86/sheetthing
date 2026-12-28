import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { readOds } from "./ods-read.js";
import { readXlsx } from "./xlsx-read.js";

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)));

const excelMacRows = [
  ["Text", "Hello, Excel!", "Plain text", null, "Date only", { date: "2026-12-28" }, null, "Category", "Value"],
  ["Whole number", 42, "Integer", null, "Date + time", { date: "2026-12-28T14:45:00" }, null, "Alpha", 12],
  ["Decimal", 3.14159, "Decimal number", null, "Time only", { date: "10:30:00" }, null, "Beta", 19],
  ["Percentage", 0.275, "Stored as 27.5%", null, null, null, null, "Gamma", 7],
  ["Boolean", 1, "TRUE/FALSE value", null, "Merged & Centered", null, null, "Delta", 15],
  ["Division error", { error: "#DIV/0!" }, "Excel will evaluate this as #DIV/0! when opened/recalculated"],
  ["Formula", 84, "Multiplies the whole number in B3 by 2"],
  ["Hindi / emoji", "नमस्ते दुनिया 🌏", "Unicode text"],
  ["Line break", "First line Second line", "Two lines in one cell (equivalent to Option+Enter)"],
];
const excelMacMerges = [{ start: { row: 4, col: 4 }, end: { row: 4, col: 5 } }];

describe("real files", () => {
  it("reads the openpyxl format test workbook", () => {
    const { sheets } = readXlsx(fixture("openpyxl-format-test.xlsx"));
    expect(sheets.map((s) => [s.name, s.hidden])).toEqual([
      ["Test Data", false],
      ["Hidden Data", true],
    ]);
    const [data, hidden] = sheets;
    expect(data!.merges).toEqual([{ start: { row: 5, col: 4 }, end: { row: 5, col: 5 } }]);
    expect(data!.rows).toEqual([
      ["Data Type", "Example Value", "Notes", null, "Date / Time Examples", null, null, "Chart Data"],
      ["Text", "Hello, Excel!", "Plain text", null, "Date only", { date: "2026-12-28" }, null, "Category", "Value"],
      ["Whole number", 42, "Integer", null, "Date + time", { date: "2026-12-28T14:45:00" }, null, "Alpha", 12],
      ["Decimal", 3.14159, "Decimal number", null, "Time only", { date: "10:30:00" }, null, "Beta", 19],
      ["Percentage", 0.275, "Stored as 27.5%", null, null, null, null, "Gamma", 7],
      ["Boolean", true, "TRUE/FALSE value", null, "Merged & Centered", null, null, "Delta", 15],
      ["Division error", null, "Excel will evaluate this as #DIV/0! when opened/recalculated"],
      ["Formula", null, "Multiplies the whole number in B3 by 2"],
      ["Hindi / emoji", "नमस्ते दुनिया 🌏", "Unicode text"],
      ["Line break", "First line\nSecond line", "Two lines in one cell (equivalent to Option+Enter)"],
    ]);
    expect(hidden!.rows).toEqual([["This sheet is intentionally hidden"], ["Example", 123]]);
  });

  it("reads a workbook saved by Excel for Mac", () => {
    const { sheets } = readXlsx(fixture("excel-mac.xlsx"));
    expect(sheets).toHaveLength(1);
    const [sheet] = sheets;
    expect(sheet!.name).toBe("Sheet1");
    expect(sheet!.hidden).toBe(false);
    expect(sheet!.merges).toEqual(excelMacMerges);
    expect(sheet!.rows).toEqual(excelMacRows);

  });

  it("reads the same workbook saved as ods by Excel for Mac", () => {
    const { sheets } = readOds(fixture("excel-mac.ods"));
    expect(sheets).toHaveLength(1);
    const [sheet] = sheets;
    expect(sheet!.name).toBe("Sheet1");
    expect(sheet!.hidden).toBe(false);
    expect(sheet!.merges).toEqual(excelMacMerges);
    expect(sheet!.rows).toEqual(excelMacRows);
    expect(readOds(fixture("excel-mac.ods"))).toEqual(readXlsx(fixture("excel-mac.xlsx")));
  });
});
