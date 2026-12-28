import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import type { Workbook } from "./model.js";
import { readOds } from "./ods-read.js";
import { writeOds } from "./ods-write.js";
import { excelMacMerges, excelMacRows, rich } from "./test-support.js";
import { readXlsx } from "./xlsx-read.js";
import { writeXlsx } from "./xlsx-write.js";

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)));

describe("round trips", () => {
  it("xlsx round trips a rich workbook", () => {
    const { bytes, warnings } = writeXlsx(rich);
    expect(warnings).toEqual([]);
    expect(readXlsx(bytes)).toEqual(rich);
  });

  it("ods round trips a rich workbook", () => {
    const { bytes, warnings } = writeOds(rich);
    expect(warnings).toEqual([]);
    expect(readOds(bytes)).toEqual(rich);
  });

  it("round trips the Excel for Mac fixtures through both writers", () => {
    const xlsx = readXlsx(fixture("excel-mac.xlsx"));
    expect(xlsx.sheets[0]!.rows).toEqual(excelMacRows);
    expect(xlsx.sheets[0]!.merges).toEqual(excelMacMerges);
    for (const wb of [xlsx, readOds(fixture("excel-mac.ods"))]) {
      expect(readXlsx(writeXlsx(wb).bytes)).toEqual(xlsx);
      expect(readOds(writeOds(wb).bytes)).toEqual(xlsx);
    }
    expect(readOds(writeOds(readXlsx(fixture("excel-mac.xlsx"))).bytes)).toEqual(xlsx);
  });

  it("round trips whitespace and control characters through xlsx", () => {
    const text = ["a\r\nb", "\u0001x", "_x0041_", "_x005F_x0041_", "😀", "\r", "  "];
    const wb: Workbook = { sheets: [{ name: "S", hidden: false, rows: [text], merges: [] }] };
    expect(readXlsx(writeXlsx(wb).bytes).sheets[0]!.rows).toEqual([text]);
  });
});
