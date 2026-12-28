import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import type { Cell, Sheet, Workbook } from "./model.js";
import { readOds } from "./ods-read.js";
import { writeOds } from "./ods-write.js";
import { rich } from "./test-support.js";

const wb = (...sheets: Partial<Sheet>[]): Workbook => ({
  sheets: sheets.map((s, i) => ({ name: `S${i + 1}`, rows: [], merges: [], hidden: false, ...s })),
});
const one = (rows: Cell[][], extra: Partial<Sheet> = {}) => wb({ name: "S", rows, ...extra });
const content = (workbook: Workbook) => strFromU8(unzipSync(writeOds(workbook).bytes)["content.xml"]!);
const roundTrip = (workbook: Workbook) => {
  const { bytes, warnings } = writeOds(workbook);
  return { book: readOds(bytes), warnings };
};

describe("writeOds structure", () => {
  it("writes mimetype first, stored, without extra field", () => {
    const { bytes } = writeOds(rich);
    const view = new DataView(bytes.buffer, bytes.byteOffset);
    const nameLen = view.getUint16(26, true);
    expect(view.getUint32(0, true)).toBe(0x04034b50);
    expect(view.getUint16(8, true)).toBe(0);
    expect(view.getUint16(28, true)).toBe(0);
    expect(strFromU8(bytes.subarray(30, 30 + nameLen))).toBe("mimetype");
    expect(strFromU8(bytes.subarray(30 + nameLen, 30 + nameLen + 46))).toBe("application/vnd.oasis.opendocument.spreadsheet");
    expect(Object.keys(unzipSync(bytes))).toEqual(["mimetype", "META-INF/manifest.xml", "styles.xml", "content.xml"]);
  });

  it("links every table style to a defined master page, which Excel requires", () => {
    const files = unzipSync(writeOds(wb({ name: "A" }, { name: "B", hidden: true })).bytes);
    const styles = strFromU8(files["styles.xml"]!);
    const xml = strFromU8(files["content.xml"]!);
    expect(styles).toContain('<style:page-layout style:name="pm1"/>');
    expect(styles).toContain('<office:master-styles><style:master-page style:name="mp1" style:page-layout-name="pm1"/></office:master-styles>');
    const tableStyles = xml.match(/<style:style [^>]*style:family="table"[^>]*>/g)!;
    expect(tableStyles).toHaveLength(2);
    for (const tag of tableStyles) expect(tag).toContain('style:master-page-name="mp1"');
  });

  it("writes no trailing padding and collapses empty rows", () => {
    const xml = content(one([["a"], [], [], [], ["b"], [], []]));
    expect(xml.match(/<table:table-row/g)).toHaveLength(3);
    expect(xml).toContain('<table:table-row table:number-rows-repeated="3"><table:table-cell table:number-columns-repeated="1"/></table:table-row>');
    expect(xml.trimEnd().endsWith("</office:document-content>")).toBe(true);
  });

  it("collapses null cells without trailing padding", () => {
    const xml = content(one([[null, null, null, "x", null, null]]));
    expect(xml).toContain('<table:table-column table:number-columns-repeated="4"/>');
    expect(xml).toContain('<table:table-cell table:number-columns-repeated="3"/><table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell></table:table-row>');
  });

  it("writes an empty sheet as one empty row", () => {
    expect(content(one([]))).toContain("<table:table-row><table:table-cell/></table:table-row>");
    expect(readOds(writeOds(one([])).bytes).sheets[0]!.rows).toEqual([]);
  });

  it("writes spans, covered cells and extends rows for merges", () => {
    const xml = content(one([["m"]], { merges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 2 } }] }));
    expect(xml).toContain('table:number-columns-spanned="3" table:number-rows-spanned="3"');
    expect(xml).toContain('<table:covered-table-cell table:number-columns-repeated="2"/>');
    expect(xml).toContain('<table:covered-table-cell table:number-columns-repeated="3"/>');
    expect(xml.match(/<table:table-row/g)).toHaveLength(3);
  });

  it("encodes text with ODF whitespace rules", () => {
    const xml = content(one([["a\r\nb", "  x \t y  ", ""]]));
    expect(xml).toContain("<text:p>a</text:p><text:p>b</text:p>");
    expect(xml).toContain('<text:p><text:s text:c="2"/>x <text:tab/> y <text:s text:c="1"/></text:p>');
    expect(xml).toContain('office:string-value=""');
  });

  it("encodes errors the LibreOffice way", () => {
    expect(content(one([[{ error: "#DIV/0!" }]]))).toContain('table:formula="of:=#DIV/0!" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>#DIV/0!</text:p>');
  });

  it("encodes dates and times", () => {
    const xml = content(one([[{ date: "2026-12-28" }, { date: "2026-12-28T14:45:00" }, { date: "14:45:00.500" }]]));
    expect(xml).toContain('table:style-name="ce1" office:value-type="date" office:date-value="2026-12-28"');
    expect(xml).toContain('table:style-name="ce2" office:value-type="date" office:date-value="2026-12-28T14:45:00"');
    expect(xml).toContain('table:style-name="ce3" office:value-type="time" office:time-value="PT14H45M00.500S"');
  });
});

describe("writeOds repairs", () => {
  it("rejects a workbook without sheets", () => {
    expect(() => writeOds({ sheets: [] })).toThrowError(expect.objectContaining({ code: "unsupported" }));
  });

  it("removes illegal characters with a warning, with no length limit", () => {
    const long = "a".repeat(40000);
    const { book, warnings } = roundTrip(one([["a\u0001b", long]]));
    expect(book.sheets[0]!.rows).toEqual([["ab", long]]);
    expect(warnings).toEqual(['Sheet "S": characters that XML cannot hold were removed from 1 cell']);
  });

  it("drops values under merged cells", () => {
    const { book, warnings } = roundTrip(one([["m", "x", "y"], ["z"]], { merges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }] }));
    expect(book.sheets[0]!.rows).toEqual([["m", null, "y"]]);
    expect(warnings).toEqual(['Sheet "S": 2 cells hidden under merged cells were dropped']);
  });

  it("renames sheets", () => {
    const names = ["a/b", "'q'", "", "Dup", "dup", "x".repeat(40)];
    const { book, warnings } = roundTrip(wb(...names.map((name) => ({ name }))));
    expect(book.sheets.map((s) => s.name)).toEqual(["a_b", "q", "Sheet3", "Dup", "dup (2)", "x".repeat(40)]);
    expect(warnings).toEqual(['Sheet "a/b" was renamed to "a_b"', 'Sheet "\'q\'" was renamed to "q"', 'Sheet "" was renamed to "Sheet3"', 'Sheet "dup" was renamed to "dup (2)"']);
  });

  it("repairs bad values and hidden sheets", () => {
    const { book, warnings } = roundTrip(wb({ hidden: true, rows: [[NaN, { date: "nope" }, { error: "oops" }]] }));
    expect(book.sheets[0]).toMatchObject({ hidden: false, rows: [[{ error: "#NUM!" }, "nope", "oops"]] });
    expect(warnings).toHaveLength(4);
  });

  it("rejects oversized grids", () => {
    expect(() => writeOds(one([new Array(16385).fill(1)]))).toThrowError(expect.objectContaining({ code: "unsupported" }));
  });
});
