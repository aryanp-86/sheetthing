import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { SheetError } from "./errors.js";
import type { SheetErrorCode } from "./errors.js";
import { MAIN, makeXlsx, relsXml, REL, sheetXml, sstXml, stylesXml } from "./test-support.js";
import type { XlsxParts } from "./test-support.js";
import { readXlsx } from "./xlsx-read.js";

const rowsOf = (data: string, parts: XlsxParts = {}) => readXlsx(makeXlsx(parts, [sheetXml(data)])).sheets[0]!.rows;
const cell = (xml: string, parts: XlsxParts = {}) => rowsOf(`<row r="1">${xml}</row>`, parts)[0]![0];
const styled = (format: string | number, value: string) =>
  cell(`<c s="1"><v>${value}</v></c>`, {
    "xl/styles.xml": typeof format === "number" ? stylesXml({}, [0, format]) : stylesXml({ 200: format }, [0, 200]),
    "xl/_rels/workbook.xml.rels": relsXml([
      ["rId1", "worksheet", "worksheets/sheet1.xml"],
      ["rId9", "styles", "styles.xml"],
    ]),
  });

const codeOf = (fn: () => unknown): SheetErrorCode | undefined => {
  try {
    fn();
  } catch (e) {
    if (e instanceof SheetError) return e.code;
    throw e;
  }
};

const withSst = (items: string[]): XlsxParts => ({
  "xl/sharedStrings.xml": sstXml(items),
  "xl/_rels/workbook.xml.rels": relsXml([
    ["rId1", "worksheet", "worksheets/sheet1.xml"],
    ["rId8", "sharedStrings", "sharedStrings.xml"],
  ]),
});

describe("values", () => {
  it("reads shared strings with rich text, phonetics and unescaping", () => {
    const parts = withSst([
      "<t>plain</t>",
      "<r><t>ri</t></r><r><t xml:space=\"preserve\"> ch </t></r>",
      "<t>漢字</t><rPh sb=\"0\" eb=\"2\"><t>カンジ</t></rPh>",
      "<t>a_x000D_b</t>",
      "<t>_x005F_x0041_</t>",
    ]);
    expect(rowsOf(`<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="s"><v>2</v></c><c t="s"><v>3</v></c><c t="s"><v>4</v></c></row>`, parts)).toEqual([
      ["plain", "ri ch ", "漢字", "a\rb", "_x0041_"],
    ]);
  });

  it("reads numbers, booleans, errors, str, inline strings", () => {
    expect(
      rowsOf(
        `<row><c><v>1.5</v></c><c t="n"><v>-2</v></c><c t="b"><v>1</v></c><c t="b"><v>false</v></c><c t="e"><v>#DIV/0!</v></c><c t="str"><f>A1</f><v>x_x000D_y</v></c>` +
          `<c t="inlineStr"><is><t>in</t><r><t>line</t></r><rPh><t>ph</t></rPh></is></c><c><f>1+1</f></c><c s="0"/><c><v></v></c></row>`,
      ),
    ).toEqual([[1.5, -2, true, false, { error: "#DIV/0!" }, "x\ry", "inline"]]);
  });

  it("falls back to raw text for non-finite numbers and rejects bad booleans", () => {
    expect(cell(`<c><v>abc</v></c>`)).toBe("abc");
    expect(cell(`<c><v>0x1A</v></c>`)).toBe("0x1A");
    expect(cell(`<c><v>1e3</v></c>`)).toBe(1000);
    expect(cell(`<c><v>.5</v></c>`)).toBe(0.5);
    expect(codeOf(() => cell(`<c t="b"><v>2</v></c>`))).toBe("unreadable");
  });

  it("applies round15 and normalizes negative zero", () => {
    expect(cell(`<c><v>0.30000000000000004</v></c>`)).toBe(0.3);
    expect(Object.is(cell(`<c><v>-0</v></c>`), 0)).toBe(true);
  });

  it("rejects bad shared string references", () => {
    expect(codeOf(() => cell(`<c t="s"><v>0</v></c>`))).toBe("unreadable");
    expect(codeOf(() => cell(`<c t="s"><v>5</v></c>`, withSst(["<t>a</t>"])))).toBe("unreadable");
    expect(codeOf(() => cell(`<c t="s"><v>x</v></c>`, withSst(["<t>a</t>"])))).toBe("unreadable");
  });
});

describe("positions", () => {
  it("handles missing r on rows and cells", () => {
    expect(rowsOf(`<row><c><v>1</v></c><c><v>2</v></c></row><row><c><v>3</v></c></row>`)).toEqual([[1, 2], [3]]);
    expect(rowsOf(`<row r="3"><c><v>1</v></c></row><row><c><v>2</v></c></row>`)).toEqual([[], [], [1], [2]]);
  });

  it("trusts cell refs and keeps sparse cells dense", () => {
    expect(rowsOf(`<row r="1"><c r="A1" t="inlineStr"><is><t>v</t></is></c></row><row r="3"><c r="C3" t="inlineStr"><is><t>w</t></is></c></row>`)).toEqual([["v"], [], [null, null, "w"]]);
    expect(rowsOf(`<row r="1"><c r="B2"><v>1</v></c></row>`)).toEqual([[], [null, 1]]);
  });

  it("rejects invalid positions", () => {
    expect(codeOf(() => rowsOf(`<row r="1048577"><c><v>1</v></c></row>`))).toBe("unreadable");
    expect(codeOf(() => rowsOf(`<row><c r="ZZZ9"><v>1</v></c></row>`))).toBe("unreadable");
  });

  it("returns [] for an empty sheet", () => {
    expect(rowsOf("")).toEqual([]);
  });
});

describe("dates", () => {
  it.each([
    [14, "45000", { date: "2023-03-15" }],
    [22, "45000.5", { date: "2023-03-15T12:00:00" }],
    [20, "0.5", { date: "12:00:00" }],
    [31, "45000", { date: "2023-03-15" }],
    [1, "45000", 45000],
    [46, "1.5", 1.5],
    [14, "60", 60],
    [14, "-1", -1],
  ])("builtin %s value %s", (id, value, expected) => expect(styled(id, value)).toEqual(expected));

  it.each([
    ["yyyy-mm-dd", "45000", { date: "2023-03-15" }],
    ["dd/mm/yyyy hh:mm", "45000.5", { date: "2023-03-15T12:00:00" }],
    ["[$-409]mmmm d, yyyy;@", "45000", { date: "2023-03-15" }],
    ["mm:ss", "0.5", { date: "12:00:00" }],
    ["m/d", "45000", { date: "2023-03-15" }],
    ["[h]:mm:ss", "1.5", 1.5],
    ["0.00E+00", "1.5", 1.5],
    ['0.0" days"', "1.5", 1.5],
    ["[Red]#,##0", "1500", 1500],
    ["General", "1.5", 1.5],
  ])("custom %s value %s", (format, value, expected) => expect(styled(format, value)).toEqual(expected));

  it("overrides built-in ids with custom formats and ignores cellStyleXfs", () => {
    const parts: XlsxParts = {
      "xl/styles.xml": stylesXml({ 14: "0.00" }, [14]),
      "xl/_rels/workbook.xml.rels": relsXml([["rId1", "worksheet", "worksheets/sheet1.xml"], ["rId9", "styles", "styles.xml"]]),
    };
    expect(cell(`<c s="0"><v>45000</v></c>`, parts)).toBe(45000);
  });

  it("ignores numFmt entries inside dxfs", () => {
    const styles = `<styleSheet xmlns="${MAIN}"><numFmts><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts><cellXfs><xf numFmtId="0"/><xf numFmtId="164"/></cellXfs><dxfs><dxf><numFmt numFmtId="164" formatCode="0.00"/></dxf></dxfs></styleSheet>`;
    const parts: XlsxParts = {
      "xl/styles.xml": styles,
      "xl/_rels/workbook.xml.rels": relsXml([["rId1", "worksheet", "worksheets/sheet1.xml"], ["rId9", "styles", "styles.xml"]]),
    };
    expect(cell(`<c s="1"><v>45000</v></c>`, parts)).toEqual({ date: "2023-03-15" });
  });

  it.each(["1", "true"])("honours date1904=%s", (flag) => {
    const parts: XlsxParts = {
      "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><workbookPr date1904="${flag}"/><sheets><sheet name="S" r:id="rId1"/></sheets></workbook>`,
      "xl/styles.xml": stylesXml({}, [0, 14]),
      "xl/_rels/workbook.xml.rels": relsXml([["rId1", "worksheet", "worksheets/sheet1.xml"], ["rId9", "styles", "styles.xml"]]),
    };
    expect(cell(`<c s="1"><v>0</v></c>`, parts)).toEqual({ date: "1904-01-01" });
  });

  it.each([
    ["2023-03-15", 0, { date: "2023-03-15" }],
    ["2023-03-15T10:20:30", 0, { date: "2023-03-15T10:20:30" }],
    ["2023-03-15T10:20:30Z", 0, { date: "2023-03-15T10:20:30" }],
    ["2023-03-15T10:20:30+05:30", 0, { date: "2023-03-15T10:20:30" }],
    ["2023-03-15T10:20:30.5", 0, { date: "2023-03-15T10:20:30.500" }],
    ["2023-03-15T10:20:30.000", 0, { date: "2023-03-15T10:20:30" }],
    ["2023-03-15T10:20:30.123456", 0, { date: "2023-03-15T10:20:30.123" }],
    ["garbage", 0, "garbage"],
  ])("t=d %s", (text, _s, expected) => expect(cell(`<c t="d"><v>${text}</v></c>`)).toEqual(expected));

  it("t=d honours the style kind", () => {
    const parts: XlsxParts = {
      "xl/styles.xml": stylesXml({}, [0, 14, 20]),
      "xl/_rels/workbook.xml.rels": relsXml([["rId1", "worksheet", "worksheets/sheet1.xml"], ["rId9", "styles", "styles.xml"]]),
    };
    expect(cell(`<c t="d" s="1"><v>2023-03-15T10:20:30</v></c>`, parts)).toEqual({ date: "2023-03-15" });
    expect(cell(`<c t="d" s="2"><v>2023-03-15T10:20:30</v></c>`, parts)).toEqual({ date: "10:20:30" });
  });
});

describe("workbook structure", () => {
  it("reads merges, skipping invalid ones", () => {
    const book = readXlsx(makeXlsx({}, [sheetXml(`<row><c><v>1</v></c></row>`, `<mergeCells><mergeCell ref="A1:B2"/><mergeCell ref="bad"/><mergeCell ref="C3"/></mergeCells>`)]));
    expect(book.sheets[0]!.merges).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
      { start: { row: 2, col: 2 }, end: { row: 2, col: 2 } },
    ]);
  });

  it("reads hidden states", () => {
    const parts: XlsxParts = {
      "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="A" r:id="rId1"/><sheet name="B" state="hidden" r:id="rId2"/><sheet name="C" state="veryHidden" r:id="rId3"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": relsXml([1, 2, 3].map((i) => [`rId${i}`, "worksheet", `worksheets/sheet${i}.xml`])),
    };
    const book = readXlsx(makeXlsx(parts, [sheetXml(""), sheetXml(""), sheetXml("")]));
    expect(book.sheets.map((s) => [s.name, s.hidden])).toEqual([["A", false], ["B", true], ["C", true]]);
  });

  it("skips chart sheets and keeps order", () => {
    const parts: XlsxParts = {
      "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="One" r:id="rId1"/><sheet name="Chart" r:id="rId2"/><sheet name="Two" r:id="rId3"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": relsXml([
        ["rId1", "worksheet", "worksheets/sheet1.xml"],
        ["rId2", "chartsheet", "chartsheets/sheet1.xml"],
        ["rId3", "worksheet", "worksheets/sheet2.xml"],
      ]),
      "xl/chartsheets/sheet1.xml": "<chartsheet/>",
    };
    expect(readXlsx(makeXlsx(parts, [sheetXml(""), sheetXml("")])).sheets.map((s) => s.name)).toEqual(["One", "Two"]);
  });

  it("returns no sheets for a workbook without worksheets", () => {
    const parts: XlsxParts = { "xl/workbook.xml": `<workbook xmlns="${MAIN}"><sheets/></workbook>` };
    expect(readXlsx(makeXlsx(parts))).toEqual({ sheets: [] });
  });

  it("rejects a worksheet rel with a missing part", () => {
    expect(codeOf(() => readXlsx(makeXlsx({ "xl/worksheets/sheet1.xml": null })))).toBe("unreadable");
  });

  it("reads OpenXML SDK style prefixes", () => {
    const parts: XlsxParts = {
      "xl/workbook.xml": `<x:workbook xmlns:x="${MAIN}" xmlns:r="${REL}"><x:sheets><x:sheet name="P" r:id="rId1"/></x:sheets></x:workbook>`,
    };
    const sheet = `<x:worksheet xmlns:x="${MAIN}"><x:sheetData><x:row r="1"><x:c r="A1" t="b"><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>`;
    expect(readXlsx(makeXlsx(parts, [sheet])).sheets[0]).toMatchObject({ name: "P", rows: [[true]] });
  });

  it("reads strict namespaces and purl rel types", () => {
    const smain = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    const srel = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const parts: XlsxParts = {
      "_rels/.rels": relsXml([["rId1", "officeDocument", "xl/workbook.xml"]], srel),
      "xl/workbook.xml": `<workbook xmlns="${smain}" xmlns:r="${srel}"><sheets><sheet name="S" r:id="rId1"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": relsXml([["rId1", "worksheet", "worksheets/sheet1.xml"], ["rId2", "sharedStrings", "sharedStrings.xml"]], srel),
      "xl/sharedStrings.xml": `<sst xmlns="${smain}"><si><t>strict</t></si></sst>`,
    };
    const sheet = `<worksheet xmlns="${smain}"><sheetData><row><c t="s"><v>0</v></c></row></sheetData></worksheet>`;
    expect(readXlsx(makeXlsx(parts, [sheet])).sheets[0]!.rows).toEqual([["strict"]]);
  });

  it("supports a non-default workbook path, case mismatches and percent-encoded targets", () => {
    const parts: XlsxParts = {
      "_rels/.rels": relsXml([["rId1", "officeDocument", "/book/main.xml"]]),
      "xl/workbook.xml": null,
      "xl/_rels/workbook.xml.rels": null,
      "xl/worksheets/sheet1.xml": null,
      "book/main.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="A" r:id="rId1"/><sheet name="B" r:id="rId2"/></sheets></workbook>`,
      "book/_rels/main.xml.rels": relsXml([["rId1", "worksheet", "sheets/one.xml"], ["rId2", "worksheet", "sheets/my%20two.xml"]]),
      "book/Sheets/ONE.xml": sheetXml(`<row><c><v>1</v></c></row>`),
      "book/sheets/my two.xml": sheetXml(`<row><c><v>2</v></c></row>`),
    };
    expect(readXlsx(makeXlsx(parts)).sheets.map((s) => s.rows)).toEqual([[[1]], [[2]]]);
  });

  it("falls back to xl/workbook.xml without package rels", () => {
    expect(readXlsx(makeXlsx({ "_rels/.rels": null }, [sheetXml(`<row><c><v>7</v></c></row>`)])).sheets[0]!.rows).toEqual([[7]]);
  });

  it("rejects xlsb and packages without a workbook", () => {
    const bin = makeXlsx({ "_rels/.rels": relsXml([["rId1", "officeDocument", "xl/workbook.bin"]]) });
    expect(codeOf(() => readXlsx(bin))).toBe("unsupported");
    expect(codeOf(() => readXlsx(zipSync({ "a.txt": strToU8("x") })))).toBe("unreadable");
  });
});

describe("file detection", () => {
  const cfb = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  it("classifies CFB files", () => {
    const marker = [..."EncryptedPackage"].flatMap((c) => [c.charCodeAt(0), 0]);
    expect(codeOf(() => readXlsx(Uint8Array.from([...cfb, 1, 2, 3, ...marker, 4])))).toBe("encrypted");
    expect(codeOf(() => readXlsx(Uint8Array.from([...cfb, 1, 2, 3])))).toBe("unsupported");
  });

  it("rejects random bytes", () => {
    expect(codeOf(() => readXlsx(strToU8("hello world")))).toBe("unreadable");
  });
});

describe("limits", () => {
  const dense = `<row>${"<c><v>1</v></c>".repeat(10)}</row>`.repeat(10);
  it("caps dense sheets", () => {
    expect(codeOf(() => readXlsx(makeXlsx({}, [sheetXml(dense)]), { maxCells: 50 }))).toBe("too_large");
    expect(readXlsx(makeXlsx({}, [sheetXml(dense)]), { maxCells: 200 }).sheets[0]!.rows).toHaveLength(10);
  });

  it("caps sparse sheets", () => {
    const sparse = `<row r="1"><c r="A1"><v>1</v></c></row><row r="1000"><c r="Z1000"><v>1</v></c></row>`;
    expect(codeOf(() => readXlsx(makeXlsx({}, [sheetXml(sparse)]), { maxCells: 100 }))).toBe("too_large");
  });

  it("shares the budget across sheets", () => {
    const one = sheetXml(`<row>${"<c><v>1</v></c>".repeat(30)}</row>`);
    expect(readXlsx(makeXlsx({}, [one]), { maxCells: 40 }).sheets).toHaveLength(1);
    expect(codeOf(() => readXlsx(makeXlsx({}, [one, one]), { maxCells: 40 }))).toBe("too_large");
  });

  it("rejects a DOCTYPE in a sheet", () => {
    const xml = `<!DOCTYPE worksheet [<!ENTITY e "x">]>` + sheetXml(`<row><c t="str"><v>&e;</v></c></row>`);
    expect(codeOf(() => readXlsx(makeXlsx({}, [xml])))).toBe("unreadable");
  });
});
