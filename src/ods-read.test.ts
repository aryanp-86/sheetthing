import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { SheetError } from "./errors.js";
import type { SheetErrorCode } from "./errors.js";
import { dateStyle, makeOds, ODS_MIME, odsContent, odsManifest, odsStyles } from "./test-support.js";
import { readOds } from "./ods-read.js";

const table = (rows: string, name = "S", attrs = "") => `<table:table table:name="${name}"${attrs}>${rows}</table:table>`;
const row = (cells: string, attrs = "") => `<table:table-row${attrs}>${cells}</table:table-row>`;
const rowsOf = (cells: string) => readOds(makeOds({ content: odsContent(table(row(cells))) })).sheets[0]!.rows[0]!;
const one = (cell: string) => rowsOf(cell)[0];
const val = (attrs: string, text = "") => `<table:table-cell ${attrs}>${text ? `<text:p>${text}</text:p>` : ""}</table:table-cell>`;

const codeOf = (fn: () => unknown): SheetErrorCode | undefined => {
  try {
    fn();
  } catch (e) {
    if (e instanceof SheetError) return e.code;
    throw e;
  }
};

describe("values", () => {
  it("reads numeric types, booleans and strings", () => {
    expect(
      rowsOf(
        val('office:value-type="float" office:value="1.5"', "1.5") +
          val('office:value-type="percentage" office:value="0.25"') +
          val('office:value-type="currency" office:value="9" office:currency="USD"') +
          val('office:value-type="boolean" office:boolean-value="true"') +
          val('office:value-type="boolean" office:boolean-value="false"') +
          val('office:value-type="string" office:string-value="attr"', "text") +
          val('office:value-type="string"', "from text") +
          val('office:value-type="float" office:value="0x1A"', "0x1A") +
          val('office:value-type="float"') +
          val('office:value-type="float" office:value="0.30000000000000004"'),
      ),
    ).toEqual([1.5, 0.25, 9, true, false, "attr", "from text", "0x1A", null, 0.3]);
  });

  it("rejects a bad boolean", () => {
    expect(codeOf(() => one(val('office:value-type="boolean" office:boolean-value="maybe"')))).toBe("unreadable");
  });

  it("reads dates and times", () => {
    expect(
      rowsOf(
        val('office:value-type="date" office:date-value="2023-03-15"') +
          val('office:value-type="date" office:date-value="2023-03-15T10:20:30"') +
          val('office:value-type="date" office:date-value="2023-03-15T10:20:30.5+02:00"') +
          val('office:value-type="date" office:date-value="junk"') +
          val('office:value-type="time" office:time-value="PT10H30M00S"') +
          val('office:value-type="time" office:time-value="PT10H30M00.5S"') +
          val('office:value-type="time" office:time-value="PT36H"') +
          val('office:value-type="time" office:time-value="-PT1H"') +
          val('office:value-type="time" office:time-value="P1DT2H"') +
          val('office:value-type="time" office:time-value="nope"') +
          val('office:value-type="time" office:time-value="PT0S"'),
      ),
    ).toEqual([
      { date: "2023-03-15" },
      { date: "2023-03-15T10:20:30" },
      { date: "2023-03-15T10:20:30.500" },
      "junk",
      { date: "10:30:00" },
      { date: "10:30:00.500" },
      1.5,
      -0.0416666666666667,
      1.08333333333333,
      "nope",
      { date: "00:00:00" },
    ]);
  });

  it("reads LibreOffice error cells", () => {
    expect(one(val('office:value-type="string" calcext:value-type="error"', "#DIV/0!"))).toEqual({ error: "#DIV/0!" });
    expect(one(val('calcext:value-type="error"', "#N/A"))).toEqual({ error: "#N/A" });
  });

  it("uses text for cells without a value type and ignores formulas", () => {
    expect(rowsOf(val("", "plain") + val('table:formula="of:=1+1" office:value-type="float" office:value="2"') + val(""))).toEqual(["plain", 2]);
  });
});

describe("text", () => {
  it("joins paragraphs and handles spaces, tabs, breaks and inline elements", () => {
    const text =
      `<text:p>a<text:s text:c="3"/>b<text:tab/>c<text:line-break/>d</text:p>` +
      `<text:p>x <text:span>y</text:span> <text:a xlink:href="http://x">z</text:a></text:p>` +
      `<text:h>head</text:h>`;
    expect(one(`<table:table-cell office:value-type="string">${text}</table:table-cell>`)).toBe("a   b\tc\nd\nx y z\nhead");
  });

  it("collapses raw whitespace but not generated whitespace", () => {
    expect(one(val('office:value-type="string"', "a  \n\t  b<text:s/> <text:s/>c"))).toBe("a b   c");
  });

  it("skips annotations and notes", () => {
    const cell = `<table:table-cell office:value-type="string"><office:annotation><text:p>secret</text:p></office:annotation><text:p>shown<text:note><text:note-body><text:p>foot</text:p></text:note-body></text:note></text:p></table:table-cell>`;
    expect(one(cell)).toBe("shown");
  });
});

describe("repeats and padding", () => {
  it("repeats values across columns and rows", () => {
    const cells = `<table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="3"/>`;
    const wb = readOds(makeOds({ content: odsContent(table(row(cells, ' table:number-rows-repeated="2"'))) }));
    expect(wb.sheets[0]!.rows).toEqual([[1, 1, 1], [1, 1, 1]]);
  });

  it("skips padding quickly and lands later rows at the right index", () => {
    const pad = row(`<table:table-cell table:number-columns-repeated="1024"/>`, ' table:number-rows-repeated="1048000"');
    const real = row(val('office:value-type="float" office:value="7"'));
    const tail = row(`<table:table-cell table:number-columns-repeated="16384"/>`, ' table:number-rows-repeated="1048576"');
    const start = performance.now();
    const wb = readOds(makeOds({ content: odsContent(table(pad + real + tail)) }));
    expect(performance.now() - start).toBeLessThan(1000);
    expect(wb.sheets[0]!.rows).toHaveLength(1_048_001);
    expect(wb.sheets[0]!.rows[1_048_000]).toEqual([7]);
  });

  it("produces no rows for trailing padding", () => {
    const wb = readOds(makeOds({ content: odsContent(table(row(val('office:value-type="float" office:value="1"')) + row(`<table:table-cell table:number-columns-repeated="1024"/>`, ' table:number-rows-repeated="1048575"'))) }));
    expect(wb.sheets[0]!.rows).toEqual([[1]]);
  });

  it("ignores values past the grid bounds", () => {
    const r = row(`<table:table-cell table:number-columns-repeated="16384"/>` + val('office:value-type="float" office:value="1"'));
    expect(readOds(makeOds({ content: odsContent(table(r)) })).sheets[0]!.rows).toEqual([]);
  });

  it("applies the cell budget to repeated values", () => {
    const r = row(val('office:value-type="float" office:value="1"'), ' table:number-rows-repeated="1000000"');
    expect(codeOf(() => readOds(makeOds({ content: odsContent(table(r)) }), { maxCells: 1000 }))).toBe("too_large");
  });

  it("shares the budget across sheets", () => {
    const sheet = (n: string) => table(row(val('office:value-type="float" office:value="1"').repeat(30)), n);
    const content = odsContent(sheet("A") + sheet("B"));
    expect(readOds(makeOds({ content }), { maxCells: 70 }).sheets).toHaveLength(2);
    expect(codeOf(() => readOds(makeOds({ content }), { maxCells: 40 }))).toBe("too_large");
  });
});

describe("structure", () => {
  it("records merges and covered cells", () => {
    const r1 = row(`<table:table-cell office:value-type="string" table:number-columns-spanned="2" table:number-rows-spanned="2"><text:p>m</text:p></table:table-cell><table:covered-table-cell><text:p>hidden</text:p></table:covered-table-cell>${val('office:value-type="float" office:value="3"')}`);
    const r2 = row(`<table:covered-table-cell table:number-columns-repeated="2"/>${val('office:value-type="float" office:value="4"')}`);
    const sheet = readOds(makeOds({ content: odsContent(table(r1 + r2)) })).sheets[0]!;
    expect(sheet.rows).toEqual([["m", null, 3], [null, null, 4]]);
    expect(sheet.merges).toEqual([{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }]);
  });

  it("clips merges to the grid", () => {
    const r = row(`<table:table-cell office:value-type="float" office:value="1" table:number-columns-spanned="99999"/>`);
    expect(readOds(makeOds({ content: odsContent(table(r)) })).sheets[0]!.merges[0]!.end.col).toBe(16383);
  });

  it("reads rows in header rows and groups", () => {
    const c = (n: number) => row(val(`office:value-type="float" office:value="${n}"`));
    const body = `<table:table-header-rows>${c(1)}</table:table-header-rows><table:table-row-group><table:table-rows>${c(2)}</table:table-rows></table:table-row-group>${c(3)}`;
    expect(readOds(makeOds({ content: odsContent(table(body)) })).sheets[0]!.rows).toEqual([[1], [2], [3]]);
  });

  it("ignores nested tables", () => {
    const nested = `<table:table-cell office:value-type="string"><text:p>outer</text:p>${table(row(val('office:value-type="float" office:value="9"')), "Inner")}</table:table-cell>`;
    const wb = readOds(makeOds({ content: odsContent(table(row(nested) + row(val('office:value-type="float" office:value="2"')))) }));
    expect(wb.sheets.map((s) => s.name)).toEqual(["S"]);
    expect(wb.sheets[0]!.rows).toEqual([["outer"], [2]]);
  });

  it("marks hidden sheets from automatic styles", () => {
    const styles = `<style:style style:name="ta1" style:family="table"><style:table-properties table:display="true"/></style:style><style:style style:name="ta2" style:family="table"><style:table-properties table:display="false"/></style:style>`;
    const wb = readOds(makeOds({ content: odsContent(table("", "A", ' table:style-name="ta1"') + table("", "B", ' table:style-name="ta2"') + table("", "C"), styles) }));
    expect(wb.sheets.map((s) => [s.name, s.hidden])).toEqual([["A", false], ["B", true], ["C", false]]);
  });

  it("returns no sheets for an empty spreadsheet", () => {
    expect(readOds(makeOds())).toEqual({ sheets: [] });
  });
});

describe("file checks", () => {
  it("checks the mimetype", () => {
    expect(codeOf(() => readOds(makeOds({ mimetype: "application/vnd.oasis.opendocument.text" })))).toBe("unreadable");
    expect(() => readOds(makeOds({ mimetype: `${ODS_MIME}-template\n` }))).not.toThrow();
  });

  it("falls back to the manifest without a mimetype", () => {
    expect(() => readOds(makeOds({ mimetype: null }))).not.toThrow();
    expect(codeOf(() => readOds(makeOds({ mimetype: null, manifest: odsManifest("", "application/vnd.oasis.opendocument.text") })))).toBe("unreadable");
    expect(codeOf(() => readOds(makeOds({ mimetype: null, manifest: null })))).toBe("unreadable");
  });

  it("rejects missing content.xml", () => {
    expect(codeOf(() => readOds(makeOds({ content: null })))).toBe("unreadable");
  });

  it("detects encryption before reading content", () => {
    const manifest = odsManifest(`<manifest:encryption-data manifest:checksum-type="x"/>`);
    expect(codeOf(() => readOds(makeOds({ manifest, content: "\u0000garbage" })))).toBe("encrypted");
  });

  it("classifies CFB, random bytes and DOCTYPEs", () => {
    expect(codeOf(() => readOds(Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0])))).toBe("unsupported");
    expect(codeOf(() => readOds(strToU8("hello world")))).toBe("unreadable");
    expect(codeOf(() => readOds(zipSync({ "a.txt": strToU8("x") })))).toBe("unreadable");
    const doctype = `<!DOCTYPE x [<!ENTITY e "y">]>` + odsContent("");
    expect(codeOf(() => readOds(makeOds({ content: doctype })))).toBe("unreadable");
  });
});

describe("date kinds from styles", () => {
  const dateCell = (style: string, value = "2026-12-28T14:45:00") =>
    `<table:table-cell office:value-type="date" office:date-value="${value}"${style ? ` table:style-name="${style}"` : ""}/>`;
  const cellStyle = (name: string, attrs: string) => `<style:style style:name="${name}" style:family="table-cell" ${attrs}/>`;
  const common = odsStyles(
    dateStyle("N36") +
      dateStyle("N37", true) +
      `<number:time-style style:name="N38"><number:hours/><number:text>:</number:text><number:minutes/></number:time-style>` +
      cellStyle("Default", 'style:data-style-name="N36"') +
      cellStyle("Child", 'style:parent-style-name="Default"') +
      cellStyle("LoopA", 'style:parent-style-name="LoopB"') +
      cellStyle("LoopB", 'style:parent-style-name="LoopA"'),
  );
  const read = (body: string, auto = "", styles: string | null = common) =>
    readOds(makeOds({ styles, content: odsContent(table(body), auto) })).sheets[0]!.rows;
  const auto = cellStyle("ce5", 'style:data-style-name="N36"') + cellStyle("ce6", 'style:data-style-name="N37"') + cellStyle("ce7", 'style:data-style-name="N38"') + cellStyle("ce8", 'style:parent-style-name="Child"');

  it("reads Excel's error value type", () => {
    const cell = `<table:table-cell office:value-type="error" office:string-value="#DIV/0!"><text:p>#DIV/0!</text:p></table:table-cell>`;
    expect(one(cell)).toEqual({ error: "#DIV/0!" });
  });

  it("applies date, datetime and time data styles", () => {
    expect(read(row(dateCell("ce5", "2026-12-28T00:00:00") + dateCell("ce6") + dateCell("ce7") + dateCell("ce6", "2026-12-28")), auto)[0]).toEqual([
      { date: "2026-12-28" },
      { date: "2026-12-28T14:45:00" },
      { date: "14:45:00" },
      { date: "2026-12-28" },
    ]);
  });

  it("reads data styles from automatic styles in content.xml", () => {
    const content = dateStyle("N50") + cellStyle("ce1", 'style:data-style-name="N50"');
    expect(read(row(dateCell("ce1")), content, null)[0]).toEqual([{ date: "2026-12-28" }]);
  });

  it("inherits through parent styles and the default style", () => {
    expect(read(row(dateCell("ce8")), auto)[0]).toEqual([{ date: "2026-12-28" }]);
    const def = odsStyles(dateStyle("N36") + `<style:default-style style:family="table-cell" style:data-style-name="N36"/>`);
    expect(read(row(dateCell("")), "", def)[0]).toEqual([{ date: "2026-12-28" }]);
  });

  it("uses row and column defaults, with the cell style winning", () => {
    const col = `<table:table-column table:number-columns-repeated="16384" table:default-cell-style-name="ce5"/>`;
    const high = `<table:table-cell table:number-columns-repeated="9000"/>${dateCell("")}`;
    const rows = read(col + row(dateCell("")) + row(dateCell(""), ' table:default-cell-style-name="ce6"') + row(dateCell("ce6")) + row(high), auto);
    expect(rows[0]).toEqual([{ date: "2026-12-28" }]);
    expect(rows[1]).toEqual([{ date: "2026-12-28T14:45:00" }]);
    expect(rows[2]).toEqual([{ date: "2026-12-28T14:45:00" }]);
    expect(rows[3]![9000]).toEqual({ date: "2026-12-28" });
  });

  it("resolves a column default for a second column range", () => {
    const cols = `<table:table-column table:number-columns-repeated="2"/><table:table-column table:default-cell-style-name="ce5"/>`;
    expect(read(cols + row(dateCell("") + dateCell("") + dateCell("")), auto)[0]).toEqual([
      { date: "2026-12-28T14:45:00" },
      { date: "2026-12-28T14:45:00" },
      { date: "2026-12-28" },
    ]);
  });

  it("falls back for unknown styles and survives parent cycles", () => {
    expect(read(row(dateCell("nope") + dateCell("LoopA") + dateCell("nope", "2026-12-28")))[0]).toEqual([
      { date: "2026-12-28T14:45:00" },
      { date: "2026-12-28T14:45:00" },
      { date: "2026-12-28" },
    ]);
  });
});
