import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { formatBytes, SheetError } from "./errors.js";
import { createBudget, Grid } from "./grid.js";
import { DEFAULT_LIMITS } from "./limits.js";
import { MAX_COLS, MAX_ROWS } from "./ref.js";
import { makeOds, odsContent } from "./test-support.js";
import { makeXlsx, sheetXml } from "./test-support.js";
import { readOds } from "./ods-read.js";
import { writeXlsx } from "./xlsx-write.js";
import { readXlsx } from "./xlsx-read.js";
import { openZip } from "./zip.js";

const caught = (fn: () => unknown): SheetError => {
  try {
    fn();
  } catch (e) {
    if (e instanceof SheetError) return e;
    throw e;
  }
  throw new Error("expected a SheetError");
};

const DAMAGED = "This spreadsheet is damaged and can't be read";
const cells = (n: number) => `<row>${"<c><v>1</v></c>".repeat(n)}</row>`;

describe("SheetError", () => {
  it("sets detail only when given", () => {
    expect(new SheetError("unreadable", "m").detail).toBeUndefined();
    expect("detail" in new SheetError("unreadable", "m")).toBe(false);
    expect(new SheetError("unreadable", "m", "d").detail).toBe("d");
  });

  it("keeps the old text as detail for a damaged zip", () => {
    const zip = makeXlsx();
    const error = caught(() => readXlsx(zip.subarray(0, zip.length - 10)));
    expect(error).toMatchObject({ code: "unreadable", message: DAMAGED });
    expect(error.detail).toBeTruthy();
    expect(caught(() => readXlsx(strToU8("PK\u0003\u0004 not really a zip at all, just bytes"))).detail).toBe("not a zip archive");
  });

  it("keeps the old text as detail for a DOCTYPE", () => {
    const doctype = `<!DOCTYPE x [<!ENTITY e "y">]>${sheetXml("")}`;
    expect(caught(() => readXlsx(makeXlsx({}, [doctype])))).toMatchObject({ code: "unreadable", message: DAMAGED, detail: "XML with a DOCTYPE is not allowed" });
    expect(caught(() => readOds(makeOds({ content: `<!DOCTYPE x>${odsContent("")}` })))).toMatchObject({ message: DAMAGED, detail: "XML with a DOCTYPE is not allowed" });
  });

  it("keeps the old text as detail for reader failures", () => {
    expect(caught(() => readXlsx(makeXlsx({ "xl/worksheets/sheet1.xml": null })))).toMatchObject({ message: DAMAGED, detail: "missing worksheet part xl/worksheets/sheet1.xml" });
    expect(caught(() => readOds(makeOds({ content: null })))).toMatchObject({ message: DAMAGED, detail: "Spreadsheet has no content.xml" });
  });

  it("has no detail when the message says everything", () => {
    for (const run of [() => readXlsx(strToU8("hello")), () => readOds(strToU8("hello")), () => readOds(makeOds({ mimetype: "text/plain" }))]) {
      expect(caught(run).detail).toBeUndefined();
    }
    expect(caught(() => readXlsx(strToU8("hello"))).message).toBe("This file isn't a spreadsheet");
    expect(caught(() => readOds(makeOds({ mimetype: "text/plain" }))).message).toBe("This file isn't an ODS spreadsheet");
  });
});

describe("limit messages", () => {
  it("formats the cell limit", () => {
    const big = makeXlsx({}, [sheetXml(cells(1600))]);
    expect(caught(() => readXlsx(big, { maxCells: 1500 }))).toMatchObject({ code: "too_large", message: "This spreadsheet has more than 1,500 cells" });
    const dense = sheetXml(cells(1));
    expect(caught(() => readXlsx(makeXlsx({}, [dense]), { maxCells: 1 })).message).toBe("This spreadsheet has more than 1 cells");
  });

  it("reads 5,000,000 cells by default", () => {
    expect(caught(() => new Grid(createBudget(DEFAULT_LIMITS.maxCells)).set(5_000_000, 0, 1)).message).toBe("This spreadsheet has more than 5,000,000 cells");
  });

  it("formats the unpacked size limit", () => {
    const zeros = zipSync({ z: [new Uint8Array(100_000), { level: 9 }] });
    expect(caught(() => openZip(zeros, { maxUnzippedBytes: 5000, maxEntries: 10 }).read("z")).message).toBe("This spreadsheet is too large to open (over 5 KB once unpacked)");
    expect(caught(() => openZip(zeros, { maxUnzippedBytes: 500, maxEntries: 10 }).read("z")).message).toBe("This spreadsheet is too large to open (over 500 bytes once unpacked)");
    expect(formatBytes(200 * 1024 * 1024)).toBe("200 MB");
    expect(formatBytes(1536 * 1024)).toBe("2 MB");
  });

  it("formats the entry limit", () => {
    const zip = zipSync({ a: strToU8("1"), b: strToU8("2"), c: strToU8("3") });
    expect(caught(() => openZip(zip, { maxUnzippedBytes: 1000, maxEntries: 2 }))).toMatchObject({ code: "too_large", message: "This spreadsheet has too many internal files (more than 2)" });
    const many = zipSync(Object.fromEntries(Array.from({ length: 1500 }, (_, i) => [`f${i}`, strToU8("x")])));
    expect(caught(() => openZip(many, { maxUnzippedBytes: 1e6, maxEntries: 1000 })).message).toBe("This spreadsheet has too many internal files (more than 1,000)");
  });
});

describe("other messages", () => {
  const cfb = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0];

  it("explains old and binary formats", () => {
    const xls = "Old .xls files aren't supported. Save it as .xlsx and try again";
    expect(caught(() => readXlsx(Uint8Array.from(cfb)))).toMatchObject({ code: "unsupported", message: xls });
    expect(caught(() => readOds(Uint8Array.from(cfb))).message).toBe(xls);
    const xlsb = makeXlsx({ "_rels/.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/></Relationships>` });
    expect(caught(() => readXlsx(xlsb))).toMatchObject({ code: "unsupported", message: "Binary .xlsb files aren't supported. Save it as .xlsx and try again" });
    expect(caught(() => readXlsx(xlsb)).detail).toBeUndefined();
  });

  it("explains encrypted and unsupported zip entries", () => {
    const zip = zipSync({ a: strToU8("hi") });
    const patch = (offset: number, value: number) => {
      const out = zip.slice();
      const view = new DataView(out.buffer);
      for (let i = 0; i + 4 <= out.length; i++) if (view.getUint32(i, true) === 0x02014b50) view.setUint16(i + offset, value, true);
      return out;
    };
    const limits = { maxUnzippedBytes: 1000, maxEntries: 10 };
    expect(caught(() => openZip(patch(8, 1), limits).read("a"))).toMatchObject({ code: "encrypted", message: "This spreadsheet is password protected", detail: "entry a is encrypted" });
    expect(caught(() => openZip(patch(10, 12), limits).read("a"))).toMatchObject({
      code: "unsupported",
      message: "This spreadsheet uses a compression method that isn't supported",
      detail: "unsupported compression method 12",
    });
  });

  it("formats writer grid limits", () => {
    const rows = new Array(MAX_ROWS + 1).fill([]);
    expect(caught(() => writeXlsx({ sheets: [{ name: "S", rows, merges: [], hidden: false }] })).message).toBe('Sheet "S" has more than 1,048,576 rows');
    const wide = [new Array(MAX_COLS + 1).fill(null)];
    expect(caught(() => writeXlsx({ sheets: [{ name: "S", rows: wide, merges: [], hidden: false }] })).message).toBe('Sheet "S" has more than 16,384 columns');
  });
});
