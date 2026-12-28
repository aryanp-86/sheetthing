import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { findPart, parseRels, relsPathFor, relType, resolveTarget } from "./opc.js";
import { openZip } from "./zip.js";

describe("opc", () => {
  it("parses rels", () => {
    const rels = parseRels(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="a" Type="t/worksheet" Target="s.xml"/><Relationship Id="b" Type="t/hyperlink" Target="http://x" TargetMode="External"/></Relationships>`,
    );
    expect(rels).toEqual([
      { id: "a", type: "t/worksheet", target: "s.xml", external: false },
      { id: "b", type: "t/hyperlink", target: "http://x", external: true },
    ]);
  });

  it("ignores rels in other namespaces", () => {
    expect(parseRels(`<Relationships xmlns="urn:x"><Relationship Id="a" Type="t" Target="s"/></Relationships>`)).toEqual([]);
  });

  it("computes rels paths", () => {
    expect(relsPathFor("xl/workbook.xml")).toBe("xl/_rels/workbook.xml.rels");
    expect(relsPathFor("")).toBe("_rels/.rels");
    expect(relsPathFor("book.xml")).toBe("_rels/book.xml.rels");
  });

  it("resolves targets", () => {
    expect(resolveTarget("xl/workbook.xml", "worksheets/sheet1.xml")).toBe("xl/worksheets/sheet1.xml");
    expect(resolveTarget("xl/workbook.xml", "/xl/sharedStrings.xml")).toBe("xl/sharedStrings.xml");
    expect(resolveTarget("xl/worksheets/sheet1.xml", "../styles.xml")).toBe("xl/styles.xml");
    expect(resolveTarget("xl/workbook.xml", "./a/./b.xml")).toBe("xl/a/b.xml");
    expect(resolveTarget("xl/workbook.xml", "../../../x.xml")).toBe("x.xml");
    expect(resolveTarget("", "xl/workbook.xml")).toBe("xl/workbook.xml");
    expect(resolveTarget("xl/workbook.xml", "my%20sheet.xml")).toBe("xl/my sheet.xml");
    expect(resolveTarget("xl/workbook.xml", "100%.xml")).toBe("xl/100%.xml");
  });

  it("finds parts case-insensitively", () => {
    const zip = openZip(zipSync({ "XL/Workbook.xml": strToU8("x") }), { maxUnzippedBytes: 1000, maxEntries: 10 });
    expect(findPart(zip, "XL/Workbook.xml")).toBe("XL/Workbook.xml");
    expect(findPart(zip, "xl/workbook.xml")).toBe("XL/Workbook.xml");
    expect(findPart(zip, "nope")).toBeNull();
  });

  it("matches rel types by suffix", () => {
    const rel = { id: "a", type: "http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet", target: "", external: false };
    expect(relType(rel, "/worksheet")).toBe(true);
    expect(relType(rel, "/styles")).toBe(false);
  });
});
