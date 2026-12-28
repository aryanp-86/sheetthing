import { strToU8, zipSync } from "fflate";
import type { Workbook } from "./model.js";

export const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";

export type XlsxParts = Record<string, string | Uint8Array | null>;

export const sheetXml = (data: string, extra = "") =>
  `<?xml version="1.0"?><worksheet xmlns="${MAIN}"><sheetData>${data}</sheetData>${extra}</worksheet>`;

export const relsXml = (rels: [id: string, type: string, target: string][], rt = RT) =>
  `<Relationships xmlns="${PKG}">${rels.map(([id, t, target]) => `<Relationship Id="${id}" Type="${rt}/${t}" Target="${target}"/>`).join("")}</Relationships>`;

export function makeXlsx(overrides: XlsxParts = {}, sheets: string[] = [sheetXml("")]): Uint8Array {
  const sheetEntries = sheets.map((_, i) => `<sheet name="Sheet${i + 1}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("");
  const parts: XlsxParts = {
    "_rels/.rels": relsXml([["rId1", "officeDocument", "xl/workbook.xml"]]),
    "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${sheetEntries}</sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": relsXml(sheets.map((_, i) => [`rId${i + 1}`, "worksheet", `worksheets/sheet${i + 1}.xml`])),
    ...Object.fromEntries(sheets.map((s, i) => [`xl/worksheets/sheet${i + 1}.xml`, s])),
    ...overrides,
  };
  const files: Record<string, Uint8Array> = {};
  for (const [name, content] of Object.entries(parts)) if (content !== null) files[name] = typeof content === "string" ? strToU8(content) : content;
  return zipSync(files);
}

export const stylesXml = (formats: Record<number, string>, xfIds: number[]) =>
  `<styleSheet xmlns="${MAIN}"><numFmts>${Object.entries(formats).map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${code.replace(/"/g, "&quot;")}"/>`).join("")}</numFmts><cellStyleXfs><xf numFmtId="14"/></cellStyleXfs><cellXfs>${xfIds.map((id) => `<xf numFmtId="${id}"/>`).join("")}</cellXfs></styleSheet>`;

export const sstXml = (items: string[]) => `<sst xmlns="${MAIN}">${items.map((i) => `<si>${i}</si>`).join("")}</sst>`;

export const ODS_MIME = "application/vnd.oasis.opendocument.spreadsheet";

export type OdsParts = { content?: string | null; manifest?: string | null; mimetype?: string | null; styles?: string | null; extra?: XlsxParts };

export const odsContent = (body: string, autoStyles = "") =>
  `<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"><office:automatic-styles>${autoStyles}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`;

export const odsManifest = (entry = "", mime = ODS_MIME) =>
  `<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml">${entry}</manifest:file-entry></manifest:manifest>`;

export function makeOds({ content = odsContent(""), manifest = odsManifest(), mimetype = ODS_MIME, styles = null, extra = {} }: OdsParts = {}): Uint8Array {
  const parts: XlsxParts = { "META-INF/manifest.xml": manifest, "content.xml": content, "styles.xml": styles, ...extra };
  const files: Record<string, [Uint8Array, { level: 0 }] | Uint8Array> = {};
  if (mimetype !== null) files["mimetype"] = [strToU8(mimetype), { level: 0 }];
  for (const [name, part] of Object.entries(parts)) if (part !== null) files[name] = typeof part === "string" ? strToU8(part) : part;
  return zipSync(files);
}

export const odsStyles = (body: string) =>
  `<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"><office:styles>${body}</office:styles></office:document-styles>`;

export const dateStyle = (name: string, withTime = false) =>
  `<number:date-style style:name="${name}"><number:day/><number:text>-</number:text><number:month/><number:text>-</number:text><number:year/>${withTime ? "<number:text> </number:text><number:hours/><number:text>:</number:text><number:minutes/>" : ""}</number:date-style>`;

export const excelMacRows = [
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
export const excelMacMerges = [{ start: { row: 4, col: 4 }, end: { row: 4, col: 5 } }];

export const rich: Workbook = {
  sheets: [
    {
      name: "Rich",
      hidden: false,
      rows: [
        ["text", 1.5, true, false, { date: "2026-12-28" }, { date: "2026-12-28T14:45:00" }, { date: "10:30:00" }, { error: "#DIV/0!" }],
        [0, -3, 1e21, 123456789.125, { date: "2026-12-28T14:45:00.500" }, { date: "00:00:00" }, { error: "#N/A" }, ""],
        ["line1\nline2", "tab\there", "  lead", "trail  ", "multi   space", "_x0041_", "नमस्ते 🌏", "a & b < c > \"d\""],
        [],
        [null, null, "sparse", null, "x"],
        ["m1", null, null, "m2", null, "end"],
        [],
        ["last"],
      ],
      merges: [
        { start: { row: 5, col: 0 }, end: { row: 6, col: 2 } },
        { start: { row: 5, col: 3 }, end: { row: 5, col: 4 } },
      ],
    },
    { name: "Hidden", hidden: true, rows: [["h", 1]], merges: [] },
    { name: "Second", hidden: false, rows: [[null, "b2"]], merges: [] },
  ],
};
