import { strToU8, zipSync } from "fflate";
import { SheetError } from "./errors.js";
import type { Range, Sheet, Workbook, WriteResult } from "./model.js";
import {
  checkGrid, cells, cleanSheetName, escAttr, escText, hasIllegalXml, normalizeMerges, prepare, stripIllegalXml, uniqueNames, visibility, were, Warnings,
} from "./write-common.js";
import type { MergeBudget, Prepared, SheetWarn } from "./write-common.js";

const MIME = "application/vnd.oasis.opendocument.spreadsheet";
const HEAD = '<?xml version="1.0" encoding="UTF-8"?>\n';
const NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ' +
  'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"';
const CELL_STYLE = { date: "ce1", datetime: "ce2", time: "ce3" } as const;

const manifest =
  `${HEAD}<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">` +
  `<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${MIME}"/>` +
  `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>` +
  `<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>`;

const stylesXml = `${HEAD}<office:document-styles ${NS} office:version="1.3"><office:styles/><office:automatic-styles><style:page-layout style:name="pm1"/></office:automatic-styles><office:master-styles><style:master-page style:name="mp1" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>`;

const part = (tag: string, style: string) => `<number:${tag}${style}/>`;
const dateParts = `${part("year", ' number:style="long"')}<number:text>-</number:text>${part("month", ' number:style="long"')}<number:text>-</number:text>${part("day", ' number:style="long"')}`;
const timeParts = `${part("hours", ' number:style="long"')}<number:text>:</number:text>${part("minutes", ' number:style="long"')}<number:text>:</number:text>${part("seconds", ' number:style="long"')}`;
const autoStyles =
  `<style:style style:name="ta1" style:family="table" style:master-page-name="mp1"><style:table-properties table:display="true"/></style:style>` +
  `<style:style style:name="ta2" style:family="table" style:master-page-name="mp1"><style:table-properties table:display="false"/></style:style>` +
  `<number:date-style style:name="N1">${dateParts}</number:date-style>` +
  `<number:date-style style:name="N2">${dateParts}<number:text> </number:text>${timeParts}</number:date-style>` +
  `<number:time-style style:name="N3">${timeParts}</number:time-style>` +
  [1, 2, 3].map((i) => `<style:style style:name="ce${i}" style:family="table-cell" style:data-style-name="N${i}"/>`).join("");

function paragraphs(raw: string, warn: SheetWarn): string {
  let text = raw;
  if (hasIllegalXml(text)) {
    text = stripIllegalXml(text);
    warn("illegal", (n) => `characters that XML cannot hold were removed from ${cells(n)}`);
  }
  return text
    .replace(/\r\n?/g, "\n")
    .split("\n")
    .map((p) => {
      if (p === "") return "<text:p/>";
      let out = "";
      for (let i = 0; i < p.length; ) {
        if (p[i] === "\t") {
          out += "<text:tab/>";
          i++;
        } else if (p[i] === " ") {
          let j = i;
          while (p[j] === " ") j++;
          let k = j - i;
          if (i > 0) {
            out += " ";
            k--;
          }
          for (; k > 0; k -= 10000) out += `<text:s text:c="${Math.min(k, 10000)}"/>`;
          i = j;
        } else {
          let j = i;
          while (j < p.length && p[j] !== " " && p[j] !== "\t") j++;
          out += escText(p.slice(i, j));
          i = j;
        }
      }
      return `<text:p>${out}</text:p>`;
    })
    .join("");
}

function cellXml(p: Prepared, attrs: string, warn: SheetWarn): string {
  if (!p) return `<table:table-cell${attrs}/>`;
  switch (p.t) {
    case "s":
      return p.v === ""
        ? `<table:table-cell${attrs} office:value-type="string" office:string-value=""><text:p/></table:table-cell>`
        : `<table:table-cell${attrs} office:value-type="string">${paragraphs(p.v, warn)}</table:table-cell>`;
    case "n":
      return `<table:table-cell${attrs} office:value-type="float" office:value="${String(p.v)}"><text:p>${String(p.v)}</text:p></table:table-cell>`;
    case "b":
      return `<table:table-cell${attrs} office:value-type="boolean" office:boolean-value="${p.v}"><text:p>${p.v ? "TRUE" : "FALSE"}</text:p></table:table-cell>`;
    case "d": {
      const style = ` table:style-name="${CELL_STYLE[p.kind]}"`;
      if (p.kind === "time") {
        const [h, m, s] = p.iso.split(":") as [string, string, string];
        return `<table:table-cell${attrs}${style} office:value-type="time" office:time-value="PT${h}H${m}M${s}S"><text:p>${p.iso}</text:p></table:table-cell>`;
      }
      return `<table:table-cell${attrs}${style} office:value-type="date" office:date-value="${p.iso}"><text:p>${p.iso}</text:p></table:table-cell>`;
    }
    case "e":
      return `<table:table-cell${attrs} table:formula="of:=${escAttr(p.v)}" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>${escText(p.v)}</text:p></table:table-cell>`;
  }
}

function tableXml(sheet: Sheet, name: string, hidden: boolean, warn: SheetWarn, budget: MergeBudget): string {
  const merges = normalizeMerges(sheet, warn, budget);
  const rows = sheet.rows;
  const lastCols = rows.map((row) => {
    let c = (row?.length ?? 0) - 1;
    while (c >= 0 && (row![c] === null || row![c] === undefined)) c--;
    return c;
  });
  const byRow = new Map<number, Range[]>();
  let width = lastCols.reduce((w, c) => Math.max(w, c + 1), 1);
  let height = lastCols.reduce((h, c, r) => (c >= 0 ? r + 1 : h), 0);
  for (const m of merges) {
    width = Math.max(width, m.end.col + 1);
    height = Math.max(height, m.end.row + 1);
    for (let r = m.start.row; r <= m.end.row; r++) {
      const list = byRow.get(r);
      if (list) list.push(m);
      else byRow.set(r, [m]);
    }
  }
  const emptyRow = (n: number) =>
    `<table:table-row${n > 1 ? ` table:number-rows-repeated="${n}"` : ""}><table:table-cell table:number-columns-repeated="${width}"/></table:table-row>`;

  let gap = 0;
  let body = "";
  for (let r = 0; r < height; r++) {
    const covering = byRow.get(r);
    let last = lastCols[r] ?? -1;
    if (last < 0 && !covering) {
      gap++;
      continue;
    }
    const covers = new Map<number, { top: Range | null }>();
    for (const m of covering ?? []) {
      last = Math.max(last, m.end.col);
      for (let c = m.start.col; c <= m.end.col; c++) covers.set(c, { top: m.start.row === r && c === m.start.col ? m : null });
    }
    if (gap) body += emptyRow(gap);
    gap = 0;
    let out = "";
    let run = 0;
    let covered = false;
    const flush = () => {
      if (run) out += `<table:${covered ? "covered-table-cell" : "table-cell"}${run > 1 ? ` table:number-columns-repeated="${run}"` : ""}/>`;
      run = 0;
    };
    const row = rows[r];
    for (let c = 0; c <= last; c++) {
      const cover = covers.get(c);
      const value = row?.[c];
      const isNull = value === null || value === undefined;
      if (cover?.top) {
        flush();
        const m = cover.top;
        out += cellXml(prepare(value, warn), ` table:number-columns-spanned="${m.end.col - m.start.col + 1}" table:number-rows-spanned="${m.end.row - m.start.row + 1}"`, warn);
      } else if (cover || isNull) {
        const isCovered = cover !== undefined;
        if (isCovered && !isNull) warn("covered", (n) => `${cells(n)} hidden under merged cells ${were(n)} dropped`);
        if (isCovered !== covered) flush();
        covered = isCovered;
        run++;
      } else {
        flush();
        out += cellXml(prepare(value, warn), "", warn);
      }
    }
    flush();
    body += `<table:table-row>${out}</table:table-row>`;
  }
  if (!body) body = "<table:table-row><table:table-cell/></table:table-row>";
  return `<table:table table:name="${escAttr(name)}" table:style-name="${hidden ? "ta2" : "ta1"}"><table:table-column table:number-columns-repeated="${width}"/>${body}</table:table>`;
}

export function writeOds(workbook: Workbook): WriteResult {
  const sheets = workbook.sheets;
  if (sheets.length === 0) throw new SheetError("unsupported", "A workbook needs at least one sheet");
  checkGrid(sheets);
  const w = new Warnings();
  const hidden = visibility(sheets, w);
  const names = uniqueNames(
    sheets.map((s) => s.name),
    (name, n) => cleanSheetName(name, n, Infinity),
    Infinity,
    w,
  );
  const mergeBudget = { used: 0 };
  const tables = sheets.map((sheet, i) => tableXml(sheet, names[i]!, hidden[i]!, w.sheet(i, sheet.name), mergeBudget));
  const content = `${HEAD}<office:document-content ${NS} office:version="1.3"><office:automatic-styles>${autoStyles}</office:automatic-styles><office:body><office:spreadsheet>${tables.join("")}</office:spreadsheet></office:body></office:document-content>`;
  const bytes = zipSync({
    mimetype: [strToU8(MIME), { level: 0 }],
    "META-INF/manifest.xml": strToU8(manifest),
    "styles.xml": strToU8(stylesXml),
    "content.xml": strToU8(content),
  });
  return { bytes, warnings: w.list() };
}
