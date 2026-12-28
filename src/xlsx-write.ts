import { strToU8, zipSync } from "fflate";
import { SheetError } from "./errors.js";
import type { Sheet, Workbook, WriteResult } from "./model.js";
import { formatRange, indexToCol } from "./ref.js";
import {
  checkGrid, cells, cleanSheetName, escAttr, escText, normalizeMerges, prepare, LONE_SURROGATE, truncateUnits, uniqueNames, visibility, were, Warnings,
} from "./write-common.js";
import type { Prepared } from "./write-common.js";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const OD = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAX_TEXT = 32767;
const STYLE_OF = { date: 1, datetime: 2, time: 3 } as const;

const xstring = (s: string): string =>
  escText(
    s
      .replace(/_(?=x[0-9A-Fa-f]{4}_)/g, "_x005F_")
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF\r]/g, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`),
  );

const stylesXml =
  `${HEAD}<styleSheet xmlns="${MAIN}"><numFmts count="3"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/><numFmt numFmtId="165" formatCode="yyyy-mm-dd hh:mm:ss"/><numFmt numFmtId="166" formatCode="hh:mm:ss"/></numFmts>` +
  `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
  `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
  `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
  `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
  `<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
  [164, 165, 166].map((id) => `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join("") +
  `</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

const sheetName = (name: string, n: number) => {
  const cleaned = cleanSheetName(name, n, 31);
  return cleaned.toLowerCase() === "history" ? "History_" : cleaned;
};

export function writeXlsx(workbook: Workbook): WriteResult {
  const sheets = workbook.sheets;
  if (sheets.length === 0) throw new SheetError("unsupported", "A workbook needs at least one sheet");
  checkGrid(sheets);
  const w = new Warnings();
  const hidden = visibility(sheets, w);
  const names = uniqueNames(
    sheets.map((s) => s.name),
    sheetName,
    31,
    w,
  );

  const mergeBudget = { used: 0 };
  const strings = new Map<string, number>();
  let stringUses = 0;

  const writeSheet = (sheet: Sheet, index: number): string => {
    const warn = w.sheet(index, sheet.name);
    const merges = normalizeMerges(sheet, warn, mergeBudget);
    const colNames: string[] = [];
    const colName = (c: number) => (colNames[c] ??= indexToCol(c));
    const stringIndex = (raw: string): number => {
      let text = raw;
      if (text.length > MAX_TEXT) {
        text = truncateUnits(text, MAX_TEXT);
        warn("long", (n) => `${cells(n)} longer than 32,767 characters ${were(n)} cut`);
      }
      const kept = text.replace(LONE_SURROGATE, "");
      if (kept !== text) warn("surrogate", (n) => `unpaired surrogate characters were removed from ${cells(n)}`);
      stringUses++;
      let id = strings.get(kept);
      if (id === undefined) strings.set(kept, (id = strings.size));
      return id;
    };
    const encode = (ref: string, p: NonNullable<Prepared>): string => {
      switch (p.t) {
        case "s":
          return `<c r="${ref}" t="s"><v>${stringIndex(p.v)}</v></c>`;
        case "n":
          return `<c r="${ref}"><v>${String(p.v)}</v></c>`;
        case "b":
          return `<c r="${ref}" t="b"><v>${p.v ? 1 : 0}</v></c>`;
        case "d":
          return `<c r="${ref}" s="${STYLE_OF[p.kind]}"><v>${String(p.serial)}</v></c>`;
        case "e":
          return `<c r="${ref}" t="e"><v>${escText(p.v)}</v></c>`;
      }
    };

    const out: string[] = [];
    let maxRow = -1;
    let maxCol = -1;
    sheet.rows.forEach((row, r) => {
      if (!row) return;
      let body = "";
      for (let c = 0; c < row.length; c++) {
        const p = prepare(row[c], warn);
        if (!p) continue;
        body += encode(`${colName(c)}${r + 1}`, p);
        maxCol = Math.max(maxCol, c);
      }
      if (body) {
        out.push(`<row r="${r + 1}">${body}</row>`);
        maxRow = r;
      }
    });
    for (const m of merges) {
      maxRow = Math.max(maxRow, m.end.row);
      maxCol = Math.max(maxCol, m.end.col);
    }
    const dimension = formatRange({ start: { row: 0, col: 0 }, end: { row: Math.max(maxRow, 0), col: Math.max(maxCol, 0) } });
    const mergeXml = merges.length ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${formatRange(m)}"/>`).join("")}</mergeCells>` : "";
    return `${HEAD}<worksheet xmlns="${MAIN}"><dimension ref="${dimension}"/><sheetData>${out.join("")}</sheetData>${mergeXml}</worksheet>`;
  };

  const sheetXmls = sheets.map(writeSheet);
  const active = hidden.indexOf(false);
  const hasStrings = strings.size > 0;
  const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;

  const files: Record<string, Uint8Array> = {
    "[Content_Types].xml": strToU8(
      `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
        `<Override PartName="/xl/workbook.xml" ContentType="${OD}.sheet.main+xml"/>` +
        sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${OD}.worksheet+xml"/>`).join("") +
        `<Override PartName="/xl/styles.xml" ContentType="${OD}.styles+xml"/>` +
        (hasStrings ? `<Override PartName="/xl/sharedStrings.xml" ContentType="${OD}.sharedStrings+xml"/>` : "") +
        `</Types>`,
    ),
    "_rels/.rels": strToU8(`${HEAD}<Relationships xmlns="${PKG_REL}">${rel("rId1", "officeDocument", "xl/workbook.xml")}</Relationships>`),
    "xl/workbook.xml": strToU8(
      `${HEAD}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><bookViews><workbookView activeTab="${active}" firstSheet="${active}"/></bookViews><sheets>` +
        names.map((n, i) => `<sheet name="${escAttr(n)}" sheetId="${i + 1}"${hidden[i] ? ' state="hidden"' : ""} r:id="rId${i + 1}"/>`).join("") +
        `</sheets></workbook>`,
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      `${HEAD}<Relationships xmlns="${PKG_REL}">` +
        sheets.map((_, i) => rel(`rId${i + 1}`, "worksheet", `worksheets/sheet${i + 1}.xml`)).join("") +
        rel(`rId${sheets.length + 1}`, "styles", "styles.xml") +
        (hasStrings ? rel(`rId${sheets.length + 2}`, "sharedStrings", "sharedStrings.xml") : "") +
        `</Relationships>`,
    ),
    "xl/styles.xml": strToU8(stylesXml),
  };
  sheetXmls.forEach((xml, i) => (files[`xl/worksheets/sheet${i + 1}.xml`] = strToU8(xml)));
  if (hasStrings) {
    const items = [...strings.keys()].map((s) => {
      const preserve = /^\s|\s$|[\n\t]/.test(s) ? ' xml:space="preserve"' : "";
      return `<si><t${preserve}>${xstring(s)}</t></si>`;
    });
    files["xl/sharedStrings.xml"] = strToU8(`${HEAD}<sst xmlns="${MAIN}" count="${stringUses}" uniqueCount="${strings.size}">${items.join("")}</sst>`);
  }
  return { bytes: zipSync(files), warnings: w.list() };
}
