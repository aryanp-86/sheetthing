import { isoCell, serialToDate } from "./dates.js";
import type { DateKind } from "./dates.js";
import { damaged, SheetError } from "./errors.js";
import { createBudget, Grid } from "./grid.js";
import { resolveLimits } from "./limits.js";
import type { Budget } from "./grid.js";
import type { Cell, Range, ReadOptions, Sheet, Workbook } from "./model.js";
import { builtinKind, formatKind } from "./numfmt.js";
import { DECIMAL, round15 } from "./numbers.js";
import { findPart, parseRels, relsPathFor, relType, resolveTarget } from "./opc.js";
import { MAX_ROWS, parseRange, parseRef } from "./ref.js";
import { attr, NS, parseXml } from "./xml.js";
import type { XmlElement } from "./xml.js";
import { isCfb, isZip, openZip } from "./zip.js";
import type { ZipArchive } from "./zip.js";

const ENCRYPTED_MARKER = Uint8Array.from([..."EncryptedPackage"].flatMap((c) => [c.charCodeAt(0), 0]));

const unreadable = damaged;
const isMain = (el: XmlElement) => (NS.main as readonly string[]).includes(el.ns);
const unescapeXstring = (s: string) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(parseInt(h, 16)));
const xsdBool = (v: string | undefined) => v === "1" || v === "true";

function includesBytes(bytes: Uint8Array, pattern: Uint8Array): boolean {
  const first = pattern[0]!;
  for (let i = bytes.indexOf(first); i >= 0 && i + pattern.length <= bytes.length; i = bytes.indexOf(first, i + 1)) {
    if (pattern.every((b, j) => bytes[i + j] === b)) return true;
  }
  return false;
}

function requireText(zip: ZipArchive, part: string): string {
  const text = zip.text(part);
  if (text === null) throw unreadable(`missing part ${part}`);
  return text;
}

function readSharedStrings(xml: string): string[] {
  const strings: string[] = [];
  let buf = "";
  let inT = false;
  let phase = 0;
  parseXml(xml, {
    open(el) {
      if (!isMain(el)) return;
      if (el.name === "si") buf = "";
      else if (el.name === "t") inT = true;
      else if (el.name === "rPh") phase++;
    },
    close(el) {
      if (!isMain(el)) return;
      if (el.name === "si") strings.push(unescapeXstring(buf));
      else if (el.name === "t") inT = false;
      else if (el.name === "rPh") phase--;
    },
    text(text) {
      if (inT && phase === 0) buf += text;
    },
  });
  return strings;
}

function readStyleKinds(xml: string): (DateKind | null)[] {
  const custom = new Map<number, string>();
  const ids: number[] = [];
  let section = "";
  parseXml(xml, {
    open(el) {
      if (!isMain(el)) return;
      if (el.name === "numFmts" || el.name === "cellXfs") section = el.name;
      else if (el.name === "numFmt" && section === "numFmts") custom.set(Number(attr(el, "numFmtId")), attr(el, "formatCode") ?? "");
      else if (el.name === "xf" && section === "cellXfs") ids.push(Number(attr(el, "numFmtId") ?? 0));
    },
    close(el) {
      if (isMain(el) && el.name === section) section = "";
    },
  });
  return ids.map((id) => {
    const code = custom.get(id);
    return code === undefined ? builtinKind(id) : formatKind(code);
  });
}

type Ctx = { date1904: boolean; strings: string[] | null; kinds: (DateKind | null)[] };

function cellValue(ctx: Ctx, type: string, style: number, v: string, is: string, hasValue: boolean): Cell {
  if (!hasValue) return null;
  const kind = ctx.kinds[style] ?? null;
  switch (type) {
    case "s": {
      const text = v.trim();
      const index = Number(text);
      if (!ctx.strings || !/^\d+$/.test(text) || index >= ctx.strings.length) throw unreadable("invalid shared string reference");
      return ctx.strings[index]!;
    }
    case "str":
      return unescapeXstring(v);
    case "inlineStr":
      return unescapeXstring(is);
    case "b": {
      const text = v.trim();
      if (text === "1" || text === "true") return true;
      if (text === "0" || text === "false") return false;
      throw unreadable("invalid boolean cell");
    }
    case "e":
      return { error: v.trim() };
    case "d":
      return isoCell(v.trim(), kind);
    default: {
      const text = v.trim();
      if (text === "") return null;
      const n = DECIMAL.test(text) ? Number(text) : NaN;
      if (!Number.isFinite(n)) return v;
      if (kind) {
        const date = serialToDate(n, ctx.date1904, kind);
        if (date !== null) return { date };
      }
      return round15(n);
    }
  }
}

function readWorksheet(xml: string, ctx: Ctx, budget: Budget): { rows: Cell[][]; merges: Range[] } {
  const grid = new Grid(budget);
  const merges: Range[] = [];
  let inSheetData = false;
  let curRow = -1;
  let curCol = -1;
  let cell: { row: number; col: number; type: string; style: number } | null = null;
  let v = "";
  let is = "";
  let hasValue = false;
  let target: "v" | "t" | null = null;
  let inIs = false;
  let phase = 0;
  parseXml(xml, {
    open(el) {
      if (!isMain(el)) return;
      switch (el.name) {
        case "sheetData":
          inSheetData = true;
          break;
        case "row": {
          if (!inSheetData) break;
          const r = Number(attr(el, "r"));
          if (Number.isInteger(r) && r >= 1) {
            if (r > MAX_ROWS) throw unreadable("row index out of range");
            curRow = r - 1;
          } else curRow++;
          curCol = -1;
          break;
        }
        case "c": {
          if (!inSheetData) break;
          const ref = attr(el, "r");
          let row = curRow;
          let col = curCol + 1;
          if (ref !== undefined) {
            const pos = parseRef(ref);
            if (!pos) throw unreadable(`invalid cell reference ${ref}`);
            ({ row, col } = pos);
            curRow = row;
          } else if (row < 0) row = curRow = 0;
          curCol = col;
          cell = { row, col, type: attr(el, "t") ?? "n", style: Number(attr(el, "s") ?? 0) };
          v = is = "";
          hasValue = false;
          break;
        }
        case "v":
          if (cell) {
            target = "v";
            hasValue = true;
          }
          break;
        case "is":
          if (cell) {
            inIs = true;
            hasValue = true;
          }
          break;
        case "t":
          if (inIs && phase === 0) target = "t";
          break;
        case "rPh":
          phase++;
          break;
        case "mergeCell": {
          const range = parseRange(attr(el, "ref") ?? "");
          if (range) merges.push(range);
          break;
        }
      }
    },
    close(el) {
      if (!isMain(el)) return;
      switch (el.name) {
        case "sheetData":
          inSheetData = false;
          break;
        case "c":
          if (cell) grid.set(cell.row, cell.col, cellValue(ctx, cell.type, cell.style, v, is, hasValue));
          cell = null;
          break;
        case "v":
        case "t":
          target = null;
          break;
        case "is":
          inIs = false;
          break;
        case "rPh":
          phase--;
          break;
      }
    },
    text(text) {
      if (target === "v") v += text;
      else if (target === "t") is += text;
    },
  });
  return { rows: grid.rows(), merges };
}

export function readXlsx(bytes: Uint8Array, options?: ReadOptions): Workbook {
  if (isCfb(bytes)) {
    if (includesBytes(bytes, ENCRYPTED_MARKER)) throw new SheetError("encrypted", "This spreadsheet is password protected");
    throw new SheetError("unsupported", "Old .xls files aren't supported. Save it as .xlsx and try again");
  }
  if (!isZip(bytes)) throw new SheetError("unreadable", "This file isn't a spreadsheet");
  const limits = resolveLimits(options);
  const zip = openZip(bytes, limits);
  const budget = createBudget(limits.maxCells);

  let workbookPart: string | null = null;
  const rootRels = findPart(zip, "_rels/.rels");
  const officeRel = rootRels && parseRels(requireText(zip, rootRels)).find((r) => !r.external && relType(r, "/officeDocument"));
  if (officeRel) {
    const target = resolveTarget("", officeRel.target);
    if (target.toLowerCase().endsWith(".bin")) throw new SheetError("unsupported", "Binary .xlsb files aren't supported. Save it as .xlsx and try again");
    workbookPart = findPart(zip, target);
  } else workbookPart = findPart(zip, "xl/workbook.xml");
  if (!workbookPart) throw unreadable("Spreadsheet has no workbook part");

  type SheetRef = { name: string; hidden: boolean; rid: string };
  const refs: SheetRef[] = [];
  let date1904 = false;
  parseXml(requireText(zip, workbookPart), {
    open(el) {
      if (!isMain(el)) return;
      if (el.name === "workbookPr") date1904 = xsdBool(attr(el, "date1904"));
      else if (el.name === "sheet") {
        const state = attr(el, "state");
        refs.push({
          name: attr(el, "name") ?? "",
          hidden: state === "hidden" || state === "veryHidden",
          rid: attr(el, "id", NS.rel) ?? "",
        });
      }
    },
  });

  const relsPart = findPart(zip, relsPathFor(workbookPart));
  const rels = relsPart ? parseRels(requireText(zip, relsPart)).filter((r) => !r.external) : [];
  const partOf = (rel: { target: string }) => resolveTarget(workbookPart!, rel.target);
  const optional = (suffix: string) => {
    const rel = rels.find((r) => relType(r, suffix));
    const part = rel && findPart(zip, partOf(rel));
    return part ? requireText(zip, part) : null;
  };

  const sstXml = optional("/sharedStrings");
  const stylesXml = optional("/styles");
  const ctx: Ctx = {
    date1904,
    strings: sstXml === null ? null : readSharedStrings(sstXml),
    kinds: stylesXml === null ? [] : readStyleKinds(stylesXml),
  };

  const sheets: Sheet[] = [];
  for (const ref of refs) {
    const rel = rels.find((r) => r.id === ref.rid);
    if (!rel || !relType(rel, "/worksheet")) continue;
    const part = findPart(zip, partOf(rel));
    if (!part) throw unreadable(`missing worksheet part ${partOf(rel)}`);
    const { rows, merges } = readWorksheet(requireText(zip, part), ctx, budget);
    sheets.push({ name: ref.name, rows, merges, hidden: ref.hidden });
  }
  return { sheets };
}
