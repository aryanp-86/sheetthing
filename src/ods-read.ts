import { isoCell } from "./dates.js";
import type { DateKind } from "./dates.js";
import { damaged, SheetError } from "./errors.js";
import { createBudget, Grid } from "./grid.js";
import type { Budget } from "./grid.js";
import { resolveLimits } from "./limits.js";
import type { Cell, Range, ReadOptions, Sheet, Workbook } from "./model.js";
import { DECIMAL, round15 } from "./numbers.js";
import { createKindResolver, createStyles, trackStyles } from "./ods-styles.js";
import type { OdsStyles } from "./ods-styles.js";
import { MAX_COLS, MAX_ROWS } from "./ref.js";
import { attr, NS, parseXml } from "./xml.js";
import { isCfb, isZip, openZip } from "./zip.js";

const ODS_TYPES = ["application/vnd.oasis.opendocument.spreadsheet", "application/vnd.oasis.opendocument.spreadsheet-template"];
const DAY_MS = 86_400_000;
const DURATION = /^(-)?P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?)?$/;

const unreadable = damaged;
const pad = (n: number, width = 2) => String(n).padStart(width, "0");
const count = (value: string | undefined) => Math.max(1, Math.floor(Number(value)) || 1);

function timeCell(text: string): Cell {
  const m = DURATION.exec(text);
  if (!m || m.slice(2).every((p) => p === undefined)) return text;
  const [days, hours, minutes, seconds] = m.slice(2).map(Number) as [number, number, number, number];
  const total = Math.round((((days || 0) * 24 + (hours || 0)) * 60 + (minutes || 0)) * 60_000 + (seconds || 0) * 1000);
  if (m[1] || total >= DAY_MS) return round15((m[1] ? -total : total) / DAY_MS);
  const ms = total % 1000;
  const s = Math.floor(total / 1000);
  return { date: `${pad(Math.floor(s / 3600))}:${pad(Math.floor(s / 60) % 60)}:${pad(s % 60)}${ms ? `.${pad(ms, 3)}` : ""}` };
}

type RawCell = { type: string | undefined; error: boolean; officeError: boolean; style: string | undefined; value: string | undefined; date: string | undefined; time: string | undefined; bool: string | undefined; string: string | undefined };

function cellValue(c: RawCell, text: string, kind: DateKind | null): Cell {
  if (c.error) return { error: text };
  if (c.officeError) return { error: c.string || text };
  const fallback = text === "" ? null : text;
  switch (c.type) {
    case "float":
    case "percentage":
    case "currency":
      return c.value !== undefined && DECIMAL.test(c.value.trim()) ? round15(Number(c.value)) : fallback;
    case "date":
      return c.date === undefined ? fallback : isoCell(c.date.trim(), kind);
    case "time":
      return c.time === undefined ? fallback : timeCell(c.time.trim());
    case "boolean":
      if (c.bool === "true") return true;
      if (c.bool === "false") return false;
      throw unreadable("invalid boolean cell");
    case "string":
      return c.string ?? fallback;
    default:
      return fallback;
  }
}

function readContent(xml: string, budget: Budget, styles: OdsStyles): Sheet[] {
  const tracker = trackStyles(styles);
  const kindOf = createKindResolver(styles);
  let columns: { start: number; end: number; style: string }[] = [];
  let colCursor = 0;
  let rowStyle: string | undefined;
  const columnStyle = (c: number) => {
    let lo = 0;
    let hi = columns.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const r = columns[mid]!;
      if (c < r.start) hi = mid - 1;
      else if (c > r.end) lo = mid + 1;
      else return r.style;
    }
  };
  const sheets: Sheet[] = [];
  const hiddenStyles = new Set<string>();
  let styleName: string | null = null;
  let inSpreadsheet = false;
  let tableDepth = 0;
  let name = "";
  let hidden = false;
  let grid: Grid | null = null;
  let merges: Range[] = [];
  let row = 0;
  let col = 0;
  let rowRepeat = 1;
  let inRow = false;
  let pending: [number, Cell][] = [];
  let cell: (RawCell & { covered: boolean; repeat: number; colSpan: number; rowSpan: number }) | null = null;
  let annotationDepth = 0;
  let paraDepth = 0;
  let paras: string[] = [];
  let para = "";
  let afterSpace = false;
  const active = () => cell !== null && annotationDepth === 0 && tableDepth === 1;
  const append = (s: string) => {
    para += s;
    afterSpace = false;
  };

  parseXml(xml, {
    open(el) {
      const { ns } = el;
      tracker.open(el);
      if (ns === NS.style) {
        if (el.name === "style") styleName = attr(el, "family", NS.style) === "table" ? (attr(el, "name", NS.style) ?? null) : null;
        else if (el.name === "table-properties" && styleName !== null && attr(el, "display", NS.table) === "false") hiddenStyles.add(styleName);
      } else if (ns === NS.office) {
        if (el.name === "spreadsheet") inSpreadsheet = true;
        else if (el.name === "annotation" && cell) annotationDepth++;
      } else if (ns === NS.table) {
        switch (el.name) {
          case "table":
            if (++tableDepth === 1 && inSpreadsheet) {
              name = attr(el, "name", NS.table) ?? "";
              hidden = hiddenStyles.has(attr(el, "style-name", NS.table) ?? "");
              grid = new Grid(budget);
              merges = [];
              row = 0;
              columns = [];
              colCursor = 0;
            }
            break;
          case "table-column": {
            if (tableDepth !== 1 || !grid) break;
            const repeat = count(attr(el, "number-columns-repeated", NS.table));
            const style = attr(el, "default-cell-style-name", NS.table);
            if (style !== undefined) columns.push({ start: colCursor, end: colCursor + repeat - 1, style });
            colCursor += repeat;
            break;
          }
          case "table-row":
            if (tableDepth !== 1 || !grid) break;
            inRow = true;
            col = 0;
            pending = [];
            rowStyle = attr(el, "default-cell-style-name", NS.table);
            rowRepeat = count(attr(el, "number-rows-repeated", NS.table));
            break;
          case "table-cell":
          case "covered-table-cell":
            if (tableDepth !== 1 || !inRow || cell) break;
            cell = {
              covered: el.name === "covered-table-cell",
              repeat: count(attr(el, "number-columns-repeated", NS.table)),
              colSpan: count(attr(el, "number-columns-spanned", NS.table)),
              rowSpan: count(attr(el, "number-rows-spanned", NS.table)),
              type: attr(el, "value-type", NS.office),
              error: attr(el, "value-type", NS.calcext) === "error",
              officeError: attr(el, "value-type", NS.office) === "error",
              style: attr(el, "style-name", NS.table),
              value: attr(el, "value", NS.office),
              date: attr(el, "date-value", NS.office),
              time: attr(el, "time-value", NS.office),
              bool: attr(el, "boolean-value", NS.office),
              string: attr(el, "string-value", NS.office),
            };
            paras = [];
            break;
        }
      } else if (ns === NS.text && active()) {
        switch (el.name) {
          case "p":
          case "h":
            if (paraDepth++ === 0) {
              para = "";
              afterSpace = false;
            }
            break;
          case "s":
            if (paraDepth) append(" ".repeat(Math.min(count(attr(el, "c", NS.text)), 10000)));
            break;
          case "tab":
            if (paraDepth) append("\t");
            break;
          case "line-break":
            if (paraDepth) append("\n");
            break;
          case "note":
            annotationDepth++;
            break;
        }
      } else if (ns === NS.text && el.name === "note" && cell) annotationDepth++;
    },
    close(el) {
      const { ns } = el;
      tracker.close(el);
      if (ns === NS.style) {
        if (el.name === "style") styleName = null;
      } else if (ns === NS.office) {
        if (el.name === "spreadsheet") inSpreadsheet = false;
        else if (el.name === "annotation" && cell) annotationDepth--;
      } else if (ns === NS.text) {
        if (el.name === "note" && cell) annotationDepth--;
        else if ((el.name === "p" || el.name === "h") && active() && paraDepth && --paraDepth === 0) paras.push(para);
      } else if (ns === NS.table) {
        switch (el.name) {
          case "table":
            if (tableDepth === 1 && inSpreadsheet && grid) {
              sheets.push({ name, rows: grid.rows(), merges, hidden });
              grid = null;
            }
            tableDepth--;
            break;
          case "table-row":
            if (tableDepth !== 1 || !inRow) break;
            inRow = false;
            if (pending.length)
              for (let r = 0; r < rowRepeat && row + r < MAX_ROWS; r++) for (const [c, v] of pending) grid!.set(row + r, c, v);
            row += rowRepeat;
            break;
          case "table-cell":
          case "covered-table-cell": {
            if (!cell || tableDepth !== 1) break;
            const c = cell;
            cell = null;
            if (!c.covered) {
              const kind = c.type === "date" ? kindOf(c.style ?? rowStyle ?? columnStyle(col)) : null;
              const value = cellValue(c, paras.join("\n"), kind);
              if ((value !== null || c.colSpan > 1 || c.rowSpan > 1) && col < MAX_COLS && row < MAX_ROWS) {
                if (c.colSpan > 1 || c.rowSpan > 1)
                  merges.push({
                    start: { row, col },
                    end: { row: Math.min(row + c.rowSpan - 1, MAX_ROWS - 1), col: Math.min(col + c.colSpan - 1, MAX_COLS - 1) },
                  });
                if (value !== null) for (let i = 0; i < c.repeat && col + i < MAX_COLS; i++) pending.push([col + i, value]);
              }
            }
            col += c.repeat;
            break;
          }
        }
      }
    },
    text(text) {
      if (!active() || !paraDepth) return;
      for (const ch of text) {
        const space = ch === " " || ch === "\t" || ch === "\r" || ch === "\n";
        if (space && afterSpace) continue;
        para += space ? " " : ch;
        afterSpace = space;
      }
    },
  });
  return sheets;
}

export function readOds(bytes: Uint8Array, options?: ReadOptions): Workbook {
  if (isCfb(bytes)) throw new SheetError("unsupported", "Old .xls files aren't supported. Save it as .xlsx and try again");
  if (!isZip(bytes)) throw new SheetError("unreadable", "This file isn't a spreadsheet");
  const limits = resolveLimits(options);
  const zip = openZip(bytes, limits);

  let mediaType = zip.text("mimetype")?.trim() ?? null;
  let encrypted = false;
  const manifest = zip.text("META-INF/manifest.xml");
  if (manifest !== null)
    parseXml(manifest, {
      open(el) {
        if (el.ns !== NS.manifest) return;
        if (el.name === "encryption-data") encrypted = true;
        else if (el.name === "file-entry" && mediaType === null && attr(el, "full-path", NS.manifest) === "/")
          mediaType = attr(el, "media-type", NS.manifest)?.trim() ?? null;
      },
    });
  if (mediaType === null || !ODS_TYPES.includes(mediaType)) throw new SheetError("unreadable", "This file isn't an ODS spreadsheet");
  if (encrypted) throw new SheetError("encrypted", "This spreadsheet is password protected");

  const styles = createStyles();
  const stylesXml = zip.text("styles.xml");
  if (stylesXml !== null) parseXml(stylesXml, trackStyles(styles));
  const content = zip.text("content.xml");
  if (content === null) throw unreadable("Spreadsheet has no content.xml");
  return { sheets: readContent(content, createBudget(limits.maxCells), styles) };
}
