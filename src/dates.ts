import type { Cell } from "./model.js";

export type DateKind = "date" | "datetime" | "time";

const DAY_MS = 86_400_000;
const MAX_SERIAL = 2_958_465;
const pad = (n: number, width = 2) => String(n).padStart(width, "0");

export function serialToDate(serial: number, date1904: boolean, kind: DateKind): string | null {
  if (!Number.isFinite(serial) || serial < 0 || serial > MAX_SERIAL) return null;
  const totalMs = Math.round(serial * DAY_MS);
  const day = Math.floor(totalMs / DAY_MS);
  const ms = totalMs - day * DAY_MS;
  const sec = Math.floor(ms / 1000);
  const frac = ms % 1000;
  const time = `${pad(Math.floor(sec / 3600))}:${pad(Math.floor(sec / 60) % 60)}:${pad(sec % 60)}${frac ? `.${pad(frac, 3)}` : ""}`;
  if (kind === "time") return time;
  if (!date1904 && day === 60) return null;
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : day < 60 ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30);
  const d = new Date(epoch + day * DAY_MS);
  if (d.getUTCFullYear() > 9999) return null;
  const iso = `${pad(d.getUTCFullYear(), 4)}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  return kind === "date" ? iso : `${iso}T${time}`;
}

export function dateToSerial(iso: string, date1904: boolean): number | null {
  const m = /^(?:(\d{4})-(\d{2})-(\d{2})(?:T|$))?(?:(\d{2}):(\d{2}):(\d{2})(?:\.(\d{3}))?)?$/.exec(iso);
  if (!m || iso === "" || iso.endsWith("T") || (m[1] === undefined && m[4] === undefined)) return null;
  let days = 0;
  if (m[1] !== undefined) {
    const [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])];
    const t = new Date(Date.UTC(y, mo - 1, d));
    t.setUTCFullYear(y);
    if (t.getUTCFullYear() !== y || t.getUTCMonth() !== mo - 1 || t.getUTCDate() !== d) return null;
    const ms = t.getTime();
    if (date1904) days = (ms - Date.UTC(1904, 0, 1)) / DAY_MS;
    else days = (ms - Date.UTC(1899, 11, ms < Date.UTC(1900, 2, 1) ? 31 : 30)) / DAY_MS;
    if (days < 0 || days > MAX_SERIAL) return null;
  }
  let fraction = 0;
  if (m[4] !== undefined) {
    const [h, mi, s, f] = [Number(m[4]), Number(m[5]), Number(m[6]), Number(m[7] ?? 0)];
    if (h > 23 || mi > 59 || s > 59) return null;
    fraction = (((h * 60 + mi) * 60 + s) * 1000 + f) / DAY_MS;
  }
  return days + fraction;
}

const ISO_DATE = /^(\d{4}-\d{2}-\d{2})(?:T(\d{2}:\d{2}:\d{2})(\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?$/;

export function isoCell(text: string, kind: DateKind | null): Cell {
  const m = ISO_DATE.exec(text);
  if (!m) return text;
  const [, date, time, fraction] = m as unknown as [string, string, string | undefined, string | undefined];
  if (kind === "date" || !time) return { date };
  if (kind === "time") return { date: time };
  const ms = fraction ? fraction.slice(1, 4).padEnd(3, "0") : "000";
  return { date: `${date}T${time}${ms === "000" ? "" : `.${ms}`}` };
}
