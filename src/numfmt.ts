import type { DateKind } from "./dates.js";

const kindsOf = (kind: DateKind, ids: number[]): [number, DateKind][] => ids.map((id) => [id, kind]);

const BUILTIN = new Map<number, DateKind>([
  ...kindsOf("date", [14, 15, 16, 17, 27, 28, 29, 30, 31, 36, 50, 51, 52, 53, 54, 57, 58]),
  ...kindsOf("time", [18, 19, 20, 21, 45, 47, 32, 33, 34, 35, 55, 56]),
  [22, "datetime"],
]);

export const builtinKind = (id: number): DateKind | null => BUILTIN.get(id) ?? null;

export function formatKind(code: string): DateKind | null {
  if (code.trim().toLowerCase() === "general") return null;
  let out = "";
  scan: for (let i = 0; i < code.length; i++) {
    const ch = code[i]!;
    switch (ch) {
      case ";":
        break scan;
      case '"': {
        const end = code.indexOf('"', i + 1);
        i = end < 0 ? code.length : end;
        break;
      }
      case "\\":
      case "_":
      case "*":
        i++;
        break;
      case "[": {
        const end = code.indexOf("]", i + 1);
        if (end < 0) return null;
        if (/^(h+|m+|s+)$/i.test(code.slice(i + 1, end))) return null;
        i = end;
        break;
      }
      default:
        out += ch.toLowerCase();
    }
  }
  const stripped = out.replace(/am\/pm|a\/p/g, "");
  const hasTime = stripped !== out || /[hs]/.test(stripped);
  const hasDate = /[yd]/.test(stripped) || (!hasTime && stripped.includes("m"));
  return hasDate && hasTime ? "datetime" : hasDate ? "date" : hasTime ? "time" : null;
}
