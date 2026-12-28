import { describe, expect, it } from "vitest";
import { builtinKind, formatKind } from "./numfmt.js";

describe("builtinKind", () => {
  it("maps built-in ids", () => {
    for (const id of [14, 15, 16, 17, 27, 31, 36, 50, 54, 57, 58]) expect(builtinKind(id), String(id)).toBe("date");
    for (const id of [18, 19, 20, 21, 45, 47, 32, 35, 55, 56]) expect(builtinKind(id), String(id)).toBe("time");
    expect(builtinKind(22)).toBe("datetime");
    for (const id of [0, 1, 9, 10, 37, 46, 49, 100]) expect(builtinKind(id), String(id)).toBeNull();
  });
});

describe("formatKind", () => {
  it.each([
    ["yyyy-mm-dd", "date"],
    ["dd/mm/yyyy hh:mm", "datetime"],
    ["[$-409]mmmm d, yyyy;@", "date"],
    ["mm:ss", "time"],
    ["h:mm AM/PM", "time"],
    ["m/d", "date"],
    ["mmm", "date"],
    ["m", "date"],
    ['"Date:" yyyy', "date"],
    ["[$€-407]dd.mm.yyyy", "date"],
    ["[Red]yyyy", "date"],
    ["[h]:mm:ss", null],
    ["[mm]:ss", null],
    ["0.00E+00", null],
    ['0.0" days"', null],
    ["[Red]#,##0", null],
    ["General", null],
    ["general", null],
    ["#,##0.00;[Red]-#,##0.00", null],
    ["0;yyyy", null],
    ['"d"0', null],
    ["\\d0", null],
    ["_d0", null],
    ["", null],
  ] as const)("%s", (code, kind) => expect(formatKind(code)).toBe(kind));
});
