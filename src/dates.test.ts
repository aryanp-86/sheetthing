import { describe, expect, it } from "vitest";
import { dateToSerial, serialToDate } from "./dates.js";

describe("serialToDate 1900", () => {
  it("maps whole days", () => {
    expect(serialToDate(0, false, "date")).toBe("1899-12-31");
    expect(serialToDate(1, false, "date")).toBe("1900-01-01");
    expect(serialToDate(59, false, "date")).toBe("1900-02-28");
    expect(serialToDate(61, false, "date")).toBe("1900-03-01");
    expect(serialToDate(45000, false, "date")).toBe("2023-03-15");
    expect(serialToDate(2958465, false, "date")).toBe("9999-12-31");
  });

  it("treats day 60 as the fake leap day", () => {
    expect(serialToDate(60, false, "date")).toBeNull();
    expect(serialToDate(60, false, "datetime")).toBeNull();
    expect(serialToDate(60, false, "time")).toBe("00:00:00");
  });

  it("formats times", () => {
    expect(serialToDate(45000.5, false, "datetime")).toBe("2023-03-15T12:00:00");
    expect(serialToDate(45000.5, false, "time")).toBe("12:00:00");
    expect(serialToDate(45000.75, false, "date")).toBe("2023-03-15");
    expect(serialToDate(45000 + 1.5 / 86400, false, "datetime")).toBe("2023-03-15T00:00:01.500");
    expect(serialToDate(1.5 / 86400, false, "time")).toBe("00:00:01.500");
  });

  it("rounds to the millisecond and carries into the next day", () => {
    expect(serialToDate(0.9999999999, false, "datetime")).toBe("1900-01-01T00:00:00");
  });

  it("rejects out of range values", () => {
    for (const n of [2958466, -1, NaN, Infinity, -Infinity]) expect(serialToDate(n, false, "date")).toBeNull();
  });
});

describe("serialToDate 1904", () => {
  it("returns null past year 9999", () => {
    expect(serialToDate(2957003, true, "date")).toBe("9999-12-31");
    expect(serialToDate(2957004, true, "date")).toBeNull();
  });

  it("uses the 1904 epoch", () => {
    expect(serialToDate(0, true, "date")).toBe("1904-01-01");
    expect(serialToDate(1, true, "date")).toBe("1904-01-02");
    expect(serialToDate(60, true, "date")).toBe("1904-03-01");
  });
});

describe("dateToSerial", () => {
  it("inverts the 1900 mappings", () => {
    expect(dateToSerial("1899-12-31", false)).toBe(0);
    expect(dateToSerial("1900-01-01", false)).toBe(1);
    expect(dateToSerial("1900-02-28", false)).toBe(59);
    expect(dateToSerial("1900-03-01", false)).toBe(61);
    expect(dateToSerial("2023-03-15", false)).toBe(45000);
    expect(dateToSerial("2023-03-15T12:00:00", false)).toBe(45000.5);
    expect(dateToSerial("12:00:00", false)).toBe(0.5);
    expect(dateToSerial("9999-12-31", false)).toBe(2958465);
  });

  it("inverts the 1904 mappings", () => {
    expect(dateToSerial("1904-01-01", true)).toBe(0);
    expect(dateToSerial("1904-01-02", true)).toBe(1);
  });

  it("returns null before the epoch", () => {
    expect(dateToSerial("1899-12-30", false)).toBeNull();
    expect(dateToSerial("1903-12-31", true)).toBeNull();
  });

  it("returns null for invalid input", () => {
    for (const bad of [
      "",
      "T",
      "foo",
      "2023-02-30",
      "2023-13-01",
      "2023-00-10",
      "2023-01-01T24:00:00",
      "24:00:00",
      "12:60:00",
      "12:00:60",
      "2023-01-01T",
      "2023-01-01 12:00:00",
      "2023-1-1",
      "12:00",
      "2023-01-01T12:00:00Z",
      "2023-01-01T12:00:00.5",
      "10000-01-01",
    ])
      expect(dateToSerial(bad, false), bad).toBeNull();
    expect(dateToSerial("2024-02-29", false)).not.toBeNull();
    expect(dateToSerial("2023-02-29", false)).toBeNull();
  });

  it("keeps milliseconds", () => {
    expect(dateToSerial("2023-03-15T00:00:01.500", false)).toBeCloseTo(45000 + 1.5 / 86400, 9);
  });

  it("round trips a spread of serials", () => {
    for (const date1904 of [false, true]) {
      for (let day = 0; day <= (date1904 ? 2957003 : 2958465); day += 997) {
        if (!date1904 && day === 60) continue;
        for (const frac of [0, 0.25, 0.123]) {
          const serial = day + frac;
          const iso = serialToDate(serial, date1904, "datetime")!;
          expect(Math.abs(dateToSerial(iso, date1904)! - serial)).toBeLessThan(1e-8);
        }
      }
    }
  });
});
