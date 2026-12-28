import { describe, expect, it } from "vitest";
import { createBudget, Grid } from "./grid.js";

describe("Grid", () => {
  it("builds dense rows without holes", () => {
    const g = new Grid(createBudget(100));
    g.set(0, 0, "v");
    g.set(2, 2, "w");
    const rows = g.rows();
    expect(rows).toEqual([["v"], [], [null, null, "w"]]);
    expect(Object.keys(rows[2]!)).toEqual(["0", "1", "2"]);
  });

  it("ignores null and overwrites", () => {
    const g = new Grid(createBudget(100));
    g.set(5, 5, null);
    expect(g.rows()).toEqual([]);
    g.set(0, 0, 1);
    g.set(0, 0, 2);
    expect(g.rows()).toEqual([[2]]);
  });

  it("charges rows plus row lengths", () => {
    const b = createBudget(100);
    const g = new Grid(b);
    g.set(2, 1, "x");
    expect(b.used).toBe(3 + 2);
    g.set(2, 0, "y");
    expect(b.used).toBe(5);
    g.set(3, 0, "z");
    expect(b.used).toBe(7);
  });

  it("throws too_large as soon as the budget is exceeded", () => {
    const g = new Grid(createBudget(10));
    g.set(0, 0, 1);
    expect(() => g.set(1_000_000, 16_000, 1)).toThrowError(expect.objectContaining({ code: "too_large" }));
  });

  it("shares a budget across grids", () => {
    const b = createBudget(5);
    new Grid(b).set(0, 2, 1);
    expect(() => new Grid(b).set(0, 2, 1)).toThrowError(expect.objectContaining({ code: "too_large" }));
  });
});
