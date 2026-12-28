import { expect, it } from "vitest";
import { round15 } from "./numbers.js";

it("rounds to 15 significant digits", () => {
  expect(round15(0.30000000000000004)).toBe(0.3);
  expect(round15(1234567890123456789)).toBe(1234567890123460000);
  expect(round15(42)).toBe(42);
  expect(round15(1.5)).toBe(1.5);
});

it("normalizes negative zero and passes non-finite through", () => {
  expect(Object.is(round15(-0), 0)).toBe(true);
  expect(round15(Infinity)).toBe(Infinity);
  expect(round15(NaN)).toBeNaN();
});
