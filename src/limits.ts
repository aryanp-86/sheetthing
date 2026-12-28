import type { ReadOptions } from "./model.js";

export const DEFAULT_LIMITS = {
  maxCells: 5_000_000,
  maxUnzippedBytes: 200 * 1024 * 1024,
  maxEntries: 10_000,
} as const;

export type Limits = { maxCells: number; maxUnzippedBytes: number; maxEntries: number };

export function resolveLimits(options?: ReadOptions): Limits {
  const limits: Limits = { ...DEFAULT_LIMITS };
  for (const key of Object.keys(limits) as (keyof Limits)[]) {
    const value = options?.[key];
    if (value === undefined) continue;
    if (!Number.isFinite(value) || value <= 0) throw new RangeError(`${key} must be a positive finite number`);
    limits[key] = value;
  }
  return limits;
}
