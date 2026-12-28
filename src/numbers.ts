export const round15 = (n: number): number => (Number.isFinite(n) ? Number(n.toPrecision(15)) + 0 : n);
export const DECIMAL = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;
