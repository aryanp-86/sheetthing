import { formatCount, SheetError } from "./errors.js";
import type { Cell } from "./model.js";

export type Budget = { used: number; max: number };
export const createBudget = (max: number): Budget => ({ used: 0, max });

export class Grid {
  private readonly map = new Map<number, Cell[]>();
  private maxRow = -1;

  constructor(private readonly budget: Budget) {}

  private charge(n: number) {
    this.budget.used += n;
    if (this.budget.used > this.budget.max) throw new SheetError("too_large", `This spreadsheet has more than ${formatCount(this.budget.max)} cells`);
  }

  set(row: number, col: number, cell: Cell): void {
    if (cell === null) return;
    if (row > this.maxRow) {
      this.charge(row - this.maxRow);
      this.maxRow = row;
    }
    let r = this.map.get(row);
    if (!r) this.map.set(row, (r = []));
    if (col >= r.length) {
      this.charge(col + 1 - r.length);
      while (r.length < col) r.push(null);
      r.push(cell);
    } else r[col] = cell;
  }

  rows(): Cell[][] {
    return Array.from({ length: this.maxRow + 1 }, (_, i) => this.map.get(i) ?? []);
  }
}
