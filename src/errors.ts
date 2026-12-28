export type SheetErrorCode = "unreadable" | "unsupported" | "encrypted" | "too_large";

export class SheetError extends Error {
  readonly code: SheetErrorCode;
  declare readonly detail?: string;

  constructor(code: SheetErrorCode, message: string, detail?: string) {
    super(message);
    this.name = "SheetError";
    this.code = code;
    if (detail !== undefined) Object.defineProperty(this, "detail", { value: detail, enumerable: true });
  }
}

export const damaged = (detail: string) => new SheetError("unreadable", "This spreadsheet is damaged and can't be read", detail);
export const formatCount = (n: number) => n.toLocaleString("en-US");
export const formatBytes = (n: number) => (n >= 1048576 ? `${Math.round(n / 1048576)} MB` : n >= 1024 ? `${Math.round(n / 1024)} KB` : `${n} bytes`);
