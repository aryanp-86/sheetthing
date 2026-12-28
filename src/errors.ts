export type SheetErrorCode = "unreadable" | "unsupported" | "encrypted" | "too_large";

export class SheetError extends Error {
  readonly code: SheetErrorCode;

  constructor(code: SheetErrorCode, message: string) {
    super(message);
    this.name = "SheetError";
    this.code = code;
  }
}
