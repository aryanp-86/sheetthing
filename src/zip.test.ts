import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { SheetError } from "./errors.js";
import type { SheetErrorCode } from "./errors.js";
import { isCfb, isZip, openZip } from "./zip.js";

const limits = { maxUnzippedBytes: 1 << 20, maxEntries: 100 };
const u8 = (...n: number[]) => new Uint8Array(n);

const codeOf = (fn: () => unknown): SheetErrorCode | undefined => {
  try {
    fn();
  } catch (e) {
    if (e instanceof SheetError) return e.code;
    throw e;
  }
};

const cdEntries = (zip: Uint8Array) => {
  const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  const found: number[] = [];
  for (let i = 0; i + 4 <= zip.length; i++) if (view.getUint32(i, true) === 0x02014b50) found.push(i);
  return { view, found };
};

const patch = (zip: Uint8Array, field: "flags" | "method" | "usize", value: number) => {
  const out = zip.slice();
  const { view, found } = cdEntries(out);
  for (const p of found) {
    if (field === "flags") view.setUint16(p + 8, value, true);
    else if (field === "method") view.setUint16(p + 10, value, true);
    else view.setUint32(p + 24, value, true);
  }
  return out;
};

const sample = zipSync({
  "stored.txt": [strToU8("stored data"), { level: 0 }],
  "deflated.txt": [strToU8("hello ".repeat(100)), { level: 6 }],
  "/lead.txt": [strToU8("lead"), { level: 0 }],
  "dir/": [new Uint8Array(), { level: 0 }],
  "dir/inner.txt": [strToU8("inner"), { level: 0 }],
});

describe("openZip", () => {
  it("reads stored and deflated entries", () => {
    const zip = openZip(sample, limits);
    expect(zip.text("stored.txt")).toBe("stored data");
    expect(zip.text("deflated.txt")).toBe("hello ".repeat(100));
    expect(zip.read("stored.txt")).toEqual(strToU8("stored data"));
  });

  it("lists names, strips leading slash, hides directories", () => {
    const zip = openZip(sample, limits);
    expect(zip.names.sort()).toEqual(["deflated.txt", "dir/inner.txt", "lead.txt", "stored.txt"]);
    expect(zip.has("stored.txt")).toBe(true);
    expect(zip.has("lead.txt")).toBe(true);
    expect(zip.has("dir/")).toBe(false);
    expect(zip.has("nope")).toBe(false);
  });

  it("returns null for missing entries", () => {
    const zip = openZip(sample, limits);
    expect(zip.read("nope")).toBeNull();
    expect(zip.text("nope")).toBeNull();
  });

  it("decodes BOMs", () => {
    const utf16le = new Uint8Array([0xff, 0xfe, ...[..."hi é"].flatMap((c) => [c.charCodeAt(0), 0])]);
    const utf16be = new Uint8Array([0xfe, 0xff, ...[..."hi é"].flatMap((c) => [0, c.charCodeAt(0)])]);
    const zip = openZip(
      zipSync({
        bom8: [new Uint8Array([0xef, 0xbb, 0xbf, ...strToU8("hi é")]), { level: 0 }],
        le: [utf16le, { level: 0 }],
        be: [utf16be, { level: 0 }],
        plain: [strToU8("hi é"), { level: 0 }],
      }),
      limits,
    );
    for (const name of ["bom8", "le", "be", "plain"]) expect(zip.text(name)).toBe("hi é");
  });

  it("rejects non-zips and truncated archives as unreadable", () => {
    expect(codeOf(() => openZip(strToU8("definitely not a zip file at all"), limits))).toBe("unreadable");
    expect(codeOf(() => openZip(new Uint8Array(), limits))).toBe("unreadable");
    expect(codeOf(() => openZip(sample.subarray(0, sample.length - 10), limits))).toBe("unreadable");
    expect(codeOf(() => openZip(sample.subarray(0, 40), limits))).toBe("unreadable");
  });

  it("rejects too many entries", () => {
    expect(codeOf(() => openZip(sample, { ...limits, maxEntries: 2 }))).toBe("too_large");
  });

  it("caps actual inflated bytes", () => {
    const zeros = zipSync({ z: [new Uint8Array(1 << 20), { level: 9 }] });
    const small = { ...limits, maxUnzippedBytes: 512 * 1024 };
    expect(codeOf(() => openZip(zeros, small).read("z"))).toBe("too_large");
    expect(codeOf(() => openZip(patch(zeros, "usize", 10), small).read("z"))).toBe("too_large");
  });

  it("rejects a declared size that differs from the real one", () => {
    const zip = zipSync({ z: [new Uint8Array(1000), { level: 9 }] });
    expect(codeOf(() => openZip(patch(zip, "usize", 10), limits).read("z"))).toBe("unreadable");
  });

  it("keeps a running total across reads, including stored entries", () => {
    const zip = zipSync({
      a: [new Uint8Array(300), { level: 9 }],
      b: [new Uint8Array(300), { level: 0 }],
    });
    const archive = openZip(zip, { ...limits, maxUnzippedBytes: 500 });
    expect(archive.read("a")).toHaveLength(300);
    expect(codeOf(() => archive.read("b"))).toBe("too_large");
  });

  it("flags encrypted entries", () => {
    expect(codeOf(() => openZip(patch(sample, "flags", 1), limits).read("stored.txt"))).toBe("encrypted");
  });

  it("flags unsupported methods", () => {
    expect(codeOf(() => openZip(patch(sample, "method", 12), limits).read("stored.txt"))).toBe("unsupported");
  });

  it("reads ZIP64 archives", () => {
    const content = strToU8("zip64 content");
    const name = strToU8("big.txt");
    const w = new Writer();
    w.u32(0x04034b50).u16(45).u16(0).u16(0).u16(0).u16(0).u32(0).u32(content.length).u32(content.length);
    w.u16(name.length).u16(0).bytes(name).bytes(content);
    const cdStart = w.length;
    w.u32(0x02014b50).u16(45).u16(45).u16(0).u16(0).u16(0).u16(0).u32(0).u32(0xffffffff).u32(0xffffffff);
    w.u16(name.length).u16(28).u16(0).u16(0).u16(0).u32(0).u32(0xffffffff).bytes(name);
    w.u16(1).u16(24).u64(content.length).u64(content.length).u64(0);
    const cdSize = w.length - cdStart;
    const eocd64 = w.length;
    w.u32(0x06064b50).u64(44).u16(45).u16(45).u32(0).u32(0).u64(1).u64(1).u64(cdSize).u64(cdStart);
    w.u32(0x07064b50).u32(0).u64(eocd64).u32(1);
    w.u32(0x06054b50).u16(0).u16(0).u16(0xffff).u16(0xffff).u32(0xffffffff).u32(0xffffffff).u16(0);
    const zip = openZip(w.done(), limits);
    expect(zip.names).toEqual(["big.txt"]);
    expect(zip.text("big.txt")).toBe("zip64 content");
  });
});

describe("signatures", () => {
  it("detects zip and cfb", () => {
    expect(isZip(sample)).toBe(true);
    expect(isZip(u8(0x50, 0x4b, 0x05, 0x06))).toBe(false);
    expect(isZip(new Uint8Array())).toBe(false);
    expect(isCfb(u8(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0))).toBe(true);
    expect(isCfb(sample)).toBe(false);
  });
});

class Writer {
  private parts: number[] = [];
  get length() {
    return this.parts.length;
  }
  private num(n: number, size: number) {
    for (let i = 0; i < size; i++) this.parts.push(Number((BigInt(n) >> BigInt(8 * i)) & 0xffn));
    return this;
  }
  u16(n: number) {
    return this.num(n, 2);
  }
  u32(n: number) {
    return this.num(n, 4);
  }
  u64(n: number) {
    return this.num(n, 8);
  }
  bytes(b: Uint8Array) {
    this.parts.push(...b);
    return this;
  }
  done() {
    return new Uint8Array(this.parts);
  }
}
