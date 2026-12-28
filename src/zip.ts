import { Inflate } from "fflate";
import { damaged, formatBytes, formatCount, SheetError } from "./errors.js";
import type { Limits } from "./limits.js";

export type ZipArchive = {
  names: string[];
  has(name: string): boolean;
  read(name: string): Uint8Array | null;
  text(name: string): string | null;
};

type Entry = { method: number; flags: number; csize: number; usize: number; offset: number };

const SLICE = 16 * 1024;
const startsWith = (bytes: Uint8Array, sig: number[]) => sig.every((b, i) => bytes[i] === b);

export const isZip = (bytes: Uint8Array) => startsWith(bytes, [0x50, 0x4b, 0x03, 0x04]);
export const isCfb = (bytes: Uint8Array) => startsWith(bytes, [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

const bad = damaged;

export function openZip(bytes: Uint8Array, limits: Pick<Limits, "maxUnzippedBytes" | "maxEntries">): ZipArchive {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const len = bytes.byteLength;
  const u16 = (o: number) => {
    if (o < 0 || o + 2 > len) throw bad("zip structure out of bounds");
    return view.getUint16(o, true);
  };
  const u32 = (o: number) => {
    if (o < 0 || o + 4 > len) throw bad("zip structure out of bounds");
    return view.getUint32(o, true);
  };
  const u64 = (o: number) => {
    const lo = u32(o);
    const hi = u32(o + 4);
    const n = hi * 2 ** 32 + lo;
    if (n > Number.MAX_SAFE_INTEGER || n > len) throw bad("zip64 value out of range");
    return n;
  };

  let eocd = -1;
  for (let i = len - 22; i >= Math.max(0, len - 22 - 65535); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw bad("not a zip archive");

  let count = u16(eocd + 10);
  let cdSize = u32(eocd + 12);
  let cdOffset = u32(eocd + 16);
  if (count === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    if (u32(eocd - 20) !== 0x07064b50) throw bad("missing zip64 locator");
    const rec = u64(eocd - 20 + 8);
    if (u32(rec) !== 0x06064b50) throw bad("bad zip64 end record");
    count = u64(rec + 32);
    cdSize = u64(rec + 40);
    cdOffset = u64(rec + 48);
  }
  if (count > limits.maxEntries) throw new SheetError("too_large", `This spreadsheet has too many internal files (more than ${formatCount(limits.maxEntries)})`);
  if (cdOffset + cdSize > len) throw bad("central directory out of bounds");

  const entries = new Map<string, Entry>();
  const names: string[] = [];
  const decoder = new TextDecoder("utf-8");
  let p = cdOffset;
  for (let i = 0; i < count; i++) {
    if (u32(p) !== 0x02014b50) throw bad("bad central directory entry");
    const flags = u16(p + 8);
    const method = u16(p + 10);
    let csize = u32(p + 20);
    let usize = u32(p + 24);
    const nameLen = u16(p + 28);
    const extraLen = u16(p + 30);
    const commentLen = u16(p + 32);
    let offset = u32(p + 42);
    const nameStart = p + 46;
    const extraStart = nameStart + nameLen;
    const next = extraStart + extraLen + commentLen;
    if (next > len) throw bad("central directory entry out of bounds");
    if (csize === 0xffffffff || usize === 0xffffffff || offset === 0xffffffff) {
      const needUsize = usize === 0xffffffff;
      const needCsize = csize === 0xffffffff;
      const needOffset = offset === 0xffffffff;
      let found = false;
      for (let q = extraStart; q + 4 <= extraStart + extraLen; ) {
        const id = u16(q);
        const size = u16(q + 2);
        if (q + 4 + size > extraStart + extraLen) throw bad("bad extra field");
        if (id === 1) {
          let r = q + 4;
          const take = () => {
            if (r + 8 > q + 4 + size) throw bad("short zip64 extra field");
            const v = u64(r);
            r += 8;
            return v;
          };
          if (needUsize) usize = take();
          if (needCsize) csize = take();
          if (needOffset) offset = take();
          found = true;
          break;
        }
        q += 4 + size;
      }
      if (!found) throw bad("missing zip64 extra field");
    }
    const name = decoder.decode(bytes.subarray(nameStart, extraStart)).replace(/^\//, "");
    if (!entries.has(name)) {
      entries.set(name, { method, flags, csize, usize, offset });
      if (!name.endsWith("/")) names.push(name);
    }
    p = next;
  }

  let total = 0;
  const tooLarge = () => new SheetError("too_large", `This spreadsheet is too large to open (over ${formatBytes(limits.maxUnzippedBytes)} once unpacked)`);

  const inflate = (data: Uint8Array, expected: number): Uint8Array => {
    const chunks: Uint8Array[] = [];
    let size = 0;
    let failure: unknown;
    const stream = new Inflate((chunk) => {
      total += chunk.length;
      if (total > limits.maxUnzippedBytes) throw tooLarge();
      size += chunk.length;
      chunks.push(chunk);
    });
    try {
      for (let i = 0; i < data.length || i === 0; i += SLICE) stream.push(data.subarray(i, i + SLICE), i + SLICE >= data.length);
    } catch (e) {
      failure = e;
    }
    if (failure instanceof SheetError) throw failure;
    if (failure !== undefined) throw bad(`invalid deflate data: ${failure instanceof Error ? failure.message : failure}`);
    if (size !== expected) throw bad("inflated size does not match the central directory");
    const out = new Uint8Array(size);
    let at = 0;
    for (const c of chunks) {
      out.set(c, at);
      at += c.length;
    }
    return out;
  };

  const read = (name: string): Uint8Array | null => {
    const e = entries.get(name);
    if (!e || name.endsWith("/")) return null;
    if (e.flags & 1) throw new SheetError("encrypted", "This spreadsheet is password protected", `entry ${name} is encrypted`);
    if (e.method !== 0 && e.method !== 8) throw new SheetError("unsupported", "This spreadsheet uses a compression method that isn't supported", `unsupported compression method ${e.method}`);
    if (u32(e.offset) !== 0x04034b50) throw bad("bad local header");
    const start = e.offset + 30 + u16(e.offset + 26) + u16(e.offset + 28);
    if (start + e.csize > len) throw bad("entry data out of bounds");
    const data = bytes.subarray(start, start + e.csize);
    if (e.method === 8) return inflate(data, e.usize);
    total += data.length;
    if (total > limits.maxUnzippedBytes) throw tooLarge();
    if (data.length !== e.usize) throw bad("stored size does not match the central directory");
    return data.slice();
  };

  const text = (name: string): string | null => {
    const data = read(name);
    if (!data) return null;
    if (data[0] === 0xef && data[1] === 0xbb && data[2] === 0xbf) return new TextDecoder("utf-8").decode(data.subarray(3));
    if (data[0] === 0xff && data[1] === 0xfe) return new TextDecoder("utf-16le").decode(data.subarray(2));
    if (data[0] === 0xfe && data[1] === 0xff) return new TextDecoder("utf-16be").decode(data.subarray(2));
    return new TextDecoder("utf-8").decode(data);
  };

  return { names, has: (name) => entries.has(name) && !name.endsWith("/"), read, text };
}
