import { attr, NS, parseXml } from "./xml.js";
import type { ZipArchive } from "./zip.js";

export type Rel = { id: string; type: string; target: string; external: boolean };

export function parseRels(xml: string): Rel[] {
  const rels: Rel[] = [];
  parseXml(xml, {
    open(el) {
      if (el.ns !== NS.pkgRel || el.name !== "Relationship") return;
      rels.push({
        id: attr(el, "Id") ?? "",
        type: attr(el, "Type") ?? "",
        target: attr(el, "Target") ?? "",
        external: attr(el, "TargetMode")?.toLowerCase() === "external",
      });
    },
  });
  return rels;
}

export function relsPathFor(part: string): string {
  if (part === "") return "_rels/.rels";
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}

export function resolveTarget(fromPart: string, target: string): string {
  const base = target.startsWith("/") ? [] : fromPart.split("/").slice(0, -1);
  for (const seg of target.split("/")) {
    if (seg === "" || seg === ".") continue;
    if (seg === "..") base.pop();
    else base.push(seg);
  }
  const path = base.join("/");
  try {
    return decodeURIComponent(path);
  } catch {
    return path;
  }
}

export function findPart(zip: ZipArchive, path: string): string | null {
  if (zip.has(path)) return path;
  const lower = path.toLowerCase();
  return zip.names.find((n) => n.toLowerCase() === lower) ?? null;
}

export const relType = (rel: Rel, suffix: string): boolean => rel.type.endsWith(suffix);
