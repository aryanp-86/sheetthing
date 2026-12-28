import type { DateKind } from "./dates.js";
import { attr, NS } from "./xml.js";
import type { XmlHandlers } from "./xml.js";

export type OdsStyles = {
  data: Map<string, DateKind>;
  cells: Map<string, { data?: string; parent?: string }>;
  fallback?: string;
};

export const createStyles = (): OdsStyles => ({ data: new Map(), cells: new Map() });

export function trackStyles(styles: OdsStyles): Required<Pick<XmlHandlers, "open" | "close">> {
  let dataName: string | undefined;
  let kind: DateKind = "date";
  return {
    open(el) {
      if (el.ns === NS.style) {
        if (attr(el, "family", NS.style) !== "table-cell") return;
        const data = attr(el, "data-style-name", NS.style);
        if (el.name === "default-style") styles.fallback = data;
        else if (el.name === "style") styles.cells.set(attr(el, "name", NS.style) ?? "", { data, parent: attr(el, "parent-style-name", NS.style) });
      } else if (el.ns === NS.number) {
        if (el.name === "date-style" || el.name === "time-style") {
          dataName = attr(el, "name", NS.style);
          kind = el.name === "time-style" ? "time" : "date";
        } else if (dataName !== undefined && kind === "date" && ["hours", "minutes", "seconds", "am-pm"].includes(el.name)) kind = "datetime";
      }
    },
    close(el) {
      if (el.ns === NS.number && (el.name === "date-style" || el.name === "time-style") && dataName !== undefined) {
        styles.data.set(dataName, kind);
        dataName = undefined;
      }
    },
  };
}

export function createKindResolver(styles: OdsStyles): (name: string | undefined) => DateKind | null {
  const memo = new Map<string, DateKind | null>();
  const resolve = (name: string | undefined): DateKind | null => {
    let data: string | undefined;
    const seen = new Set<string>();
    for (let n = name; n !== undefined && !seen.has(n) && seen.size < 20; ) {
      seen.add(n);
      const style = styles.cells.get(n);
      if (!style) break;
      if (style.data !== undefined) {
        data = style.data;
        break;
      }
      n = style.parent;
    }
    data ??= styles.fallback;
    return data === undefined ? null : (styles.data.get(data) ?? null);
  };
  return (name) => {
    const key = name ?? "";
    let kind = memo.get(key);
    if (kind === undefined) memo.set(key, (kind = resolve(name)));
    return kind;
  };
}
