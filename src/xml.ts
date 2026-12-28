import { Parser } from "htmlparser2";
import { SheetError } from "./errors.js";

export type XmlAttr = { ns: string; name: string; value: string };
export type XmlElement = { ns: string; name: string; attrs: XmlAttr[] };
export type XmlHandlers = {
  open?(el: XmlElement): void;
  close?(el: XmlElement): void;
  text?(text: string): void;
};

const XML_NS = "http://www.w3.org/XML/1998/namespace";

export function parseXml(xml: string, handlers: XmlHandlers): void {
  const scopes: Map<string, string>[] = [new Map([["xml", XML_NS]])];
  const elements: XmlElement[] = [];
  const split = (qname: string): [string, string] => {
    const i = qname.indexOf(":");
    return i < 0 ? ["", qname] : [qname.slice(0, i), qname.slice(i + 1)];
  };
  const parser = new Parser(
    {
      onopentag(qname, raw) {
        let scope = scopes[scopes.length - 1]!;
        for (const [k, v] of Object.entries(raw)) {
          if (k !== "xmlns" && !k.startsWith("xmlns:")) continue;
          if (scope === scopes[scopes.length - 1]) scope = new Map(scope);
          scope.set(k === "xmlns" ? "" : k.slice(6), v);
        }
        scopes.push(scope);
        const [prefix, name] = split(qname);
        const attrs: XmlAttr[] = [];
        for (const [k, value] of Object.entries(raw)) {
          if (k === "xmlns" || k.startsWith("xmlns:")) continue;
          const [p, local] = split(k);
          attrs.push({ ns: p === "" ? "" : (scope.get(p) ?? ""), name: local, value });
        }
        const el: XmlElement = { ns: scope.get(prefix) ?? "", name, attrs };
        elements.push(el);
        handlers.open?.(el);
      },
      onclosetag() {
        const el = elements.pop();
        if (!el) return;
        handlers.close?.(el);
        scopes.pop();
      },
      onprocessinginstruction(name) {
        if (name.toLowerCase() === "!doctype") throw new SheetError("unreadable", "XML with a DOCTYPE is not allowed");
      },
      ontext(text) {
        handlers.text?.(text);
      },
    },
    { xmlMode: true, decodeEntities: true },
  );
  parser.end(xml);
}

export function attr(el: XmlElement, name: string, ns: string | readonly string[] = ""): string | undefined {
  const match = (a: XmlAttr) => a.name === name && (typeof ns === "string" ? a.ns === ns : ns.includes(a.ns));
  return el.attrs.find(match)?.value;
}

export const NS = {
  main: ["http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main"],
  rel: [
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
  ],
  pkgRel: "http://schemas.openxmlformats.org/package/2006/relationships",
  office: "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
  table: "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
  text: "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
  manifest: "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
  style: "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
  number: "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
  calcext: "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0",
} as const satisfies Record<string, string | readonly string[]>;
