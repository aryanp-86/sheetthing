import { describe, expect, it } from "vitest";
import { SheetError } from "./errors.js";
import { attr, NS, parseXml } from "./xml.js";
import type { XmlElement } from "./xml.js";

const collect = (xml: string) => {
  const opened: XmlElement[] = [];
  const closed: XmlElement[] = [];
  let text = "";
  parseXml(xml, { open: (e) => opened.push(e), close: (e) => closed.push(e), text: (t) => (text += t) });
  return { opened, closed, text };
};

const main = NS.main[0];

describe("parseXml", () => {
  it("resolves arbitrary prefixes", () => {
    const { opened } = collect(`<x:worksheet xmlns:x="${main}"><x:row/></x:worksheet>`);
    expect(opened.map((e) => [e.ns, e.name])).toEqual([[main, "worksheet"], [main, "row"]]);
  });

  it("uses the default namespace", () => {
    const { opened } = collect(`<worksheet xmlns="${main}"><row/></worksheet>`);
    expect(opened.every((e) => e.ns === main)).toBe(true);
  });

  it("scopes nested redeclarations", () => {
    const { opened } = collect(`<a xmlns="urn:one"><b xmlns="urn:two"><c/></b><d/></a>`);
    expect(opened.map((e) => e.ns)).toEqual(["urn:one", "urn:two", "urn:two", "urn:one"]);
  });

  it("resolves unknown prefixes to an empty namespace", () => {
    const { opened } = collect(`<q:a/>`);
    expect(opened[0]).toMatchObject({ ns: "", name: "a" });
  });

  it("resolves attribute namespaces and hides xmlns attributes", () => {
    const { opened } = collect(`<s xmlns="${main}" xmlns:r="${NS.rel[0]}" r:id="rId1" name="x" xml:space="preserve"/>`);
    const el = opened[0]!;
    expect(el.attrs).toEqual([
      { ns: NS.rel[0], name: "id", value: "rId1" },
      { ns: "", name: "name", value: "x" },
      { ns: "http://www.w3.org/XML/1998/namespace", name: "space", value: "preserve" },
    ]);
    expect(attr(el, "name")).toBe("x");
    expect(attr(el, "id")).toBeUndefined();
    expect(attr(el, "id", NS.rel)).toBe("rId1");
    expect(attr(el, "id", NS.rel[1])).toBeUndefined();
    expect(attr(el, "id", [NS.main[0], NS.rel[0]])).toBe("rId1");
  });

  it("passes the same object to close", () => {
    const { opened, closed } = collect(`<a><b/></a>`);
    expect(closed).toHaveLength(2);
    expect(closed[0]).toBe(opened[1]);
    expect(closed[1]).toBe(opened[0]);
  });

  it("decodes entities", () => {
    expect(collect(`<a>&amp; &lt; &#65; &#x42;</a>`).text).toBe("& < A B");
  });

  it("does not decode HTML named entities", () => {
    expect(collect(`<a>x&nbsp;y</a>`).text).toBe("x&nbsp;y");
  });

  it("rejects a DOCTYPE", () => {
    const xml = `<?xml version="1.0"?><!DOCTYPE a [<!ENTITY e "boom">]><a>&e;</a>`;
    expect(() => collect(xml)).toThrow(expect.objectContaining({ name: "SheetError", code: "unreadable" }));
    expect(() => collect(`<!doctype a><a/>`)).toThrow(SheetError);
  });

  it("allows the XML declaration", () => {
    expect(collect(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a>ok</a>`).text).toBe("ok");
  });

  it("delivers CDATA as text", () => {
    expect(collect(`<a><![CDATA[<b> & c]]></a>`).text).toBe("<b> & c");
  });
});
