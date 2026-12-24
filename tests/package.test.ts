// The XML and zip helpers both editors are built on.
import { expect, test } from "vitest";
import { escapeXml, escapeXmlText, parseXml } from "../src/docx/xml";
import { decodeXmlAttr, parseRels } from "../src/docx/zip";

test("whatever is typed or pasted, the XML can be read back", () => {
  const nasty = 'a\u000bb & <c> "d"\ne\tf\u0000\uffff';
  const el = parseXml(`<x at="${escapeXml(nasty)}">${escapeXmlText(nasty)}</x>`).documentElement;
  expect(el.getAttribute("at")).toBe('ab & <c> "d"\ne\tf');
  expect(el.textContent).toBe('ab & <c> "d"\ne\tf');
});

test("relationships in other spellings", () => {
  const rels = parseRels(`<pr:Relationships xmlns:pr="x"><pr:Relationship Target='https://example.com/?a=1&amp;b=2' TargetMode='External' Id='rId1' Type = "link"/><Relationship Id="rId2" Type="t" Target="a&#38;b.xml"/></pr:Relationships>`);
  expect([...rels.values()]).toEqual([{ id: "rId1", type: "link", target: "https://example.com/?a=1&b=2", mode: "External" }, { id: "rId2", type: "t", target: "a&b.xml", mode: null }]);
  expect(decodeXmlAttr("&amp;lt; &#x20AC;")).toBe("&lt; €");
});
