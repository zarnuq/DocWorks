import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { readNoteLinks } from "../src/infrastructure/office-links";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const HL = `${R}/hyperlink`;
const PLAN = "obsidian://open?vault=notes&amp;file=Projects%2FPlan.md%23Goals";
const OTHER_VAULT = "obsidian://open?vault=work&amp;file=Plan.md";

const rels = (...items: [string, string, string, boolean?][]) =>
  `<Relationships xmlns="${RELS}">${items.map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"${ext ? ' TargetMode="External"' : ""}/>`).join("")}</Relationships>`;

async function zip(parts: Record<string, string>): Promise<Uint8Array> {
  const z = new JSZip();
  for (const [path, xml] of Object.entries(parts)) z.file(path, xml);
  return z.generateAsync({ type: "uint8array" });
}

describe("readNoteLinks", () => {
  it("finds note links in a document with their text, ignoring web links, other vaults and unused relationships", async () => {
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const bytes = await zip({
      "word/document.xml": `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p><w:r><w:t>See </w:t></w:r><w:hyperlink r:id="rId5"><w:r><w:t>our goals</w:t></w:r></w:hyperlink><w:hyperlink r:id="rId6"><w:r><w:t>web</w:t></w:r></w:hyperlink><w:hyperlink r:id="rId7"><w:r><w:t>elsewhere</w:t></w:r></w:hyperlink></w:p></w:body></w:document>`,
      "word/_rels/document.xml.rels": rels(["rId5", HL, PLAN, true], ["rId6", HL, "https://example.com", true], ["rId7", HL, OTHER_VAULT, true], ["rId8", HL, PLAN, true]),
    });
    expect(await readNoteLinks(bytes, "notes")).toEqual([{ target: "Projects/Plan.md#Goals", text: "our goals", place: "" }]);
  });

  it("finds text and shape links on slides, placed by slide number", async () => {
    const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const slide = (body: string) => `<p:sld xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${R}"><p:cSld><p:spTree>${body}</p:spTree></p:cSld></p:sld>`;
    const bytes = await zip({
      "ppt/presentation.xml": `<p:presentation xmlns:p="${P}" xmlns:r="${R}"><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/></p:sldIdLst></p:presentation>`,
      "ppt/_rels/presentation.xml.rels": rels(["rId2", `${R}/slide`, "slides/slide7.xml"], ["rId3", `${R}/slide`, "slides/slide1.xml"]),
      "ppt/slides/slide7.xml": slide(""),
      "ppt/slides/slide1.xml": slide(
        `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"><a:hlinkClick r:id="rId9"/></p:cNvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>Shape text</a:t></a:r></a:p></p:txBody></p:sp>` +
        `<p:sp><p:txBody><a:p><a:r><a:rPr><a:hlinkClick r:id="rId9"/></a:rPr><a:t>Plan</a:t></a:r></a:p></p:txBody></p:sp>`,
      ),
      "ppt/slides/_rels/slide1.xml.rels": rels(["rId9", HL, PLAN, true]),
    });
    expect(await readNoteLinks(bytes, "notes")).toEqual([
      { target: "Projects/Plan.md#Goals", text: "Shape text", place: "#2" },
      { target: "Projects/Plan.md#Goals", text: "Plan", place: "#2" },
    ]);
  });

  it("finds cell links in a workbook with the cell's text, placed by sheet and cell", async () => {
    const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const bytes = await zip({
      "xl/workbook.xml": `<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="Q1 plan" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": rels(["rId1", `${R}/worksheet`, "worksheets/sheet1.xml"], ["rId2", `${R}/sharedStrings`, "sharedStrings.xml"]),
      "xl/sharedStrings.xml": `<sst xmlns="${S}"><si><t>zero</t></si><si><t>Plan</t></si></sst>`,
      "xl/worksheets/sheet1.xml": `<worksheet xmlns="${S}" xmlns:r="${R}"><sheetData><row r="4"><c r="B4" t="s"><v>1</v></c><c r="C4" t="inlineStr"><is><t>inline</t></is></c></row></sheetData><hyperlinks><hyperlink ref="B4" r:id="rId3"/><hyperlink ref="C4" r:id="rId3"/></hyperlinks></worksheet>`,
      "xl/worksheets/_rels/sheet1.xml.rels": rels(["rId3", HL, PLAN, true]),
    });
    expect(await readNoteLinks(bytes, "notes")).toEqual([
      { target: "Projects/Plan.md#Goals", text: "Plan", place: "#'Q1 plan'!B4" },
      { target: "Projects/Plan.md#Goals", text: "inline", place: "#'Q1 plan'!C4" },
    ]);
  });

  it("doesn't parse anything but relationships when no note is linked", async () => {
    const bytes = await zip({ "word/document.xml": "<not-xml", "word/_rels/document.xml.rels": rels(["rId1", HL, "https://example.com", true]) });
    expect(await readNoteLinks(bytes, "notes")).toEqual([]);
  });
});

describe("OfficeLinkIndex", () => {
  it("lists the Office files linking to a note, reading each file again only after it changes", async () => {
    const { App, TFile } = await import("./obsidian-stub");
    const { OfficeLinkIndex } = await import("../src/presentation/common/office-backlinks");
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const doc = (href: string) => zip({
      "word/document.xml": `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p><w:hyperlink r:id="rId1"><w:r><w:t>the plan</w:t></w:r></w:hyperlink></w:p></w:body></w:document>`,
      "word/_rels/document.xml.rels": rels(["rId1", HL, href, true]),
    });
    const plan = new TFile("Projects/Plan.md");
    const a = new TFile("a.docx");
    const b = new TFile("b.docx");
    const c = new TFile("c.docx");
    const files = new Map<string, Uint8Array>([
      ["a.docx", await doc(PLAN)],
      ["b.docx", await doc("https://example.com")],
      ["c.docx", await doc("obsidian://open?vault=notes&amp;file=Other.md")],
    ]);
    const app = new App();
    (app.vault as any).getName = () => "notes";
    app.vault.getFiles = () => [plan, a, b, c] as never;
    const reads: string[] = [];
    app.vault.readBinary = async (f: any) => (reads.push(f.path), files.get(f.path)!.slice().buffer);
    app.metadataCache.getFirstLinkpathDest = (path: string) => (path === "Projects/Plan.md" ? plan : null) as never;
    const index = new OfficeLinkIndex(app as never, () => ["docx", "pptx", "xlsx"]);
    const hits = await index.linksTo(plan as never);
    expect(hits.map((h) => [h.file.path, h.link.text])).toEqual([["a.docx", "the plan"]]);
    expect(reads.sort()).toEqual(["a.docx", "b.docx", "c.docx"]);
    // Nothing changed: nothing is read again.
    reads.length = 0;
    await index.linksTo(plan as never);
    expect(reads).toEqual([]);
    // c now links the plan: only c is read.
    files.set("c.docx", await doc(PLAN));
    c.stat = { ...c.stat, mtime: 5 };
    const again = await index.linksTo(plan as never);
    expect(reads).toEqual(["c.docx"]);
    expect(again.map((h) => h.file.path)).toEqual(["a.docx", "c.docx"]);
  });
});
