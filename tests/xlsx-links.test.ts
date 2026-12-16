import { describe, it, expect } from "vitest";
import JSZip from "jszip";
import { XlsxWorkbook } from "../src/infrastructure/xlsx/xlsx-workbook";
import { Workbook } from "../src/domain/xlsx/workbook-model";
import { Edits } from "../src/domain/xlsx/commands";
import { linksOf, setLink } from "../src/domain/xlsx/links";
import { xlsx } from "./xlsx-fixtures";

const setup = async () => new Edits(Workbook.open(await XlsxWorkbook.load(await xlsx())));

describe("cell links", () => {
  it("adds a web link as a native hyperlink (external relationship), saves and reopens it, and removes it", async () => {
    const e = await setup();
    const path = e.wb.sheets[0].ref.path;
    e.structural(() => setLink(e.wb.pkg, path, "B2", "https://example.com/a"));
    expect([...linksOf(e.wb.pkg, path)]).toEqual([["B2", "https://example.com/a"]]);
    const bytes = await e.wb.pkg.save();
    const zip = await JSZip.loadAsync(bytes);
    const sheetXml = await zip.file(path)!.async("text");
    expect(sheetXml).toMatch(/<hyperlinks><hyperlink ref="B2" r:id="rId\d+"\/><\/hyperlinks>/);
    // Schema order: hyperlinks come before pageMargins.
    if (sheetXml.includes("<pageMargins")) expect(sheetXml.indexOf("<hyperlinks>")).toBeLessThan(sheetXml.indexOf("<pageMargins"));
    const rels = await zip.file(path.replace(/worksheets\//, "worksheets/_rels/") + ".rels")!.async("text");
    expect(rels).toContain('Target="https://example.com/a" TargetMode="External"');
    const back = new Edits(Workbook.open(await XlsxWorkbook.load(bytes)));
    expect(linksOf(back.wb.pkg, path).get("B2")).toBe("https://example.com/a");
    e.structural(() => setLink(e.wb.pkg, path, "B2", null));
    expect(linksOf(e.wb.pkg, path).size).toBe(0);
    expect(new XMLSerializer().serializeToString(e.wb.pkg.xml(path)!)).not.toContain("hyperlinks");
    e.undo();
    expect(linksOf(e.wb.pkg, path).get("B2")).toBe("https://example.com/a");
  });

  it("links to a place in the workbook with a location, and replaces an existing link", async () => {
    const e = await setup();
    const path = e.wb.sheets[0].ref.path;
    e.structural(() => setLink(e.wb.pkg, path, "A1", "https://old.example"));
    e.structural(() => setLink(e.wb.pkg, path, "A1", "#'Sheet 2'!C3"));
    expect([...linksOf(e.wb.pkg, path)]).toEqual([["A1", "#'Sheet 2'!C3"]]);
    expect(new XMLSerializer().serializeToString(e.wb.pkg.xml(path)!)).toContain(`location="'Sheet 2'!C3"`);
  });
});

describe("Edits.setLink", () => {
  it("links a cell as one undoable step without rebuilding the workbook", async () => {
    const e = await setup();
    const wb = e.wb;
    const sheet = wb.sheets[0];
    const path = sheet.ref.path;
    e.setLink(sheet, "B2", "obsidian://open?vault=notes&file=Plan.md");
    expect(e.wb).toBe(wb);
    expect(linksOf(e.wb.pkg, path).get("B2")).toBe("obsidian://open?vault=notes&file=Plan.md");
    e.setLink(sheet, "B2", "https://example.com");
    expect(linksOf(e.wb.pkg, path).get("B2")).toBe("https://example.com");
    e.undo();
    expect(linksOf(e.wb.pkg, path).get("B2")).toBe("obsidian://open?vault=notes&file=Plan.md");
    e.undo();
    expect(linksOf(e.wb.pkg, path).size).toBe(0);
    expect(e.wb.pkg.rels(path).filter((r) => r.external)).toEqual([]);
    expect(e.wb).toBe(wb);
    e.redo();
    e.redo();
    expect(linksOf(e.wb.pkg, path).get("B2")).toBe("https://example.com");
  });

  it("puts the text and the link in the same undo step when run inside an edit", async () => {
    const e = await setup();
    const sheet = e.wb.sheets[0];
    const path = sheet.ref.path;
    e.run(() => {
      e.writeInput(sheet, 10, 5, "'Plan");
      e.setLink(sheet, "F11", "obsidian://open?vault=notes&file=Plan.md");
      return [{ sheet, row: 10, col: 5 }];
    });
    expect(sheet.at(10, 5)?.value).toBe("Plan");
    e.undo();
    expect(sheet.at(10, 5)?.value ?? null).toBeNull();
    expect(linksOf(e.wb.pkg, path).size).toBe(0);
  });

  it("clearing cells removes their links, and undo brings them back", async () => {
    const e = await setup();
    const sheet = e.wb.sheets[0];
    const path = sheet.ref.path;
    e.input(sheet, 1, 1, "Plan");
    e.setLink(sheet, "B2", "obsidian://open?vault=notes&file=Plan.md");
    e.setLink(sheet, "D4", "https://example.com");
    const wb = e.wb;
    e.clear(sheet, { r1: 0, c1: 0, r2: 2, c2: 2 });
    expect(e.wb).toBe(wb);
    expect(sheet.at(1, 1)?.value ?? null).toBeNull();
    expect([...linksOf(e.wb.pkg, path).keys()]).toEqual(["D4"]);
    e.undo();
    expect(sheet.at(1, 1)?.value).toBe("Plan");
    expect(linksOf(e.wb.pkg, path).get("B2")).toBe("obsidian://open?vault=notes&file=Plan.md");
  });
});
