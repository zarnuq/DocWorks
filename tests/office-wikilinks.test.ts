import { describe, expect, it } from "vitest";
import type { App as RealApp, Plugin, TFile as RealFile } from "obsidian";
import JSZip from "jszip";
import { App, TFile } from "./obsidian-stub";
import { makeWikiLink, openVaultLink, vaultHref, vaultTarget, wikiSuffix } from "../src/presentation/common/vault-links";
import { readOfficeReferences, registerOfficeLinkIndex } from "../src/presentation/common/office-link-index";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const P = "http://schemas.openxmlformats.org/package/2006/relationships";
const escapeXml = (s: string) => s.replace(/&/g,"&amp;").replace(/"/g,"&quot;");

/** A minimal package part, with one active, one orphaned and one external hyperlink. */
async function officePart(part: string, xml: string): Promise<Uint8Array> {
  const zip = new JSZip();
  const slash = part.lastIndexOf("/");
  zip.file(part,xml);
  const rels = `<Relationships xmlns="${P}">${[
    ["rId1",vaultHref("Work", "01 Notes/Plan.md#Goals")],
    ["rId2",vaultHref("Work", "Orphan.md")],
    ["rId3","https://example.com"],
    ["rId4",vaultHref("Other", "Foreign.md")],
  ].map(([id,target]) => `<Relationship Id="${id}" Type="${R}/hyperlink" TargetMode="External" Target="${escapeXml(target)}"/>`).join("")}</Relationships>`;
  zip.file(part.slice(0,slash+1)+"_rels/"+part.slice(slash+1)+".rels",rels);
  return zip.generateAsync({type:"uint8array"});
}

describe("Office wikilinks", () => {
  it("recognizes incomplete and completed wikilinks without consuming preceding prose", () => {
    expect(wikiSuffix("See [[Plan")).toEqual({start:4,query:"Plan",complete:false});
    expect(wikiSuffix("See [[Plan|Roadmap]]")).toEqual({start:4,query:"Plan|Roadmap",complete:true});
    expect(wikiSuffix("Normal text")).toBeNull();
    expect(wikiSuffix("[Plan]")).toBeNull();
  });
  it("preserves paths, headings, special characters and vault identity", () => {
    const target = "01 Notes/Plan & Budget.md#Goals";
    const href = vaultHref("Work & Home",target);
    expect(vaultTarget(href,"Work & Home")).toBe(target);
    expect(vaultTarget(href,"Other")).toBeNull();
    expect(vaultTarget("https://example.com","Work & Home")).toBeNull();
  });
  it("resolves a note, alias and display text and navigates through Obsidian", () => {
    const stub = new App();
    const file = new TFile("01 Notes/Plan.md");
    stub.vault.getFiles = () => [file];
    stub.metadataCache.getFileCache = () => ({frontmatter:{aliases:["Roadmap"]}});
    stub.metadataCache.getFirstLinkpathDest = link => link === "Plan" || link === file.path ? file : null;
    const app = stub as unknown as RealApp;
    app.vault.getName = () => "Work";
    const opened: unknown[][] = [];
    app.workspace.openLinkText = async (...args) => { opened.push(args); };
    expect(makeWikiLink(app,"Doc.docx","Plan")?.label).toBe("Plan");
    expect(makeWikiLink(app,"Doc.docx","Roadmap")?.label).toBe("Roadmap");
    const link = makeWikiLink(app,"Doc.docx","Plan#Goals|Target")!;
    expect(link.target).toBe("01 Notes/Plan.md#Goals");
    expect(link.label).toBe("Target");
    expect(openVaultLink(app,"Doc.docx",link.href)).toBe(true);
    expect(opened).toEqual([["01 Notes/Plan.md#Goals","Doc.docx",false]]);
    expect(makeWikiLink(app,"Doc.docx","Missing")?.target).toBe("Missing");
    expect(makeWikiLink(app,"Doc.docx","Plan",file as unknown as RealFile)?.label).toBe("Plan");
  });
  it("indexes only used same-vault hyperlinks in DOCX, XLSX and PPTX", async () => {
    const doc = await officePart("word/document.xml",`<w:document xmlns:w="urn:word" xmlns:r="${R}"><w:hyperlink r:id="rId1"><w:t>Goals</w:t></w:hyperlink><w:hyperlink r:id="rId3"/><w:hyperlink r:id="rId4"/></w:document>`);
    const sheet = await officePart("xl/worksheets/sheet1.xml",`<worksheet xmlns:r="${R}"><hyperlink ref="B2" r:id="rId1"/></worksheet>`);
    const slide = await officePart("ppt/slides/slide1.xml",`<p:sld xmlns:p="urn:presentation" xmlns:a="urn:drawing" xmlns:r="${R}"><a:r><a:rPr><a:hlinkClick r:id="rId1"/></a:rPr><a:t>Goals</a:t></a:r></p:sld>`);
    for (const [data,part] of [[doc,"word/document.xml"],[sheet,"xl/worksheets/sheet1.xml"],[slide,"ppt/slides/slide1.xml"]] as const) {
      const refs = await readOfficeReferences(data,"Work");
      expect(refs).toHaveLength(1);
      expect(refs[0].target).toBe("01 Notes/Plan.md#Goals");
      expect(refs[0].part).toBe(part);
      expect(await readOfficeReferences(data,"Unrelated")).toEqual([]);
    }
  });
  it("does not report deleted hyperlinks left in the relationship table", async () => {
    const doc = await officePart("word/document.xml", `<w:document xmlns:w="urn:word" xmlns:r="${R}"/>`);
    expect(await readOfficeReferences(doc,"Work")).toEqual([]);
  });
});


describe("Office backlink index lifecycle", () => {
  it("publishes source file backlinks, removes deleted hyperlinks and restores the original cache methods", async () => {
    const stub = new App();
    const source = new TFile("Report.docx"), target = new TFile("01 Notes/Plan.md");
    const app = stub as unknown as RealApp;
    const active = await officePart("word/document.xml", `<w:document xmlns:w="urn:word" xmlns:r="${R}"><w:hyperlink r:id="rId1"><w:t>Goals</w:t></w:hyperlink></w:document>`);
    const empty = await officePart("word/document.xml", `<w:document xmlns:w="urn:word" xmlns:r="${R}"/>`);
    let data = active;
    stub.vault.getFiles = () => [source, target];
    stub.vault.getAbstractFileByPath = path => path === source.path ? source : path === target.path ? target : null;
    stub.vault.readBinary = async () => data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) as ArrayBuffer;
    app.vault.getName = () => "Work";
    stub.metadataCache.getFirstLinkpathDest = path => path === target.path ? target : null;
    const vaultEvents = new Map<string, (...args: unknown[]) => void>();
    stub.vault.on = (name, cb) => { vaultEvents.set(name,cb); return {}; };
    const metaEvents = new Map<string, (...args: unknown[]) => void>();
    stub.metadataCache.on = (name, cb) => { metaEvents.set(name,cb); return {}; };
    let finished: () => void = () => {};
    class Dict {
      data: Record<string, unknown[]> = {};
      add(key: string, value: unknown) { (this.data[key] ??= []).push(value); }
      get(key: string) { return this.data[key] ?? null; }
    }
    const cache = Object.assign(app.metadataCache, {
      unresolvedLinks: {} as Record<string,Record<string,number>>,
      trigger: (name: string, ...args: unknown[]) => { metaEvents.get(name)?.(...args); if (name === "resolved") finished(); },
      getBacklinksForFile: (_file: RealFile) => new Dict(),
    });
    const original = cache.getBacklinksForFile;
    const originalFileCache = cache.getFileCache;
    let layout: () => void = () => {};
    app.workspace.onLayoutReady = cb => { layout = cb; };
    let cleanup: () => void = () => {};
    const plugin = {app, registerEvent: () => {}, register: (cb: () => void) => {cleanup=cb;}, addCommand: () => {}} as unknown as Plugin;
    registerOfficeLinkIndex(plugin);
    await new Promise<void>(resolve => { finished=resolve; layout(); });
    expect(cache.resolvedLinks[source.path][target.path]).toBe(1);
    expect(cache.getBacklinksForFile(target as unknown as RealFile).get(source.path)).toHaveLength(1);
    expect(cache.getFileCache(source as unknown as RealFile)?.links?.[0].link).toBe(target.path+"#Goals");
    data = empty;
    await new Promise<void>(resolve => { finished=resolve; vaultEvents.get("modify")?.(source); });
    expect(cache.resolvedLinks[source.path][target.path]).toBe(undefined);
    expect(cache.getBacklinksForFile(target as unknown as RealFile).get(source.path)).toBeNull();
    cleanup();
    expect(cache.getBacklinksForFile).toBe(original);
    expect(cache.getFileCache).toBe(originalFileCache);
    expect(cache.resolvedLinks[source.path]).toBe(undefined);
  });
});
