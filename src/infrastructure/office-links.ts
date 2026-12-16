/**
 * Links to vault notes saved in a .docx / .pptx / .xlsx (hyperlinks to obsidian://open addresses), for listing the
 * Office files that link to a note. Only relationship parts are unzipped first; a part is parsed only when its
 * relationships hold such a link, so files without note links cost one small read per part.
 */
import JSZip from "jszip";
import { vaultTarget } from "../core/utils/wikilinks";
import { parseXml, resolvePath } from "./ooxml/ooxml-package";
import { quoteSheet } from "../domain/xlsx/references";

export interface NoteLinkRef {
  /** Vault path with #heading, as saved in the address. */
  target: string;
  /** The linked text (a shape's text for a shape link, a cell's text for a cell link). */
  text: string;
  /** Where it is, as a deep link subpath: "#3" (slide), "#'Sheet 1'!B4" (cell); "" for documents. */
  place: string;
}

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS = /^(.*?)_rels\/([^/]+)\.rels$/;
const LINK_ELEMENTS = new Set(["hyperlink", "hlinkClick", "hlinkMouseOver"]);

async function text(zip: JSZip, path: string): Promise<string | null> {
  return (await zip.file(path)?.async("text")) ?? null;
}

/** A part's relationships as id -> { target resolved against the part, external }. */
function relsOf(xml: string, dir: string): Map<string, { target: string; type: string; external: boolean }> {
  const out = new Map<string, { target: string; type: string; external: boolean }>();
  for (const r of Array.from(parseXml(xml)?.getElementsByTagName("Relationship") ?? [])) {
    const external = r.getAttribute("TargetMode") === "External";
    const raw = r.getAttribute("Target") ?? "";
    const target = external ? raw : raw.startsWith("/") ? raw.slice(1) : resolvePath(dir.replace(/\/$/, ""), raw);
    out.set(r.getAttribute("Id") ?? "", { target, type: r.getAttribute("Type") ?? "", external });
  }
  return out;
}

/** Slide part path -> "#n" from the presentation's slide list. */
async function slidePlaces(zip: JSZip): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  const pres = await text(zip, "ppt/presentation.xml");
  const relsXml = await text(zip, "ppt/_rels/presentation.xml.rels");
  if (!pres || !relsXml) return out;
  const rels = relsOf(relsXml, "ppt/");
  Array.from(parseXml(pres)?.getElementsByTagNameNS("*", "sldId") ?? []).forEach((s, i) => {
    const part = rels.get(s.getAttributeNS(R, "id") ?? "")?.target;
    if (part) out.set(part, `#${i + 1}`);
  });
  return out;
}

/** Sheet part path -> sheet name, and the shared strings, for cell links. */
async function workbookInfo(zip: JSZip): Promise<{ sheets: Map<string, string>; strings: string[] }> {
  const sheets = new Map<string, string>();
  const strings: string[] = [];
  const wb = await text(zip, "xl/workbook.xml");
  const relsXml = await text(zip, "xl/_rels/workbook.xml.rels");
  if (!wb || !relsXml) return { sheets, strings };
  const rels = relsOf(relsXml, "xl/");
  for (const s of Array.from(parseXml(wb)?.getElementsByTagNameNS("*", "sheet") ?? [])) {
    const part = rels.get(s.getAttributeNS(R, "id") ?? "")?.target;
    if (part) sheets.set(part, s.getAttribute("name") ?? "");
  }
  const sstPath = [...rels.values()].find((r) => r.type.endsWith("/sharedStrings"))?.target;
  const sst = sstPath ? await text(zip, sstPath) : null;
  for (const si of Array.from((sst && parseXml(sst)?.getElementsByTagNameNS("*", "si")) || [])) {
    strings.push(Array.from(si.getElementsByTagNameNS("*", "t")).filter((t) => t.parentElement?.localName !== "rPh").map((t) => t.textContent ?? "").join(""));
  }
  return { sheets, strings };
}

function cellText(sheet: Document, ref: string, strings: string[]): string {
  const c = Array.from(sheet.getElementsByTagNameNS("*", "c")).find((el) => el.getAttribute("r") === ref);
  if (!c) return "";
  const t = c.getAttribute("t");
  if (t === "inlineStr") return Array.from(c.getElementsByTagNameNS("*", "t")).map((x) => x.textContent ?? "").join("");
  const v = c.getElementsByTagNameNS("*", "v")[0]?.textContent ?? "";
  return t === "s" ? (strings[Number(v)] ?? "") : v;
}

/** The text a link element stands for: its own runs, a text run's text, or the whole shape's text. */
function linkText(el: Element): string {
  if (el.localName === "hyperlink") return el.textContent ?? "";
  const holder = el.parentElement;
  if (holder?.localName === "rPr") return holder.parentElement?.textContent ?? "";
  // A shape link sits in cNvPr: the shape is three levels up (p:sp > p:nvSpPr > p:cNvPr).
  const shape = holder?.parentElement?.parentElement;
  return Array.from(shape?.getElementsByTagNameNS("*", "t") ?? []).map((t) => t.textContent ?? "").join("");
}

/** Links to notes of vault `vault` in an Office file, in part and document order. */
export async function readNoteLinks(bytes: ArrayBuffer | Uint8Array, vault: string): Promise<NoteLinkRef[]> {
  const zip = await JSZip.loadAsync(bytes);
  const out: NoteLinkRef[] = [];
  let slides: Map<string, string> | null = null;
  let book: { sheets: Map<string, string>; strings: string[] } | null = null;
  for (const name of Object.keys(zip.files).sort()) {
    const m = RELS.exec(name);
    if (!m) continue;
    const relsXml = await text(zip, name);
    // Most files never link a note: skip them before parsing anything.
    if (!relsXml?.includes("obsidian://open")) continue;
    const targets = new Map<string, string>();
    for (const [id, r] of relsOf(relsXml, m[1])) {
      const target = r.external && r.type.endsWith("/hyperlink") ? vaultTarget(r.target, vault) : null;
      if (target) targets.set(id, target);
    }
    if (!targets.size) continue;
    const partPath = m[1] + m[2];
    const partXml = await text(zip, partPath);
    const part = partXml ? parseXml(partXml) : null;
    if (!part) continue;
    let place = "";
    if (partPath.startsWith("ppt/slides/")) place = (slides ??= await slidePlaces(zip)).get(partPath) ?? "";
    const sheetName = partPath.startsWith("xl/worksheets/") ? (book ??= await workbookInfo(zip)).sheets.get(partPath) : undefined;
    for (const el of Array.from(part.getElementsByTagName("*"))) {
      if (!LINK_ELEMENTS.has(el.localName)) continue;
      const target = targets.get(el.getAttributeNS(R, "id") ?? "");
      if (!target) continue;
      const ref = el.localName === "hyperlink" ? (el.getAttribute("ref") ?? "").split(":")[0] : "";
      if (sheetName !== undefined && ref) {
        out.push({ target, text: cellText(part, ref, book!.strings), place: `#${quoteSheet(sheetName)}!${ref}` });
      } else out.push({ target, text: linkText(el).trim(), place });
    }
  }
  return out;
}
