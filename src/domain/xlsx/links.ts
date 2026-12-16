/**
 * Cell links (Google Sheets' Insert › Link): native hyperlinks in the sheet's <hyperlinks>. A web address is an
 * external relationship of the sheet; a place in the workbook ("#'Sheet 2'!C3") is the hyperlink's location.
 */
import type { XlsxWorkbook } from "../../infrastructure/xlsx/xlsx-workbook";
import { WORKSHEET_ORDER } from "./sheet-edit";
import { kids } from "../../core/utils/xml";

const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";


/** The sheet's links by cell reference (a range's links are listed at its first cell): a web address, or "#" + location. */
export function linksOf(pkg: XlsxWorkbook, sheetPath: string): Map<string, string> {
  const out = new Map<string, string>();
  const root = pkg.xml(sheetPath)?.documentElement ?? null;
  const rels = new Map(pkg.rels(sheetPath).map((r) => [r.id, r.target]));
  for (const h of kids(kids(root, "hyperlinks", S)[0] ?? null, "hyperlink", S)) {
    const ref = (h.getAttribute("ref") ?? "").split(":")[0];
    const id = h.getAttributeNS(R, "id");
    const target = id ? rels.get(id) : h.hasAttribute("location") ? `#${h.getAttribute("location")}` : undefined;
    if (ref && target !== undefined) out.set(ref, target);
  }
  return out;
}

/** A copy of the sheet's <hyperlinks> element (null when it has none), for undo. */
export function hyperlinksCopy(pkg: XlsxWorkbook, sheetPath: string): Element | null {
  const list = kids(pkg.xml(sheetPath)?.documentElement ?? null, "hyperlinks", S)[0];
  return list ? (list.cloneNode(true) as Element) : null;
}

/** Put back a <hyperlinks> element saved by `hyperlinksCopy` (null removes the sheet's). */
export function restoreHyperlinks(pkg: XlsxWorkbook, sheetPath: string, saved: Element | null): void {
  const root = pkg.xml(sheetPath)!.documentElement;
  kids(root, "hyperlinks", S)[0]?.remove();
  if (saved) insertHyperlinks(root, saved.cloneNode(true) as Element);
  pkg.touch(sheetPath);
}

function insertHyperlinks(root: Element, list: Element): Element {
  const after = WORKSHEET_ORDER.slice(WORKSHEET_ORDER.indexOf("hyperlinks") + 1);
  return root.insertBefore(list, Array.from(root.children).find((c) => after.includes(c.localName)) ?? null);
}

/** Link cell `ref` to `url` (a web address, or "#" + a place in the workbook); null removes its link. */
export function setLink(pkg: XlsxWorkbook, sheetPath: string, ref: string, url: string | null): void {
  const doc = pkg.xml(sheetPath)!;
  const root = doc.documentElement;
  let list = kids(root, "hyperlinks", S)[0] ?? null;
  for (const h of kids(list, "hyperlink", S)) {
    if ((h.getAttribute("ref") ?? "").split(":")[0] !== ref) continue;
    const id = h.getAttributeNS(R, "id");
    h.remove();
    if (id && !doc.querySelector(`[*|id="${id}"]`)) pkg.dropRel(sheetPath, id);
  }
  if (url) {
    list ??= insertHyperlinks(root, doc.createElementNS(S, "hyperlinks"));
    const h = list.appendChild(doc.createElementNS(S, "hyperlink"));
    h.setAttribute("ref", ref);
    if (url.startsWith("#")) h.setAttribute("location", url.slice(1));
    else h.setAttributeNS(R, "r:id", pkg.addLinkRel(sheetPath, url));
  }
  if (list && !kids(list, "hyperlink", S).length) list.remove();
  pkg.touch(sheetPath);
}
