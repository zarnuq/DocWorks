import JSZip from "jszip";
import { NS, insertInOrder, kid } from "../../core/utils/xml";
import { IMAGE_MIME } from "../../core/utils/images";
import { displayPicture } from "../images/emf";
import { OoxmlPackage, parseXml, relsPathOf } from "../ooxml/ooxml-package";
import { wVal } from "../../domain/docx/docx-reader";
import { numberingLevel } from "../../domain/docx/docx-styles";
import { deobfuscateFont } from "../fonts/odttf";
import { BIB_NS, readSources, writeSources, type CitationStyle, type Source } from "../../domain/docx/citations";

export type ListKind = "bullet" | "ordered" | "task";

const DEFAULT_MAIN = "word/document.xml";
const NUMBERING_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const BULLETS = ["•", "◦", "▪"];
const ORDERED_FORMATS = ["decimal", "lowerLetter", "lowerRoman"];
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
export interface DocxComment {
  id: string; author: string; initials: string; date: string; text: string;
  parentId?: string;
  resolved?: boolean;
}


function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(binary);
}

/** Nine list levels, 0.5" apart, cycling bullet glyphs or decimal / letter / roman. */
function abstractNumXml(id: number, kind: ListKind): string {
  const levels = Array.from({ length: 9 }, (_, i) => {
    // Task lists: no marker; the text starts with its box at the hanging indent, where a bullet would be.
    if (kind === "task")
      return `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="none"/><w:suff w:val="nothing"/><w:lvlText w:val=""/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
    const fmt = kind === "bullet" ? "bullet" : ORDERED_FORMATS[i % 3];
    const text = kind === "bullet" ? BULLETS[i % 3] : `%${i + 1}.`;
    return (
      `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/>` +
      `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`
    );
  }).join("");
  return `<w:abstractNum xmlns:w="${NS.w}" w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>${levels}</w:abstractNum>`;
}

const heading = (lvl: number, sz: number, extra = "") =>
  [`heading ${lvl + 1}`, `<w:keepNext/><w:spacing w:before="240" w:after="60"/><w:outlineLvl w:val="${lvl}"/>`, `<w:b/>${extra}<w:sz w:val="${sz}"/>`] as const;

/** Word's built-in paragraph styles the editor can apply: [name, pPr, rPr]. */
const BUILTIN_STYLES: Record<string, readonly [string, string, string]> = {
  Title: ["Title", `<w:spacing w:after="120"/>`, `<w:sz w:val="56"/>`],
  Heading1: heading(0, 32),
  Heading2: heading(1, 26),
  Heading3: heading(2, 24),
  Heading4: heading(3, 22, "<w:i/>"),
  Heading5: heading(4, 22),
  Heading6: heading(5, 22, "<w:i/>"),
  Quote: ["Quote", `<w:ind w:left="720" w:right="720"/>`, `<w:i/>`],
  TOCHeading: ["TOC Heading", `<w:keepNext/><w:spacing w:before="240" w:after="120"/>`, `<w:b/><w:sz w:val="28"/>`],
  TOC1: ["toc 1", `<w:spacing w:after="100"/>`, ``],
  TOC2: ["toc 2", `<w:spacing w:after="100"/><w:ind w:left="220"/>`, ``],
  TOC3: ["toc 3", `<w:spacing w:after="100"/><w:ind w:left="440"/>`, ``],
};

/** Tail of CT_Settings' child order, from the settings we add onward. */
const SETTINGS_ORDER = ["evenAndOddHeaders", "bookFoldRevPrinting", "bookFoldPrinting", "bookFoldPrintingSheets", "drawingGridHorizontalSpacing", "drawingGridVerticalSpacing", "displayHorizontalDrawingGridEvery", "displayVerticalDrawingGridEvery", "doNotUseMarginsForDrawingGridOrigin", "drawingGridHorizontalOrigin", "drawingGridVerticalOrigin", "doNotShadeFormData", "noPunctuationKerning", "characterSpacingControl", "printTwoOnOne", "strictFirstAndLastChars", "noLineBreaksAfter", "noLineBreaksBefore", "savePreviewPicture", "doNotValidateAgainstSchema", "saveInvalidXml", "ignoreMixedContent", "alwaysShowPlaceholderText", "doNotDemarcateInvalidXml", "saveXmlDataOnly", "useXSLTWhenSaving", "saveThroughXslt", "showXMLTags", "alwaysMergeEmptyNamespace", "updateFields", "hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator"];

/** CT_SectPr child order. */
const SECT_ORDER = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"];

/** Which header / footer of a section: every page, the first page, or even pages. */
export type HFType = "default" | "first" | "even";

const nextId = (part: Document, tag: string) =>
  Array.from(part.getElementsByTagNameNS(NS.w, tag)).reduce((m, e) => Math.max(m, Number(wVal(e, "id")) || 0), 0) + 1;

/** Plain text of a comment or footnote: one line per paragraph. */
function noteText(el: Element): string {
  return Array.from(el.getElementsByTagNameNS(NS.w, "p"))
    .map((p) => Array.from(p.getElementsByTagNameNS(NS.w, "t")).map((t) => t.textContent).join(""))
    .join("\n")
    .replace(/^\s+/, "");
}

/**
 * Replace a comment's or footnote's text, one paragraph per line. The first
 * paragraph's properties and its reference mark run (w:annotationRef /
 * w:footnoteRef) are kept.
 */
function setNoteText(el: Element, text: string): void {
  const doc = el.ownerDocument;
  const first = el.getElementsByTagNameNS(NS.w, "p")[0];
  const pPr = first && kid(first, "pPr", NS.w);
  const mark = first && Array.from(first.children).find((r) => r.localName === "r" && Array.from(r.children).some((c) => /^(annotationRef|footnoteRef|endnoteRef)$/.test(c.localName)));
  el.replaceChildren();
  text.split("\n").forEach((line, i) => {
    const p = el.appendChild(doc.createElementNS(NS.w, "w:p"));
    if (pPr) p.appendChild(pPr.cloneNode(true));
    if (i === 0 && mark) {
      p.appendChild(mark.cloneNode(true));
      if (mark.getElementsByTagNameNS(NS.w, "footnoteRef").length) line = ` ${line}`;
    }
    if (!line) return;
    const t = p.appendChild(doc.createElementNS(NS.w, "w:r")).appendChild(doc.createElementNS(NS.w, "w:t"));
    t.setAttributeNS(NS.xml, "xml:space", "preserve");
    t.textContent = line;
  });
}

/**
 * A .docx package. The main document part stays a live DOM; the editor rewrites
 * only <w:body>, so headers, footers, styles, comments etc. pass through.
 */
export class DocxDocument extends OoxmlPackage {
  mainPath = DEFAULT_MAIN;

  static async load(data: ArrayBuffer | Uint8Array): Promise<DocxDocument> {
    const zip = await JSZip.loadAsync(data);
    const doc = new DocxDocument(zip);
    await doc.readParts();
    doc.mainPath = doc.relOfType("", "officeDocument") ?? DEFAULT_MAIN;
    const root = doc.parts.get(doc.mainPath)?.documentElement;
    if (!zip.file(doc.mainPath) || (root && (root.namespaceURI !== NS.w || root.localName !== "document"))) {
      throw new Error("Not a valid .docx file: word/document.xml is missing.");
    }
    if (!root) throw new Error("Failed to parse word/document.xml (file may be corrupt).");
    if (!doc.document.getElementsByTagNameNS(NS.w, "body")[0]) throw new Error("word/document.xml has no <w:body>.");
    return doc;
  }

  get document(): Document {
    return this.parts.get(this.mainPath)!;
  }

  get body(): Element {
    return this.document.getElementsByTagNameNS(NS.w, "body")[0];
  }

  stylesXml(): Document | null {
    const path = this.relOfType(this.mainPath, "styles");
    return path ? this.xml(path) : null;
  }

  /** The theme part (fonts that styles refer to by theme name). */
  themeXml(): Document | null {
    const path = this.relOfType(this.mainPath, "theme");
    return path ? this.xml(path) : null;
  }

  /** Add definitions for built-in paragraph styles the document uses but doesn't define (Word would fall back to Normal). */
  ensureParagraphStyles(ids: Iterable<string>): void {
    const styles = this.stylesXml();
    if (!styles) return;
    const have = new Set(Array.from(styles.getElementsByTagNameNS(NS.w, "style")).map((st) => st.getAttributeNS(NS.w, "styleId")));
    for (const id of new Set(ids)) {
      const def = BUILTIN_STYLES[id];
      if (!def || have.has(id)) continue;
      const [name, pPr, rPr] = def;
      const xml =
        `<w:style xmlns:w="${NS.w}" w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/>` +
        `<w:next w:val="Normal"/><w:qFormat/><w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`;
      styles.documentElement.appendChild(styles.importNode(parseXml(xml)!.documentElement, true));
      have.add(id);
    }
  }

  numberingXml(): Document | null {
    const path = this.relOfType(this.mainPath, "numbering");
    return path ? this.xml(path) : null;
  }

  /** Every image relationship of the main part as a data URL, keyed by rId. */
  /** rId -> data URL for the images a part (the body by default, or a header / footer) refers to. */
  async imageUrls(part = this.mainPath): Promise<Map<string, string>> {
    const out = new Map<string, string>();
    for (const rel of this.rels(part)) {
      const ext = rel.target.split(".").pop()?.toLowerCase() ?? "";
      if (rel.type !== "image" || rel.external || !(IMAGE_MIME[ext] || ext === "emf") || !this.zip.file(rel.target)) continue;
      // EMF (Visio drawings, object previews) is drawn as SVG.
      const pic = displayPicture(await this.media(rel.target), rel.target);
      if (pic) out.set(rel.id, `data:${pic.mime};base64,${bytesToBase64(pic.bytes)}`);
    }
    return out;
  }

  /** The page count Word saved (docProps/app.xml), or null; it describes the file as Word last laid it out. */
  wordPages(): number | null {
    const app = this.relOfType("", "extended-properties");
    const text = (app && this.xml(app)?.getElementsByTagNameNS("*", "Pages")[0]?.textContent) ?? "";
    const pages = Number.parseInt(text, 10);
    return pages > 0 ? pages : null;
  }

  /** Fonts embedded in the document (word/fontTable.xml), as plain TrueType, by family and style. */
  async embeddedFonts(): Promise<{ family: string; bold: boolean; italic: boolean; data: Uint8Array }[]> {
    const out: { family: string; bold: boolean; italic: boolean; data: Uint8Array }[] = [];
    const table = this.relOfType(this.mainPath, "fontTable");
    const fonts = table ? this.xml(table)?.getElementsByTagNameNS(NS.w, "font") ?? [] : [];
    for (const font of Array.from(fonts)) {
      const family = font.getAttributeNS(NS.w, "name");
      if (!family) continue;
      for (const [tag, bold, italic] of [["embedRegular", false, false], ["embedBold", true, false], ["embedItalic", false, true], ["embedBoldItalic", true, true]] as const) {
        const embed = font.getElementsByTagNameNS(NS.w, tag)[0];
        const rId = embed?.getAttributeNS(NS.r, "id");
        const path = rId && this.relTarget(table!, rId);
        if (!path || !this.zip.file(path)) continue;
        const key = embed.getAttributeNS(NS.w, "fontKey");
        const data = await this.media(path);
        out.push({ family, bold, italic, data: key ? deobfuscateFont(data, key) : data });
      }
    }
    return out;
  }

  hyperlinkHref(rId: string, part = this.mainPath): string | null {
    const rel = this.rels(part).find((r) => r.id === rId && r.type === "hyperlink");
    return rel ? rel.target : null;
  }

  // --- Headers and footers ---------------------------------------------------

  /** The body's final w:sectPr (page setup), created if asked. */
  private finalSectPr(create: boolean): Element | null {
    const last = this.body.lastElementChild;
    if (last?.localName === "sectPr" && last.namespaceURI === NS.w) return last;
    if (!create) return null;
    return this.body.appendChild(this.document.createElementNS(NS.w, "w:sectPr"));
  }

  /**
   * The document's sections, as their w:sectPr in order: one in each paragraph that ends a section, then the
   * body's final one (created if asked).
   */
  sections(create = false): Element[] {
    const inParagraphs = Array.from(this.body.getElementsByTagNameNS(NS.w, "sectPr")).filter((e) => e.parentElement?.localName === "pPr" && e.parentElement.parentElement?.parentElement === this.body);
    const last = this.finalSectPr(create);
    return last ? [...inParagraphs, last] : inParagraphs;
  }

  /** Section `section` (default: the last). */
  private sectionAt(section: number | undefined, create = false): Element | null {
    const all = this.sections(create);
    return all[section ?? all.length - 1] ?? null;
  }

  private ownReference(sectPr: Element | null, kind: "header" | "footer", type: HFType): Element | null {
    return Array.from(sectPr?.children ?? []).find((c) => c.localName === `${kind}Reference` && (wVal(c, "type") ?? "default") === type) ?? null;
  }

  /** Part path of a header or footer of a section (default: the last); one without its own uses the previous section's, as in Word. */
  headerFooterPath(kind: "header" | "footer", type: HFType = "default", section?: number): string | null {
    const all = this.sections();
    for (let i = section ?? all.length - 1; i >= 0; i--) {
      const ref = this.ownReference(all[i], kind, type);
      if (ref) return this.relTarget(this.mainPath, ref.getAttributeNS(NS.r, "id") ?? "") || null;
    }
    return null;
  }

  /** Root (w:hdr / w:ftr) of a header or footer, if the document has one. */
  headerFooter(kind: "header" | "footer", type: HFType = "default", section?: number): Element | null {
    const path = this.headerFooterPath(kind, type, section);
    return (path && this.xml(path)?.documentElement) || null;
  }

  /**
   * The section's own header or footer of `type`, created and referenced if missing: a copy of the one it used
   * from a previous section, or empty.
   */
  ensureHeaderFooter(kind: "header" | "footer", type: HFType = "default", section?: number): Element {
    const sectPr = this.sectionAt(section, true)!;
    const own = this.ownReference(sectPr, kind, type);
    if (own) return this.headerFooter(kind, type, section)!;
    const inherited = this.headerFooter(kind, type, section);
    const path = this.nextPartPath(`word/${kind}`, ".xml");
    const tag = kind === "header" ? "hdr" : "ftr";
    this.parts.set(path, parseXml(inherited ? new XMLSerializer().serializeToString(inherited) : `<w:${tag} xmlns:w="${NS.w}" xmlns:r="${NS.r}"><w:p/></w:${tag}>`)!);
    this.addOverride(path, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`);
    // A copy keeps the pictures and links of the part it came from.
    const from = inherited && this.headerFooterPath(kind, type, section);
    const rels = from && this.xml(relsPathOf(from));
    if (rels) this.putXml(relsPathOf(path), parseXml(new XMLSerializer().serializeToString(rels))!);
    const rId = this.addRel(this.mainPath, kind, path);
    const ref = this.document.createElementNS(NS.w, `w:${kind}Reference`);
    ref.setAttributeNS(NS.w, "w:type", type);
    ref.setAttributeNS(NS.r, "r:id", rId);
    // Header / footer references come first in w:sectPr.
    const before = Array.from(sectPr.children).find((c) => !c.localName.endsWith("Reference")) ?? null;
    sectPr.insertBefore(ref, before);
    return this.headerFooter(kind, type, section)!;
  }

  /** Whether a section (not the first) shows the previous section's headers (or footers): it has none of its own. */
  linkedToPrevious(kind: "header" | "footer", section: number): boolean {
    return section > 0 && !Array.from(this.sectionAt(section)?.children ?? []).some((c) => c.localName === `${kind}Reference`);
  }

  /** Google Docs' / Word's "Link to previous": drop the section's own headers, or give it copies of the ones it showed. */
  setLinkedToPrevious(kind: "header" | "footer", section: number, linked: boolean): void {
    const sectPr = this.sectionAt(section);
    if (!sectPr || section === 0 || linked === this.linkedToPrevious(kind, section)) return;
    if (linked) {
      Array.from(sectPr.children).filter((c) => c.localName === `${kind}Reference`).forEach((c) => c.remove());
      return;
    }
    for (const type of ["default", "first", "even"] as const) if (this.headerFooter(kind, type, section)) this.ensureHeaderFooter(kind, type, section);
    if (!Array.from(sectPr.children).some((c) => c.localName === `${kind}Reference`)) this.ensureHeaderFooter(kind, "default", section);
  }

  /** "Different first page" (w:titlePg) of a section (default: the last). */
  differentFirstPage(section?: number): boolean {
    const el = Array.from(this.sectionAt(section)?.children ?? []).find((c) => c.localName === "titlePg");
    return !!el && !["0", "false", "off"].includes(wVal(el) ?? "");
  }

  setDifferentFirstPage(on: boolean, section?: number): void {
    const sectPr = this.sectionAt(section, true)!;
    Array.from(sectPr.children).filter((c) => c.localName === "titlePg").forEach((c) => c.remove());
    if (!on) return;
    insertInOrder(sectPr, this.document.createElementNS(NS.w, "w:titlePg"), SECT_ORDER);
  }

  /** "Different odd & even" pages (w:evenAndOddHeaders in settings.xml). */
  differentOddEven(): boolean {
    const el = this.partOf("settings")?.getElementsByTagNameNS(NS.w, "evenAndOddHeaders")[0];
    return !!el && !["0", "false", "off"].includes(wVal(el) ?? "");
  }

  setDifferentOddEven(on: boolean): void {
    const settings = on ? this.ensurePart("settings", "settings", `<w:settings xmlns:w="${NS.w}"/>`) : this.partOf("settings");
    Array.from(settings?.getElementsByTagNameNS(NS.w, "evenAndOddHeaders") ?? []).forEach((e) => e.remove());
    if (on) this.ensureSetting("evenAndOddHeaders", `<w:evenAndOddHeaders/>`);
  }

  private partOf(type: string): Document | null {
    const path = this.relOfType(this.mainPath, type);
    return path ? this.xml(path) : null;
  }

  /** Nonprinting document variables survive native Word edits and carry note properties back to Markdown. */
  documentVariable(name: string): string | null {
    const variable = Array.from(this.partOf("settings")?.getElementsByTagNameNS(NS.w, "docVar") ?? []).find(e => wVal(e, "name") === name);
    return wVal(variable);
  }

  setDocumentVariable(name: string, value: string): void {
    this.ensurePart("settings", "settings", `<w:settings xmlns:w="${NS.w}"/>`);
    this.ensureSetting("docVars", "<w:docVars/>");
    const vars = this.partOf("settings")!.getElementsByTagNameNS(NS.w, "docVars")[0];
    const variable = Array.from(vars.children).find(e => wVal(e, "name") === name) ?? vars.appendChild(vars.ownerDocument.createElementNS(NS.w, "w:docVar"));
    variable.setAttributeNS(NS.w, "w:name", name);
    variable.setAttributeNS(NS.w, "w:val", value);
  }

  /** Word's bibliography sources part: a customXml item of the main document whose root is b:Sources. */
  private sourcesPath(): string | null {
    return this.rels(this.mainPath).find((r) => r.type === "customXml" && this.xml(r.target)?.documentElement.namespaceURI === BIB_NS)?.target ?? null;
  }

  /** The citation style and sources Word's References tab shares. */
  sources(): { style: CitationStyle; sources: Source[] } {
    const path = this.sourcesPath();
    return readSources(path ? this.xml(path) : null);
  }

  /** Store the sources (and style), creating Word's customXml item with its properties part when missing. */
  setSources(style: CitationStyle, sources: Source[]): void {
    let path = this.sourcesPath();
    const xml = writeSources(path ? this.xml(path) : null, style, sources);
    if (path) {
      this.putXml(path, parseXml(xml)!);
      return;
    }
    path = this.nextPartPath("customXml/item", ".xml");
    const props = path.replace("item", "itemProps");
    const guid = `{${crypto.randomUUID().toUpperCase()}}`;
    this.putXml(path, parseXml(xml)!, "application/xml");
    this.putXml(props, parseXml(`<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="${guid}"><ds:schemaRefs><ds:schemaRef ds:uri="${BIB_NS}"/></ds:schemaRefs></ds:datastoreItem>`)!, "application/vnd.openxmlformats-officedocument.customXmlProperties+xml");
    this.addRel(path, "customXmlProps", props);
    this.addRel(this.mainPath, "customXml", path);
  }

  /** A part related from the main document, created from `rootXml` if missing. */
  private ensurePart(type: string, file: string, rootXml: string): Document {
    const existing = this.partOf(type);
    if (existing) return existing;
    const path = `word/${file}.xml`;
    this.parts.set(path, parseXml(rootXml)!);
    this.addOverride(path, `application/vnd.openxmlformats-officedocument.wordprocessingml.${file}+xml`);
    this.addRel(this.mainPath, type, path);
    return this.parts.get(path)!;
  }

  private notes(part: Document | null, tag: string): Element[] {
    return Array.from(part?.getElementsByTagNameNS(NS.w, tag) ?? []).filter((n) => !["separator", "continuationSeparator", "continuationNotice"].includes(wVal(n, "type") ?? ""));
  }

  comments(): DocxComment[] {
    const comments = this.notes(this.partOf("comments"), "comment");
    const ids = new Map(comments.map(c => [this.commentParaId(c), wVal(c, "id")!]));
    const extensions = new Map(Array.from(this.partOf("commentsExtended")?.getElementsByTagNameNS(W15, "commentEx") ?? []).map(e => [e.getAttributeNS(W15, "paraId"), e]));
    return comments.map((c) => {
      // Comments without a paragraph id (Google Docs, LibreOffice, older Word) have no extension and no parent.
      const paraId = this.commentParaId(c);
      const ex = paraId ? extensions.get(paraId) : undefined;
      const parentRef = ex?.getAttributeNS(W15, "paraIdParent");
      const parentId = parentRef ? ids.get(parentRef) : undefined;
      return ({
      id: wVal(c, "id") ?? "",
      author: wVal(c, "author") ?? "",
      initials: wVal(c, "initials") ?? "",
      date: wVal(c, "date") ?? "",
      text: noteText(c),
      ...(parentId ? { parentId } : {}),
      ...(ex ? { resolved: ["1", "true", "on"].includes(ex.getAttributeNS(W15, "done") ?? "") } : {}),
    }); });
  }

  private commentParaId(comment: Element): string | null {
    const paragraphs = comment.getElementsByTagNameNS(NS.w, "p");
    return paragraphs[paragraphs.length - 1]?.getAttributeNS(W14, "paraId") ?? null;
  }

  private commentExtension(id: string): Element {
    const comment = this.notes(this.partOf("comments"), "comment").find(c => wVal(c, "id") === id);
    if (!comment) throw new Error("Comment no longer exists");
    let paraId = this.commentParaId(comment);
    if (!paraId) {
      const used = new Set(this.notes(this.partOf("comments"), "comment").map(c => this.commentParaId(c)));
      let n = 1;
      while (used.has(n.toString(16).toUpperCase().padStart(8, "0"))) n++;
      paraId = n.toString(16).toUpperCase().padStart(8, "0");
      const paragraphs = comment.getElementsByTagNameNS(NS.w, "p");
      paragraphs[paragraphs.length - 1].setAttributeNS(W14, "w14:paraId", paraId);
    }
    let part = this.partOf("commentsExtended");
    if (!part) {
      const path = "word/commentsExtended.xml";
      this.putXml(path, parseXml(`<w15:commentsEx xmlns:w15="${W15}"/>`)!, "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml");
      this.addRel(this.mainPath, "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", path);
      part = this.xml(path)!;
    }
    const existing = Array.from(part.documentElement.children).find(e => e.getAttributeNS(W15, "paraId") === paraId);
    if (existing) return existing;
    const ex = part.documentElement.appendChild(part.createElementNS(W15, "w15:commentEx"));
    ex.setAttributeNS(W15, "w15:paraId", paraId);
    return ex;
  }

  replyToComment(parentId: string, text: string, author: string): string {
    // Replies to replies belong to the same top-level thread.
    const seen = new Set<string>();
    let parent = this.comments().find(c => c.id === parentId);
    if (!parent) throw new Error("Comment no longer exists");
    while (parent.parentId && !seen.has(parent.id)) {
      seen.add(parent.id);
      parent = this.comments().find(c => c.id === parent!.parentId) ?? parent;
    }
    const parentEx = this.commentExtension(parent.id);
    const id = this.addComment(text, author);
    this.commentExtension(id).setAttributeNS(W15, "w15:paraIdParent", parentEx.getAttributeNS(W15, "paraId")!);
    return id;
  }

  setCommentResolved(id: string, resolved: boolean): void {
    this.commentExtension(id).setAttributeNS(W15, "w15:done", resolved ? "1" : "0");
  }

  /** New comment; returns its id (anchor it in the text with the editor's addCommentAnchors). */
  addComment(text: string, author: string): string {
    const part = this.ensurePart("comments", "comments", `<w:comments xmlns:w="${NS.w}"/>`);
    const id = String(nextId(part, "comment"));
    const initials = author.split(/\s+/).filter(Boolean).map((w) => w[0].toUpperCase()).join("").slice(0, 3);
    const date = new Date().toISOString().replace(/\.\d+Z$/, "Z");
    const el = part.createElementNS(NS.w, "w:comment");
    for (const [k, v] of [["id", id], ["author", author], ["date", date], ["initials", initials]]) el.setAttributeNS(NS.w, `w:${k}`, v);
    part.documentElement.appendChild(el);
    setNoteText(el, text);
    return id;
  }

  setCommentText(id: string, text: string): void {
    const el = this.notes(this.partOf("comments"), "comment").find((c) => wVal(c, "id") === id);
    if (el) {
      const paraId = this.commentParaId(el);
      setNoteText(el, text);
      if (paraId) {
        const paragraphs = el.getElementsByTagNameNS(NS.w, "p");
        paragraphs[paragraphs.length - 1].setAttributeNS(W14, "w14:paraId", paraId);
      }
    }
  }

  deleteComment(id: string): void {
    for (const reply of this.comments().filter(c => c.parentId === id)) this.deleteComment(reply.id);
    const comment = this.notes(this.partOf("comments"), "comment").find((c) => wVal(c, "id") === id);
    if (!comment) return;
    const paraId = this.commentParaId(comment);
    for (const ex of Array.from(this.partOf("commentsExtended")?.documentElement.children ?? [])) {
      if (ex.getAttributeNS(W15, "paraId") === paraId) ex.remove();
    }
    comment.remove();
  }

  // --- Footnotes -------------------------------------------------------------------

  footnotes(): { id: string; text: string }[] {
    return this.notes(this.partOf("footnotes"), "footnote").map((f) => ({ id: wVal(f, "id") ?? "", text: noteText(f) }));
  }

  /** New footnote; returns its id (place the reference with the editor's insertFootnote). */
  addFootnote(text: string): string {
    const fresh = !this.partOf("footnotes");
    const sep = (type: string, id: number, mark: string) =>
      `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${mark}/></w:r></w:p></w:footnote>`;
    const part = this.ensurePart(
      "footnotes",
      "footnotes",
      `<w:footnotes xmlns:w="${NS.w}">${sep("separator", -1, "separator")}${sep("continuationSeparator", 0, "continuationSeparator")}</w:footnotes>`
    );
    if (fresh) this.ensureSetting("footnotePr", `<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>`);
    const id = String(Math.max(1, nextId(part, "footnote")));
    const el = parseXml(`<w:footnote xmlns:w="${NS.w}" w:id="${id}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r></w:p></w:footnote>`)!.documentElement;
    const node = part.documentElement.appendChild(part.importNode(el, true));
    setNoteText(node, text);
    return id;
  }

  setFootnoteText(id: string, text: string): void {
    const el = this.notes(this.partOf("footnotes"), "footnote").find((f) => wVal(f, "id") === id);
    if (el) setNoteText(el, text);
  }

  deleteFootnote(id: string): void {
    this.notes(this.partOf("footnotes"), "footnote").find((f) => wVal(f, "id") === id)?.remove();
  }

  /** Styles a table of contents uses, and a request for Word to refresh fields (page numbers) on open. */
  prepareToc(): void {
    this.ensureParagraphStyles(["TOCHeading", "TOC1", "TOC2", "TOC3"]);
    this.ensureSetting("updateFields", `<w:updateFields w:val="true"/>`);
  }

  /** Add a document setting (settings.xml) at its schema position, if the document has settings and lacks it. */
  ensureSetting(local: string, xml: string): void {
    const settings = this.partOf("settings");
    if (!settings || settings.getElementsByTagNameNS(NS.w, local).length) return;
    insertInOrder(settings.documentElement, settings.importNode(parseXml(`<r xmlns:w="${NS.w}">${xml}</r>`)!.documentElement.firstElementChild!, true), SETTINGS_ORDER);
  }

  hyperlinkRel(href: string): string {
    return this.rels(this.mainPath).find((r) => r.type === "hyperlink" && r.external && r.target === href)?.id ?? this.addRel(this.mainPath, "hyperlink", href, true);
  }

  /** Store image bytes in word/media; returns the media path. */
  storeMedia(bytes: Uint8Array, ext: string): string {
    return this.storeImage("word", bytes, ext);
  }

  /** A picture relationship from `part` to media `path`, reusing one that exists. */
  imageRel(part: string, path: string): string {
    return this.rels(part).find((r) => r.type === "image" && !r.external && r.target === path)?.id ?? this.addRel(part, "image", path);
  }

  /** Every header (or footer) part the sections use, each once. */
  headerFooterPaths(kind: "header" | "footer"): string[] {
    const out = new Set<string>();
    this.sections().forEach((_, i) => {
      for (const type of ["default", "first", "even"] as const) {
        const path = this.headerFooterPath(kind, type, i);
        if (path) out.add(path);
      }
    });
    return [...out];
  }

  /** Store an image and relate it to the document. Returns the rId. */
  addImage(bytes: Uint8Array, ext: string, part = this.mainPath): string {
    return this.addRel(part, "image", this.storeImage("word", bytes, ext));
  }

  /** Width of the last section's text area (page width less the side margins), in twips. */
  textWidth(): number {
    const sectPr = this.finalSectPr(false);
    const get = (local: string, attr: string, fallback: number) => {
      const el = Array.from(sectPr?.children ?? []).find((c) => c.localName === local);
      return Number(el ? wVal(el, attr) : null) || fallback;
    };
    return get("pgSz", "w", 12240) - get("pgMar", "left", 1440) - get("pgMar", "right", 1440);
  }

  /** wp:docPr ids must be unique across the document. */
  nextDocPrId(): number {
    const ids = Array.from(this.document.getElementsByTagNameNS(NS.wp, "docPr")).map((e) => Number(e.getAttribute("id")) || 0);
    const next = Math.max(0, this.lastDocPrId, ...ids) + 1;
    this.lastDocPrId = next;
    return next;
  }
  private lastDocPrId = 0;

  /** numFmt of a list level ("bullet", "decimal", ...), or null if undefined. */
  listFormat(numId: string, ilvl: number): string | null {
    const lvl = this.listLevel(numId, ilvl);
    return lvl ? wVal(kid(lvl, "numFmt", NS.w)) : null;
  }

  listLevel(numId: string, ilvl: number): Element | null {
    return numberingLevel(this.numberingXml(), numId, ilvl);
  }

  /** A numId for a multi-level bullet/ordered list, reusing one we created before or creating it. */
  /** A new numbering instance of list `numId`'s definition that counts from 1 again (another list in the text). */
  restartList(numId: string): string {
    const numbering = this.numberingXml();
    const src = numbering && Array.from(numbering.getElementsByTagNameNS(NS.w, "num")).find((n) => wVal(n, "numId") === numId);
    if (!numbering || !src) return numId;
    const next = String(Array.from(numbering.getElementsByTagNameNS(NS.w, "num")).reduce((m, e) => Math.max(m, Number(wVal(e, "numId")) || 0), 0) + 1);
    const abs = wVal(kid(src, "abstractNumId", NS.w), "val") ?? "0";
    const num = parseXml(`<w:num xmlns:w="${NS.w}" w:numId="${next}"><w:abstractNumId w:val="${abs}"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>`)!.documentElement;
    const root = numbering.documentElement;
    root.insertBefore(numbering.importNode(num, true), kid(root, "numIdMacAtCleanup", NS.w));
    return next;
  }

  ensureList(kind: ListKind): string {
    let numbering = this.numberingXml();
    if (!numbering) {
      const path = "word/numbering.xml";
      numbering = parseXml(`<w:numbering xmlns:w="${NS.w}"/>`)!;
      this.parts.set(path, numbering);
      this.addOverride(path, NUMBERING_CT);
      this.addRel(this.mainPath, "numbering", path);
    }
    const wanted = kind === "bullet" ? "bullet" : kind === "task" ? "none" : "decimal";
    const nums = Array.from(numbering.getElementsByTagNameNS(NS.w, "num"));
    // Only reuse multi-level definitions: single-level template lists can't be nested.
    const reuse = nums.find((n) => {
      const id = wVal(n, "numId")!;
      return this.listFormat(id, 0) === wanted && this.listLevel(id, 8) !== null;
    });
    if (reuse) return wVal(reuse, "numId")!;

    const root = numbering.documentElement;
    const maxOf = (tag: string, attr: string) =>
      Array.from(numbering.getElementsByTagNameNS(NS.w, tag)).reduce((m, e) => Math.max(m, Number(wVal(e, attr)) || 0), 0);
    const absId = maxOf("abstractNum", "abstractNumId") + 1;
    const numId = String(maxOf("num", "numId") + 1);

    // Schema order: all abstractNum elements precede all num elements.
    const abs = numbering.importNode(parseXml(abstractNumXml(absId, kind))!.documentElement, true);
    root.insertBefore(abs, nums[0] ?? kid(root, "numIdMacAtCleanup", NS.w));
    const num = numbering.createElementNS(NS.w, "w:num");
    num.setAttributeNS(NS.w, "w:numId", numId);
    const ref = numbering.createElementNS(NS.w, "w:abstractNumId");
    ref.setAttributeNS(NS.w, "w:val", String(absId));
    num.appendChild(ref);
    root.insertBefore(num, kid(root, "numIdMacAtCleanup", NS.w));
    return numId;
  }
}
