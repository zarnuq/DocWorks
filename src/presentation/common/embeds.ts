/*
 * Embeds in notes: ![[report.docx]], ![[deck.pptx#3]] (slide 3), ![[budget.xlsx#Sheet2]] (that sheet) and
 * ![[budget.xlsx#Sheet2!A1:D10]] or ![[budget.xlsx#A1:D10]] (just that range) show a
 * read-only preview inside the note, through Obsidian's embed registry (as its own PDF and canvas embeds do).
 * Clicking the preview's title opens the file in its editor.
 */
import { App, Component, Plugin, TFile } from "obsidian";
import { EditorState } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import { IMAGE_MIME } from "../../core/utils/images";
import { displayPicture } from "../../infrastructure/images/emf";
import { readDocx } from "../../domain/docx/docx-reader";
import { headingSection } from "../../domain/docx/headings";
import type { Node as PMNode } from "prosemirror-model";
import { DocxStyles } from "../../domain/docx/docx-styles";
import { parseSlide } from "../../domain/pptx/slide-model";
import { Edits } from "../../domain/xlsx/commands";
import { chartModel, sheetCharts } from "../../domain/xlsx/charts";
import { ConditionalFormats } from "../../domain/xlsx/conditional";
import { sheetPictures } from "../../domain/xlsx/drawing";
import { tableReference } from "../../domain/xlsx/tables";
import { formulaSparklines, readSparklines } from "../../domain/xlsx/sparklines";
import { Sheet, Workbook } from "../../domain/xlsx/workbook-model";
import { parseRange, rangeName, Rect } from "../../domain/xlsx/references";
import { eotToTtf } from "../../infrastructure/fonts/eot";
import { DocxDocument } from "../../infrastructure/docx/docx-document";
import { PptxDocument } from "../../infrastructure/pptx/pptx-document";
import { XlsxWorkbook } from "../../infrastructure/xlsx/xlsx-workbook";
import { docxPlugins } from "../docx/docx-editor";
import { renderChart } from "../pptx/chart-renderer";
import { loadEmbeddedFonts } from "../pptx/embedded-fonts";
import { renderSlide } from "../pptx/slide-renderer";
import { textWidthEm } from "../pptx/text-fit";
import { Grid } from "../xlsx/grid";
import { KIND_EXTENSIONS } from "./settings";

/** Rows and columns an embedded sheet shows at most (the file opens for the rest). */
const MAX_ROWS = 60, MAX_COLS = 20;
/** An explicit range is drawn as asked, up to this size. */
const MAX_RANGE_ROWS = 500, MAX_RANGE_COLS = 50;

/** The cells an embed shows: the range asked for (up to MAX_RANGE_*), or the sheet's used area (up to MAX_*). */
export function embedRange(sheet: Sheet, range: Rect | null, floating: { x: number; y: number; w: number; h: number }[] = []): Rect | null {
  const used = range ?? sheet.used() ?? (floating.length ? { r1: 0, c1: 0, r2: 0, c2: 0 } : null);
  if (!used) return null;
  if (range) return { ...used, r2: Math.min(used.r2, used.r1 + MAX_RANGE_ROWS - 1), c2: Math.min(used.c2, used.c1 + MAX_RANGE_COLS - 1) };
  const r: Rect = { r1: 0, c1: 0, r2: Math.min(used.r2, MAX_ROWS - 1), c2: Math.min(used.c2, MAX_COLS - 1) };
  // Left-aligned text in a row's last cell runs on over the empty columns after it, as the grid draws it.
  let end = sheet.colX(r.c2 + 1);
  for (let row = r.r1; row <= r.r2; row++)
    for (let col = r.c2; col >= r.c1; col--) {
      const cell = sheet.at(row, col);
      if (!cell || cell.value === null || cell.value === "") continue;
      const fmt = sheet.wb.styles.format(cell.style);
      const text = sheet.display(row, col).text;
      if (typeof cell.value === "string" && !fmt.wrap && (fmt.hAlign === "general" || fmt.hAlign === "left") && text) {
        const px = (fmt.fontSize * 4) / 3;
        end = Math.max(end, sheet.colX(col) + 6 + px * (textWidthEm(text, fmt.fontName, fmt.bold, fmt.italic) ?? text.length * 0.55));
      }
      break;
    }
  // Charts and pictures float over the cells: the embed reaches as far as they do.
  let bottom = 0;
  for (const f of floating) {
    end = Math.max(end, f.x + f.w);
    bottom = Math.max(bottom, f.y + f.h);
  }
  while (r.c2 < MAX_COLS - 1 && sheet.colX(r.c2 + 1) < end) r.c2++;
  while (r.r2 < MAX_ROWS - 1 && sheet.rowY(r.r2 + 1) < bottom) r.r2++;
  return r;
}

/** "#Sheet!A1:D10", "#'My sheet'!B2", "#A1:D10" (first sheet), "#Sheet" or, given the workbook, "#Table" (its current extent): the sheet and range to show. */
export function sheetTarget(subpath: string, names: string[], wb?: Workbook): { sheet: string | null; range: Rect | null } {
  const text = decodeURIComponent(subpath.replace(/^#/, "")).trim();
  if (!text || names.includes(text)) return { sheet: text || null, range: null };
  const bang = text.lastIndexOf("!");
  const name = bang < 0 ? null : text.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
  const range = parseRange(text.slice(bang + 1));
  if (range) return { sheet: name, range };
  const table = wb?.sheets.length && !/[[\]]/.test(text) ? tableReference(wb, wb.sheets[0], 0, 0, `${text}[#All]`) : null;
  return table?.type === "ref" ? { sheet: table.sheet ?? null, range: table.range } : { sheet: null, range: null };
}

/** "#3" as slide index 2; anything else (or nothing) is the first slide. */
export function slideIndex(subpath: string, count: number): number {
  const n = Number(subpath.replace(/^#/, ""));
  return Number.isInteger(n) && n >= 1 && n <= count ? n - 1 : 0;
}

const blobUrl = (bytes: Uint8Array, path: string) => {
  const ext = path.slice(path.lastIndexOf(".") + 1).toLowerCase();
  const pic = displayPicture(bytes, path);
  return URL.createObjectURL(new Blob([(pic?.bytes ?? bytes) as BlobPart], { type: pic?.mime ?? `image/${ext}` }));
};

/** Told the link subpath of what the embed now shows ("#3", "#Sheet"), so opening the file goes there. */
type OnPlace = (subpath: string) => void;

/** A deck's slide, with previous / next buttons. Returns what to undo when the embed goes. */
export async function renderPptxEmbed(el: HTMLElement, bytes: ArrayBuffer | Uint8Array, subpath: string, onPlace?: OnPlace): Promise<() => void> {
  const doc = await PptxDocument.load(bytes);
  const urls = new Map<string, string>();
  for (const path of doc.mediaPaths()) if (/\.emf$/i.test(path) || IMAGE_MIME[path.slice(path.lastIndexOf(".") + 1).toLowerCase()]) urls.set(path, blobUrl(await doc.media(path), path));
  const fonts = await loadEmbeddedFonts(await doc.embeddedFonts(), eotToTtf).catch(() => ({ unload: () => undefined }));
  const count = doc.slides().length;
  let index = slideIndex(subpath, count);
  const stage = el.createDiv({ cls: "dw-embed-slide" });
  const nav = el.createDiv({ cls: "dw-embed-nav" });
  const prev = nav.createEl("button", { text: "‹", attr: { "aria-label": "Previous slide" } });
  const label = nav.createSpan();
  const next = nav.createEl("button", { text: "›", attr: { "aria-label": "Next slide" } });
  const draw = () => {
    stage.empty();
    const width = el.clientWidth || 640;
    renderSlide(stage, parseSlide(doc, doc.slides()[index].path), doc.slideSize, { width, editable: false, imageUrl: (p) => urls.get(p) ?? null, slideNumber: index + 1 });
    label.setText(`${index + 1} / ${count}`);
  };
  const go = (i: number) => {
    index = i;
    draw();
    onPlace?.(`#${index + 1}`);
  };
  prev.addEventListener("click", () => go(Math.max(0, index - 1)));
  next.addEventListener("click", () => go(Math.min(count - 1, index + 1)));
  draw();
  // Redrawn at the note's width (the slide is laid out in pixels).
  let last = el.clientWidth;
  const resize = new ResizeObserver(() => {
    if (el.clientWidth && el.clientWidth !== last) {
      last = el.clientWidth;
      draw();
    }
  });
  resize.observe(el);
  return () => {
    resize.disconnect();
    fonts.unload();
    for (const url of urls.values()) URL.revokeObjectURL(url);
  };
}

/** A sheet's used area (up to MAX_ROWS × MAX_COLS) as the grid draws it, with sheet tabs when there are several. */
export async function renderXlsxEmbed(el: HTMLElement, bytes: ArrayBuffer | Uint8Array, subpath: string, onPlace?: OnPlace): Promise<() => void> {
  const edits = new Edits(Workbook.open(await XlsxWorkbook.load(bytes)));
  const wb = edits.wb;
  const visible = wb.sheets.filter((s) => s.ref.state === "visible");
  const target = sheetTarget(subpath, wb.sheets.map((s) => s.name), wb);
  let sheet = wb.sheets.find((s) => s.name === target.sheet) ?? visible[0] ?? wb.sheets[0];
  const urls = new Map<string, string>();
  // A range shows just those cells, named above them; a sheet gets tabs for the others.
  const caption = target.range ? el.createDiv({ cls: "dw-embed-range" }) : null;
  // Follows Obsidian's theme, like the editor's dark paper (white fills and black text turn dark / light).
  const dark = document.body.hasClass("theme-dark");
  const area = el.createDiv({ cls: ["dw-embed-sheet", ...(dark ? ["xlsx-theme-dark"] : [])] });
  const tabs = !target.range && visible.length > 1 ? el.createDiv({ cls: "dw-embed-tabs" }) : null;
  const draw = async () => {
    area.empty();
    const pictures = sheetPictures(wb, sheet);
    const charts = sheetCharts(wb, sheet).map((chart) => ({
      key: chart.path,
      ...chart.box,
      // Points, as on slides: the chart's pixel size at 96 dpi.
      draw: (host: HTMLElement) => renderChart(host, chartModel(wb, chart.path), { w: chart.box.w * 0.75, h: chart.box.h * 0.75 }),
    }));
    const r = embedRange(sheet, target.range, [...pictures, ...charts]);
    if (!r) return void area.createDiv({ cls: "dw-muted", text: "This sheet is empty." });
    for (const p of pictures) if (!urls.has(p.image)) urls.set(p.image, blobUrl(await wb.pkg.media(p.image).catch(() => new Uint8Array()), p.image));
    const cf = new ConditionalFormats(sheet, (r, c, f) => edits.calc.evaluate(sheet, r, c, f));
    const sparks = [...readSparklines(sheet), ...formulaSparklines(sheet, (s, r, c, f) => edits.calc.evaluateArray(s, r, c, f))];
    const painter = new Grid(createDiv(), {
      sheet: () => sheet,
      pictures: () => pictures,
      imageUrl: (path) => urls.get(path) ?? null,
      charts: () => charts,
      conditional: (row, col) => (cf.empty ? null : cf.at(row, col)),
      sparklines: () => sparks,
      isStale: () => false,
      isCircular: () => false,
      commit: () => false,
      selectionChanged: () => undefined,
      editing: () => undefined,
      clear: () => undefined,
      fill: () => undefined,
      resize: () => undefined,
      autofit: () => undefined,
      contextMenu: () => undefined,
      filterMenu: () => undefined,
    });
    painter.dark = dark;
    caption?.setText(`${sheet.name}!${rangeName(r)}`);
    // The painted cells are positioned absolutely; the box takes their size so the frame scrolls over them.
    const grid = area.createDiv({ cls: "dw-embed-grid" });
    grid.setCssProps({ "--dw-grid-w": `${sheet.colX(r.c2 + 1) - sheet.colX(r.c1)}px`, "--dw-grid-h": `${sheet.rowY(r.r2 + 1) - sheet.rowY(r.r1)}px` });
    painter.drawRange(grid, r);
    tabs?.querySelectorAll("button").forEach((b) => b.toggleClass("is-active", b.textContent === sheet.name));
  };
  for (const s of visible) tabs?.createEl("button", { text: s.name }).addEventListener("click", () => {
    sheet = s;
    void draw();
    onPlace?.(`#${encodeURIComponent(s.name)}`);
  });
  await draw();
  return () => {
    for (const url of urls.values()) URL.revokeObjectURL(url);
  };
}

/** Just the "#Heading" section of a document (the whole document when there's no such heading). */
export function sectionOf(doc: PMNode, subpath: string): PMNode {
  const r = subpath ? headingSection(doc, subpath) : null;
  return r ? doc.copy(doc.content.cut(r.from, r.to)) : doc;
}

/** The document's text flow, read-only (no page view: the note is the page). */
export async function renderDocxEmbed(el: HTMLElement, bytes: ArrayBuffer | Uint8Array, subpath = ""): Promise<() => void> {
  const docx = await DocxDocument.load(bytes);
  const urls = await docx.imageUrls();
  const doc = sectionOf(readDocx(docx.body, { imageSrc: (id) => urls.get(id) ?? null, hyperlinkHref: (id) => docx.hyperlinkHref(id) }).doc, subpath);
  const styles = new DocxStyles(docx.stylesXml(), docx.numberingXml(), docx.themeXml());
  const host = el.createDiv({ cls: "docx-editor-host dw-embed-doc" });
  const view = new EditorView(host, {
    state: EditorState.create({ doc, plugins: docxPlugins({ styles, ensureList: () => "", listKind: () => null }) }),
    editable: () => false,
  });
  return () => {
    view.destroy();
    for (const url of urls.values()) URL.revokeObjectURL(url);
  };
}

const RENDER = { docx: renderDocxEmbed, pptx: renderPptxEmbed, xlsx: renderXlsxEmbed } as const;
type Kind = keyof typeof RENDER;

class OfficeEmbed extends Component {
  private cleanup: (() => void) | null = null;
  /** What the embed shows (a tab or slide the reader moved to), where the title opens the file. */
  private place: string;

  constructor(private app: App, private containerEl: HTMLElement, private file: TFile, private subpath: string, private kind: Kind) {
    super();
    this.place = subpath;
  }

  /** Called by Obsidian once the embed is attached. */
  async loadFile(): Promise<void> {
    const el = this.containerEl;
    el.empty();
    el.addClass("dw-embed", `dw-embed-file-${this.kind}`);
    const title = el.createDiv({ cls: "dw-embed-title", text: this.file.basename });
    title.addEventListener("click", () => void this.app.workspace.getLeaf("tab").openFile(this.file, this.place ? { eState: { subpath: this.place } } : undefined));
    const body = el.createDiv({ cls: `dw-embed-body dw-embed-${this.kind}` });
    try {
      this.cleanup = await RENDER[this.kind](body, await this.app.vault.readBinary(this.file), this.subpath, (p) => (this.place = p));
    } catch (err) {
      body.setText(`Couldn't show this file: ${(err as Error).message}`);
    }
  }

  onunload(): void {
    this.cleanup?.();
    this.cleanup = null;
  }
}

interface EmbedRegistry {
  isExtensionRegistered(ext: string): boolean;
  registerExtension(ext: string, create: (ctx: { containerEl: HTMLElement }, file: TFile, subpath: string) => Component): void;
  unregisterExtension(ext: string): void;
}

/** Every extension of the kinds of file, with its kind (templates and macro-enabled files embed like documents). */
export const embedExtensions = (kinds: Kind[]): [ext: string, kind: Kind][] => kinds.flatMap((kind) => KIND_EXTENSIONS[kind].map((ext): [string, Kind] => [ext, kind]));

/** Register embeds for the file types Doc Works opens (the registry isn't in Obsidian's typings; skipped if absent). */
export function registerEmbeds(plugin: Plugin, kinds: Kind[]): void {
  const registry = (plugin.app as unknown as { embedRegistry?: EmbedRegistry }).embedRegistry;
  if (!registry) return;
  for (const [ext, kind] of embedExtensions(kinds)) {
    if (registry.isExtensionRegistered(ext)) continue;
    registry.registerExtension(ext, (ctx, file, subpath) => new OfficeEmbed(plugin.app, ctx.containerEl, file, subpath, kind));
    plugin.register(() => registry.unregisterExtension(ext));
  }
}
