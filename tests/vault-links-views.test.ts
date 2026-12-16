/* eslint-disable @typescript-eslint/no-explicit-any */
import { afterEach, describe, expect, it, vi } from "vitest";
import type { TFile as RealTFile, WorkspaceLeaf as RealLeaf } from "obsidian";
import { App, TFile, WorkspaceLeaf } from "./obsidian-stub";
import { TextSelection } from "prosemirror-state";
import { XlsxView } from "../src/presentation/xlsx/xlsx-view";
import { DocxView } from "../src/presentation/docx/docx-view";
import { PptxView } from "../src/presentation/pptx/pptx-view";
import { docxSchema as schema } from "../src/domain/docx/schema";
import { fixture } from "./helpers";
import { DEFAULT_SETTINGS } from "../src/presentation/common/settings";
import { linksOf } from "../src/domain/xlsx/links";
import { sheetXml, xlsx } from "./xlsx-fixtures";

afterEach(() => {
  document.body.empty();
  vi.restoreAllMocks();
});

const PLAN = new TFile("Projects/Plan.md");
const ROADMAP = new TFile("Roadmap.md");
const PLAN_HREF = "obsidian://open?vault=notes&file=Projects%2FPlan.md";

/** A vault "notes" with Projects/Plan.md (headings Goals, Risks) and Roadmap.md (alias "Big plan"). */
function vaultApp(): { app: App; opened: string[] } {
  const app = new App();
  const opened: string[] = [];
  (app.vault as any).getName = () => "notes";
  (app.vault as any).getMarkdownFiles = () => [PLAN, ROADMAP];
  app.vault.getFiles = () => [PLAN, ROADMAP] as never;
  app.metadataCache.getFirstLinkpathDest = (link: string) => ([PLAN, ROADMAP].find((f) => f.path === link || f.basename === link) ?? null) as never;
  app.metadataCache.getFileCache = (f: TFile) =>
    f === PLAN ? { headings: [{ heading: "Goals", level: 2 }, { heading: "Risks", level: 2 }] } : f === ROADMAP ? { frontmatter: { aliases: ["Big plan"] } } : null;
  (app.workspace as any).openLinkText = async (link: string) => void opened.push(link);
  return { app, opened };
}

async function openXl() {
  const bytes = await xlsx({ sheets: [sheetXml(`<row r="1"><c r="A1"><v>2</v></c></row>`)] });
  const { app, opened } = vaultApp();
  app.vault.readBinary = async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  const view = new XlsxView(new WorkspaceLeaf(app) as unknown as RealLeaf, { ...DEFAULT_SETTINGS });
  document.body.appendChild(view.containerEl);
  const file = new TFile("Books/a.xlsx") as unknown as RealTFile;
  view.file = file;
  await view.onLoadFile(file);
  const v = view as any;
  const links = () => linksOf(v.edits.wb.pkg, v.sheet.ref.path);
  return { view, v, opened, links };
}

const key = (el: HTMLElement, k: string) => el.dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, cancelable: true }));
const suggestions = () => Array.from(document.querySelectorAll(".dw-note-suggest .suggestion-title")).map((e) => e.textContent);

describe("note links in sheets", () => {
  it("a typed [[Note]] becomes the note's name linked to it, in one undo step", async () => {
    const { v, links } = await openXl();
    const wb = v.edits.wb;
    expect(v.commit(1, 0, "[[Plan]]")).toBe(true);
    expect(v.sheet.at(1, 0).value).toBe("Plan");
    expect(links().get("A2")).toBe(PLAN_HREF);
    // Not a structural edit: the workbook model wasn't rebuilt.
    expect(v.edits.wb).toBe(wb);
    v.undo();
    expect(v.sheet.at(1, 0)?.value ?? null).toBeNull();
    expect(links().size).toBe(0);
  });

  it("takes a label, a heading and an alias", async () => {
    const { v, links } = await openXl();
    v.commit(1, 0, "[[Plan#Goals|Our goals]]");
    expect(v.sheet.at(1, 0).value).toBe("Our goals");
    expect(links().get("A2")).toBe("obsidian://open?vault=notes&file=Projects%2FPlan.md%23Goals");
    v.commit(2, 0, "[[Plan#Risks]]");
    expect(v.sheet.at(2, 0).value).toBe("Plan > Risks");
    v.commit(3, 0, "[[big plan]]");
    expect(v.sheet.at(3, 0).value).toBe("Big plan");
    expect(links().get("A4")).toBe("obsidian://open?vault=notes&file=Roadmap.md");
  });

  it("editing a linked cell's text keeps its link, as Google Sheets does; clearing it removes the link", async () => {
    const { v, links } = await openXl();
    v.commit(1, 0, "[[Plan]]");
    v.commit(1, 0, "The plan");
    expect(v.sheet.at(1, 0).value).toBe("The plan");
    expect(links().get("A2")).toBe(PLAN_HREF);
    v.grid.select({ row: 1, col: 0 });
    v.edits.clear(v.sheet, { r1: 1, c1: 0, r2: 1, c2: 0 });
    v.linksCache = null;
    expect(links().size).toBe(0);
  });

  it("Ctrl+click on a note link opens the note in Obsidian", async () => {
    const { v, opened } = await openXl();
    v.commit(1, 0, "[[Plan#Goals]]");
    const open = vi.spyOn(window, "open").mockImplementation(() => null);
    expect(v.openLink(1, 0)).toBe(true);
    expect(opened).toEqual(["Projects/Plan.md#Goals"]);
    expect(open).not.toHaveBeenCalled();
  });

  it("double-clicking a note-linked cell opens the note; other cells (and Alt+double-click) edit", async () => {
    const { v, opened } = await openXl();
    v.commit(1, 0, "[[Plan]]");
    v.commit(2, 0, "plain");
    const dbl = (row: number, alt = false) => {
      const x = v.sheet.colX(0) + 5, y = v.sheet.rowY(row) + 5;
      v.grid.hit = () => ({ area: "cell", row, col: 0 });
      v.grid.canvas.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, clientX: x, clientY: y, altKey: alt }));
    };
    dbl(1);
    expect(opened).toEqual(["Projects/Plan.md"]);
    expect(v.grid.edit).toBeNull();
    dbl(2);
    expect(opened).toHaveLength(1);
    expect(v.grid.edit).not.toBeNull();
    v.grid.cancelEdit();
    dbl(1, true);
    expect(opened).toHaveLength(1);
    expect(v.grid.edit).not.toBeNull();
  });

  it("typing [[ in the cell editor lists notes; Enter writes the link", async () => {
    const { v, links } = await openXl();
    v.grid.select({ row: 4, col: 1 });
    v.grid.beginEdit("[[pla", true);
    const input: HTMLTextAreaElement = v.grid.input;
    input.setSelectionRange(5, 5);
    input.dispatchEvent(new Event("input", { bubbles: true }));
    expect(suggestions()).toEqual(["Plan", "Big plan"]);
    key(input, "Enter");
    expect(document.querySelector(".dw-note-suggest")).toBeNull();
    expect(v.sheet.at(4, 1).value).toBe("Plan");
    expect(links().get("B5")).toBe(PLAN_HREF);
    expect(v.grid.edit).toBeNull();
  });

  it("does nothing special for text that only starts like a link, or for formulas", async () => {
    const { v, links } = await openXl();
    v.commit(1, 0, "[[Plan]] and more");
    v.commit(2, 0, '="[[Plan]]"');
    expect(v.sheet.at(1, 0).value).toBe("[[Plan]] and more");
    expect(links().size).toBe(0);
  });
});

async function openDoc(readOnly = false) {
  const { app, opened } = vaultApp();
  const bytes = fixture("sample.docx");
  app.vault.readBinary = async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  const view = new DocxView(new WorkspaceLeaf(app) as unknown as RealLeaf, { ...DEFAULT_SETTINGS, readOnly });
  document.body.appendChild(view.containerEl);
  const file = new TFile("Docs/a.docx") as unknown as RealTFile;
  view.file = file;
  await view.onLoadFile(file);
  const v = view as any;
  const ed = () => v.editor;
  const end = ed().state.doc.child(0).nodeSize - 1;
  ed().dispatch(ed().state.tr.setSelection(TextSelection.create(ed().state.doc, end)));
  /** Type as the keyboard does: each character offered to handleTextInput first. */
  const type = async (text: string) => {
    for (const ch of text) {
      const { from, to } = ed().state.selection;
      const handled = ed().someProp("handleTextInput", (f: any) => f(ed(), from, to, ch, () => ed().state.tr.insertText(ch, from, to)));
      if (!handled) ed().dispatch(ed().state.tr.insertText(ch, from, to));
      await new Promise((r) => setTimeout(r, 0));
    }
  };
  /** Text runs of the first paragraph with their link targets. */
  const runs = () => {
    const out: [string, string | null][] = [];
    ed().state.doc.child(0).forEach((n: any) => out.push([n.text ?? "", n.marks.find((m: any) => m.type === schema.marks.link)?.attrs.href ?? null]));
    return out;
  };
  return { view, v, ed, type, runs, opened };
}

describe("note links in documents", () => {
  it("typing [[ lists notes under the caret; Enter replaces the typed text with the linked name", async () => {
    const { ed, type, runs } = await openDoc();
    await type(" [[pla");
    expect(suggestions()).toEqual(["Plan", "Big plan"]);
    key(ed().dom, "ArrowDown");
    key(ed().dom, "ArrowUp");
    key(ed().dom, "Enter");
    expect(document.querySelector(".dw-note-suggest")).toBeNull();
    expect(runs().at(-1)).toEqual(["Plan", PLAN_HREF]);
    expect(ed().state.doc.child(0).textContent).toMatch(/ Plan$/);
    // Text typed next isn't part of the link.
    await type("!");
    expect(runs().at(-1)).toEqual(["!", null]);
  });

  it("a finished [[Note#Heading|Label]] typed by hand becomes a link", async () => {
    const { ed, type, runs } = await openDoc();
    const before = ed().state.doc.child(0).textContent;
    await type("[[Plan#Goals|our goals]]");
    expect(runs().at(-1)).toEqual(["our goals", "obsidian://open?vault=notes&file=Projects%2FPlan.md%23Goals"]);
    expect(ed().state.doc.child(0).textContent).toBe(before + "our goals");
  });

  it("lists a note's headings after #", async () => {
    const { type } = await openDoc();
    await type("[[Plan#ri");
    expect(suggestions()).toEqual(["Plan > Risks"]);
  });

  it("a click on a note link opens it in a new tab; Alt+click and web links don't", async () => {
    const { v, ed, type, opened } = await openDoc();
    await type("[[Plan]]");
    const a = ed().dom.querySelector('a.docx-link[href^="obsidian:"]') as HTMLElement;
    a.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, altKey: true }));
    expect(opened).toEqual([]);
    a.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }));
    expect(opened).toEqual(["Projects/Plan.md"]);
    a.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, ctrlKey: true }));
    expect(opened).toEqual(["Projects/Plan.md", "Projects/Plan.md"]);
    expect(v.file.path).toBe("Docs/a.docx");
    const open = vi.spyOn(window, "open").mockImplementation(() => null);
    const web = ed().dom.querySelector('a.docx-link[href^="http"]') as HTMLElement | null;
    if (web) {
      web.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }));
      expect(open).not.toHaveBeenCalled();
    }
  });

  it("Insert › Link finds a note and inserts its name at the caret", async () => {
    const { v, runs } = await openDoc();
    const done = v.editLink();
    await new Promise((r) => setTimeout(r, 0));
    const note = document.querySelector<HTMLInputElement>('.test-modal input[aria-label="Search notes"]')!;
    note.value = "road";
    note.dispatchEvent(new Event("input"));
    expect(suggestions()).toEqual(["Roadmap"]);
    key(note, "Enter");
    await done;
    expect(runs().at(-1)).toEqual(["Roadmap", "obsidian://open?vault=notes&file=Roadmap.md"]);
  });

  it("read-only documents don't turn typed brackets into links", async () => {
    const { ed, runs } = await openDoc(true);
    const { from, to } = ed().state.selection;
    expect(ed().someProp("handleTextInput", (f: any) => f(ed(), from, to, "[", () => null))).toBeFalsy();
    expect(runs().every(([, href]: [string, string | null]) => href === null || !href.startsWith("obsidian:"))).toBe(true);
  });
});

async function openDeck() {
  const { app, opened } = vaultApp();
  const bytes = fixture("sample.pptx");
  app.vault.readBinary = async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  const view = new PptxView(new WorkspaceLeaf(app) as unknown as RealLeaf, { ...DEFAULT_SETTINGS });
  document.body.appendChild(view.containerEl);
  const file = new TFile("Decks/a.pptx") as unknown as RealTFile;
  view.file = file;
  await view.onLoadFile(file);
  const v = view as any;
  const rs = v.rendered.find((r: any) => r.textEl && r.textEl.textContent);
  const textEl = rs.textEl as HTMLElement;
  textEl.focus();
  v.activeText = rs;
  /** Type at the end of the box's first paragraph: the text lands in its last text node, then an input event. */
  const type = (text: string) => {
    const p = textEl.querySelector("p")!;
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    for (let n = walker.nextNode(); n; n = walker.nextNode()) last = n as Text;
    last!.data += text;
    getSelection()!.collapse(last!, last!.data.length);
    textEl.dispatchEvent(new InputEvent("input", { bubbles: true }));
  };
  const slideRels = () => v.doc.rels(v.doc.slides()[v.index].path).map((r: any) => r.target);
  return { view, v, rs, textEl, type, opened, slideRels };
}

describe("note links on slides", () => {
  it("a typed [[Note]] becomes the linked name, saved as a native hyperlink", async () => {
    const { v, textEl, type, slideRels } = await openDeck();
    type(" [[Plan]]");
    const link = textEl.querySelector<HTMLElement>(`[data-link="${PLAN_HREF}"]`)!;
    expect(link.textContent).toBe("Plan");
    expect(textEl.textContent).not.toContain("[[");
    v.flushCommit();
    expect(slideRels()).toContain(PLAN_HREF);
  });

  it("text typed right after a note link isn't part of it", async () => {
    const { textEl, type } = await openDeck();
    type(" [[Plan]]");
    // Chrome would put the next character at the end of the link's own text.
    const link = textEl.querySelector<HTMLElement>("[data-link^='obsidian:']")!;
    getSelection()!.collapse(link.firstChild!, link.textContent!.length);
    const typed = new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "x" });
    textEl.dispatchEvent(typed);
    expect(typed.defaultPrevented).toBe(true);
    expect(link.textContent).toBe("Plan");
    expect(link.nextSibling?.textContent).toBe("x");
    expect(getSelection()!.anchorNode).toBe(link.nextSibling);
  });

  it("typing [[ lists notes; Enter inserts the chosen one", async () => {
    const { textEl, type } = await openDeck();
    type(" [[big");
    expect(suggestions()).toEqual(["Big plan"]);
    key(textEl, "Enter");
    expect(textEl.querySelector<HTMLElement>('[data-link="obsidian://open?vault=notes&file=Roadmap.md"]')!.textContent).toBe("Big plan");
    expect(textEl.textContent).not.toContain("[[");
  });

  it("a click on a note link opens the note; Alt+click doesn't", async () => {
    const { v, textEl, type, opened } = await openDeck();
    type(" [[Plan]]");
    const link = textEl.querySelector<HTMLElement>("[data-link^='obsidian:']")!;
    link.dispatchEvent(new MouseEvent("click", { bubbles: true, altKey: true }));
    expect(opened).toEqual([]);
    link.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    expect(opened).toEqual(["Projects/Plan.md"]);
    expect(v.file.path).toBe("Decks/a.pptx");
  });
});
