/**
 * Links from Office files to vault notes: [[ suggestions while typing, a finished [[Note]] turned into a native
 * hyperlink to an obsidian://open address, the note search in each editor's link dialog, and following such links
 * inside Obsidian instead of the browser.
 */
import { App, Modal, Setting, TFile, parseLinktext } from "obsidian";
import { NoteName, rankNotes, vaultHref, vaultTarget } from "../../core/utils/wikilinks";

export interface WikiLink {
  /** Vault path plus #heading, as saved in the address. */
  target: string;
  /** The text shown in the file. */
  label: string;
  href: string;
}

const LIMIT = 12;

/** Frontmatter is untyped: only string aliases count. */
function aliasesOf(app: App, file: TFile): string[] {
  const aliases: unknown = app.metadataCache.getFileCache(file)?.frontmatter?.aliases;
  if (typeof aliases === "string") return [aliases];
  return Array.isArray(aliases) ? aliases.filter((a): a is string => typeof a === "string") : [];
}

function notesOf(app: App): (NoteName & { file: TFile })[] {
  return app.vault.getMarkdownFiles().map((file) => ({ file, path: file.path, basename: file.basename, aliases: aliasesOf(app, file) }));
}

/** "Note#Heading" shown as Obsidian shows it: "Note > Heading". */
const shown = (name: string, subpath: string) => (subpath ? `${name} > ${subpath.replace(/^#\^?/, "").split("#").join(" > ")}` : name);

/**
 * The link `query` ("Note", "Folder/Note#Heading", "Note|Label") makes from file `source`: the note it resolves to
 * (or the one chosen in the list), else a note with that exact alias, else the name as typed (an unresolved link,
 * which Obsidian creates when followed). Null for an empty name.
 */
export function makeWikiLink(app: App, source: string, query: string, chosen?: TFile): WikiLink | null {
  const bar = query.indexOf("|");
  const label = bar < 0 ? "" : query.slice(bar + 1).trim();
  const { path, subpath } = parseLinktext((bar < 0 ? query : query.slice(0, bar)).trim());
  if (!path && !chosen) return null;
  let file = chosen ?? app.metadataCache.getFirstLinkpathDest(path, source);
  let alias: string | undefined;
  if (!file && !path.includes("/")) {
    const q = path.toLowerCase();
    const hits = notesOf(app).filter((n) => n.aliases.some((a) => a.toLowerCase() === q));
    if (hits.length === 1) {
      file = hits[0].file;
      alias = hits[0].aliases.find((a) => a.toLowerCase() === q);
    }
  }
  const target = (file?.path ?? path) + subpath;
  const name = alias ?? file?.basename ?? path.slice(path.lastIndexOf("/") + 1).replace(/\.md$/i, "");
  return { target, label: label || shown(name, subpath), href: vaultHref(app.vault.getName(), target) };
}

/** Open an obsidian://open link to this vault in Obsidian; false for any other address. */
export function openVaultLink(app: App, source: string, href: string, newTab = true): boolean {
  const target = vaultTarget(href, app.vault.getName());
  if (!target) return false;
  void app.workspace.openLinkText(target, source, newTab);
  return true;
}

/** Whether `href` is a link to a note in this vault. */
export const isVaultLink = (app: App, href: string | null | undefined): boolean => !!href && vaultTarget(href, app.vault.getName()) !== null;

/** Links for a typed query: notes by name / alias / path, or a note's headings after "#". */
export function suggestLinks(app: App, source: string, query: string): WikiLink[] {
  const bar = query.indexOf("|");
  const label = bar < 0 ? "" : query.slice(bar);
  const typed = bar < 0 ? query : query.slice(0, bar);
  const hash = typed.indexOf("#");
  const notes = notesOf(app);
  if (hash < 0) {
    return rankNotes(typed, notes, LIMIT).flatMap(({ note, alias }) => makeWikiLink(app, source, `${note.path}${label || (alias ? `|${alias}` : "")}`, note.file) ?? []);
  }
  const heading = typed.slice(hash + 1).toLowerCase();
  const name = typed.slice(0, hash);
  const files = name ? rankNotes(name, notes, 5).map((h) => h.note.file) : [app.vault.getAbstractFileByPath(source)].filter((f): f is TFile => f instanceof TFile);
  const out: WikiLink[] = [];
  for (const file of files) {
    for (const h of app.metadataCache.getFileCache(file)?.headings ?? []) {
      if (!h.heading.toLowerCase().includes(heading)) continue;
      const link = makeWikiLink(app, source, `${file.path}#${h.heading}${label}`, file);
      if (link) out.push(link);
      if (out.length >= LIMIT) return out;
    }
  }
  return out;
}

/**
 * The [[ suggestion list under the caret. Focus stays in the editor (so its selection and undo are untouched);
 * the editor passes its keys through `key` first.
 */
export class NoteSuggest {
  private list: HTMLElement | null = null;
  private hits: WikiLink[] = [];
  private selected = 0;
  private choose: ((link: WikiLink) => void) | null = null;

  constructor(private app: App) {}

  get open(): boolean {
    return !!this.list;
  }

  close(): void {
    this.list?.remove();
    this.list = null;
    this.hits = [];
    this.choose = null;
  }

  /** Show links for `query` below `at` (screen coordinates); closes when nothing matches. */
  show(owner: HTMLElement, at: { left: number; bottom: number }, source: string, query: string, choose: (link: WikiLink) => void): void {
    this.hits = suggestLinks(this.app, source, query);
    if (!this.hits.length) return this.close();
    this.choose = choose;
    this.selected = 0;
    if (!this.list) {
      this.list = owner.ownerDocument.body.createDiv({ cls: "suggestion-container dw-note-suggest" });
      this.list.addEventListener("mousedown", (e) => e.preventDefault());
    }
    const win = owner.ownerDocument.defaultView;
    this.list.setCssProps({
      "--dw-note-suggest-left": `${Math.max(4, Math.min(at.left, (win?.innerWidth ?? 800) - 340))}px`,
      "--dw-note-suggest-top": `${Math.max(4, Math.min(at.bottom + 4, (win?.innerHeight ?? 600) - 280))}px`,
    });
    this.list.empty();
    const box = this.list.createDiv({ cls: "suggestion", attr: { role: "listbox", "aria-label": "Notes" } });
    this.hits.forEach((link, n) => {
      const item = box.createDiv({ cls: "suggestion-item mod-complex", attr: { role: "option" } });
      const content = item.createDiv({ cls: "suggestion-content" });
      content.createDiv({ cls: "suggestion-title", text: link.label });
      content.createDiv({ cls: "suggestion-note", text: link.target });
      item.addEventListener("mousemove", () => this.selected !== n && this.select(n));
      item.addEventListener("click", () => this.accept(n));
    });
    this.select(0);
  }

  /** Arrow keys, Enter / Tab and Escape while the list is open; true when the key was used. */
  key(e: KeyboardEvent): boolean {
    if (!this.list || e.isComposing || e.ctrlKey || e.metaKey || e.altKey) return false;
    if (e.key === "Escape") this.close();
    else if (e.key === "Enter" || e.key === "Tab") this.accept(this.selected);
    else if (e.key === "ArrowDown" || e.key === "ArrowUp") this.select((this.selected + (e.key === "ArrowDown" ? 1 : -1) + this.hits.length) % this.hits.length);
    else return false;
    e.preventDefault();
    e.stopImmediatePropagation();
    return true;
  }

  private select(n: number): void {
    this.selected = n;
    const items = Array.from(this.list?.querySelectorAll<HTMLElement>(".suggestion-item") ?? []);
    items.forEach((el, i) => {
      el.toggleClass("is-selected", i === n);
      el.setAttribute("aria-selected", String(i === n));
    });
    items[n]?.scrollIntoView?.({ block: "nearest" });
  }

  private accept(n: number): void {
    const link = this.hits[n];
    const choose = this.choose;
    this.close();
    if (link) choose?.(link);
  }
}

/**
 * [[ suggestions in a plain text box (a sheet's cell editor and formula bar): only when the box holds just the link
 * being typed. Choosing writes "[[path|label]]" and runs `chosen` (which commits it).
 */
export function attachNoteSuggest(app: App, input: HTMLTextAreaElement | HTMLInputElement, source: () => string, chosen: () => void): NoteSuggest {
  const popup = new NoteSuggest(app);
  input.addEventListener("keydown", (e: Event) => void popup.key(e as KeyboardEvent), true);
  input.addEventListener("blur", () => popup.close());
  input.addEventListener("input", () => {
    const value = input.value;
    const open = !input.readOnly && value.startsWith("[[") && !value.includes("]]") && !value.includes("\n") && input.selectionStart === value.length;
    if (!open) return popup.close();
    popup.show(input, input.getBoundingClientRect(), source(), value.slice(2), (link) => {
      input.value = `[[${link.target}|${link.label}]]`;
      input.dispatchEvent(new Event("input", { bubbles: true }));
      chosen();
    });
  });
  return popup;
}

/**
 * Insert › Link with notes: a web address, or a note found by name. Resolves the address (with the note's name as
 * `label` when a note was picked), null to remove the link, or undefined when cancelled.
 */
export function noteLinkDialog(app: App, source: string, current: string, extra?: (contentEl: HTMLElement, done: (href: string) => void) => void): Promise<{ href: string; label?: string } | null | undefined> {
  return new Promise((resolve) => {
    let result: { href: string; label?: string } | null | undefined;
    const modal = new Modal(app);
    const done = (value: typeof result) => {
      result = value;
      modal.close();
    };
    modal.titleEl.setText("Link");
    const target = vaultTarget(current, app.vault.getName());
    const url = modal.contentEl.createEl("input", { type: "text", cls: "dw-link-input", attr: { placeholder: "Paste a link", "aria-label": "Link address" } });
    url.value = isVaultLink(app, current) ? "" : current;
    const apply = () => {
      const v = url.value.trim();
      // A note link is kept when the address box was left empty; Remove link removes it.
      if (!v && target) modal.close();
      else done(v ? { href: v } : null);
    };
    url.addEventListener("keydown", (e) => {
      if (e.key !== "Enter" || e.isComposing) return;
      e.preventDefault();
      apply();
    });
    const note = modal.contentEl.createEl("input", { type: "text", cls: "dw-link-input", attr: { placeholder: "Or search notes in this vault", "aria-label": "Search notes" } });
    if (target) note.value = target;
    const popup = new NoteSuggest(app);
    const search = () => popup.show(note, note.getBoundingClientRect(), source, note.value, (link) => done({ href: link.href, label: link.label }));
    note.addEventListener("input", search);
    note.addEventListener("focus", search);
    note.addEventListener("keydown", (e) => void popup.key(e));
    note.addEventListener("blur", () => popup.close());
    extra?.(modal.contentEl, (href) => done({ href }));
    const buttons = new Setting(modal.contentEl).addButton((b) => b.setButtonText("Apply").setCta().onClick(apply));
    if (current) buttons.addButton((b) => b.setButtonText("Remove link").onClick(() => done(null)));
    buttons.addButton((b) => b.setButtonText("Cancel").onClick(() => modal.close()));
    modal.onClose = () => {
      popup.close();
      resolve(result);
    };
    modal.open();
    window.setTimeout(() => (target ? note : url).focus());
  });
}
