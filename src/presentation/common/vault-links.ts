import { App, TFile, parseLinktext, Modal, Setting } from "obsidian";

export interface WikiLink { target: string; label: string; href: string }
export function wikiSuffix(text: string): { start: number; query: string; complete: boolean } | null {
  const match = /\[\[([^[\]\n]+)\]\]$/.exec(text) ?? /\[\[([^[\]\n]*)$/.exec(text);
  return match ? { start: match.index, query: match[1], complete: match[0].endsWith("]]" ) } : null;
}
export function vaultHref(vault: string, target: string): string {
  return `obsidian://open?vault=${encodeURIComponent(vault)}&file=${encodeURIComponent(target)}`;
}
export function vaultTarget(href: string, vault: string): string | null {
  if (!/^obsidian:\/\/open\?/i.test(href)) return null;
  const p = new URLSearchParams(href.slice(href.indexOf("?") + 1));
  return p.get("vault") === vault ? p.get("file") || null : null;
}
/** Frontmatter is untyped; only string aliases are valid note names. */
function noteAliases(app: App, file: TFile): string[] {
  const aliases: unknown = app.metadataCache.getFileCache(file)?.frontmatter?.aliases;
  if (typeof aliases === "string") return [aliases];
  if (!Array.isArray(aliases)) return [];
  return aliases.filter((alias: unknown): alias is string => typeof alias === "string");
}
export function makeWikiLink(app: App, source: string, query: string, chosen?: TFile): WikiLink | null {
  const [raw, ...alias] = query.split("|");
  const { path, subpath } = parseLinktext(raw.trim());
  if (!path) return null;
  let file = chosen ?? app.metadataCache.getFirstLinkpathDest(path, source);
  // An exact, unique YAML alias can also be typed directly, not just selected.
  if (!file && !path.includes("/")) {
    const matches = app.vault.getFiles().filter(f => {
      if (f.extension !== "md") return false;
      return noteAliases(app, f).some(a => a.toLowerCase() === path.toLowerCase());
    });
    if (matches.length === 1) file = matches[0];
  }
  const target = (file?.path ?? path) + subpath;
  const matchedAlias = file ? noteAliases(app, file).find(a => a.toLowerCase() === path.toLowerCase()) : undefined;
  const label = alias.join("|").trim() || (matchedAlias ?? file?.basename ?? path.split("/").pop()!.replace(/\.md$/i, "")) + subpath;
  return { target, label, href: vaultHref(app.vault.getName(), target) };
}
export function openVaultLink(app: App, source: string, href: string, newTab = false): boolean {
  if (!/^obsidian:\/\/open\?/i.test(href)) return false;
  const target = vaultTarget(href, app.vault.getName());
  if (!target) return false;
  void app.workspace.openLinkText(target, source, newTab);
  return true;
}

/** A caret-anchored picker; no focus transfer, so editor selection/undo remains intact. */
export class WikiSuggest {
  private el: HTMLDivElement | null = null;
  private choices: WikiLink[] = [];
  private selected = 0;
  private observer: MutationObserver | null = null;
  private choose: ((link: WikiLink) => void) | null = null;
  constructor(private app: App) {}
  close(): void { this.observer?.disconnect(); this.observer = null; this.el?.remove(); this.el = null; this.choices = []; this.choose = null; }
  show(owner: HTMLElement, rect: { left: number; bottom: number }, source: string, query: string, choose: (link: WikiLink) => void): void {
    this.close();
    const [raw, ...aliases] = query.split("|");
    const [name, ...heading] = raw.split("#");
    const q = name.toLowerCase().trim();
    const files = this.app.vault.getFiles().filter(f => f.extension === "md");
    const hits = files.map(file => {
      const aliases = noteAliases(this.app, file);
      const names = [file.basename, file.path, ...aliases].map(s => s.toLowerCase());
      const score = names.some(n => n === q) ? 0 : names.some(n => n.startsWith(q)) ? 1 : names.some(n => n.includes(q)) ? 2 : 3;
      return { file, score };
    }).filter(x => x.score < 3).sort((a,b) => a.score-b.score || a.file.path.localeCompare(b.file.path));
    for (const {file} of hits.slice(0, 40)) {
      if (heading.length) {
        const h = heading.join("#").toLowerCase();
        for (const entry of this.app.metadataCache.getFileCache(file)?.headings ?? []) {
          if (!entry.heading.toLowerCase().includes(h)) continue;
          const link = makeWikiLink(this.app, source, `${file.path}#${entry.heading}${aliases.length ? "|"+aliases.join("|") : ""}`, file);
          if (link) this.choices.push(link);
        }
      } else {
        const alias = noteAliases(this.app, file).find(a => q && a.toLowerCase() === q);
        const display = aliases.length ? aliases.join("|") : alias;
        const link = makeWikiLink(this.app, source, `${file.path}${display ? "|"+display : ""}`, file);
        if (link) this.choices.push(link);
      }
      if (this.choices.length >= 12) break;
    }
    this.choices = this.choices.slice(0,12);
    if (!this.choices.length) return;
    this.choose = choose; this.selected = 0;
    const doc = owner.ownerDocument;
    const el = this.el = doc.createElement("div");
    el.className = "suggestion-container dw-wiki-suggest";
    el.setAttribute("role", "listbox");
    el.style.left = `${Math.max(4, Math.min(rect.left, (doc.defaultView?.innerWidth ?? 800)-320))}px`;
    el.style.top = `${Math.max(4, Math.min(rect.bottom+3, (doc.defaultView?.innerHeight ?? 600)-260))}px`;
    for (const [i, link] of this.choices.entries()) {
      const item = doc.createElement("div"); item.className = "suggestion-item"; item.setAttribute("role", "option");
      const label = doc.createElement("div"); label.textContent = link.label; item.append(label);
      const path = doc.createElement("small"); path.textContent = link.target; item.append(path);
      item.addEventListener("pointerdown", e => e.preventDefault());
      item.addEventListener("mousedown", e => e.preventDefault());
      item.addEventListener("click", () => this.accept(i));
      el.append(item);
    }
    doc.body.append(el); this.highlight();
    // Slide and page redraws may detach a focused editor without a blur event.
    this.observer = new MutationObserver(() => { if (!owner.isConnected) this.close(); });
    this.observer.observe(doc.body, { childList: true, subtree: true });
  }
  private highlight(): void { Array.from(this.el?.children ?? []).forEach((el,i) => { el.classList.toggle("is-selected", i===this.selected); el.setAttribute("aria-selected", String(i===this.selected)); if (i===this.selected) el.scrollIntoView?.({block:"nearest"}); }); }
  private accept(i: number): void { const link = this.choices[i], cb = this.choose; this.close(); if (link) cb?.(link); }
  key(e: KeyboardEvent): boolean {
    if (!this.el || e.isComposing || e.ctrlKey || e.metaKey || e.altKey) return false;
    if (!["ArrowDown", "ArrowUp", "Enter", "Tab", "Escape"].includes(e.key)) return false;
    e.preventDefault(); e.stopImmediatePropagation();
    if (e.key === "Escape") this.close();
    else if (e.key === "Enter" || e.key === "Tab") this.accept(this.selected);
    else { this.selected = (this.selected + (e.key === "ArrowDown" ? 1 : -1) + this.choices.length) % this.choices.length; this.highlight(); }
    return true;
  }
}

/** Spreadsheet cells store one native hyperlink; the selected suggestion is committed as a wikilink token. */
export function attachWikiInput(app: App, input: HTMLInputElement | HTMLTextAreaElement, source: () => string, commit?: () => void): void {
  const popup = new WikiSuggest(app);
  input.addEventListener("keydown", e => {
    if (e instanceof KeyboardEvent) popup.key(e);
  }, true);
  input.addEventListener("blur", () => popup.close());
  input.addEventListener("input", () => {
    const token = wikiSuffix(input.value);
    if (input.readOnly || input.value.startsWith("=") || !token || token.start !== 0 || token.complete || input.selectionStart !== input.value.length) return popup.close();
    popup.show(input, input.getBoundingClientRect(), source(), token.query, link => {
      input.value = `[[${link.target}|${link.label}]]`;
      input.setSelectionRange(input.value.length, input.value.length);
      input.dispatchEvent(new Event("input", { bubbles: true }));
      commit?.();
    });
  });
}

/** Keep URL support while providing the same note search from Ctrl+K. */
export function vaultLinkDialog(app: App, source: string, current: string): Promise<{href: string; label?: string} | null | undefined> {
  return new Promise(resolve => {
    const modal = new Modal(app);
    let result: {href: string; label?: string} | null | undefined;
    const popup = new WikiSuggest(app);
    modal.titleEl.setText("Insert link");
    const url = modal.contentEl.createEl("input", { type: "text", attr: {placeholder: "Web address", "aria-label":"Link address"}, value: current });
    const note = modal.contentEl.createEl("input", { type: "text", attr: {placeholder: "Search vault notes…", "aria-label":"Search vault notes"} });
    const done = (value: typeof result) => { result = value; modal.close(); };
    note.addEventListener("input", () => popup.show(note, note.getBoundingClientRect(), source, note.value, link => done(link)));
    note.addEventListener("keydown", e => popup.key(e));
    note.addEventListener("blur", () => popup.close());
    const applyUrl = () => {
      const value = url.value.trim();
      done(value && value !== "https://" ? {href:value} : null);
    };
    url.addEventListener("keydown", e => { if (e.key === "Enter" && !e.isComposing) { e.preventDefault(); applyUrl(); } });
    new Setting(modal.contentEl).addButton(b => b.setButtonText("Save").setCta().onClick(applyUrl)).addButton(b => b.setButtonText("Remove link").onClick(() => done(null))).addButton(b => b.setButtonText("Cancel").onClick(() => modal.close()));
    modal.onClose = () => { popup.close(); resolve(result); };
    modal.open(); url.focus();
  });
}
