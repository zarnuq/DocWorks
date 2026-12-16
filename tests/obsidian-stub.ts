/*
 * Runtime stand-in for the `obsidian` package (types only on npm), aliased in
 * vitest.config.mjs. Covers just what the views touch on load / unload / find /
 * gallery; extend it as tests reach further.
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
type Fn = (...args: any[]) => any;

export class Scope {
  keys: { mods: string[]; key: string; fn: Fn }[] = [];
  constructor(public parent?: Scope) {}
  register(mods: string[], key: string, fn: Fn) {
    const k = { mods, key, fn };
    this.keys.push(k);
    return k;
  }
  unregister(handler: { mods: string[]; key: string; fn: Fn }) {
    this.keys = this.keys.filter((k) => k !== handler);
  }
}

export class TFile {
  constructor(public path: string) {}
  get name() { return this.path.slice(this.path.lastIndexOf("/") + 1); }
  get basename() { return this.name.replace(/\.[^.]*$/, ""); }
  stat = { mtime: 0, ctime: 0, size: 0 };
  get extension() { return this.name.slice(this.name.lastIndexOf(".") + 1); }
}
export class TFolder {}

/** The vault's local storage behind App.loadLocalStorage / saveLocalStorage, shared by every App. */
export const localData = new Map<string, unknown>();
/** Desktop by default; tests flip it to check the mobile app. */
export const Platform = { isDesktopApp: true, isMobile: false, isMacOS: false };

export class App {
  scope = new Scope();
  keymap = { scopes: [] as Scope[], pushScope(s: Scope) { this.scopes.push(s); }, popScope(s: Scope) { this.scopes = this.scopes.filter((x) => x !== s); } };
  workspace = { getActiveViewOfType: (_type: unknown): unknown => null, trigger: (_name: string, ..._args: unknown[]) => {} };
  fileManager = { generateMarkdownLink: (f: TFile, _source: string, subpath = "") => `[[${f.basename}.${f.extension}${subpath}]]` };
  loadLocalStorage(key: string): unknown {
    return localData.get(key) ?? null;
  }
  saveLocalStorage(key: string, data: unknown): void {
    if (data === null || data === undefined) localData.delete(key);
    else localData.set(key, data);
  }
  vault = {
    readBinary: async (_f: TFile): Promise<ArrayBuffer> => new ArrayBuffer(0),
    modifyBinary: async (_f: TFile, _d: ArrayBuffer) => {},
    read: async (_f: TFile): Promise<string> => "",
    create: async (path: string, _data: string): Promise<TFile> => new TFile(path),
    modify: async (_f: TFile, _data: string) => {},
    getAbstractFileByPath: (_path: string): TFile | null => null,
    getFiles: (): TFile[] => [],
    getMarkdownFiles: (): TFile[] => [],
    getName: () => "vault",
    on: (_name: string, _cb: Fn) => ({}),
    cachedRead: async (_f: TFile): Promise<string> => "",
  };
  metadataCache = {
    resolvedLinks: {} as Record<string, Record<string, number>>,
    getFileCache: (_f: TFile): unknown => null,
    getFirstLinkpathDest: (_link: string, _source: string): TFile | null => null,
    on: (_name: string, _cb: Fn) => ({}),
  };
}

export class WorkspaceLeaf {
  constructor(public app: App) {}
}

export class FileView {
  app: App;
  containerEl = createDiv({ cls: "workspace-leaf-content" });
  contentEl = this.containerEl.createDiv({ cls: "view-content" });
  scope: Scope | null = null;
  file: TFile | null = null;
  constructor(public leaf: WorkspaceLeaf) {
    this.app = leaf.app;
  }
  registerEvent(_ref: unknown) {}
  onPaneMenu(_menu: Menu, _source: string) {}
  setEphemeralState(_state: unknown) {}
}

export class ItemView {
  app: App;
  containerEl = createDiv({ cls: "workspace-leaf-content" });
  contentEl = this.containerEl.createDiv({ cls: "view-content" });
  constructor(public leaf: WorkspaceLeaf) {
    this.app = leaf.app;
  }
  registerEvent(_ref: unknown) {}
  register(_cb: () => void) {}
}

export const Keymap = { isModEvent: (e?: MouseEvent | KeyboardEvent | null) => !!(e && (e.ctrlKey || e.metaKey)) };

export class Notice {
  /** Every message shown, for tests. */
  static messages: string[] = [];
  constructor(public message: string, _duration?: number) {
    Notice.messages.push(message);
  }
  hide() {}
}

export class Menu {
  /** Items added, by title, so tests can run one. Separators are `{ title: "---" }`. */
  items: { title: string; run?: Fn; checked?: boolean | null; disabled?: boolean; submenu?: Menu; icon?: string }[] = [];
  addItem(cb: Fn) {
    const entry: { title: string; run?: Fn; checked?: boolean | null; disabled?: boolean; submenu?: Menu; icon?: string } = { title: "" };
    const item: any = {
      setTitle: (t: string) => ((entry.title = t), item), setIcon: (icon: string) => ((entry.icon = icon), item), setSection: () => item, setWarning: () => item,
      onClick: (fn: Fn) => ((entry.run = fn), item),
      setChecked: (c: boolean | null) => ((entry.checked = c), item),
      setDisabled: (d: boolean) => ((entry.disabled = d), item),
    };
    item.setSubmenu = () => (entry.submenu ??= new Menu()); // Obsidian's (unlisted) MenuItem.setSubmenu
    cb(item);
    this.items.push(entry);
    return this;
  }
  hideCallbacks: Fn[] = [];
  addSeparator() { this.items.push({ title: "---" }); return this; }
  onHide(cb: Fn) { this.hideCallbacks.push(cb); return this; }
  hide() { this.hideCallbacks.forEach((cb) => cb()); return this; }
  showAtPosition() { Menu.last = this; }
  showAtMouseEvent() { Menu.last = this; }
  static last: Menu | null = null;
}

export class Modal {
  modalEl = createDiv();
  titleEl = createDiv();
  contentEl = createDiv();
  onClose() {}
  constructor(public app: App) {}
  open() { this.modalEl.addClass("test-modal"); this.modalEl.append(this.titleEl,this.contentEl); document.body.append(this.modalEl); (this as any).onOpen?.(); }
  close() { this.modalEl.remove(); this.onClose(); }
}

export class FuzzySuggestModal<T> extends Modal {
  setPlaceholder(_p: string) {}
  getItems(): T[] { return []; }
  getItemText(_item: T): string { return ""; }
  onChooseItem(_item: T): void {}
}

export function normalizePath(path: string): string {
  return path.replace(/\/+/g, "/").replace(/^\/|\/$/g, "");
}

export class Setting {
  settingEl: HTMLElement;
  constructor(public containerEl: HTMLElement) {
    this.settingEl = containerEl.createDiv({ cls: "setting-item" });
  }
  setName(name: string) { this.settingEl.createDiv({ cls: "setting-item-name", text: name }); return this; }
  setDesc(desc?: string) { if (desc) this.settingEl.createDiv({ cls: "setting-item-description", text: desc }); return this; }
  setHeading() { return this; }
  private control(cb: Fn, kind = "text") {
    const input = kind === "select" ? this.settingEl.createEl("select") : kind === "textarea" ? this.settingEl.createEl("textarea") : this.settingEl.createEl("input", { type: kind });
    const c: any = {
      setValue: (value: any) => { if (kind === "checkbox") (input as HTMLInputElement).checked = value; else input.value = String(value); return c; },
      onChange: (fn: Fn) => { input.addEventListener("change", () => fn(kind === "checkbox" ? (input as HTMLInputElement).checked : kind === "range" ? Number(input.value) : input.value)); return c; },
      addOptions: (options: Record<string, string>) => { for (const [value, text] of Object.entries(options)) input.createEl("option", { value, text }); return c; },
      setPlaceholder: () => c,
      setLimits: (min: number, max: number, step: number) => { Object.assign(input, { min: String(min), max: String(max), step: String(step) }); return c; },
      setDynamicTooltip: () => c, inputEl: input, selectEl: input, toggleEl: input,
    };
    cb(c);
    return this;
  }
  addToggle(cb: Fn) { return this.control(cb, "checkbox"); }
  addDropdown(cb: Fn) { return this.control(cb, "select"); }
  addSlider(cb: Fn) { return this.control(cb, "range"); }
  addText(cb: Fn) { return this.control(cb); }
  addTextArea(cb: Fn) { return this.control(cb, "textarea"); }
  addColorPicker(cb: Fn) { return this.control(cb, "color"); }
  addButton(cb: Fn) {
    const el = this.settingEl.createEl("button");
    const b: any = { buttonEl: el, setButtonText: (text: string) => { el.textContent = text; return b; }, setCta: () => b, setDisabled: (d: boolean) => { el.disabled = d; return b; }, onClick: (fn: () => void) => { el.addEventListener("click", fn); return b; } };
    cb(b); return this;
  }
}

export class Plugin {}

export function setIcon(_el: HTMLElement, _icon: string) {}

export class Component {
  load() { this.onload(); }
  onload() {}
  unload() { this.onunload(); }
  onunload() {}
  register(_cb: () => unknown) {}
}

export const MarkdownRenderer = {
  async render(_app: App, _markdown: string, _el: HTMLElement, _source: string, _component: Component) {},
};
export async function finishRenderMath() {}
export function parseLinktext(link: string) {
  const hash = link.indexOf("#");
  return hash < 0 ? { path: link, subpath: "" } : { path: link.slice(0, hash), subpath: link.slice(hash) };
}
export function resolveSubpath(_cache: unknown, _subpath: string): any { return null; }

export class MarkdownRenderChild extends Component {
  constructor(public containerEl: HTMLElement) {
    super();
  }
  registerEvent(_ref: unknown) {}
}
