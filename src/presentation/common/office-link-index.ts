import { App, CachedMetadata, LinkCache, Modal, Plugin, TFile, parseLinktext } from "obsidian";
import JSZip from "jszip";
import { parseXml } from "../../infrastructure/ooxml/ooxml-package";
import { kindOfExtension } from "./settings";
import { vaultTarget } from "./vault-links";

const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export interface OfficeReference { target: string; label: string; part: string }

/** Read used hyperlink relationships, not orphaned relationships left behind by Office/editors. */
export async function readOfficeReferences(data: ArrayBuffer | Uint8Array, vault: string): Promise<OfficeReference[]> {
  const zip = await JSZip.loadAsync(data);
  const result: OfficeReference[] = [];
  for (const name of Object.keys(zip.files)) {
    const match = /^(.*\/)?_rels\/([^/]+\.xml)\.rels$/.exec(name);
    if (!match) continue;
    const part = (match[1] ?? "") + match[2];
    const xml = zip.file(part);
    if (!xml) continue;
    const relDoc = parseXml(await zip.file(name)!.async("string"));
    if (!relDoc) continue;
    const targets = new Map<string,string>();
    for (const rel of Array.from(relDoc.getElementsByTagNameNS(RELS,"Relationship"))) {
      if (rel.getAttribute("TargetMode") !== "External" || !rel.getAttribute("Type")?.endsWith("/hyperlink")) continue;
      const target = vaultTarget(rel.getAttribute("Target") ?? "", vault);
      if (target) targets.set(rel.getAttribute("Id") ?? "", target);
    }
    if (!targets.size) continue;
    const body = parseXml(await xml.async("string"));
    if (!body) continue;
    for (const el of Array.from(body.getElementsByTagName("*"))) {
      if (!["hyperlink", "hlinkClick", "hlinkMouseOver"].includes(el.localName)) continue;
      const target = targets.get(el.getAttributeNS(R,"id") ?? "");
      if (!target) continue;
      const text = el.localName === "hyperlink" ? el.textContent : el.parentElement?.parentElement?.textContent;
      result.push({ target, label: text?.trim() || el.getAttribute("ref") || target, part });
    }
  }
  return result;
}

interface BacklinkDictionary { data?: Record<string,LinkCache[]>; get(key: string): LinkCache[] | null; add(key: string, value: LinkCache): void }
type NativeCache = App["metadataCache"] & { getBacklinksForFile?: (file: TFile) => BacklinkDictionary };
function asLink(ref: OfficeReference): LinkCache {
  return { link: ref.target, original: `[[${ref.target}|${ref.label}]]`, displayText: ref.label,
    // Binary parts have no Markdown line offsets. The source file is the navigation target.
    position: {start:{line:0,col:0,offset:0},end:{line:0,col:0,offset:0}} };
}

/** Read-only bridge to the live Obsidian index. Never write binary files through the Markdown cache. */
export function registerOfficeLinkIndex(plugin: Plugin): void {
  const app = plugin.app;
  const cache = app.metadataCache as NativeCache;
  const entries = new Map<string, OfficeReference[]>();
  const pending = new Map<string, number>();
  type Counts = Record<string,number>;
  const published = new Map<string, {resolved: Counts; unresolved: Counts; beforeResolved?: Counts; beforeUnresolved?: Counts}>();
  let active = true, serial = 0, publishing = false;
  const office = (f: unknown): f is TFile => f instanceof TFile && !!kindOfExtension(f.extension);
  const targetOf = (ref: OfficeReference, source: string) => app.metadataCache.getFirstLinkpathDest(parseLinktext(ref.target).path, source);
  const remove = (path: string) => {
    entries.delete(path); pending.delete(path);
    const previous = published.get(path);
    if (previous && cache.resolvedLinks[path] === previous.resolved) {
      if (previous.beforeResolved) cache.resolvedLinks[path] = previous.beforeResolved;
      else delete cache.resolvedLinks[path];
    }
    if (previous && cache.unresolvedLinks[path] === previous.unresolved) {
      if (previous.beforeUnresolved) cache.unresolvedLinks[path] = previous.beforeUnresolved;
      else delete cache.unresolvedLinks[path];
    }
    published.delete(path);
  };
  const publish = (file: TFile) => {
    const refs = entries.get(file.path);
    if (!refs) return;
    const resolved = Object.create(null) as Counts, unresolved = Object.create(null) as Counts;
    for (const ref of refs) {
      const target = targetOf(ref,file.path);
      const map = target ? resolved : unresolved;
      const key = target?.path ?? parseLinktext(ref.target).path;
      map[key] = (map[key] ?? 0) + 1;
    }
    const previous = published.get(file.path);
    const beforeResolved = previous && cache.resolvedLinks[file.path] === previous.resolved ? previous.beforeResolved : cache.resolvedLinks[file.path];
    const beforeUnresolved = previous && cache.unresolvedLinks[file.path] === previous.unresolved ? previous.beforeUnresolved : cache.unresolvedLinks[file.path];
    for (const [key,count] of Object.entries(beforeResolved ?? {})) resolved[key] = Math.max(resolved[key] ?? 0,count);
    for (const [key,count] of Object.entries(beforeUnresolved ?? {})) unresolved[key] = Math.max(unresolved[key] ?? 0,count);
    const changed = !previous || JSON.stringify(previous.resolved) !== JSON.stringify(resolved) || JSON.stringify(previous.unresolved) !== JSON.stringify(unresolved);
    if (!changed && cache.resolvedLinks[file.path] === previous?.resolved && cache.unresolvedLinks[file.path] === previous?.unresolved) return;
    cache.resolvedLinks[file.path] = resolved; cache.unresolvedLinks[file.path] = unresolved;
    published.set(file.path,{resolved,unresolved,beforeResolved,beforeUnresolved});
    cache.trigger("resolve",file);
  };
  const refresh = () => {
    if (!active || publishing) return;
    publishing = true;
    try { for (const path of entries.keys()) { const f = app.vault.getAbstractFileByPath(path); if (office(f)) publish(f); } }
    finally { publishing = false; }
  };
  const scan = async (file: TFile) => {
    if (!active) return;
    const path = file.path, revision = ++serial;
    pending.set(path,revision);
    try {
      const refs = await readOfficeReferences(await app.vault.readBinary(file), app.vault.getName());
      if (!active || pending.get(path) !== revision || file.path !== path) return;
      entries.set(path,refs); publish(file);
      publishing = true;
      try { cache.trigger("resolved"); } finally { publishing = false; }
    } catch (error) { if (active && pending.get(path) === revision) console.warn("Doc Works: could not index links in " + path,error); }
    finally { if (pending.get(path) === revision) pending.delete(path); }
  };
  // Public per-file lookup, extended only for Office files with indexed links.
  // Keep the original function identity for unload; always invoke it with cache as its receiver.
  const cacheMethods: { getFileCache: (this: NativeCache, file: TFile) => CachedMetadata | null } = cache;
  const getFileCache = cacheMethods.getFileCache;
  const wrappedFileCache = function(file: TFile): CachedMetadata | null {
    const base = getFileCache.call(cache,file);
    const refs = entries.get(file.path);
    if (!refs?.length) return base;
    const links = [...(base?.links ?? [])];
    const existing = new Set(links.map(l => l.link));
    links.push(...refs.filter(r => !existing.has(r.target)).map(asLink));
    return {...base, links};
  };
  cache.getFileCache = wrappedFileCache;
  // Obsidian's core Backlinks pane uses this undocumented method. Feature-detect and preserve its normal results.
  const getBacklinks = cache.getBacklinksForFile;
  const wrappedBacklinks = getBacklinks && function(file: TFile): BacklinkDictionary {
    const original = getBacklinks.call(cache,file);
    if (!original || typeof original.add !== "function" || typeof original.get !== "function" || !original.data) return original;
    // Other plugins may return a cached dictionary: do not mutate their persistent entries.
    const result = Object.assign(Object.create(Object.getPrototypeOf(original) as object | null) as BacklinkDictionary, original, {
      data: Object.fromEntries(Object.entries(original.data).map(([k,v]) => [k,[...v]])),
    });
    for (const [source, refs] of entries) {
      // Some Obsidian/plugin versions already consult the public index; avoid duplicates.
      if (result.get(source)?.length) continue;
      for (const ref of refs) if (targetOf(ref,source)?.path === file.path) result.add(source,asLink(ref));
    }
    return result;
  };
  if (wrappedBacklinks) cache.getBacklinksForFile = wrappedBacklinks;
  plugin.registerEvent(app.vault.on("create",f => office(f) ? void scan(f) : refresh()));
  plugin.registerEvent(app.vault.on("modify",f => { if (office(f)) void scan(f); }));
  plugin.registerEvent(app.vault.on("delete",f => {
    for (const path of new Set([...entries.keys(), ...pending.keys()])) if (path === f.path || path.startsWith(f.path + "/")) remove(path);
    refresh(); cache.trigger("resolved");
  }));
  plugin.registerEvent(app.vault.on("rename",(f,old) => {
    for (const path of new Set([...entries.keys(), ...pending.keys()])) if (path === old || path.startsWith(old + "/")) remove(path);
    if (office(f)) void scan(f);
    else if (!(f instanceof TFile)) for (const child of app.vault.getFiles().filter(office)) if (child.path.startsWith(f.path + "/")) void scan(child);
    refresh(); cache.trigger("resolved");
  }));
  plugin.registerEvent(cache.on("resolved",refresh));
  app.workspace.onLayoutReady(() => { void (async () => { for (const f of app.vault.getFiles().filter(office)) { if (!active) break; await scan(f); } })(); });
  // Fallback for Obsidian versions whose core backlink UI cannot render binary-file snippets.
  plugin.addCommand({id:"show-office-backlinks",name:"Show incoming Office links",checkCallback: checking => {
    const file = app.workspace.getActiveFile();
    if (!file) return false;
    if (!checking) {
      const modal = new Modal(app);
      modal.titleEl.setText(`Office backlinks: ${file.basename}`);
      let count = 0;
      for (const [source,refs] of entries) {
        const matching = refs.filter(ref => targetOf(ref,source)?.path === file.path);
        if (!matching.length) continue;
        count += matching.length;
        const b = modal.contentEl.createEl("button", {text:`${source} (${matching.length})`});
        b.addEventListener("click",() => {modal.close(); void app.workspace.openLinkText(source,file.path,true);});
        modal.contentEl.createEl("p",{text:matching.map(r=>r.label).join(" · ")});
      }
      if (!count) modal.contentEl.createEl("p",{text:"No indexed Office links to this file."});
      modal.open();
    }
    return true;
  }});
  plugin.register(() => {
    active = false;
    if (cache.getFileCache === wrappedFileCache) cache.getFileCache = getFileCache;
    if (wrappedBacklinks && cache.getBacklinksForFile === wrappedBacklinks) cache.getBacklinksForFile = getBacklinks;
    for (const path of [...published.keys()]) remove(path);
    entries.clear(); pending.clear(); cache.trigger("resolved");
  });
}
