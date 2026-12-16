/**
 * Office files linking to a note: the note links typed into .docx / .pptx / .xlsx files (see vault-links), found
 * when asked rather than at startup. Each file's links are kept in memory with its modified time and size; a file
 * is read again only after it changed, and only its relationship parts unless it holds a note link.
 */
import { App, FuzzySuggestModal, Notice, TFile, parseLinktext } from "obsidian";
import { NoteLinkRef, readNoteLinks } from "../../infrastructure/office-links";
import { FileKind, kindOfExtension } from "./settings";

export interface OfficeBacklink {
  file: TFile;
  link: NoteLinkRef;
}

export class OfficeLinkIndex {
  private files = new Map<string, { mtime: number; size: number; links: NoteLinkRef[] }>();
  private scanning: Promise<void> | null = null;

  constructor(private app: App, private kinds: () => FileKind[]) {}

  /** Office files (of the enabled kinds) linking to `note`, by path, in document order within each. */
  async linksTo(note: TFile): Promise<OfficeBacklink[]> {
    // One scan at a time: a second request waits for the running one.
    this.scanning ??= this.scan().finally(() => (this.scanning = null));
    await this.scanning;
    const out: OfficeBacklink[] = [];
    for (const file of this.officeFiles()) {
      for (const link of this.files.get(file.path)?.links ?? []) {
        if (this.app.metadataCache.getFirstLinkpathDest(parseLinktext(link.target).path, file.path) === note) out.push({ file, link });
      }
    }
    return out.sort((a, b) => a.file.path.localeCompare(b.file.path));
  }

  private officeFiles(): TFile[] {
    const kinds = this.kinds();
    return this.app.vault.getFiles().filter((f) => {
      const kind = kindOfExtension(f.extension);
      return !!kind && kinds.includes(kind);
    });
  }

  /** Read the files that are new or changed since they were last read; forget files that are gone. */
  private async scan(): Promise<void> {
    const vault = this.app.vault.getName();
    const present = new Set<string>();
    for (const file of this.officeFiles()) {
      present.add(file.path);
      const known = this.files.get(file.path);
      if (known && known.mtime === file.stat.mtime && known.size === file.stat.size) continue;
      let links: NoteLinkRef[] = [];
      try {
        links = await readNoteLinks(await this.app.vault.readBinary(file), vault);
      } catch {
        // Not a readable package (still being written, or damaged): no links until it changes again.
      }
      this.files.set(file.path, { mtime: file.stat.mtime, size: file.stat.size, links });
    }
    for (const path of [...this.files.keys()]) if (!present.has(path)) this.files.delete(path);
  }
}

/** "a.pptx · Slide 2 · Plan", "Budget.xlsx · 'Q1'!B4 · Plan", "Report.docx · Plan". */
function describe(hit: OfficeBacklink): string {
  const place = hit.link.place.replace(/^#/, "");
  const where = !place ? "" : /^\d+$/.test(place) ? `Slide ${place}` : place;
  return [hit.file.path, where, hit.link.text].filter(Boolean).join(" · ");
}

class OfficeBacklinkPicker extends FuzzySuggestModal<OfficeBacklink> {
  constructor(app: App, private hits: OfficeBacklink[], note: TFile) {
    super(app);
    this.setPlaceholder(`Office files linking to ${note.basename}`);
  }
  getItems(): OfficeBacklink[] {
    return this.hits;
  }
  getItemText(hit: OfficeBacklink): string {
    return describe(hit);
  }
  onChooseItem(hit: OfficeBacklink): void {
    // The slide or cell the link is on, through the editors' deep links.
    void this.app.workspace.openLinkText(hit.file.path + hit.link.place, "", true);
  }
}

/** The command and note menu item: list the Office files linking to `note`, or say there are none. */
export async function showOfficeBacklinks(app: App, index: OfficeLinkIndex, note: TFile): Promise<void> {
  const hits = await index.linksTo(note);
  if (!hits.length) new Notice(`No documents, presentations or spreadsheets link to ${note.basename}.`);
  else new OfficeBacklinkPicker(app, hits, note).open();
}
