/**
 * Wikilinks typed into Office files ([[Note]], [[Note#Heading|Label]]). They are saved as ordinary hyperlinks to
 * obsidian://open addresses, so Office and other apps see a normal link; nothing here knows about Obsidian itself.
 */

/** An open "[[query" or a finished "[[query]]" at the end of `text` (the text before the caret), or null. */
export function wikiSuffix(text: string): { start: number; query: string; complete: boolean } | null {
  const done = /\[\[([^[\]\n]+)\]\]$/.exec(text);
  if (done) return { start: done.index, query: done[1], complete: true };
  const open = /\[\[([^[\]\n]*)$/.exec(text);
  return open ? { start: open.index, query: open[1], complete: false } : null;
}

const OPEN = /^obsidian:\/\/open\?/i;

/** The address a link to `target` (a vault path, maybe with #heading) is saved as. */
export function vaultHref(vault: string, target: string): string {
  return `obsidian://open?vault=${encodeURIComponent(vault)}&file=${encodeURIComponent(target)}`;
}

/** The vault path an obsidian://open address points at in `vault` (no vault named = this one), or null. */
export function vaultTarget(href: string, vault: string): string | null {
  if (!OPEN.test(href)) return null;
  const params = new URLSearchParams(href.slice(href.indexOf("?") + 1));
  const named = params.get("vault");
  if (named !== null && named !== vault) return null;
  return params.get("file") || null;
}

export interface NoteName {
  path: string;
  basename: string;
  aliases: string[];
}

/**
 * Notes matching `query` by name, alias or path: exact names first, then names starting with it, then the rest that
 * contain it, each group in path order. `alias` is the alias that matched exactly or first, when one did.
 */
export function rankNotes<T extends NoteName>(query: string, notes: readonly T[], limit = 12): { note: T; alias?: string }[] {
  const q = query.trim().toLowerCase();
  const hits: { note: T; alias?: string; score: number }[] = [];
  for (const note of notes) {
    let score = 3;
    let alias: string | undefined;
    const consider = (name: string, isAlias: boolean) => {
      const n = name.toLowerCase();
      const s = n === q ? 0 : n.startsWith(q) ? 1 : n.includes(q) ? 2 : 3;
      if (s < score) {
        score = s;
        alias = isAlias ? name : undefined;
      }
    };
    consider(note.basename, false);
    for (const a of note.aliases) consider(a, true);
    if (score > 0) consider(note.path, false);
    if (score < 3) hits.push({ note, alias, score });
  }
  hits.sort((a, b) => a.score - b.score || (a.note.path < b.note.path ? -1 : a.note.path > b.note.path ? 1 : 0));
  return hits.slice(0, limit).map(({ note, alias }) => (alias === undefined ? { note } : { note, alias }));
}
