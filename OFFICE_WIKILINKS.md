# Office wikilinks — Doc Works 1.7.0 source patch

Baseline: DocWorks-main.zip, commit f0a270f662a3ae9ff08c428c198d7b9625776e3b.

## Install

1. Extract the changes-only archive into the root of your existing DocWorks source checkout, overwriting the listed source files. Back up your checkout and use a test vault first.
2. Use a Node version supported by the locked dependencies (e.g. Node 24.15 or later in the Node 24 series).
3. Run:

   ```sh
   npm ci
   npm run typecheck
   npm run test -- tests/office-wikilinks.test.ts
   npm run build
   ```

4. Disable Doc Works in Obsidian. Copy the generated `main.js`, updated `styles.css`, and existing `manifest.json` into `.obsidian/plugins/doc-works/` in your vault. Re-enable the plugin or reload Obsidian. The manifest version is intentionally unchanged.

## Intended behaviour

- DOCX body and PPTX slide text: type `[[`, search note names, paths and YAML aliases, then use Up/Down + Enter/Tab or click a suggestion. Typing `[[Note]]` manually converts it to a native Office hyperlink with label `Note`. Heading links and explicit aliases (`[[Note#Heading|Display text]]`) are supported.
- XLSX: type a wikilink in a cell or the formula bar. Choosing a suggestion commits the cell; manually entering a complete wikilink and committing the cell does the same. Each cell has one native Office hyperlink. Mixed text and multiple hyperlinks within a single cell are not supported.
- Ctrl+K includes vault-note search. Existing URL links and PowerPoint slide links remain available.
- Clicking a same-vault note link opens the note in Obsidian. Alt+click allows selection instead in editable content. Ctrl/Cmd+click on ordinary web links retains existing behaviour. Native external hyperlinks use Obsidian URIs so data is stored in the Office file, not in sidecar notes.
- An Office hyperlink index scans saved Office packages at startup and updates on vault file events. It uses actual hyperlink references, ignoring unused relationship entries and other-vault links. The Office file itself is the backlink source. It exposes per-file metadata and resolved/unresolved links, and attempts to extend Obsidian's native backlink lookup without writing to Markdown files. A command, `Doc Works: Show incoming Office links`, provides a fallback list of Office sources for the current note.

## Manual acceptance checks in a test vault

1. Create a note `Plan.md` and another note with the same basename in a different folder. Create a DOCX, XLSX and PPTX. Type `[[Pla` in each primary editor and confirm suggestions show both note paths; select the intended note. Confirm the label is `Plan`, without brackets.
2. Manually type `[[Plan]]` in each editor (commit in XLSX), test `[[Plan#Goals|Roadmap]]`, and click the links. Confirm the note/heading opens in Obsidian rather than a browser. Use Alt+click or the keyboard to select and edit a linked spreadsheet cell.
3. Save, close and reopen each Office document. Confirm the links survive. Open the destination note and inspect its native Backlinks pane and graph, with attachment nodes enabled. The Office sources should be indexed; if native display fails, use the Doc Works incoming Office links command to verify the index itself.
4. Remove a link, save and check that the corresponding backlink disappears. Reload Obsidian to verify closed documents are indexed. Test undo/redo and verify ordinary web links and internal spreadsheet/presentation links still work.
5. Test a read-only document, protection/validation rules in a spreadsheet, and note aliases/duplicate names. Test plugin disable/unload and verify Office-index additions are removed without affecting ordinary Markdown backlinks.

## Verification and limitations

- 342 source/test TypeScript files were syntax-parsed with global TypeScript; zero syntax errors.
- Six focused cases in `tests/office-wikilinks.test.ts` passed using a small Node harness, existing Obsidian test stubs, real JSZip and an available XML DOM library. They cover parsing, URI encoding, resolution/aliases/navigation, all three package formats, orphaned relationships and index lifecycle.
- The full typecheck, Vitest suite, production build and live Obsidian/editor testing were **not** run. The npm registry was unreachable (DNS failure), and the locked dependencies were not present in the environment. No compiled `main.js` is included.
- Obsidian's native backlink lookup for non-Markdown file types is not a documented public extension point. The bridge feature-detects the internal lookup and restores it on unload. Native Backlinks pane rendering, Graph View, and third-party graph plugins are not verified; binary Office files have no meaningful Markdown line offsets, so native backlink preview snippets may be absent or inaccurate. The fallback command does not depend on the native backlink pane.
- Automatic rewriting of saved Office hyperlinks after target note rename/move, block-ID autocomplete, Word headers/footers or embedded text-box editing, and PowerPoint speaker notes are not implemented. Existing Office links remain standard Office hyperlinks.
