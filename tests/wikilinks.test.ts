import { describe, expect, it } from "vitest";
import { rankNotes, vaultHref, vaultTarget, wikiSuffix } from "../src/core/utils/wikilinks";

describe("wikiSuffix", () => {
  it("finds an open [[ before the caret and the text typed after it", () => {
    expect(wikiSuffix("see [[Pla")).toEqual({ start: 4, query: "Pla", complete: false });
    expect(wikiSuffix("[[")).toEqual({ start: 0, query: "", complete: false });
  });
  it("finds a finished [[link]] that ends at the caret", () => {
    expect(wikiSuffix("see [[Plan#Goals|Roadmap]]")).toEqual({ start: 4, query: "Plan#Goals|Roadmap", complete: true });
  });
  it("ignores text without an open link, closed links further back and links across lines", () => {
    expect(wikiSuffix("plain text")).toBeNull();
    expect(wikiSuffix("[[Plan]] and more")).toBeNull();
    expect(wikiSuffix("[[Pla\nn")).toBeNull();
    expect(wikiSuffix("[[]]")).toBeNull();
  });
});

describe("vault links", () => {
  it("round-trips a note path with a heading through an obsidian://open address", () => {
    const href = vaultHref("My notes", "Projects/Plan & ideas.md#Goals");
    expect(href).toBe("obsidian://open?vault=My%20notes&file=Projects%2FPlan%20%26%20ideas.md%23Goals");
    expect(vaultTarget(href, "My notes")).toBe("Projects/Plan & ideas.md#Goals");
  });
  it("reads links without a vault, refuses other vaults and other addresses", () => {
    expect(vaultTarget("obsidian://open?file=Plan.md", "notes")).toBe("Plan.md");
    expect(vaultTarget("obsidian://open?vault=work&file=Plan.md", "notes")).toBeNull();
    expect(vaultTarget("https://example.com/?file=Plan.md", "notes")).toBeNull();
    expect(vaultTarget("obsidian://open?vault=notes", "notes")).toBeNull();
  });
});

describe("rankNotes", () => {
  const notes = [
    { path: "Projects/Plan.md", basename: "Plan", aliases: [] },
    { path: "Archive/Plan.md", basename: "Plan", aliases: [] },
    { path: "Planets.md", basename: "Planets", aliases: [] },
    { path: "Roadmap.md", basename: "Roadmap", aliases: ["Big plan"] },
    { path: "Other.md", basename: "Other", aliases: [] },
  ];
  it("puts exact names first, then prefixes, then other matches, and drops non-matches", () => {
    expect(rankNotes("plan", notes).map((n) => n.note.path)).toEqual(["Archive/Plan.md", "Projects/Plan.md", "Planets.md", "Roadmap.md"]);
  });
  it("names the alias that matched", () => {
    expect(rankNotes("big", notes)).toEqual([{ note: notes[3], alias: "Big plan" }]);
  });
  it("lists notes in path order for an empty query and stops at the limit", () => {
    expect(rankNotes("", notes, 2).map((n) => n.note.path)).toEqual(["Archive/Plan.md", "Other.md"]);
  });
});
