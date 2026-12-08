import { describe, it, expect } from "vitest";
import { symbolGlyph, symbolText } from "../src/core/utils/symbol-fonts";

describe("symbolGlyph", () => {
  it.each([
    ["ü", "Wingdings", "✓"],
    ["û", "Wingdings", "✗"],
    ["þ", "Wingdings", "☑"],
    ["Ø", "Wingdings", "➢"],
    ["§", "Wingdings", "▪"],
    ["l", "Wingdings", "●"],
    ["n", "Wingdings", "■"],
    ["q", "Wingdings", "❑"],
    ["v", "Wingdings", "❖"],
    ["·", "Symbol", "•"],
    ["¨", "Symbol", "♦"],
  ])("%s in %s is %s", (ch, font, want) => {
    expect(symbolGlyph(ch, font)).toBe(want);
  });

  it("reads Office's private-use form U+F0xx like the plain code", () => {
    expect(symbolGlyph("", "Wingdings")).toBe("✓");
    expect(symbolGlyph("", "Symbol")).toBe("•");
    expect(symbolGlyph("", "Wingdings")).toBe("▪");
  });

  it("matches the font name without case or surrounding spaces", () => {
    expect(symbolGlyph("ü", "WINGDINGS")).toBe("✓");
    expect(symbolGlyph("ü", " wingdings ")).toBe("✓");
  });

  it("leaves other fonts, no font and unmapped codes alone", () => {
    expect(symbolGlyph("ü", "Arial")).toBe("ü");
    expect(symbolGlyph("ü", null)).toBe("ü");
    expect(symbolGlyph("ü", undefined)).toBe("ü");
    expect(symbolGlyph("•", "Wingdings")).toBe("•");
    expect(symbolGlyph("€", "Symbol")).toBe("€");
    expect(symbolGlyph("\uF07F", "Symbol")).toBe("\uF07F");
  });

  it("leaves strings longer than one character and the empty string alone", () => {
    expect(symbolGlyph("üü", "Wingdings")).toBe("üü");
    expect(symbolGlyph("", "Wingdings")).toBe("");
  });

  it("doesn't map Webdings or Wingdings 2/3, whose codes mean other pictures", () => {
    expect(symbolGlyph("ü", "Wingdings 2")).toBe("ü");
    expect(symbolGlyph("ü", "Webdings")).toBe("ü");
  });
});

describe("symbolText", () => {
  it("reads Symbol-font text as Greek and maths", () => {
    expect(symbolText("abgdpS", "Symbol")).toBe("αβγδπΣ");
    expect(symbolText("å", "Symbol")).toBe("∑");
    expect(symbolText("\u00B4\u00B9\u00A3\u00B3\u00A5\u00D6", "Symbol")).toBe("×≠≤≥∞√");
    expect(symbolText("\uF061\uF0E5", "Symbol")).toBe("α∑");
  });

  it("keeps digits, spaces and brackets as they are in Symbol", () => {
    expect(symbolText("(1 + 2) = 3", "Symbol")).toBe("(1 + 2) = 3");
  });

  it("maps the Wingdings characters it knows and leaves the rest", () => {
    expect(symbolText("üA", "Wingdings")).toBe("✓A");
  });

  it("leaves text in ordinary fonts untouched", () => {
    expect(symbolText("abgå", "Times New Roman")).toBe("abgå");
    expect(symbolText("abg", null)).toBe("abg");
  });
});
