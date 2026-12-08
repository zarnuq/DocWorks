/**
 * Symbol fonts (Wingdings, Symbol) put their pictures at ordinary character codes, so a bullet stored as "ü" in
 * Wingdings is a check mark. Office also writes them in the private-use form U+F0xx. Browsers don't have these
 * fonts, so bullets are drawn as their Unicode look-alikes; the stored character is never changed.
 */
const WINGDINGS: Record<number, string> = {
  0x46: "☞", 0x4a: "☺", 0x6c: "●", 0x6d: "❍", 0x6e: "■", 0x6f: "□", 0x70: "◻", 0x71: "❑", 0x72: "❒",
  0x73: "⬧", 0x74: "⧫", 0x75: "◆", 0x76: "❖", 0x77: "⬥", 0x78: "⌧", 0x9f: "•", 0xa1: "○", 0xa7: "▪", 0xa8: "◻",
  0xd8: "➢", 0xe0: "➔", 0xe8: "➔", 0xf0: "⇨", 0xfb: "✗", 0xfc: "✓", 0xfd: "☒", 0xfe: "☑",
};
/** Adobe's Symbol encoding: 0x20-0x7E then 0xA0-0xFE (Greek letters, maths, arrows, bracket pieces). */
const SYMBOL_LOW = " !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼";
const SYMBOL_HIGH = "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪\u0000〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭";
const SYMBOL: Record<number, string> = {};
[...SYMBOL_LOW].forEach((ch, i) => (SYMBOL[0x20 + i] = ch));
[...SYMBOL_HIGH].forEach((ch, i) => { if (ch !== "\u0000") SYMBOL[0xa0 + i] = ch; });
const FONTS: Record<string, Record<number, string>> = { wingdings: WINGDINGS, symbol: SYMBOL };

/** `ch` in `font` as the Unicode character that looks like it (unchanged for other fonts or unmapped codes). */
export function symbolGlyph(ch: string, font: string | null | undefined): string {
  const table = FONTS[font?.trim().toLowerCase() ?? ""];
  if (!table || [...ch].length !== 1) return ch;
  let code = ch.codePointAt(0)!;
  if (code >= 0xf000 && code <= 0xf0ff) code -= 0xf000;
  return table[code] ?? ch;
}

/** Every character of `text` in `font` through `symbolGlyph` (text in other fonts comes back as it is). */
export function symbolText(text: string, font: string | null | undefined): string {
  if (!isSymbolFont(font)) return text;
  return [...text].map((ch) => symbolGlyph(ch, font)).join("");
}

/** Wingdings or Symbol, whose characters `symbolGlyph` reads. */
export const isSymbolFont = (font: string | null | undefined): boolean => !!FONTS[font?.trim().toLowerCase() ?? ""];
