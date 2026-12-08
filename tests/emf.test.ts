import { describe, it, expect } from "vitest";
import { displayPicture, emfToSvg, isEmf } from "../src/infrastructure/images/emf";

// ---------------------------------------------------------------------------
// A tiny EMF writer: header + records, little-endian, as GDI lays them out.
// ---------------------------------------------------------------------------

type Field = ["i32" | "u32" | "i16" | "u16" | "u8" | "f32", number] | ["bytes", Uint8Array] | ["utf16", string];

function pack(fields: Field[]): Uint8Array {
  const size = fields.reduce((n, [t, v]) =>
    n + (t === "bytes" ? (v as Uint8Array).length : t === "utf16" ? (v as string).length * 2 : t === "i16" || t === "u16" ? 2 : t === "u8" ? 1 : 4), 0);
  const out = new Uint8Array(size);
  const view = new DataView(out.buffer);
  let o = 0;
  for (const [t, v] of fields) {
    if (t === "bytes") { out.set(v as Uint8Array, o); o += (v as Uint8Array).length; }
    else if (t === "utf16") for (const ch of v as string) { view.setUint16(o, ch.charCodeAt(0), true); o += 2; }
    else if (t === "i32") { view.setInt32(o, v as number, true); o += 4; }
    else if (t === "u32") { view.setUint32(o, v as number, true); o += 4; }
    else if (t === "f32") { view.setFloat32(o, v as number, true); o += 4; }
    else if (t === "i16") { view.setInt16(o, v as number, true); o += 2; }
    else if (t === "u16") { view.setUint16(o, v as number, true); o += 2; }
    else { out[o] = v as number; o += 1; }
  }
  return out;
}

const i32 = (...ns: number[]): Field[] => ns.map((n) => ["i32", n]);
const u32 = (...ns: number[]): Field[] => ns.map((n) => ["u32", n]);
const i16 = (...ns: number[]): Field[] => ns.map((n) => ["i16", n]);
const f32 = (...ns: number[]): Field[] => ns.map((n) => ["f32", n]);
/** COLORREF: red in the low byte. */
const rgb = (r: number, g: number, b: number) => r | (g << 8) | (b << 16);

/** One record: type, size (padded to 4), body. */
function rec(type: number, body: Field[] = []): Uint8Array {
  const b = pack(body);
  const size = 8 + Math.ceil(b.length / 4) * 4;
  const out = new Uint8Array(size);
  out.set(pack(u32(type, size)), 0);
  out.set(b, 8);
  return out;
}

/** A whole file: 100 x 50 px device bounds, 1 px = 0.25 mm (so the frame is 2500 x 1250 in 0.01 mm). */
function emf(...records: Uint8Array[]): Uint8Array {
  const header = rec(1, [
    ...i32(0, 0, 99, 49), // rclBounds (device px, inclusive)
    ...i32(0, 0, 2500, 1250), // rclFrame (0.01 mm)
    ...u32(0x464d4520, 0x10000, 0, records.length + 2), // signature " EMF", version, bytes, records
    ["u16", 8], ["u16", 0], // handles, reserved
    ...u32(0, 0, 0), // description count / offset, palette entries
    ...i32(400, 200), // szlDevice (px)
    ...i32(100, 50), // szlMillimeters
  ]);
  const all = [header, ...records, rec(14, u32(0, 16, 20))];
  const out = new Uint8Array(all.reduce((n, r) => n + r.length, 0));
  let o = 0;
  for (const r of all) { out.set(r, o); o += r.length; }
  new DataView(out.buffer).setUint32(48, out.length, true);
  return out;
}

const EMR = {
  SETWINDOWEXTEX: 9, SETWINDOWORGEX: 10, SETVIEWPORTEXTEX: 11, SETVIEWPORTORGEX: 12, SETMAPMODE: 17, SETBKMODE: 18,
  SETPOLYFILLMODE: 19, SETTEXTALIGN: 22, SETTEXTCOLOR: 24, MOVETOEX: 27, INTERSECTCLIPRECT: 30, SAVEDC: 33, RESTOREDC: 34,
  SETWORLDTRANSFORM: 35, MODIFYWORLDTRANSFORM: 36, SELECTOBJECT: 37, CREATEPEN: 38, CREATEBRUSHINDIRECT: 39,
  DELETEOBJECT: 40, ELLIPSE: 42, RECTANGLE: 43, LINETO: 54, BEGINPATH: 59, ENDPATH: 60, CLOSEFIGURE: 61, FILLPATH: 62,
  STROKEANDFILLPATH: 63, STROKEPATH: 64, SELECTCLIPPATH: 67, GDICOMMENT: 70, EXTSELECTCLIPRGN: 75, BITBLT: 76,
  STRETCHDIBITS: 81, EXTCREATEFONTINDIRECTW: 82, EXTTEXTOUTW: 84, POLYBEZIER16: 85, POLYGON16: 86, POLYLINE16: 87,
  POLYBEZIERTO16: 88, POLYLINETO16: 89, POLYPOLYGON16: 91, EXTCREATEPEN: 95,
};
const STOCK = 0x80000000;

const brush = (ih: number, color: number, style = 0) => rec(EMR.CREATEBRUSHINDIRECT, u32(ih, style, color, 0));
const pen = (ih: number, style: number, width: number, color: number) => rec(EMR.CREATEPEN, u32(ih, style, width, 0, color));
const select = (ih: number) => rec(EMR.SELECTOBJECT, u32(ih));
const poly16 = (type: number, pts: number[]) => rec(type, [...i32(0, 0, 0, 0), ...u32(pts.length / 2), ...i16(...pts)]);
const font = (ih: number, height: number, face: string, weight = 400, italic = 0) => rec(EMR.EXTCREATEFONTINDIRECTW, [
  ...u32(ih), ...i32(height, 0, 0, 0, weight), ["u8", italic], ["u8", 0], ["u8", 0], ["u8", 0], ["u8", 0], ["u8", 0], ["u8", 0], ["u8", 0],
  ["utf16", face.padEnd(32, "\0")],
]);
/** ExtTextOutW with its string (and optional dx) after the fixed part. */
function textOut(x: number, y: number, text: string, dx?: number[]): Uint8Array {
  const fixed = 8 + 16 + 12 + 8 + 4 + 4 + 4 + 16 + 4; // header, bounds, mode/scales, EMRTEXT
  const strBytes = Math.ceil((text.length * 2) / 4) * 4;
  return rec(EMR.EXTTEXTOUTW, [
    ...i32(0, 0, 0, 0), ...u32(1), ...f32(0, 0),
    ...i32(x, y), ...u32(text.length, fixed, 0), ...i32(0, 0, 0, 0), ...u32(dx ? fixed + strBytes : 0),
    ["utf16", text], ...(text.length % 2 ? [["u16", 0] as Field] : []), ...(dx ? u32(...dx) : []),
  ]);
}

const svgOf = (bytes: Uint8Array) => {
  const s = emfToSvg(bytes);
  expect(s).not.toBeNull();
  return new DOMParser().parseFromString(s!, "image/svg+xml");
};
const paths = (d: Document) => Array.from(d.getElementsByTagName("path"));

describe("isEmf", () => {
  it("knows an EMF by its header record and signature", () => {
    expect(isEmf(emf())).toBe(true);
    expect(isEmf(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0, 0, 0, 0]))).toBe(false);
    expect(isEmf(new Uint8Array(10))).toBe(false);
    expect(emfToSvg(new Uint8Array(100))).toBeNull();
  });
});

describe("emfToSvg", () => {
  it("draws the picture frame in device pixels", () => {
    const svg = svgOf(emf()).documentElement;
    // 2500 x 1250 hundredths of a mm at 4 px per mm.
    expect(svg.getAttribute("viewBox")).toBe("0 0 100 50");
    expect(svg.getAttribute("preserveAspectRatio")).toBe("none");
  });

  it("fills a polygon with the selected brush and strokes it with the selected pen", () => {
    const d = svgOf(emf(brush(1, rgb(255, 0, 0)), select(1), pen(2, 0, 3, rgb(0, 0, 255)), select(2), poly16(EMR.POLYGON16, [0, 0, 10, 0, 10, 10])));
    const [p] = paths(d);
    expect(p.getAttribute("d")).toBe("M0 0L10 0L10 10Z");
    expect(p.getAttribute("fill")).toBe("#ff0000");
    expect(p.getAttribute("stroke")).toBe("#0000ff");
    expect(p.getAttribute("stroke-width")).toBe("3");
  });

  it("defaults to GDI's white brush and black pen; stock null objects draw nothing", () => {
    let [p] = paths(svgOf(emf(poly16(EMR.POLYGON16, [0, 0, 5, 0, 5, 5]))));
    expect([p.getAttribute("fill"), p.getAttribute("stroke")]).toEqual(["#ffffff", "#000000"]);
    [p] = paths(svgOf(emf(select(STOCK | 5), select(STOCK | 8), poly16(EMR.POLYGON16, [0, 0, 5, 0, 5, 5]))));
    expect([p.getAttribute("fill"), p.getAttribute("stroke")]).toEqual(["none", "none"]);
    [p] = paths(svgOf(emf(select(STOCK | 4), poly16(EMR.POLYGON16, [0, 0, 5, 0, 5, 5]))));
    expect(p.getAttribute("fill")).toBe("#000000");
  });

  it("a null-style brush or pen draws nothing", () => {
    const [p] = paths(svgOf(emf(brush(1, 0, 1), select(1), pen(2, 5, 1, 0), select(2), poly16(EMR.POLYGON16, [0, 0, 5, 0, 5, 5]))));
    expect([p.getAttribute("fill"), p.getAttribute("stroke")]).toEqual(["none", "none"]);
  });

  it("fills by the polygon fill mode: alternate is even-odd, winding is nonzero", () => {
    expect(paths(svgOf(emf(poly16(EMR.POLYGON16, [0, 0, 5, 0, 5, 5]))))[0].getAttribute("fill-rule")).toBe("evenodd");
    expect(paths(svgOf(emf(rec(EMR.SETPOLYFILLMODE, u32(2)), poly16(EMR.POLYGON16, [0, 0, 5, 0, 5, 5]))))[0].getAttribute("fill-rule")).toBe("nonzero");
  });

  it("polylines and beziers are stroked, never filled", () => {
    const d = svgOf(emf(brush(1, rgb(255, 0, 0)), select(1), poly16(EMR.POLYLINE16, [0, 0, 10, 10]), poly16(EMR.POLYBEZIER16, [0, 0, 1, 1, 2, 2, 3, 3])));
    const [line, curve] = paths(d);
    expect(line.getAttribute("d")).toBe("M0 0L10 10");
    expect(curve.getAttribute("d")).toBe("M0 0C1 1 2 2 3 3");
    expect([line.getAttribute("fill"), curve.getAttribute("fill")]).toEqual(["none", "none"]);
  });

  it("a poly-polygon is one path of several closed figures", () => {
    const d = svgOf(emf(rec(EMR.POLYPOLYGON16, [...i32(0, 0, 0, 0), ...u32(2, 6, 3, 3), ...i16(0, 0, 4, 0, 4, 4, 10, 10, 14, 10, 14, 14)])));
    expect(paths(d)[0].getAttribute("d")).toBe("M0 0L4 0L4 4ZM10 10L14 10L14 14Z");
  });

  it("MoveTo / LineTo draw from the current position", () => {
    const d = svgOf(emf(rec(EMR.MOVETOEX, i32(2, 3)), rec(EMR.LINETO, i32(8, 9)), rec(EMR.LINETO, i32(1, 1))));
    expect(paths(d).map((p) => p.getAttribute("d"))).toEqual(["M2 3L8 9", "M8 9L1 1"]);
  });

  it("records a path bracket and draws it once on FillPath / StrokePath / StrokeAndFillPath", () => {
    const figure = [
      rec(EMR.BEGINPATH), rec(EMR.MOVETOEX, i32(0, 0)), poly16(EMR.POLYLINETO16, [10, 0, 10, 10]),
      poly16(EMR.POLYBEZIERTO16, [8, 12, 2, 12, 0, 10]), rec(EMR.CLOSEFIGURE), rec(EMR.ENDPATH),
    ];
    const bounds = i32(0, 0, 0, 0);
    for (const [type, fill, stroke] of [[EMR.FILLPATH, "#00ff00", "none"], [EMR.STROKEPATH, "none", "#000000"], [EMR.STROKEANDFILLPATH, "#00ff00", "#000000"]] as const) {
      const d = svgOf(emf(brush(1, rgb(0, 255, 0)), select(1), ...figure, rec(type, bounds)));
      const ps = paths(d);
      expect(ps).toHaveLength(1);
      expect(ps[0].getAttribute("d")).toBe("M0 0L10 0L10 10C8 12 2 12 0 10Z");
      expect([ps[0].getAttribute("fill"), ps[0].getAttribute("stroke")]).toEqual([fill, stroke]);
    }
  });

  it("rectangles and ellipses use the current pen and brush", () => {
    const d = svgOf(emf(rec(EMR.RECTANGLE, i32(1, 2, 11, 22)), rec(EMR.ELLIPSE, i32(0, 0, 20, 10))));
    expect(paths(d)[0].getAttribute("d")).toBe("M1 2L11 2L11 22L1 22Z");
    // Four quarter curves through the box's edge midpoints.
    const ellipse = paths(d)[1].getAttribute("d")!;
    expect(ellipse).toMatch(/^M20 5C/);
    expect(ellipse.match(/C/g)).toHaveLength(4);
    expect(ellipse).toMatch(/ 10 10C/);
    expect(ellipse).toMatch(/ 0 5C/);
    expect(ellipse).toMatch(/ 10 0C/);
    expect(ellipse).toMatch(/ 20 5Z$/);
  });

  it("maps logical units through the window and viewport (anisotropic mapping mode)", () => {
    const d = svgOf(emf(
      rec(EMR.SETMAPMODE, u32(8)),
      rec(EMR.SETWINDOWORGEX, i32(100, 100)), rec(EMR.SETWINDOWEXTEX, i32(1000, 1000)),
      rec(EMR.SETVIEWPORTORGEX, i32(5, 5)), rec(EMR.SETVIEWPORTEXTEX, i32(100, 50)),
      poly16(EMR.POLYLINE16, [100, 100, 1100, 1100]),
    ));
    expect(paths(d)[0].getAttribute("d")).toBe("M5 5L105 55");
  });

  it("a window with a negative extent flips the axis", () => {
    const d = svgOf(emf(
      rec(EMR.SETMAPMODE, u32(8)), rec(EMR.SETWINDOWEXTEX, i32(100, -100)), rec(EMR.SETVIEWPORTEXTEX, i32(100, 100)),
      rec(EMR.SETVIEWPORTORGEX, i32(0, 50)), poly16(EMR.POLYLINE16, [0, 0, 10, 20]),
    ));
    expect(paths(d)[0].getAttribute("d")).toBe("M0 50L10 30");
  });

  it("applies the world transform: set, left and right multiply, reset", () => {
    const xform = (...m: number[]) => f32(...m);
    const line = poly16(EMR.POLYLINE16, [1, 1, 2, 2]);
    const run = (...records: Uint8Array[]) => paths(svgOf(emf(...records, line)))[0].getAttribute("d");
    expect(run(rec(EMR.SETWORLDTRANSFORM, xform(2, 0, 0, 2, 10, 0)))).toBe("M12 2L14 4");
    // Left multiply: the new transform first, then the old one: (p * 3) * 2 + 10.
    expect(run(rec(EMR.SETWORLDTRANSFORM, xform(2, 0, 0, 2, 10, 0)), rec(EMR.MODIFYWORLDTRANSFORM, [...xform(3, 0, 0, 3, 0, 0), ...u32(2)]))).toBe("M16 6L22 12");
    // Right multiply: the old one first, then the new: (p * 2 + 10) * 3.
    expect(run(rec(EMR.SETWORLDTRANSFORM, xform(2, 0, 0, 2, 10, 0)), rec(EMR.MODIFYWORLDTRANSFORM, [...xform(3, 0, 0, 3, 0, 0), ...u32(3)]))).toBe("M36 6L42 12");
    expect(run(rec(EMR.SETWORLDTRANSFORM, xform(2, 0, 0, 2, 10, 0)), rec(EMR.MODIFYWORLDTRANSFORM, [...xform(0, 0, 0, 0, 0, 0), ...u32(1)]))).toBe("M1 1L2 2");
  });

  it("pen widths scale with the transform; a zero-width pen is one pixel", () => {
    const d = svgOf(emf(rec(EMR.SETWORLDTRANSFORM, f32(2, 0, 0, 2, 0, 0)), pen(1, 0, 3, 0), select(1), poly16(EMR.POLYLINE16, [0, 0, 1, 1]),
      pen(2, 0, 0, 0), select(2), poly16(EMR.POLYLINE16, [0, 0, 1, 1])));
    expect(paths(d).map((p) => p.getAttribute("stroke-width"))).toEqual(["6", "1"]);
  });

  it("an extended pen keeps its colour, width, dashes and caps", () => {
    // PS_GEOMETRIC | PS_DASH | PS_ENDCAP_FLAT | PS_JOIN_MITER, width 2, solid brush, blue.
    const ext = rec(EMR.EXTCREATEPEN, u32(1, 0, 0, 0, 0, 0x10000 | 1 | 0x200 | 0x2000, 2, 0, rgb(0, 0, 255), 0, 0));
    const [p] = paths(svgOf(emf(ext, select(1), poly16(EMR.POLYLINE16, [0, 0, 9, 9]))));
    expect(p.getAttribute("stroke")).toBe("#0000ff");
    expect(p.getAttribute("stroke-width")).toBe("2");
    expect(p.getAttribute("stroke-dasharray")).toBe("6 2");
    expect(p.getAttribute("stroke-linecap")).toBe("butt");
    expect(p.getAttribute("stroke-linejoin")).toBe("miter");
  });

  it("SaveDC / RestoreDC bring back the pen, brush and transform", () => {
    const d = svgOf(emf(
      brush(1, rgb(255, 0, 0)), select(1), rec(EMR.SAVEDC),
      brush(2, rgb(0, 255, 0)), select(2), rec(EMR.SETWORLDTRANSFORM, f32(2, 0, 0, 2, 0, 0)), rec(EMR.RESTOREDC, i32(-1)),
      poly16(EMR.POLYGON16, [1, 1, 2, 1, 2, 2]),
    ));
    expect(paths(d)[0].getAttribute("fill")).toBe("#ff0000");
    expect(paths(d)[0].getAttribute("d")).toBe("M1 1L2 1L2 2Z");
  });

  it("a deleted object can't be selected any more; stock objects still can", () => {
    const d = svgOf(emf(brush(1, rgb(255, 0, 0)), rec(EMR.DELETEOBJECT, u32(1)), select(1), poly16(EMR.POLYGON16, [0, 0, 1, 0, 1, 1])));
    expect(paths(d)[0].getAttribute("fill")).toBe("#ffffff");
  });

  it("writes text with its font, size, colour and per-character advances", () => {
    const d = svgOf(emf(font(1, -12, "Arial", 700, 1), select(1), rec(EMR.SETTEXTCOLOR, u32(rgb(0, 128, 0))), textOut(10, 20, "Hi", [7, 5])));
    const t = d.getElementsByTagName("text")[0];
    expect(t.textContent).toBe("Hi");
    expect(t.getAttribute("font-size")).toBe("12");
    expect(t.getAttribute("font-family")).toContain("Arial");
    expect(t.getAttribute("font-weight")).toBe("700");
    expect(t.getAttribute("font-style")).toBe("italic");
    expect(t.getAttribute("fill")).toBe("#008000");
    expect(t.getAttribute("x")).toBe("0 7");
    expect(t.getAttribute("transform")).toMatch(/translate\(10 20\)/);
    expect(t.getAttribute("xml:space")).toBe("preserve");
  });

  it("draws Symbol-font text as Unicode Greek and maths in a serif face", () => {
    const t = svgOf(emf(font(1, -12, "Symbol"), select(1), textOut(0, 0, "åa"))).getElementsByTagName("text")[0];
    expect(t.textContent).toBe("∑α");
    expect(t.getAttribute("font-family")).not.toContain("Symbol");
    expect(t.getAttribute("font-family")).toContain("serif");
  });

  it("draws Wingdings text through the same look-alikes as bullets", () => {
    const t = svgOf(emf(font(1, -12, "Wingdings"), select(1), textOut(0, 0, "ü"))).getElementsByTagName("text")[0];
    expect(t.textContent).toBe("✓");
  });

  it("escapes text for XML and keeps the string's spaces", () => {
    const t = svgOf(emf(textOut(0, 0, "a<&> b"))).getElementsByTagName("text")[0];
    expect(t.textContent).toBe("a<&> b");
  });

  it("aligns text: the top of the text at the point by default, centred / right / baseline when asked", () => {
    const at = (align: number) => {
      const t = svgOf(emf(font(1, -10, "Arial"), select(1), rec(EMR.SETTEXTALIGN, u32(align)), textOut(50, 20, "abcd", [10, 10, 10, 10]))).getElementsByTagName("text")[0];
      return [t.getAttribute("x"), t.getAttribute("y")];
    };
    const top = at(0)[1]!;
    expect(Number(top)).toBeGreaterThan(5);
    expect(at(6)[0]).toBe("-20 -10 0 10"); // TA_CENTER
    expect(at(2)[0]).toBe("-40 -30 -20 -10"); // TA_RIGHT
    expect(at(24)[1]).toBe("0"); // TA_BASELINE
    expect(Number(at(8)[1])).toBeLessThan(0); // TA_BOTTOM
  });

  it("text under a flipped mapping is still drawn the right way up", () => {
    const t = svgOf(emf(rec(EMR.SETMAPMODE, u32(8)), rec(EMR.SETWINDOWEXTEX, i32(100, -100)), rec(EMR.SETVIEWPORTEXTEX, i32(100, 100)),
      font(1, -10, "Arial"), select(1), textOut(0, 0, "up"))).getElementsByTagName("text")[0];
    expect(t.getAttribute("transform")).toMatch(/scale\(1 -1\)/);
  });

  it("a font with a positive height (cell height) draws a little smaller than its cell", () => {
    const t = svgOf(emf(font(1, 20, "Arial"), select(1), textOut(0, 0, "x"))).getElementsByTagName("text")[0];
    expect(Number(t.getAttribute("font-size"))).toBeLessThan(20);
    expect(Number(t.getAttribute("font-size"))).toBeGreaterThan(14);
  });

  it("draws StretchDIBits as a BMP picture stretched over its destination", () => {
    // A 1 x 1, 24-bit DIB: BITMAPINFOHEADER + one padded pixel.
    const bmi = pack([...u32(40), ...i32(1, 1), ["u16", 1], ["u16", 24], ...u32(0, 4, 0, 0, 0, 0)]);
    const bits = new Uint8Array([0, 0, 255, 0]);
    const fixed = 80;
    const d = svgOf(emf(rec(EMR.STRETCHDIBITS, [
      ...i32(0, 0, 0, 0), ...i32(5, 6, 0, 0, 1, 1), ...u32(fixed, bmi.length, fixed + bmi.length, bits.length, 0, 0xcc0020), ...i32(20, 10),
      ["bytes", bmi], ["bytes", bits],
    ])));
    const img = d.getElementsByTagName("image")[0];
    const href = img.getAttribute("href")!;
    expect(href).toMatch(/^data:image\/bmp;base64,/);
    const raw = atob(href.split(",")[1]);
    expect(raw.slice(0, 2)).toBe("BM");
    expect(raw.length).toBe(14 + 40 + 4);
    // File header's pixel offset = 14 + header size.
    expect(raw.charCodeAt(10)).toBe(54);
    const box = img.parentElement!;
    expect([box.getAttribute("x"), box.getAttribute("y"), box.getAttribute("width"), box.getAttribute("height")]).toEqual(["5", "6", "20", "10"]);
    expect(box.getAttribute("viewBox")).toBe("0 0 1 1");
  });

  it("a BitBlt with no bitmap paints its rectangle with the brush (PATCOPY)", () => {
    const d = svgOf(emf(brush(1, rgb(1, 2, 3)), select(1), rec(EMR.BITBLT, [
      ...i32(0, 0, 0, 0), ...i32(2, 3, 10, 4), ...u32(0x00f00021), ...i32(0, 0), ...f32(1, 0, 0, 1, 0, 0), ...u32(0, 0, 0, 0, 0, 0),
    ])));
    const [p] = paths(d);
    expect(p.getAttribute("d")).toBe("M2 3L12 3L12 7L2 7Z");
    expect(p.getAttribute("fill")).toBe("#010203");
    expect(p.getAttribute("stroke")).toBe("none");
  });

  it("clips to IntersectClipRect, to a selected path, and drops the clip on an empty ExtSelectClipRgn", () => {
    const shape = poly16(EMR.POLYGON16, [0, 0, 5, 0, 5, 5]);
    const d = svgOf(emf(
      rec(EMR.INTERSECTCLIPRECT, i32(0, 0, 50, 25)), shape,
      rec(EMR.BEGINPATH), rec(EMR.RECTANGLE, i32(1, 1, 9, 9)), rec(EMR.ENDPATH), rec(EMR.SELECTCLIPPATH, u32(1)), shape,
      rec(EMR.EXTSELECTCLIPRGN, u32(0, 5)), shape,
    ));
    const [a, b, c] = paths(d).filter((p) => !p.closest("clipPath"));
    const clipA = a.parentElement!.getAttribute("clip-path");
    expect(clipA).toMatch(/^url\(#/);
    const clipB = b.parentElement!.getAttribute("clip-path");
    expect(clipB).toMatch(/^url\(#/);
    expect(clipB).not.toBe(clipA);
    // The path clip is AND-ed with the rectangle: the new clipPath is itself clipped by the old one.
    const idB = /#([^)]+)/.exec(clipB!)![1];
    expect(d.getElementById(idB)!.getAttribute("clip-path")).toBe(clipA);
    expect(c.parentElement!.getAttribute("clip-path")).toBeNull();
    // A path used as a clip isn't drawn.
    expect(paths(d).filter((p) => !p.closest("clipPath"))).toHaveLength(3);
  });

  it("skips comments (EMF+ records), unknown records and stops at EOF", () => {
    const plus = rec(EMR.GDICOMMENT, [...u32(8), ["bytes", new TextEncoder().encode("EMF+")], ...u32(0)]);
    const d = svgOf(emf(plus, rec(250, u32(1, 2, 3)), poly16(EMR.POLYLINE16, [0, 0, 1, 1])));
    expect(paths(d)).toHaveLength(1);
  });

  it("doesn't throw on a file cut short or a record with a bad size", () => {
    const whole = emf(poly16(EMR.POLYLINE16, [0, 0, 1, 1]), poly16(EMR.POLYLINE16, [0, 0, 2, 2]));
    expect(() => emfToSvg(whole.slice(0, whole.length - 30))).not.toThrow();
    const bad = emf(poly16(EMR.POLYLINE16, [0, 0, 1, 1]));
    new DataView(bad.buffer).setUint32(88 + 4, 3, true); // the first record after the 88-byte header gets size 3
    expect(() => emfToSvg(bad)).not.toThrow();
    // A point count larger than the record is ignored rather than read past it.
    const lying = rec(EMR.POLYLINE16, [...i32(0, 0, 0, 0), ...u32(1000), ...i16(0, 0, 1, 1)]);
    expect(() => emfToSvg(emf(lying))).not.toThrow();
  });
});

describe("displayPicture", () => {
  it("turns an EMF part into SVG and passes browser formats through", () => {
    const e = displayPicture(emf(poly16(EMR.POLYLINE16, [0, 0, 1, 1])), "ppt/media/image2.EMF")!;
    expect(e.mime).toBe("image/svg+xml");
    expect(new TextDecoder().decode(e.bytes)).toMatch(/^<svg /);
    const png = new Uint8Array([0x89, 0x50]);
    expect(displayPicture(png, "word/media/a.png")).toEqual({ mime: "image/png", bytes: png });
    expect(displayPicture(png, "xl/media/a.jpeg")!.mime).toBe("image/jpeg");
  });

  it("has nothing for formats the browser can't draw, or an .emf that isn't one", () => {
    expect(displayPicture(new Uint8Array(4), "ppt/media/a.wmf")).toBeNull();
    expect(displayPicture(new Uint8Array(4), "ppt/media/a.tiff")).toBeNull();
    expect(displayPicture(new Uint8Array(200), "ppt/media/a.emf")).toBeNull();
  });
});
