/**
 * Enhanced Metafile (EMF) -> SVG, so pictures Office saved as EMF (Visio drawings, OLE object previews) can be
 * drawn by the browser, which can't show EMF itself.
 *
 * Only the GDI records are drawn. EMF+ records live inside GDI comments and are skipped: Office writes "dual" files
 * whose GDI records are a complete drawing on their own. An EMF+-only file comes out blank.
 * zq: no raster ops beyond copying, no hatched / pattern brushes (drawn solid), no glyph-index text, no regions
 * other than clip rectangles, and text metrics are approximate (ascent 0.9 em). Upgrade: draw EMF+ when a file
 * has no GDI drawing.
 */
import { fontStack } from "../../core/utils/fonts";
import { IMAGE_MIME } from "../../core/utils/images";
import { isSymbolFont, symbolText } from "../../core/utils/symbol-fonts";

/** [a b c d e f]: x' = a x + c y + e, y' = b x + d y + f (SVG's matrix order). */
type Matrix = [number, number, number, number, number, number];
const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];

/** Apply `first`, then `then`. */
const compose = (first: Matrix, then: Matrix): Matrix => [
  first[0] * then[0] + first[1] * then[2],
  first[0] * then[1] + first[1] * then[3],
  first[2] * then[0] + first[3] * then[2],
  first[2] * then[1] + first[3] * then[3],
  first[4] * then[0] + first[5] * then[2] + then[4],
  first[4] * then[1] + first[5] * then[3] + then[5],
];

interface Pen { style: number; width: number; color: string; cosmetic: boolean; dashes?: number[] }
interface Brush { style: number; color: string }
interface Font { height: number; weight: number; italic: boolean; underline: boolean; strike: boolean; face: string; escapement: number }
type GdiObject = { pen: Pen } | { brush: Brush } | { font: Font };

interface DcState {
  pen: Pen;
  brush: Brush;
  font: Font;
  textColor: string;
  textAlign: number;
  fillRule: "evenodd" | "nonzero";
  world: Matrix;
  mapMode: number;
  winOrg: [number, number];
  winExt: [number, number];
  vpOrg: [number, number];
  vpExt: [number, number];
  /** Id of the clipPath in force, or null. */
  clip: string | null;
  pos: [number, number];
}

const PS_NULL = 5;
const BS_NULL = 1;
const TA_RIGHT = 2;
const TA_CENTER = 6;
const TA_BOTTOM = 8;
const TA_BASELINE = 24;
const RGN_AND = 1;
const RGN_COPY = 5;

const STOCK_OBJECTS: Record<number, GdiObject> = {
  0: { brush: { style: 0, color: "#ffffff" } },
  1: { brush: { style: 0, color: "#c0c0c0" } },
  2: { brush: { style: 0, color: "#808080" } },
  3: { brush: { style: 0, color: "#404040" } },
  4: { brush: { style: 0, color: "#000000" } },
  5: { brush: { style: BS_NULL, color: "#000000" } },
  6: { pen: { style: 0, width: 0, color: "#ffffff", cosmetic: true } },
  7: { pen: { style: 0, width: 0, color: "#000000", cosmetic: true } },
  8: { pen: { style: PS_NULL, width: 0, color: "#000000", cosmetic: true } },
};
const DEFAULT_FONT: Font = { height: -12, weight: 400, italic: false, underline: false, strike: false, face: "Arial", escapement: 0 };

const hex = (n: number) => n.toString(16).padStart(2, "0");
/** COLORREF (red in the low byte). */
const colorRef = (v: number) => `#${hex(v & 0xff)}${hex((v >> 8) & 0xff)}${hex((v >> 16) & 0xff)}`;
const fmt = (n: number) => String(Math.round(n * 1000) / 1000).replace(/^-0$/, "0");
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** True for an EMF: its first record is the header (type 1) with the " EMF" signature. */
export function isEmf(bytes: Uint8Array): boolean {
  if (bytes.length < 88) return false;
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return v.getUint32(0, true) === 1 && v.getUint32(40, true) === 0x464d4520;
}

/** The picture as an SVG document (null when `bytes` isn't an EMF). Never throws on a damaged file: it draws what it read. */
export function emfToSvg(bytes: Uint8Array): string | null {
  if (!isEmf(bytes)) return null;
  return new EmfRenderer(bytes).render();
}

class EmfRenderer {
  private v: DataView;
  private objects = new Map<number, GdiObject>();
  private saved: DcState[] = [];
  private dc: DcState;
  private defs: string[] = [];
  private body: string[] = [];
  /** Clip id of the open <g>, or null when drawing straight into the root. */
  private openClip: string | null = null;
  private clipCount = 0;
  /** Path being recorded between BeginPath and EndPath (device coordinates), or the last one recorded. */
  private recording = false;
  private path: string[] = [];
  private pxPerMm: [number, number] = [96 / 25.4, 96 / 25.4];

  constructor(private bytes: Uint8Array) {
    this.v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    this.dc = {
      pen: (STOCK_OBJECTS[7] as { pen: Pen }).pen,
      brush: (STOCK_OBJECTS[0] as { brush: Brush }).brush,
      font: DEFAULT_FONT,
      textColor: "#000000",
      textAlign: 0,
      fillRule: "evenodd",
      world: IDENTITY,
      mapMode: 1,
      winOrg: [0, 0],
      winExt: [1, 1],
      vpOrg: [0, 0],
      vpExt: [1, 1],
      clip: null,
      pos: [0, 0],
    };
  }

  render(): string {
    const v = this.v;
    // Header: rclFrame in 0.01 mm, and the reference device's size in pixels and millimetres.
    const frame = [v.getInt32(24, true), v.getInt32(28, true), v.getInt32(32, true), v.getInt32(36, true)];
    const devPx = [v.getInt32(72, true), v.getInt32(76, true)];
    const devMm = [v.getInt32(80, true), v.getInt32(84, true)];
    if (devPx[0] > 0 && devPx[1] > 0 && devMm[0] > 0 && devMm[1] > 0) this.pxPerMm = [devPx[0] / devMm[0], devPx[1] / devMm[1]];
    const box = [frame[0] / 100 * this.pxPerMm[0], frame[1] / 100 * this.pxPerMm[1], frame[2] / 100 * this.pxPerMm[0], frame[3] / 100 * this.pxPerMm[1]];
    let w = box[2] - box[0];
    let h = box[3] - box[1];
    if (!(w > 0) || !(h > 0)) {
      // No frame: fall back to the bounds in device pixels (inclusive).
      box[0] = v.getInt32(8, true);
      box[1] = v.getInt32(12, true);
      w = v.getInt32(16, true) - box[0] + 1;
      h = v.getInt32(20, true) - box[1] + 1;
    }

    let o = 0;
    while (o + 8 <= this.bytes.length) {
      const type = v.getUint32(o, true);
      const size = v.getUint32(o + 4, true);
      if (size < 8 || size % 4 || o + size > this.bytes.length) break;
      if (type === 14) break; // EOF
      try {
        this.record(type, o, size);
      } catch {
        // A record that lies about its contents: skip it and keep the rest of the picture.
      }
      o += size;
    }
    this.closeGroup();
    return `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" viewBox="${fmt(box[0])} ${fmt(box[1])} ${fmt(w)} ${fmt(h)}" ` +
      `width="${fmt(w)}" height="${fmt(h)}" preserveAspectRatio="none" overflow="hidden">` +
      `${this.defs.length ? `<defs>${this.defs.join("")}</defs>` : ""}${this.body.join("")}</svg>`;
  }

  // -------------------------------------------------------------------------
  // Reading helpers (offsets relative to the record start)
  // -------------------------------------------------------------------------

  private i32 = (o: number) => this.v.getInt32(o, true);
  private u32 = (o: number) => this.v.getUint32(o, true);
  private f32 = (o: number) => this.v.getFloat32(o, true);

  /** `count` points from `at`, 16 or 32 bit, kept inside the record. */
  private points(at: number, count: number, end: number, small: boolean): [number, number][] {
    const step = small ? 4 : 8;
    const n = Math.max(0, Math.min(count, Math.floor((end - at) / step)));
    const out: [number, number][] = [];
    for (let i = 0; i < n; i++) {
      const p = at + i * step;
      out.push(small ? [this.v.getInt16(p, true), this.v.getInt16(p + 2, true)] : [this.i32(p), this.i32(p + 4)]);
    }
    return out;
  }

  // -------------------------------------------------------------------------
  // Coordinates
  // -------------------------------------------------------------------------

  /** Page space -> device pixels from the mapping mode, window and viewport. */
  private pageToDevice(): Matrix {
    const dc = this.dc;
    let sx = 1;
    let sy = 1;
    switch (dc.mapMode) {
      case 2: [sx, sy] = [this.pxPerMm[0] / 10, -this.pxPerMm[1] / 10]; break; // LOMETRIC
      case 3: [sx, sy] = [this.pxPerMm[0] / 100, -this.pxPerMm[1] / 100]; break; // HIMETRIC
      case 4: [sx, sy] = [this.pxPerMm[0] * 0.254, -this.pxPerMm[1] * 0.254]; break; // LOENGLISH
      case 5: [sx, sy] = [this.pxPerMm[0] * 0.0254, -this.pxPerMm[1] * 0.0254]; break; // HIENGLISH
      case 6: [sx, sy] = [this.pxPerMm[0] * 25.4 / 1440, -this.pxPerMm[1] * 25.4 / 1440]; break; // TWIPS
      case 7: // ISOTROPIC: the smaller scale on both axes, signs kept
      case 8: { // ANISOTROPIC
        sx = dc.winExt[0] ? dc.vpExt[0] / dc.winExt[0] : 1;
        sy = dc.winExt[1] ? dc.vpExt[1] / dc.winExt[1] : 1;
        if (dc.mapMode === 7) {
          const m = Math.min(Math.abs(sx), Math.abs(sy));
          [sx, sy] = [Math.sign(sx) * m, Math.sign(sy) * m];
        }
        break;
      }
    }
    return [sx, 0, 0, sy, dc.vpOrg[0] - dc.winOrg[0] * sx, dc.vpOrg[1] - dc.winOrg[1] * sy];
  }

  /** Logical -> device. */
  private matrix(): Matrix {
    return compose(this.dc.world, this.pageToDevice());
  }

  private pt(m: Matrix, [x, y]: [number, number]): string {
    return `${fmt(m[0] * x + m[2] * y + m[4])} ${fmt(m[1] * x + m[3] * y + m[5])}`;
  }

  private scaleOf(m: Matrix): number {
    return Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2])) || 1;
  }

  // -------------------------------------------------------------------------
  // Output
  // -------------------------------------------------------------------------

  private emit(el: string): void {
    const clip = this.dc.clip;
    if (clip !== this.openClip) {
      this.closeGroup();
      if (clip) this.body.push(`<g clip-path="url(#${clip})">`);
      this.openClip = clip;
    }
    this.body.push(el);
  }

  private closeGroup(): void {
    if (this.openClip) this.body.push("</g>");
    this.openClip = null;
  }

  private fillAttrs(fill: boolean): string {
    const b = this.dc.brush;
    if (!fill || b.style === BS_NULL) return `fill="none"`;
    return `fill="${b.color}" fill-rule="${this.dc.fillRule}"`;
  }

  private strokeAttrs(stroke: boolean): string {
    const p = this.dc.pen;
    if (!stroke || (p.style & 0xf) === PS_NULL) return `stroke="none"`;
    const width = p.cosmetic || p.width === 0 ? 1 : p.width * this.scaleOf(this.matrix());
    const style = p.style & 0xf;
    const unit = Math.max(width, 1);
    const dashes = style === 1 ? [3, 1] : style === 2 ? [1, 1] : style === 3 ? [3, 1, 1, 1] : style === 4 ? [3, 1, 1, 1, 1, 1] : style === 7 && p.dashes?.length ? p.dashes : null;
    const cap = (p.style & 0xf00) === 0x100 ? "square" : (p.style & 0xf00) === 0x200 ? "butt" : "round";
    const join = (p.style & 0xf000) === 0x1000 ? "bevel" : (p.style & 0xf000) === 0x2000 ? "miter" : "round";
    return `stroke="${p.color}" stroke-width="${fmt(width)}"` +
      (dashes ? ` stroke-dasharray="${dashes.map((d) => fmt(style === 7 ? d * this.scaleOf(this.matrix()) : d * unit)).join(" ")}"` : "") +
      ` stroke-linecap="${cap}" stroke-linejoin="${join}"`;
  }

  private draw(d: string, fill: boolean, stroke: boolean): void {
    if (!d) return;
    this.emit(`<path d="${d}" ${this.fillAttrs(fill)} ${this.strokeAttrs(stroke)}/>`);
  }

  /** A drawing op: recorded into the path inside a bracket, drawn now outside one. */
  private shape(d: string, fill: boolean, stroke: boolean): void {
    if (this.recording) this.path.push(d);
    else this.draw(d, fill, stroke);
  }

  private polyD(m: Matrix, pts: [number, number][], close: boolean): string {
    if (!pts.length) return "";
    return `M${pts.map((p) => this.pt(m, p)).join("L")}${close ? "Z" : ""}`;
  }

  private bezierD(m: Matrix, pts: [number, number][]): string {
    let d = "";
    for (let i = 0; i + 2 < pts.length; i += 3) d += `C${this.pt(m, pts[i])} ${this.pt(m, pts[i + 1])} ${this.pt(m, pts[i + 2])}`;
    return d;
  }

  private rectD(m: Matrix, l: number, t: number, r: number, b: number): string {
    return this.polyD(m, [[l, t], [r, t], [r, b], [l, b]], true);
  }

  private ellipseD(m: Matrix, l: number, t: number, r: number, b: number): string {
    const cx = (l + r) / 2;
    const cy = (t + b) / 2;
    const rx = (r - l) / 2;
    const ry = (b - t) / 2;
    const k = 0.5522847498;
    const P = (x: number, y: number) => this.pt(m, [x, y]);
    return `M${P(cx + rx, cy)}` +
      `C${P(cx + rx, cy + ry * k)} ${P(cx + rx * k, cy + ry)} ${P(cx, cy + ry)}` +
      `C${P(cx - rx * k, cy + ry)} ${P(cx - rx, cy + ry * k)} ${P(cx - rx, cy)}` +
      `C${P(cx - rx, cy - ry * k)} ${P(cx - rx * k, cy - ry)} ${P(cx, cy - ry)}` +
      `C${P(cx + rx * k, cy - ry)} ${P(cx + rx, cy - ry * k)} ${P(cx + rx, cy)}Z`;
  }

  /** A new clipPath holding `d` (device coordinates), intersected with the current clip when `and`. */
  private setClip(d: string, mode: number): void {
    if (mode === RGN_COPY && !d) {
      this.dc.clip = null;
      return;
    }
    if (!d) return;
    const id = `emf-clip-${++this.clipCount}`;
    const outer = mode === RGN_AND && this.dc.clip ? ` clip-path="url(#${this.dc.clip})"` : "";
    this.defs.push(`<clipPath id="${id}" clipPathUnits="userSpaceOnUse"${outer}><path d="${d}"/></clipPath>`);
    this.dc.clip = id;
  }

  // -------------------------------------------------------------------------
  // Records
  // -------------------------------------------------------------------------

  private record(type: number, o: number, size: number): void {
    const end = o + size;
    const dc = this.dc;
    switch (type) {
      // Polygons, polylines and beziers: 32-bit (2-6) and 16-bit (85-89) points.
      case 2: case 85: case 3: case 86: case 4: case 87: case 5: case 88: case 6: case 89: {
        const small = type >= 85;
        const kind = small ? type - 83 : type; // 2 bezier, 3 polygon, 4 polyline, 5 bezierTo, 6 polylineTo
        const pts = this.points(o + 28, this.u32(o + 24), end, small);
        const m = this.matrix();
        if (kind === 3) this.shape(this.polyD(m, pts, true), true, true);
        else if (kind === 4) this.shape(this.polyD(m, pts, false), false, true);
        else if (kind === 2) {
          if (pts.length) this.shape(`M${this.pt(m, pts[0])}${this.bezierD(m, pts.slice(1))}`, false, true);
        } else if (pts.length) {
          // ...To: from the current position, which moves to the last point.
          const d = kind === 5 ? this.bezierD(m, pts) : `L${pts.map((p) => this.pt(m, p)).join("L")}`;
          if (this.recording) this.path.push(d);
          else this.draw(`M${this.pt(m, dc.pos)}${d}`, false, true);
          dc.pos = pts[pts.length - 1];
        }
        break;
      }
      case 7: case 90: case 8: case 91: { // POLYPOLYLINE, POLYPOLYGON (32 / 16 bit)
        const small = type >= 90;
        const closed = type === 8 || type === 91;
        const n = this.u32(o + 24);
        const counts: number[] = [];
        for (let i = 0; i < n && o + 32 + i * 4 + 4 <= end; i++) counts.push(this.u32(o + 32 + i * 4));
        let at = o + 32 + n * 4;
        const m = this.matrix();
        let d = "";
        for (const c of counts) {
          d += this.polyD(m, this.points(at, c, end, small), closed);
          at += c * (small ? 4 : 8);
        }
        this.shape(d, closed, true);
        break;
      }
      case 27: // MOVETOEX
        dc.pos = [this.i32(o + 8), this.i32(o + 12)];
        if (this.recording) this.path.push(`M${this.pt(this.matrix(), dc.pos)}`);
        break;
      case 54: { // LINETO
        const to: [number, number] = [this.i32(o + 8), this.i32(o + 12)];
        const m = this.matrix();
        if (this.recording) this.path.push(`L${this.pt(m, to)}`);
        else this.draw(`M${this.pt(m, dc.pos)}L${this.pt(m, to)}`, false, true);
        dc.pos = to;
        break;
      }
      case 43: // RECTANGLE
        this.shape(this.rectD(this.matrix(), this.i32(o + 8), this.i32(o + 12), this.i32(o + 16), this.i32(o + 20)), true, true);
        break;
      case 42: // ELLIPSE
        this.shape(this.ellipseD(this.matrix(), this.i32(o + 8), this.i32(o + 12), this.i32(o + 16), this.i32(o + 20)), true, true);
        break;
      case 44: { // ROUNDRECT
        const [l, t, r, b] = [this.i32(o + 8), this.i32(o + 12), this.i32(o + 16), this.i32(o + 20)];
        const rx = Math.min(Math.abs(this.i32(o + 24)) / 2, Math.abs(r - l) / 2);
        const ry = Math.min(Math.abs(this.i32(o + 28)) / 2, Math.abs(b - t) / 2);
        const m = this.matrix();
        const k = 0.5522847498;
        const P = (x: number, y: number) => this.pt(m, [x, y]);
        this.shape(`M${P(l + rx, t)}L${P(r - rx, t)}C${P(r - rx + rx * k, t)} ${P(r, t + ry - ry * k)} ${P(r, t + ry)}` +
          `L${P(r, b - ry)}C${P(r, b - ry + ry * k)} ${P(r - rx + rx * k, b)} ${P(r - rx, b)}` +
          `L${P(l + rx, b)}C${P(l + rx - rx * k, b)} ${P(l, b - ry + ry * k)} ${P(l, b - ry)}` +
          `L${P(l, t + ry)}C${P(l, t + ry - ry * k)} ${P(l + rx - rx * k, t)} ${P(l + rx, t)}Z`, true, true);
        break;
      }

      // Path brackets.
      case 59: // BEGINPATH
        this.recording = true;
        this.path = [];
        break;
      case 60: // ENDPATH
        this.recording = false;
        break;
      case 61: // CLOSEFIGURE
        if (this.recording) this.path.push("Z");
        break;
      case 68: // ABORTPATH
        this.recording = false;
        this.path = [];
        break;
      case 62: case 63: case 64: { // FILLPATH, STROKEANDFILLPATH, STROKEPATH
        this.recording = false;
        this.draw(this.path.join(""), type !== 64, type !== 62);
        this.path = [];
        break;
      }
      case 67: // SELECTCLIPPATH
        this.recording = false;
        this.setClip(this.path.join(""), this.u32(o + 8));
        this.path = [];
        break;

      // Clipping.
      case 30: // INTERSECTCLIPRECT (logical)
        this.setClip(this.rectD(this.matrix(), this.i32(o + 8), this.i32(o + 12), this.i32(o + 16), this.i32(o + 20)), RGN_AND);
        break;
      case 75: { // EXTSELECTCLIPRGN: rectangles in device units
        const cb = this.u32(o + 8);
        const mode = this.u32(o + 12);
        if (!cb) {
          if (mode === RGN_COPY) this.setClip("", RGN_COPY);
          break;
        }
        const n = this.u32(o + 16 + 8);
        let d = "";
        for (let i = 0; i < n && o + 48 + i * 16 + 16 <= end; i++) {
          const r = o + 48 + i * 16;
          d += this.rectD(IDENTITY, this.i32(r), this.i32(r + 4), this.i32(r + 8), this.i32(r + 12));
        }
        this.setClip(d, mode === RGN_COPY ? RGN_COPY : RGN_AND);
        break;
      }

      // State.
      case 9: dc.winExt = [this.i32(o + 8), this.i32(o + 12)]; break;
      case 10: dc.winOrg = [this.i32(o + 8), this.i32(o + 12)]; break;
      case 11: dc.vpExt = [this.i32(o + 8), this.i32(o + 12)]; break;
      case 12: dc.vpOrg = [this.i32(o + 8), this.i32(o + 12)]; break;
      case 17: dc.mapMode = this.u32(o + 8); break;
      case 19: dc.fillRule = this.u32(o + 8) === 2 ? "nonzero" : "evenodd"; break;
      case 22: dc.textAlign = this.u32(o + 8); break;
      case 24: dc.textColor = colorRef(this.u32(o + 8)); break;
      case 35: dc.world = this.xform(o + 8); break;
      case 36: {
        const x = this.xform(o + 8);
        const mode = this.u32(o + 32);
        if (mode === 1) dc.world = IDENTITY;
        else if (mode === 2) dc.world = compose(x, dc.world);
        else if (mode === 3) dc.world = compose(dc.world, x);
        else if (mode === 4) dc.world = x;
        break;
      }
      case 33: // SAVEDC
        this.saved.push({ ...dc });
        break;
      case 34: { // RESTOREDC: negative = relative to the top, positive = an absolute level
        const rel = this.i32(o + 8);
        const index = rel < 0 ? this.saved.length + rel : rel - 1;
        if (index >= 0 && index < this.saved.length) {
          this.dc = this.saved[index];
          this.saved.length = index;
        }
        break;
      }

      // Objects.
      case 37: { // SELECTOBJECT
        const ih = this.u32(o + 8);
        const obj = ih & 0x80000000 ? STOCK_OBJECTS[ih & 0x7fffffff] : this.objects.get(ih);
        if (!obj) break;
        if ("pen" in obj) dc.pen = obj.pen;
        else if ("brush" in obj) dc.brush = obj.brush;
        else dc.font = obj.font;
        break;
      }
      case 40: this.objects.delete(this.u32(o + 8)); break;
      case 38: // CREATEPEN
        this.objects.set(this.u32(o + 8), { pen: { style: this.u32(o + 12), width: this.i32(o + 16), color: colorRef(this.u32(o + 24)), cosmetic: false } });
        break;
      case 95: { // EXTCREATEPEN
        const style = this.u32(o + 28);
        const n = this.u32(o + 48);
        const dashes: number[] = [];
        for (let i = 0; i < n && o + 52 + i * 4 + 4 <= end; i++) dashes.push(this.u32(o + 52 + i * 4));
        // A pen with a null brush draws nothing.
        const brushStyle = this.u32(o + 36);
        this.objects.set(this.u32(o + 8), {
          pen: { style: brushStyle === BS_NULL ? PS_NULL : style, width: this.u32(o + 32), color: colorRef(this.u32(o + 40)), cosmetic: !(style & 0x10000), dashes },
        });
        break;
      }
      case 39: // CREATEBRUSHINDIRECT
        this.objects.set(this.u32(o + 8), { brush: { style: this.u32(o + 12), color: colorRef(this.u32(o + 16)) } });
        break;
      case 82: { // EXTCREATEFONTINDIRECTW: LOGFONTW at +12
        const f = o + 12;
        let face = "";
        for (let i = 0; i < 32 && f + 28 + i * 2 + 2 <= end; i++) {
          const c = this.v.getUint16(f + 28 + i * 2, true);
          if (!c) break;
          face += String.fromCharCode(c);
        }
        this.objects.set(this.u32(o + 8), {
          font: {
            height: this.i32(f), escapement: this.i32(f + 8), weight: this.i32(f + 16),
            italic: !!this.bytes[f + 20], underline: !!this.bytes[f + 21], strike: !!this.bytes[f + 22], face: face || "Arial",
          },
        });
        break;
      }

      // Text and pictures.
      case 84: this.text(o, end); break;
      case 81: this.stretchDib(o, end); break;
      case 76: this.bitBlt(o, end); break;
      default: break; // comments (EMF+), palettes, ICM, modes we don't draw
    }
  }

  private xform(at: number): Matrix {
    return [this.f32(at), this.f32(at + 4), this.f32(at + 8), this.f32(at + 12), this.f32(at + 16), this.f32(at + 20)];
  }

  private text(o: number, end: number): void {
    const dc = this.dc;
    const x = this.i32(o + 36);
    const y = this.i32(o + 40);
    const n = this.u32(o + 44);
    const offString = this.u32(o + 48);
    const options = this.u32(o + 52);
    const offDx = this.u32(o + 72);
    if (options & 0x10) return; // ETO_GLYPH_INDEX: glyph numbers, not characters
    let str = "";
    for (let i = 0; i < n && o + offString + i * 2 + 2 <= end; i++) str += String.fromCharCode(this.v.getUint16(o + offString + i * 2, true));
    if (!str) return;
    // Symbol / Wingdings text: Unicode look-alikes, in a face the browser has (Symbol is a Times-like serif).
    const symbolic = isSymbolFont(dc.font.face);
    if (symbolic) str = symbolText(str, dc.font.face);
    const dx: number[] = [];
    if (offDx) for (let i = 0; i < str.length && o + offDx + i * 4 + 4 <= end; i++) dx.push(this.i32(o + offDx + i * 4));

    const font = dc.font;
    // A negative height is the em size; a positive one is the cell (em + internal leading).
    const size = font.height < 0 ? -font.height : font.height > 0 ? font.height * 0.83 : 12;
    const total = dx.reduce((a, b) => a + b, 0);
    const align = dc.textAlign;
    const shift = (align & TA_CENTER) === TA_CENTER ? -total / 2 : align & TA_RIGHT ? -total : 0;
    const xs: number[] = [];
    let at = shift;
    for (const d of dx) {
      xs.push(at);
      at += d;
    }
    const anchor = dx.length ? "start" : (align & TA_CENTER) === TA_CENTER ? "middle" : align & TA_RIGHT ? "end" : "start";
    const baseline = (align & TA_BASELINE) === TA_BASELINE ? 0 : align & TA_BOTTOM ? -size * 0.21 : size * 0.9;

    const m = this.matrix();
    // Draw upright even when the mapping flips the y axis (y up), as GDI does.
    const flipped = m[0] * m[3] - m[1] * m[2] < 0;
    const parts = [`matrix(${m.map(fmt).join(" ")})`, `translate(${fmt(x)} ${fmt(y)})`];
    if (flipped) parts.push("scale(1 -1)");
    if (font.escapement) parts.push(`rotate(${fmt(-font.escapement / 10)})`);
    const deco = [font.underline && "underline", font.strike && "line-through"].filter(Boolean).join(" ");
    this.emit(`<text xml:space="preserve" transform="${parts.join(" ")}" x="${xs.length ? xs.map(fmt).join(" ") : fmt(shift)}" y="${fmt(baseline)}" ` +
      `font-family="${esc(fontStack(symbolic ? (/symbol/i.test(font.face) ? "Times New Roman" : "Segoe UI Symbol") : font.face))}" font-size="${fmt(size)}" font-weight="${font.weight || 400}"` +
      `${font.italic ? ` font-style="italic"` : ""}${deco ? ` text-decoration="${deco}"` : ""} text-anchor="${anchor}" fill="${dc.textColor}">${esc(str)}</text>`);
  }

  /** A DIB (BITMAPINFO + bits) as a BMP data URL with its pixel size. */
  private bmp(o: number, end: number, offBmi: number, cbBmi: number, offBits: number, cbBits: number): { url: string; w: number; h: number } | null {
    if (!cbBmi || !cbBits || o + offBmi + cbBmi > end || o + offBits + cbBits > end) return null;
    const w = this.i32(o + offBmi + 4);
    const h = Math.abs(this.i32(o + offBmi + 8));
    const file = new Uint8Array(14 + cbBmi + cbBits);
    const fv = new DataView(file.buffer);
    file[0] = 0x42; // "BM"
    file[1] = 0x4d;
    fv.setUint32(2, file.length, true);
    fv.setUint32(10, 14 + cbBmi, true);
    file.set(this.bytes.subarray(o + offBmi, o + offBmi + cbBmi), 14);
    file.set(this.bytes.subarray(o + offBits, o + offBits + cbBits), 14 + cbBmi);
    let bin = "";
    for (let i = 0; i < file.length; i += 0x8000) bin += String.fromCharCode(...file.subarray(i, i + 0x8000));
    return { url: `data:image/bmp;base64,${btoa(bin)}`, w, h };
  }

  private picture(dest: [number, number, number, number], src: [number, number, number, number], pic: { url: string; w: number; h: number }): void {
    const m = this.matrix();
    const [x, y, w, h] = dest;
    this.emit(`<g transform="matrix(${m.map(fmt).join(" ")})"><svg x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(h)}" ` +
      `viewBox="${src.map(fmt).join(" ")}" preserveAspectRatio="none" overflow="hidden">` +
      `<image width="${pic.w}" height="${pic.h}" preserveAspectRatio="none" href="${pic.url}"/></svg></g>`);
  }

  private stretchDib(o: number, end: number): void {
    const rop = this.u32(o + 68);
    if (rop === 0x00aa0029) return; // NOP
    const pic = this.bmp(o, end, this.u32(o + 48), this.u32(o + 52), this.u32(o + 56), this.u32(o + 60));
    if (!pic) return;
    this.picture([this.i32(o + 24), this.i32(o + 28), this.i32(o + 72), this.i32(o + 76)], [this.i32(o + 32), this.i32(o + 36), this.i32(o + 40), this.i32(o + 44)], pic);
  }

  private bitBlt(o: number, end: number): void {
    const [x, y, w, h] = [this.i32(o + 24), this.i32(o + 28), this.i32(o + 32), this.i32(o + 36)];
    const rop = this.u32(o + 40);
    const pic = this.bmp(o, end, this.u32(o + 84), this.u32(o + 88), this.u32(o + 92), this.u32(o + 96));
    if (pic) {
      this.picture([x, y, w, h], [this.i32(o + 44), this.i32(o + 48), w, h], pic);
      return;
    }
    // No bitmap: a pattern fill with the brush, or plain black / white.
    const d = this.rectD(this.matrix(), x, y, x + w, y + h);
    if (rop === 0x00f00021) this.draw(d, true, false);
    else if (rop === 0x00000042 || rop === 0x00ff0062) this.emit(`<path d="${d}" fill="${rop === 0x42 ? "#000000" : "#ffffff"}" stroke="none"/>`);
  }
}

/**
 * A stored picture in a form the browser draws: EMF becomes SVG, formats browsers know keep their bytes.
 * Null for anything else (WMF, TIFF...). Display only: the package keeps the original part.
 */
export function displayPicture(bytes: Uint8Array, path: string): { mime: string; bytes: Uint8Array } | null {
  const ext = path.slice(path.lastIndexOf(".") + 1).toLowerCase();
  if (ext === "emf") {
    const svg = emfToSvg(bytes);
    return svg ? { mime: "image/svg+xml", bytes: new TextEncoder().encode(svg) } : null;
  }
  const mime = IMAGE_MIME[ext];
  return mime ? { mime, bytes } : null;
}
