import { describe, it, expect } from "vitest";
import { parseSlide } from "../src/domain/pptx/slide-model";
import { renderSlide } from "../src/presentation/pptx/slide-renderer";
import { loadSample, roundTrip } from "./helpers";

const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const NS_DECL = `xmlns:p="${P}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
  `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`;

const pic = (rId: string) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  `<p:spPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="300" cy="200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;

/** An embedded object as PowerPoint writes it: the picture only in the Fallback (2010-style) or in both branches. */
const oleFrame = (choicePic: string, fallbackPic: string, id = 42) =>
  `<p:graphicFrame ${NS_DECL}><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Object ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="1000" y="2000"/><a:ext cx="3000000" cy="2000000"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><mc:AlternateContent>` +
  `<mc:Choice xmlns:v="urn:schemas-microsoft-com:vml" Requires="v"><p:oleObj r:id="rIdOle" imgW="100" imgH="50" progId="Visio.Drawing.11">${choicePic ? `<p:embed/>${choicePic}` : "<p:embed/>"}</p:oleObj></mc:Choice>` +
  `<mc:Fallback><p:oleObj r:id="rIdOle" imgW="100" imgH="50" progId="Visio.Drawing.11"><p:embed/>${fallbackPic}</p:oleObj></mc:Fallback>` +
  `</mc:AlternateContent></a:graphicData></a:graphic></p:graphicFrame>`;

async function deckWith(frame: (rId: string) => string, ext = "emf") {
  const doc = await loadSample();
  const path = doc.slides()[1].path;
  const rId = doc.addImage(path, new Uint8Array([1, 0, 0, 0]), ext);
  const xml = doc.xml(path)!;
  const tree = xml.getElementsByTagNameNS(P, "spTree")[0];
  tree.appendChild(xml.importNode(new DOMParser().parseFromString(frame(rId), "application/xml").documentElement, true));
  const shape = () => parseSlide(doc, path).shapes.find((s) => s.name.startsWith("Object"));
  return { doc, path, shape };
}

describe("embedded (OLE) objects", () => {
  it("draws the picture PowerPoint saved in the Fallback", async () => {
    const { shape } = await deckWith((rId) => oleFrame("", pic(rId)));
    const s = shape()!;
    expect(s.kind).toBe("frame");
    expect(s.image).toMatch(/^ppt\/media\/.+\.emf$/);
    // The frame's own place and size, not the inner picture's.
    expect(s.rect).toEqual({ x: 1000, y: 2000, w: 3000000, h: 2000000 });
  });

  it("uses the Choice's picture when it has one", async () => {
    const { shape } = await deckWith((rId) => oleFrame(pic(rId), pic("rIdMissing")));
    expect(shape()!.image).toMatch(/\.emf$/);
  });

  it("falls back to the other branch when one picture's relationship is missing", async () => {
    const { shape } = await deckWith((rId) => oleFrame(pic("rIdMissing"), pic(rId)));
    expect(shape()!.image).toMatch(/\.emf$/);
  });

  it("an object with no picture at all keeps the placeholder label", async () => {
    const { doc, path, shape } = await deckWith(() => oleFrame("", ""));
    expect(shape()!.image).toBeNull();
    const host = document.createElement("div");
    renderSlide(host, parseSlide(doc, path), doc.slideSize, { width: 960, editable: false, imageUrl: () => "blob:x" });
    expect(host.textContent).toContain("Chart or diagram (view only)");
  });

  it("is drawn as its picture, without the placeholder label", async () => {
    const { doc, path } = await deckWith((rId) => oleFrame("", pic(rId)));
    const host = document.createElement("div");
    renderSlide(host, parseSlide(doc, path), doc.slideSize, { width: 960, editable: false, imageUrl: (p) => `blob:${p}` });
    const img = Array.from(host.querySelectorAll("img")).find((i) => i.src.endsWith(".emf"));
    expect(img).toBeDefined();
    expect(host.textContent).not.toContain("Chart or diagram (view only)");
  });

  it("opening and saving the deck leaves the object's XML as it was", async () => {
    const { doc, path } = await deckWith((rId) => oleFrame("", pic(rId)));
    const before = new XMLSerializer().serializeToString(doc.xml(path)!);
    parseSlide(doc, path);
    const back = await roundTrip(doc);
    expect(new XMLSerializer().serializeToString(back.xml(path)!)).toBe(before);
  });
});
