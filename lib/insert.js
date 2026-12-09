// Putting an image on the slide.
//  • Empty/picture placeholder selected → let PowerPoint fill it natively (crops to fill, like Insert > Pictures).
//    If PowerPoint didn't fill it (web, perpetual Office), the image is fitted to the placeholder's box instead.
//  • Anything else → free-floating image at natural size, scaled to fit, centered (like paste).
import { CONFIG } from "../config.js?v=7";
import { freeInsertRect, fitInto } from "./geometry.js?v=7";

const PICTURE_PLACEHOLDERS = new Set(["Picture", "Content", "Object", "OnlinePicture", "VerticalContent"]);
const supports = (v) => Office.context.requirements.isSetSupported("PowerPointApi", v);

async function readSelection() {
  if (!supports("1.5")) return { shapes: [], placeholder: null, slideId: null };
  return PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.getSelectedShapes();
    shapes.load("items/id,items/type,items/name,items/left,items/top,items/width,items/height");
    const slides = ctx.presentation.getSelectedSlides();
    slides.load("items/id");
    await ctx.sync();
    const list = shapes.items.map((s) => ({ id: s.id, type: s.type, left: s.left, top: s.top, width: s.width, height: s.height }));
    let placeholder = null;
    if (list.length === 1 && list[0].type === "Placeholder") {
      placeholder = { ...list[0], phType: null, contained: null };
      if (supports("1.8")) {
        const f = shapes.items[0].placeholderFormat;
        f.load("type,containedType");
        await ctx.sync();
        placeholder.phType = f.type;
        placeholder.contained = f.containedType;
      }
      if (placeholder.phType && !PICTURE_PLACEHOLDERS.has(placeholder.phType)) placeholder = null; // e.g. a title
    }
    return { shapes: list, placeholder, slideId: slides.items[0] ? slides.items[0].id : null };
  });
}

async function slideShapes(slideId) {
  if (!slideId || !supports("1.5")) return null;
  return PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.slides.getItem(slideId).shapes;
    shapes.load("items/id,items/type");
    await ctx.sync();
    return shapes.items.map((s) => ({ id: s.id, type: s.type }));
  });
}

async function placeholderState(slideId, shapeId) {
  return PowerPoint.run(async (ctx) => {
    const s = ctx.presentation.slides.getItem(slideId).shapes.getItemOrNullObject(shapeId);
    s.load("id");
    await ctx.sync();
    if (s.isNullObject) return { exists: false };
    if (!supports("1.8")) return { exists: true, contained: undefined };
    const f = s.placeholderFormat;
    f.load("containedType");
    await ctx.sync();
    return { exists: true, contained: f.containedType };
  });
}

async function placeShape(slideId, shapeId, rect, name) {
  await PowerPoint.run(async (ctx) => {
    const s = ctx.presentation.slides.getItem(slideId).shapes.getItem(shapeId);
    if (rect) Object.assign(s, { left: rect.left, top: rect.top, width: rect.width, height: rect.height });
    if (name) s.name = name;
    await ctx.sync();
  });
}

function setSelectedData(data, options) {
  return new Promise((resolve, reject) => {
    Office.context.document.setSelectedDataAsync(data, options, (r) => {
      if (r.status === Office.AsyncResultStatus.Failed) {
        reject(new Error(r.error.message + " — click into a slide (Normal view) and try again"));
      } else resolve();
    });
  });
}

/**
 * asset: { kind: "svg"|"raster", data: svgText | base64 (no prefix), natural: {width,height} px, name }
 * Returns a short description of what happened, for the status line.
 */
export async function insertAsset(asset) {
  const sel = await readSelection().catch(() => ({ shapes: [], placeholder: null, slideId: null }));
  const coercionType = asset.kind === "svg" ? Office.CoercionType.XmlSvg : Office.CoercionType.Image;
  const shapeName = "Library – " + asset.name;
  const before = await slideShapes(sel.slideId).catch(() => null);
  const newShapeId = async () => {
    const after = await slideShapes(sel.slideId).catch(() => null);
    if (!before || !after) return null;
    const had = new Set(before.map((s) => s.id));
    const added = after.filter((s) => !had.has(s.id));
    return added.length ? added[added.length - 1].id : null;
  };

  if (sel.placeholder) {
    const ph = sel.placeholder;
    await setSelectedData(asset.data, { coercionType });
    const state = await placeholderState(sel.slideId, ph.id).catch(() => null);
    const addedId = await newShapeId();
    const filledNatively = state && (!state.exists || (state.contained !== null && state.contained !== undefined && ph.contained == null));
    if (filledNatively || !addedId) {
      return "Placed in placeholder";
    }
    // PowerPoint dropped it on the slide instead: fit it to the placeholder's box.
    await placeShape(sel.slideId, addedId, fitInto(asset.natural, ph), shapeName).catch(() => {});
    return "Fitted to placeholder (this PowerPoint can't fill placeholders directly)";
  }

  const rect = freeInsertRect(asset.natural, { width: CONFIG.slideWidthPt, height: CONFIG.slideHeightPt }, CONFIG.maxInsertFraction);
  await setSelectedData(asset.data, {
    coercionType, imageLeft: rect.left, imageTop: rect.top, imageWidth: rect.width, imageHeight: rect.height,
  });
  const id = await newShapeId();
  if (id) await placeShape(sel.slideId, id, null, shapeName).catch(() => {});
  return "Added to slide";
}
