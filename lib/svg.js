// SVG helpers: recolor and natural size. Pure functions (take a DOMParser/XMLSerializer
// so they can be tested outside the browser).

const NO_PAINT = /^(none|transparent|inherit)$/i;
const WHITE = /^(#fff|#ffffff|white|rgb\(\s*255\s*,\s*255\s*,\s*255\s*\))$/i;
const PAINT_PROPS = ["fill", "stroke", "stop-color", "color"];

function shouldReplace(value, keepWhite) {
  if (value == null) return false;
  const v = String(value).trim();
  if (!v || NO_PAINT.test(v) || /^url\(/i.test(v)) return false;
  if (keepWhite && WHITE.test(v)) return false;
  return true;
}

function recolorStyleText(css, hex, keepWhite) {
  return css.replace(/(^|[;{\s])(fill|stroke|stop-color|color)\s*:\s*([^;}"']+)/gi,
    (m, pre, prop, val) => (shouldReplace(val, keepWhite) ? `${pre}${prop}:${hex}` : m));
}

/**
 * Recolor every painted part of an SVG to one color.
 * keepWhite: leave white knockouts alone (common in icons).
 */
export function recolorSvg(svgText, hex, { keepWhite = true, DOMParserImpl, XMLSerializerImpl } = {}) {
  const P = DOMParserImpl || globalThis.DOMParser;
  const S = XMLSerializerImpl || globalThis.XMLSerializer;
  const doc = new P().parseFromString(svgText, "image/svg+xml");
  const root = doc.documentElement;
  if (!root || root.nodeName.toLowerCase() !== "svg") throw new Error("Not a valid SVG");

  const all = [root, ...Array.from(root.getElementsByTagName("*"))];
  for (const el of all) {
    for (const prop of PAINT_PROPS) {
      const v = el.getAttribute(prop);
      if (v != null && shouldReplace(v, keepWhite)) el.setAttribute(prop, hex);
    }
    const style = el.getAttribute("style");
    if (style) el.setAttribute("style", recolorStyleText(style, hex, keepWhite));
    if (el.nodeName.toLowerCase() === "style" && el.textContent) {
      el.textContent = recolorStyleText(el.textContent, hex, keepWhite);
    }
  }
  // Shapes with no fill set are black by default — make the default the new color too.
  if (root.getAttribute("fill") == null) root.setAttribute("fill", hex);
  root.setAttribute("color", hex); // covers currentColor
  return new S().serializeToString(doc);
}

const UNIT_TO_PX = { px: 1, pt: 96 / 72, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, "": 1 };
function toPx(v) {
  if (v == null) return null;
  const m = String(v).trim().match(/^([\d.]+)\s*(px|pt|pc|in|cm|mm)?$/i);
  if (!m) return null; // percentages etc.
  return parseFloat(m[1]) * UNIT_TO_PX[(m[2] || "").toLowerCase()];
}

/** Natural size of an SVG in CSS pixels, from width/height, else viewBox. */
export function svgSize(svgText, { DOMParserImpl } = {}) {
  const P = DOMParserImpl || globalThis.DOMParser;
  const root = new P().parseFromString(svgText, "image/svg+xml").documentElement;
  let w = toPx(root.getAttribute("width"));
  let h = toPx(root.getAttribute("height"));
  const vb = (root.getAttribute("viewBox") || "").trim().split(/[\s,]+/).map(Number);
  const hasVb = vb.length === 4 && vb[2] > 0 && vb[3] > 0;
  if (w && !h && hasVb) h = w * vb[3] / vb[2];
  if (h && !w && hasVb) w = h * vb[2] / vb[3];
  if ((!w || !h) && hasVb) { w = vb[2]; h = vb[3]; }
  return { width: w || 100, height: h || 100 };
}
