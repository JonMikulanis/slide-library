// Sizing math (points). Pure functions.

/** Size + position for a free insert: natural size, scaled down to fit the slide, centered. */
export function freeInsertRect(naturalPx, slide, maxFraction = 0.8) {
  let w = naturalPx.width * 0.75; // CSS px → pt
  let h = naturalPx.height * 0.75;
  const maxW = slide.width * maxFraction, maxH = slide.height * maxFraction;
  const s = Math.min(1, maxW / w, maxH / h);
  w *= s; h *= s;
  return { left: (slide.width - w) / 2, top: (slide.height - h) / 2, width: w, height: h };
}

/** Fit (contain) an image inside a box, centered — fallback when PowerPoint can't fill a placeholder. */
export function fitInto(naturalPx, box) {
  const ar = naturalPx.width / naturalPx.height;
  let w = box.width, h = w / ar;
  if (h > box.height) { h = box.height; w = h * ar; }
  return { left: box.left + (box.width - w) / 2, top: box.top + (box.height - h) / 2, width: w, height: h };
}
