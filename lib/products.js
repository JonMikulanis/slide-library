// Product image search: finds images for a SKU (or any name) inside read-only product folders
// such as /Products/Bentgo. Nothing is copied. Matches = everything inside folders whose name
// contains the query, plus images anywhere under the source whose file name contains it.
import * as dbx from "./dropbox.js?v=4";

export const PRODUCT_EXT = /\.(png|jpe?g)$/i;   // product search: PNG and JPG only
const SKIP_DIRS = /(^|\/)[^/]*(archive|wip)[^/]*(\/|$)/i;   // "• Archive", "WIP - NOT FINAL ART"
const MAX_FOLDERS = 6;
// Only these asset folders are returned (any depth inside a product folder, plus their subfolders).
export const INCLUDE_DIRS = ["Renderings", "Retail Packaging", "Photoshoot"];
const clean = (seg) => seg.replace(/^[•\s\u00a0]+/, "").trim();
const norm = (seg) => clean(seg).toLowerCase().replace(/\s+/g, " ");

/** Pure: returns a group label like "Renderings / wFood" if the file sits in an included folder, else null. */
export function categoryGroup(pathDisplay, include = INCLUDE_DIRS) {
  const segs = pathDisplay.split("/").slice(0, -1);
  const want = include.map((n) => n.toLowerCase());
  const i = segs.findIndex((s) => want.includes(norm(s)));
  if (i < 0) return null;
  return segs.slice(i, i + 2).map(clean).filter(Boolean).join(" / ");
}

function toItem(e, group, sourceName) {
  return {
    id: e.id, rev: e.rev, readOnly: true,
    name: e.name.replace(/\.[^.]+$/, ""), fileName: e.name,
    path: e.path_display, pathLower: e.path_lower,
    kind: /\.svg$/i.test(e.name) ? "svg" : "raster",
    collection: sourceName, group, tags: [],
  };
}

/** Group label: the subfolders between the matched product folder and the file, e.g. "ATF / GRA". Pure. */
export function groupLabel(filePathDisplay, baseFolderDisplay) {
  const rel = filePathDisplay.slice(baseFolderDisplay.length + 1).split("/").slice(0, -1);
  const clean = rel.map((s) => s.replace(/^[•\s ]+/, "").trim()).filter(Boolean);
  return clean.slice(0, 2).join(" / ") || "Main";
}

/** Pure: is this path under a skipped (archive / WIP) folder? */
export function isSkipped(pathDisplay) { return SKIP_DIRS.test(pathDisplay); }

export async function findProductImages(query, source) {
  const q = query.trim();
  if (q.length < 4) return { items: [], extra: [], folders: [] };
  const hits = await dbx.search(q, source.path);
  const lower = q.toLowerCase();
  // Product folders: folders whose name has the query, either returned by search directly or
  // found as the top-level folder (just under the source) of a matching file.
  const cand = new Map();
  for (const m of hits) {
    if (m[".tag"] === "folder") { cand.set(m.path_lower, m); continue; }
    const rel = m.path_display.slice(source.path.length + 1).split("/");
    if (rel.length > 1) {
      const pd = source.path + "/" + rel[0];
      cand.set(pd.toLowerCase(), { ".tag": "folder", name: rel[0], path_display: pd, path_lower: pd.toLowerCase() });
    }
  }
  const folders = [...cand.values()]
    .filter((m) => m.name.toLowerCase().includes(lower) && !isSkipped(m.path_display))
    // keep the outermost folders only (a SKU folder, not every subfolder inside it)
    .sort((a, b) => a.path_lower.length - b.path_lower.length)
    .filter((f, i, arr) => !arr.slice(0, i).some((p) => f.path_lower.startsWith(p.path_lower + "/")))
    .slice(0, MAX_FOLDERS);

  const byId = new Map(), extraById = new Map();
  for (const f of folders) {
    const entries = await dbx.listAll(f.path_display);
    for (const e of entries) {
      if (e[".tag"] !== "file" || !PRODUCT_EXT.test(e.name) || isSkipped(e.path_display)) continue;
      const g = categoryGroup(e.path_display);
      if (g) byId.set(e.id, toItem(e, g, source.name));
      else extraById.set(e.id, toItem(e, groupLabel(e.path_display, f.path_display), source.name));
    }
  }
  for (const m of hits) {
    if (m[".tag"] !== "file" || !PRODUCT_EXT.test(m.name) || isSkipped(m.path_display) || byId.has(m.id)) continue;
    const g = categoryGroup(m.path_display);
    if (g) byId.set(m.id, toItem(m, g, source.name));
    else if (!extraById.has(m.id)) {
      const parent = clean(m.path_display.split("/").slice(-2, -1)[0] || "Other");
      extraById.set(m.id, toItem(m, "Other matches · " + parent, source.name));
    }
  }
  const sort = (arr) => arr.sort((a, b) =>
    a.group.localeCompare(b.group, undefined, { numeric: true }) || a.name.localeCompare(b.name, undefined, { numeric: true }));
  const items = sort([...byId.values()]);
  const extra = sort([...extraById.values()].filter((e) => !byId.has(e.id)));
  return { items, extra, folders: folders.map((f) => f.name) };
}
