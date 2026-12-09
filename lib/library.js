// The library: files live in <library>/files/<Collection>/…; tags live in <library>/library.json,
// keyed by Dropbox file id (so tags survive renames and moves). Removed items go to <library>/_Removed/.
import * as dbx from "./dropbox.js?v=8";

export const IMAGE_EXT = /\.(svg|png|jpe?g)$/i;

export function libraryPaths(root) {
  const r = root.replace(/\/+$/, "");
  return { root: r, files: r + "/files", index: r + "/library.json", removed: r + "/_Removed" };
}

export function emptyIndex() { return { version: 1, items: {} }; }

/** Turn Dropbox list entries + the tag index into display items. Pure. */
export function buildItems(entries, index, filesPath) {
  const base = filesPath.toLowerCase() + "/";
  const items = [];
  for (const e of entries) {
    if (e[".tag"] !== "file" || !IMAGE_EXT.test(e.name)) continue;
    const pl = e.path_lower;
    if (!pl.startsWith(base)) continue;
    const relParts = e.path_display.slice(filesPath.length + 1).split("/");
    const collection = relParts.length > 1 ? relParts.slice(0, -1).join(" / ") : "Unsorted";
    const meta = (index.items && index.items[e.id]) || {};
    items.push({
      id: e.id,
      name: e.name.replace(/\.[^.]+$/, ""),
      fileName: e.name,
      path: e.path_display,
      pathLower: pl,
      rev: e.rev,
      kind: /\.svg$/i.test(e.name) ? "svg" : "raster",
      collection,
      tags: meta.tags || [],
      added: meta.added || e.client_modified,
    });
  }
  items.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: "base" }));
  return items;
}

export function collectionsOf(items) {
  return [...new Set(items.map((i) => i.collection))].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: "base" }));
}

/** Search over name, tags, and collection; every word must match somewhere. Pure. */
export function filterItems(items, query, collection) {
  const words = (query || "").toLowerCase().split(/\s+/).filter(Boolean);
  return items.filter((it) => {
    if (collection && collection !== "__all" && it.collection !== collection) return false;
    const hay = [it.name, it.collection, ...it.tags].join(" ").toLowerCase();
    return words.every((w) => hay.includes(w));
  });
}

export function parseTags(text) {
  return [...new Set((text || "").split(",").map((t) => t.trim().toLowerCase()).filter(Boolean))];
}

export function safeName(s) {
  return (s || "").replace(/[\\/:*?"<>|]+/g, "-").replace(/\s+/g, " ").trim().slice(0, 120);
}

// ── Dropbox-backed operations ───────────────────────────────

export async function load(root) {
  const p = libraryPaths(root);
  const meta = await dbx.getMetadata(p.root);
  if (!meta) throw Object.assign(new Error(`Library folder not found: ${p.root}`), { code: "NO_LIBRARY" });
  await dbx.ensureFolder(p.files);
  const [entries, index] = [await dbx.listAll(p.files), await readIndex(p)];
  return { items: buildItems(entries, index.data, p.files), index };
}

async function readIndex(p) {
  const m = await dbx.getMetadata(p.index);
  if (!m) return { data: emptyIndex(), rev: null };
  const { blob } = await dbx.download(p.index);
  try { return { data: JSON.parse(await blob.text()), rev: m.rev }; }
  catch { return { data: emptyIndex(), rev: m.rev }; }
}

/** Apply a change to library.json safely: if a teammate saved in between, re-read and re-apply. */
export async function updateIndex(root, mutate) {
  const p = libraryPaths(root);
  for (let attempt = 0; attempt < 4; attempt++) {
    const { data, rev } = await readIndex(p);
    mutate(data);
    const body = new Blob([JSON.stringify(data, null, 1)], { type: "application/json" });
    try {
      await dbx.upload(p.index, body, rev ? { update: rev } : "add");
      return data;
    } catch (e) {
      if (e.status === 409 && /conflict/.test(e.summary || "")) continue; // someone else saved — retry
      throw e;
    }
  }
  throw new Error("The library was busy — try that again in a moment");
}

export async function addFile(root, collection, file, tags, who) {
  const p = libraryPaths(root);
  const folder = p.files + "/" + safeName(collection || "Unsorted");
  await dbx.ensureFolder(folder);
  const saved = await dbx.upload(folder + "/" + safeName(file.name), file, "add"); // never overwrites
  if (tags.length) {
    await updateIndex(root, (d) => { d.items[saved.id] = { tags, added: new Date().toISOString(), addedBy: who || "" }; });
  }
  return saved;
}

export async function setTags(root, id, tags) {
  await updateIndex(root, (d) => { d.items[id] = { ...(d.items[id] || {}), tags }; });
}

export async function moveToCollection(root, item, collection) {
  const p = libraryPaths(root);
  const folder = p.files + "/" + safeName(collection);
  await dbx.ensureFolder(folder);
  return dbx.move(item.path, folder + "/" + item.fileName);
}

export async function remove(root, item) {
  const p = libraryPaths(root);
  await dbx.ensureFolder(p.removed);
  return dbx.move(item.path, p.removed + "/" + item.fileName);
}
