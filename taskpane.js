import { CONFIG } from "./config.js?v=9";
import * as dbx from "./lib/dropbox.js?v=9";
import * as lib from "./lib/library.js?v=9";
import { recolorSvg, svgSize } from "./lib/svg.js?v=9";
import { insertAsset } from "./lib/insert.js?v=9";
import * as products from "./lib/products.js?v=9";

const $ = (id) => document.getElementById(id);
const PREFS_KEY = "slib.prefs.v1";

const state = {
  items: [], filtered: [],
  collection: "__all", query: "",
  palette: Object.keys(CONFIG.palettes)[0], color: null, keepWhite: true,
  libraryPath: CONFIG.libraryPath,
  account: null,
  thumbs: new Map(),   // id → object URL for display
  svgText: new Map(),  // id → original svg text
  editing: null,
  productItems: [], productExtra: [], productShowAll: false, productQuery: "", productStatus: "", productSearching: false, collapsed: new Set(),
};
const PRODUCT_SOURCE = (CONFIG.productSources || [])[0] || null;
const findItem = (id) => state.items.find((i) => i.id === id) || state.productItems.find((i) => i.id === id) || state.productExtra.find((i) => i.id === id);

// ── prefs (per person, this computer) ───────────────────────
function loadPrefs() {
  try {
    const p = JSON.parse(localStorage.getItem(PREFS_KEY)) || {};
    if (p.libraryPath) state.libraryPath = p.libraryPath;
    if (p.palette && CONFIG.palettes[p.palette]) state.palette = p.palette;
    if (typeof p.keepWhite === "boolean") state.keepWhite = p.keepWhite;
    if (p.collection) state.collection = p.collection;
  } catch { /* ignore */ }
}
function savePrefs() {
  try {
    localStorage.setItem(PREFS_KEY, JSON.stringify({
      libraryPath: state.libraryPath, palette: state.palette, keepWhite: state.keepWhite, collection: state.collection,
    }));
  } catch { /* ignore */ }
}

// ── small helpers ───────────────────────────────────────────
let toastTimer;
function toast(msg, isError = false) {
  const t = $("toast");
  t.textContent = msg; t.className = "toast" + (isError ? " error" : ""); t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (t.hidden = true), isError ? 6000 : 2500);
}
function show(viewId) {
  for (const id of ["view-signin", "view-library"]) $(id).hidden = id !== viewId;
}
function panel(id) {
  for (const p of ["panel-upload", "panel-edit", "panel-settings"]) $(p).hidden = p !== id;
}
const blobToBase64 = (blob) => new Promise((res, rej) => {
  const r = new FileReader();
  r.onload = () => res(String(r.result).split(",")[1]);
  r.onerror = () => rej(r.error);
  r.readAsDataURL(blob);
});
const imageSize = (blob) => new Promise((res) => {
  const url = URL.createObjectURL(blob), img = new Image();
  img.onload = () => { res({ width: img.naturalWidth, height: img.naturalHeight }); URL.revokeObjectURL(url); };
  img.onerror = () => { res({ width: 400, height: 400 }); URL.revokeObjectURL(url); };
  img.src = url;
});
const svgUrl = (text) => URL.createObjectURL(new Blob([text], { type: "image/svg+xml" }));
function handleError(e) {
  console.error(e);
  if (e && e.code === "NOT_SIGNED_IN") { showSignIn(e.message); return; }
  toast(e && e.message ? e.message : String(e), true);
}

// ── tiny IndexedDB cache for thumbnails and SVG text (keyed by file revision) ──
const idb = (() => {
  let dbp;
  const open = () => dbp || (dbp = new Promise((res, rej) => {
    const r = indexedDB.open("slide-library", 1);
    r.onupgradeneeded = () => r.result.createObjectStore("c");
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  }));
  const tx = async (mode, fn) => {
    try {
      const db = await open();
      return await new Promise((res) => {
        const t = db.transaction("c", mode), req = fn(t.objectStore("c"));
        t.oncomplete = () => res(req && req.result);
        t.onerror = () => res(undefined);
      });
    } catch { return undefined; }
  };
  return { get: (k) => tx("readonly", (s) => s.get(k)), set: (k, v) => tx("readwrite", (s) => s.put(v, k)) };
})();

// ── sign-in ─────────────────────────────────────────────────
function showSignIn(msg = "") {
  show("view-signin");
  $("signin-msg").textContent = CONFIG.dropboxAppKey.startsWith("PASTE")
    ? "Setup needed: add your Dropbox app key in config.js (see SETUP.md)."
    : msg;
}
$("btn-signin").onclick = async (ev) => {
  ev.preventDefault();
  try { await dbx.signIn(); await start(); } catch (e) { $("signin-msg").textContent = e.message; }
};
$("btn-signin-browser").onclick = async () => {
  try {
    const { url, opened } = await dbx.startBrowserSignIn();
    $("signin-msg").innerHTML = opened
      ? "Dropbox opened in your browser. After you click <b>Allow</b>, copy the code and paste it above."
      : `Your browser didn't open. Copy this link into your browser: <br><span style="word-break:break-all">${escapeHtml(url)}</span>`;
    $("signin-code").focus();
  } catch (e) { $("signin-msg").textContent = e.message; }
};
const connectCode = async () => {
  const code = $("signin-code").value.trim();
  if (!code) { $("signin-msg").textContent = "Paste the code from Dropbox first."; return; }
  $("btn-signin-code").disabled = true;
  try { await dbx.finishBrowserSignIn(code); $("signin-code").value = ""; await start(); }
  catch (e) { $("signin-msg").textContent = e.message; }
  finally { $("btn-signin-code").disabled = false; }
};
$("btn-signin-code").onclick = connectCode;
$("signin-code").onkeydown = (e) => { if (e.key === "Enter") connectCode(); };

// ── library loading + rendering ─────────────────────────────
async function refresh() {
  $("grid").innerHTML = "";
  $("empty").hidden = false; $("empty").textContent = "Loading library…";
  try {
    const { items } = await lib.load(state.libraryPath);
    state.items = items;
    renderCollections();
    applyFilter();
  } catch (e) {
    if (e.code === "NO_LIBRARY") {
      $("empty").textContent = `Can't find the library folder "${state.libraryPath}" in your Dropbox. Check Settings (⚙) or ask whoever shared it.`;
    } else { $("empty").textContent = ""; handleError(e); }
  }
}

function renderCollections() {
  const order = (CONFIG.collectionOrder || []).map((n) => n.toLowerCase());
  const rank = (c) => { const i = order.indexOf(c.toLowerCase()); return i < 0 ? 999 : i; };
  const cols = lib.collectionsOf(state.items).sort((a, b) => rank(a) - rank(b) || a.localeCompare(b, undefined, { sensitivity: "base" }));
  if (state.collection !== "__all" && !cols.includes(state.collection)) state.collection = "__all";
  $("collection").innerHTML = `<option value="__all">All collections (${state.items.length})</option>` +
    cols.map((c) => `<option>${escapeHtml(c)}</option>`).join("");
  $("collection").value = state.collection;
  $("collections-list").innerHTML = cols.map((c) => `<option value="${escapeHtml(c)}">`).join("");
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function applyFilter() {
  state.filtered = lib.filterItems(state.items, state.query, state.collection);
  renderGrid();
}

let observer;
function makeTile(it) {
  const tile = document.createElement("div");
  tile.className = "tile"; tile.tabIndex = 0; tile.dataset.id = it.id;
  tile.title = it.readOnly
    ? `${it.name}\n${it.path}\nClick to insert`
    : `${it.name}\n${it.collection}${it.tags.length ? "\n#" + it.tags.join(" #") : ""}\nClick to insert`;
  tile.innerHTML = `<div class="thumb"><img alt=""></div><div class="name">${escapeHtml(it.name)}</div>` +
    `<span class="kind">${it.kind === "svg" ? "SVG" : it.fileName.split(".").pop().toUpperCase()}</span>` +
    (it.readOnly ? "" : `<button class="more icon" title="Tags, collection, remove" aria-label="Edit ${escapeHtml(it.name)}">⋯</button>`);
  tile.onclick = (ev) => { if (ev.target.closest(".more")) return; insert(it, tile); };
  tile.onkeydown = (ev) => { if (ev.key === "Enter") insert(it, tile); };
  if (!it.readOnly) tile.querySelector(".more").onclick = () => openEdit(it);
  paintThumb(tile, it);
  observer.observe(tile);
  return tile;
}
function sectionHead(text, cls = "section", spinning = false) {
  const h = document.createElement("div");
  h.className = cls;
  if (spinning) { const sp = document.createElement("span"); sp.className = "spinner"; h.appendChild(sp); }
  h.appendChild(document.createTextNode(text));
  return h;
}
function setSearching(on) {
  state.productSearching = on;
  $("search-wrap").classList.toggle("busy", on);
}
function renderGrid() {
  const grid = $("grid");
  grid.innerHTML = "";
  if (observer) observer.disconnect();
  observer = new IntersectionObserver(onVisible, { root: grid, rootMargin: "200px" });
  const pq = products.parseQuery(state.query);
  const showProducts = PRODUCT_SOURCE && pq.base.length >= 4;
  const pItems = showProducts ? products.refine(state.productItems, pq.words) : [];
  const pExtra = showProducts ? products.refine(state.productExtra, pq.words) : [];
  if (showProducts && state.filtered.length) grid.appendChild(sectionHead(`Library (${state.filtered.length})`));
  if (state.collection === "__all") {
    // Library grouped into collapsible sections, in the configured order.
    const order = (CONFIG.collectionOrder || []).map((n) => n.toLowerCase());
    const rank = (c) => { const i = order.indexOf(c.toLowerCase()); return i < 0 ? 999 : i; };
    const groups = new Map();
    for (const it of state.filtered) { if (!groups.has(it.collection)) groups.set(it.collection, []); groups.get(it.collection).push(it); }
    const names = [...groups.keys()].sort((a, b) => rank(a) - rank(b) || a.localeCompare(b, undefined, { sensitivity: "base" }));
    for (const c of names) {
      const key = "lib:" + c, closed = state.collapsed.has(key);
      const h = document.createElement("button");
      h.className = "cat-head" + (closed ? " closed" : "");
      h.innerHTML = `<span class="chev">▾</span>${escapeHtml(c)} <span class="muted">(${groups.get(c).length})</span>`;
      h.onclick = () => { closed ? state.collapsed.delete(key) : state.collapsed.add(key); renderGrid(); };
      grid.appendChild(h);
      if (!closed) for (const it of groups.get(c)) grid.appendChild(makeTile(it));
    }
  } else {
    for (const it of state.filtered) grid.appendChild(makeTile(it));
  }
  if (showProducts) {
    const label = pq.words.length ? `${PRODUCT_SOURCE.name} · "${pq.words.join(" ")}" (${pItems.length})` : `${PRODUCT_SOURCE.name} (${pItems.length})`;
    grid.appendChild(sectionHead(state.productStatus || label, "section", state.productSearching));
    const shown = state.productShowAll ? [...pItems, ...pExtra] : pItems;
    const counts = {};
    for (const it of shown) counts[it.category] = (counts[it.category] || 0) + 1;
    let cat = null, sub = null;
    for (const it of shown) {
      if (it.category !== cat) {
        cat = it.category; sub = null;
        const c = cat, closed = state.collapsed.has(c);
        const h = document.createElement("button");
        h.className = "cat-head" + (closed ? " closed" : "");
        h.innerHTML = `<span class="chev">▾</span>${escapeHtml(c)} <span class="muted">(${counts[c]})</span>`;
        h.onclick = () => { closed ? state.collapsed.delete(c) : state.collapsed.add(c); renderGrid(); };
        grid.appendChild(h);
      }
      if (state.collapsed.has(cat)) continue;
      if (it.sub !== sub) { sub = it.sub; if (sub) grid.appendChild(sectionHead(sub, "subsection")); }
      grid.appendChild(makeTile(it));
    }
    if (pExtra.length) {
      const b = document.createElement("button");
      b.className = "more-results";
      b.textContent = state.productShowAll
        ? "Show renderings, packaging, and photoshoot only"
        : `Show all images for "${state.query.trim()}" (${pExtra.length} more)`;
      b.onclick = () => { state.productShowAll = !state.productShowAll; renderGrid(); if (!state.productShowAll) b.scrollIntoView({ block: "end" }); };
      grid.appendChild(b);
    }
  }
  const n = state.filtered.length + pItems.length + (state.productShowAll ? pExtra.length : 0);
  $("empty").hidden = n > 0 || (showProducts && !!state.productStatus);
  $("empty").textContent = state.items.length || showProducts ? "No matches." : "The library is empty — add some images.";
  $("count").textContent = `${n} item${n === 1 ? "" : "s"}`;
}

// Product images: searched live in Dropbox (read-only, nothing copied).
let productSeq = 0, productTimer;
function scheduleProductSearch() {
  clearTimeout(productTimer);
  const q = products.parseQuery(state.query).base;
  if (!PRODUCT_SOURCE || q.length < 4) { productSeq++; setSearching(false); state.productItems = []; state.productExtra = []; state.productQuery = ""; state.productStatus = ""; return; }
  if (q === state.productQuery) return;
  state.productStatus = `Searching ${PRODUCT_SOURCE.name} for "${q}"…`;
  setSearching(true);
  productTimer = setTimeout(async () => {
    const seq = ++productSeq;
    try {
      const { items, extra } = await products.findProductImages(q, PRODUCT_SOURCE);
      if (seq !== productSeq) return;
      state.productItems = items; state.productExtra = extra; state.productShowAll = false; state.productQuery = q;
      state.productStatus = items.length || extra.length ? "" : `${PRODUCT_SOURCE.name}: nothing found for "${q}"`;
    } catch (e) {
      if (seq !== productSeq) return;
      state.productItems = []; state.productExtra = []; state.productStatus = `${PRODUCT_SOURCE.name}: search failed (${e.message})`;
    }
    if (seq === productSeq) setSearching(false);
    renderGrid();
  }, 600);
}

const recolorCache = new Map();
function displaySrc(it) {
  if (it.kind === "svg" && state.svgText.has(it.id)) {
    if (!state.color) return state.thumbs.get(it.id);
    const key = `${it.id}|${state.color}|${state.keepWhite}`;
    if (!recolorCache.has(key)) {
      try { recolorCache.set(key, svgUrl(recolorSvg(state.svgText.get(it.id), state.color, { keepWhite: state.keepWhite }))); }
      catch { return state.thumbs.get(it.id); }
    }
    return recolorCache.get(key);
  }
  return state.thumbs.get(it.id);
}
function paintThumb(tile, it) {
  const src = displaySrc(it);
  if (src) tile.querySelector("img").src = src;
}

// Load thumbnails only for tiles scrolled into view, in batches.
let pending = new Set(), flushTimer;
function onVisible(entries) {
  for (const e of entries) {
    if (!e.isIntersecting) continue;
    const id = e.target.dataset.id;
    if (!state.thumbs.has(id)) pending.add(id);
    observer.unobserve(e.target);
  }
  clearTimeout(flushTimer);
  flushTimer = setTimeout(loadThumbs, 80);
}
async function loadThumbs() {
  const ids = [...pending]; pending = new Set();
  const items = ids.map(findItem).filter(Boolean);
  const needRaster = [];
  await Promise.all(items.map(async (it) => {
    const cached = await idb.get(it.id + ":" + it.rev);
    if (cached) {
      if (it.kind === "svg") { state.svgText.set(it.id, cached); state.thumbs.set(it.id, svgUrl(cached)); }
      else state.thumbs.set(it.id, "data:image/png;base64," + cached);
      repaint(it);
    } else if (it.kind === "raster") needRaster.push(it);
    else await loadSvg(it).catch(() => {});
  }));
  if (needRaster.length) {
    try {
      const map = await dbx.thumbnails(needRaster.map((i) => i.path));
      for (const it of needRaster) {
        const b64 = map.get(it.path.toLowerCase());
        if (!b64) continue;
        state.thumbs.set(it.id, "data:image/png;base64," + b64);
        idb.set(it.id + ":" + it.rev, b64);
        repaint(it);
      }
    } catch (e) { handleError(e); }
  }
}
async function loadSvg(it) {
  if (state.svgText.has(it.id)) return state.svgText.get(it.id);
  const cached = await idb.get(it.id + ":" + it.rev);
  const text = cached || await (await dbx.download(it.path)).blob.text();
  if (!cached) idb.set(it.id + ":" + it.rev, text);
  state.svgText.set(it.id, text);
  state.thumbs.set(it.id, svgUrl(text));
  repaint(it);
  return text;
}
function repaint(it) {
  const tile = $("grid").querySelector(`[data-id="${CSS.escape(it.id)}"]`);
  if (tile) paintThumb(tile, it);
}

// ── insert ──────────────────────────────────────────────────
async function insert(it, tile) {
  tile.classList.add("busy");
  try {
    let asset;
    if (it.kind === "svg") {
      let text = await loadSvg(it);
      if (state.color) text = recolorSvg(text, state.color, { keepWhite: state.keepWhite });
      asset = { kind: "svg", data: text, natural: svgSize(text), name: it.name };
    } else {
      const { blob } = await dbx.download(it.path);
      asset = { kind: "raster", data: await blobToBase64(blob), natural: await imageSize(blob), name: it.name };
    }
    try { toast(await insertAsset(asset)); }
    catch (err) {
      if (asset.kind !== "raster") throw err;
      // Very large images can be refused by PowerPoint: retry with a 2048px version.
      const small = await dbx.bigThumbnail(it.path);
      toast(await insertAsset({ ...asset, data: await blobToBase64(small), natural: await imageSize(small) }) + " (reduced size)");
    }
  } catch (e) { handleError(e); }
  finally { tile.classList.remove("busy"); }
}

// ── recolor controls ────────────────────────────────────────
function renderPalette() {
  $("palette").innerHTML = Object.keys(CONFIG.palettes).map((p) => `<option>${escapeHtml(p)}</option>`).join("");
  $("palette").value = state.palette;
  const sw = $("swatches");
  sw.innerHTML = "";
  const add = (hex, name, cls = "") => {
    const b = document.createElement("button");
    b.className = "swatch " + cls + (state.color === hex ? " on" : "");
    if (hex) b.style.background = hex;
    b.title = name; b.setAttribute("aria-label", name);
    b.onclick = () => { state.color = hex; renderPalette(); renderGrid(); };
    sw.appendChild(b);
  };
  add(null, "Original colors", "original");
  for (const c of CONFIG.palettes[state.palette] || []) add(c.hex, `${c.name} ${c.hex}`);
}
$("palette").onchange = (e) => { state.palette = e.target.value; state.color = null; savePrefs(); renderPalette(); renderGrid(); };
$("keep-white").onchange = (e) => { state.keepWhite = e.target.checked; savePrefs(); if (state.color) renderGrid(); };

// ── search / filter ─────────────────────────────────────────
let searchTimer;
$("search").oninput = (e) => { clearTimeout(searchTimer); searchTimer = setTimeout(() => { state.query = e.target.value; scheduleProductSearch(); applyFilter(); }, 120); };
$("collection").onchange = (e) => { state.collection = e.target.value; savePrefs(); applyFilter(); };
$("btn-refresh").onclick = () => refresh();

// ── upload ──────────────────────────────────────────────────
let uploadFiles = [];
function openUpload(files = []) {
  uploadFiles = files.filter((f) => lib.IMAGE_EXT.test(f.name));
  $("up-files").value = "";
  $("up-collection").value = state.collection !== "__all" ? state.collection : "";
  $("up-tags").value = "";
  $("up-msg").textContent = files.length && !uploadFiles.length ? "Only SVG, PNG, and JPG files can be added." : "";
  renderUploadList();
  panel("panel-upload");
}
function renderUploadList() {
  $("up-list").innerHTML = uploadFiles.map((f) => `<li>${escapeHtml(f.name)}</li>`).join("");
  $("up-go").disabled = !uploadFiles.length;
}
$("btn-add").onclick = () => openUpload();
$("up-files").onchange = (e) => { uploadFiles = [...e.target.files].filter((f) => lib.IMAGE_EXT.test(f.name)); renderUploadList(); };
$("up-cancel").onclick = () => panel(null);
$("up-go").onclick = async () => {
  const collection = $("up-collection").value.trim() || "Unsorted";
  const tags = lib.parseTags($("up-tags").value);
  $("up-go").disabled = true;
  let done = 0;
  try {
    for (const f of uploadFiles) {
      $("up-msg").textContent = `Uploading ${done + 1} of ${uploadFiles.length}: ${f.name}`;
      await lib.addFile(state.libraryPath, collection, f, tags, state.account && state.account.name);
      done++;
    }
    panel(null);
    toast(`Added ${done} image${done === 1 ? "" : "s"} to ${collection}`);
    state.collection = collection; savePrefs();
    await refresh();
  } catch (e) {
    $("up-msg").textContent = `Stopped after ${done}: ${e.message}`;
    $("up-go").disabled = false;
  }
};

// Drag and drop anywhere on the pane
let dragDepth = 0;
const hasFiles = (e) => e.dataTransfer && [...e.dataTransfer.types].includes("Files");
window.addEventListener("dragenter", (e) => { if (!hasFiles(e) || $("view-library").hidden) return; dragDepth++; $("drop").hidden = false; });
window.addEventListener("dragleave", () => { if (--dragDepth <= 0) { dragDepth = 0; $("drop").hidden = true; } });
window.addEventListener("dragover", (e) => { if (hasFiles(e)) e.preventDefault(); });
window.addEventListener("drop", (e) => {
  if (!hasFiles(e)) return;
  e.preventDefault(); dragDepth = 0; $("drop").hidden = true;
  if (!$("view-library").hidden) openUpload([...e.dataTransfer.files]);
});

// ── edit / remove ───────────────────────────────────────────
function openEdit(it) {
  state.editing = it;
  $("ed-name").textContent = it.name;
  $("ed-img").src = displaySrc(it) || "";
  $("ed-tags").value = it.tags.join(", ");
  $("ed-collection").value = it.collection;
  $("ed-msg").textContent = "";
  const rm = $("ed-remove"); rm.classList.remove("armed"); rm.textContent = "Remove from library";
  panel("panel-edit");
}
$("ed-cancel").onclick = () => panel(null);
$("ed-save").onclick = async () => {
  const it = state.editing;
  const tags = lib.parseTags($("ed-tags").value);
  const col = $("ed-collection").value.trim();
  $("ed-save").disabled = true;
  try {
    if (tags.join(",") !== it.tags.join(",")) await lib.setTags(state.libraryPath, it.id, tags);
    if (col && col !== it.collection) await lib.moveToCollection(state.libraryPath, it, col);
    panel(null); toast("Saved"); await refresh();
  } catch (e) { $("ed-msg").textContent = e.message; }
  finally { $("ed-save").disabled = false; }
};
$("ed-remove").onclick = async () => {
  const b = $("ed-remove");
  if (!b.classList.contains("armed")) { b.classList.add("armed"); b.textContent = "Click again to remove"; return; }
  try {
    await lib.remove(state.libraryPath, state.editing);
    panel(null); toast(`Moved "${state.editing.name}" to _Removed`); await refresh();
  } catch (e) { $("ed-msg").textContent = e.message; }
};

// ── settings ────────────────────────────────────────────────
$("btn-settings").onclick = () => {
  $("set-account").textContent = state.account ? `${state.account.name} (${state.account.email})` : "…";
  $("set-path").value = state.libraryPath;
  try { $("set-autoshow").checked = !!Office.context.document.settings.get("Office.AutoShowTaskpaneWithDocument"); } catch { /* not supported */ }
  panel("panel-settings");
};
$("set-cancel").onclick = () => panel(null);
$("set-save").onclick = async () => {
  let p = $("set-path").value.trim();
  if (p && !p.startsWith("/")) p = "/" + p;
  state.libraryPath = p || CONFIG.libraryPath;
  savePrefs(); panel(null); await refresh();
};
$("set-autoshow").onchange = (e) => {
  try {
    const st = Office.context.document.settings;
    if (e.target.checked) { st.set("Office.AutoShowTaskpaneWithDocument", true); st.remove("slib.autoshowOff"); }
    else { st.remove("Office.AutoShowTaskpaneWithDocument"); st.set("slib.autoshowOff", true); }
    st.saveAsync((r) => toast(r.status === Office.AsyncResultStatus.Succeeded
      ? (e.target.checked ? "On — save the file to keep it" : "Off — save the file to keep it")
      : "Couldn't change that setting", r.status !== Office.AsyncResultStatus.Succeeded));
  } catch (err) { handleError(err); }
};
$("set-signout").onclick = () => { dbx.signOut(); panel(null); showSignIn("Signed out."); };

// ── start ───────────────────────────────────────────────────
// Match PowerPoint's own theme (White, Colorful, Dark Gray, Black) so the panel blends in.
function hexRgb(h) { const m = /^#?([0-9a-f]{6})$/i.exec(h || ""); if (!m) return null; const n = parseInt(m[1], 16); return [n >> 16, (n >> 8) & 255, n & 255]; }
function mix(a, b, t) { const A = hexRgb(a), B = hexRgb(b); if (!A || !B) return a; return "#" + A.map((v, i) => Math.round(v * (1 - t) + B[i] * t).toString(16).padStart(2, "0")).join(""); }
function applyOfficeTheme() {
  try {
    const t = Office.context.officeTheme;
    if (!t || !hexRgb(t.bodyBackgroundColor)) return;
    const bg = t.bodyBackgroundColor, fg = t.bodyForegroundColor;
    const [r, g, b] = hexRgb(bg); const dark = (0.299 * r + 0.587 * g + 0.114 * b) < 128;
    const css = document.documentElement.style;
    css.setProperty("--bg", bg); css.setProperty("--fg", fg);
    css.setProperty("--ctrl-bg", t.controlBackgroundColor || bg); css.setProperty("--ctrl-fg", t.controlForegroundColor || fg);
    css.setProperty("--muted", mix(fg, bg, 0.4));
    css.setProperty("--line", mix(fg, bg, dark ? 0.75 : 0.85));
    css.setProperty("--tile", mix(fg, bg, dark ? 0.88 : 0.94));
    css.setProperty("--hover", mix(fg, bg, dark ? 0.82 : 0.9));
    document.documentElement.classList.toggle("dark", dark);
  } catch { /* theme not available: keep light defaults */ }
}

// Auto-open: on by default. The first time the panel opens in a file, that file is tagged to
// reopen the panel automatically. Unticking in Settings turns it off for that file only.
function applyAutoShowDefault() {
  try {
    const st = Office.context.document.settings;
    if (st.get("slib.autoshowOff") === true || st.get("Office.AutoShowTaskpaneWithDocument") === true) return;
    st.set("Office.AutoShowTaskpaneWithDocument", true);
    st.saveAsync(() => {});
  } catch { /* not supported here */ }
}

async function start() {
  if (!dbx.isSignedIn()) return showSignIn();
  try { state.account = await dbx.currentAccount(); }
  catch (e) { return handleError(e); }
  show("view-library");
  $("keep-white").checked = state.keepWhite;
  renderPalette();
  await refresh();
}

Office.onReady(() => {
  applyOfficeTheme();
  try { Office.context.document.addHandlerAsync(Office.EventType.OfficeThemeChanged, applyOfficeTheme); } catch { /* not supported */ }
  loadPrefs(); applyAutoShowDefault(); start();
});
