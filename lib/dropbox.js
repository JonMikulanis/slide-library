// Dropbox access: sign-in (OAuth PKCE, no secret), token refresh, and the few API calls
// the library needs. There is deliberately NO delete call in this file.
import { CONFIG } from "../config.js?v=5";

const LS_KEY = "slib.dropbox.v1";
const API = "https://api.dropboxapi.com/2/";
const CONTENT = "https://content.dropboxapi.com/2/";

function readState() { try { return JSON.parse(localStorage.getItem(LS_KEY)) || {}; } catch { return {}; } }
function writeState(s) { try { localStorage.setItem(LS_KEY, JSON.stringify(s)); } catch { /* storage blocked */ } }

export function isSignedIn() { return !!readState().refresh_token; }
export function signOut() { try { localStorage.removeItem(LS_KEY); } catch { /* ignore */ } rootNsPromise = null; }

export function redirectUri() { return new URL("../auth-callback.html", import.meta.url).href; }

/** Opens the Office dialog that walks through Dropbox sign-in. */
export function signIn() {
  return new Promise((resolve, reject) => {
    const url = new URL("../auth-start.html", import.meta.url).href;
    Office.context.ui.displayDialogAsync(url, { height: 70, width: 35, promptBeforeOpen: false }, (r) => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(r.error.message));
      const dialog = r.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
        dialog.close();
        let msg;
        try { msg = JSON.parse(arg.message); } catch { return reject(new Error("Sign-in returned an unreadable reply")); }
        if (msg.error) return reject(new Error(msg.error));
        writeState({
          refresh_token: msg.refresh_token,
          access_token: msg.access_token,
          expires_at: Date.now() + (msg.expires_in - 60) * 1000,
        });
        rootNsPromise = null;
        resolve();
      });
      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => reject(new Error("Sign-in window was closed")));
    });
  });
}

// ── Sign-in through the person's own browser (works with "Continue with Google", SSO, passkeys).
// Dropbox shows a one-time code after "Allow"; the person pastes it into the pane.
const PKCE_KEY = "slib.pkce.browser";
const b64url = (bytes) => btoa(String.fromCharCode(...bytes)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");

export async function startBrowserSignIn() {
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(48)));
  const challenge = b64url(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))));
  try { localStorage.setItem(PKCE_KEY, verifier); } catch { /* ignore */ }
  const u = new URL("https://www.dropbox.com/oauth2/authorize");
  u.search = new URLSearchParams({
    client_id: CONFIG.dropboxAppKey, response_type: "code",
    code_challenge: challenge, code_challenge_method: "S256", token_access_type: "offline",
  }); // no redirect_uri → Dropbox displays the code to copy
  const url = u.href;
  try {
    if (Office.context.requirements.isSetSupported("OpenBrowserWindowApi", "1.1")) {
      Office.context.ui.openBrowserWindow(url);
      return { url, opened: true };
    }
  } catch { /* fall through */ }
  const w = window.open(url, "_blank");
  return { url, opened: !!w };
}

export async function finishBrowserSignIn(code) {
  let verifier = null;
  try { verifier = localStorage.getItem(PKCE_KEY); } catch { /* ignore */ }
  if (!verifier) throw new Error("Click 'Sign in with Dropbox' first, then paste the code.");
  const r = await fetch("https://api.dropboxapi.com/oauth2/token", {
    method: "POST",
    body: new URLSearchParams({ grant_type: "authorization_code", code: code.trim(), client_id: CONFIG.dropboxAppKey, code_verifier: verifier }),
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(/invalid_grant|code/i.test(j.error_description || j.error || "")
    ? "That code didn't work. Codes work once and expire quickly. Click 'Sign in with Dropbox' to get a new one."
    : (j.error_description || "Dropbox refused the sign-in"));
  try { localStorage.removeItem(PKCE_KEY); } catch { /* ignore */ }
  writeState({ refresh_token: j.refresh_token, access_token: j.access_token, expires_at: Date.now() + (j.expires_in - 60) * 1000 });
  rootNsPromise = null;
}

async function accessToken() {
  const s = readState();
  if (!s.refresh_token) throw Object.assign(new Error("Not signed in to Dropbox"), { code: "NOT_SIGNED_IN" });
  if (s.access_token && Date.now() < s.expires_at) return s.access_token;
  const r = await fetch("https://api.dropboxapi.com/oauth2/token", {
    method: "POST",
    body: new URLSearchParams({ grant_type: "refresh_token", refresh_token: s.refresh_token, client_id: CONFIG.dropboxAppKey }),
  });
  if (!r.ok) {
    if (r.status === 400 || r.status === 401) signOut();
    throw Object.assign(new Error("Dropbox sign-in expired — please sign in again"), { code: "NOT_SIGNED_IN" });
  }
  const j = await r.json();
  s.access_token = j.access_token;
  s.expires_at = Date.now() + (j.expires_in - 60) * 1000;
  writeState(s);
  return s.access_token;
}

// Team Dropbox: shared/team folders live under the team root, so every call is pointed there.
let rootNsPromise = null;
function rootNamespace() {
  if (!rootNsPromise) {
    rootNsPromise = (async () => {
      const t = await accessToken();
      const r = await fetch(API + "users/get_current_account", {
        method: "POST", headers: { Authorization: "Bearer " + t },
      });
      if (!r.ok) { rootNsPromise = null; throw new Error("Couldn't read your Dropbox account"); }
      const acct = await r.json();
      return { ns: acct.root_info && acct.root_info.root_namespace_id, name: acct.name && acct.name.display_name, email: acct.email };
    })();
  }
  return rootNsPromise;
}
export async function currentAccount() { return rootNamespace(); }

// Dropbox-API-Arg must be ASCII: escape anything else.
function argHeader(obj) {
  return JSON.stringify(obj).replace(/[\u007f-￿]/g, (c) => "\\u" + ("000" + c.charCodeAt(0).toString(16)).slice(-4));
}

async function headers(extra = {}) {
  const [t, root] = [await accessToken(), await rootNamespace()];
  const h = { Authorization: "Bearer " + t, ...extra };
  if (root.ns) h["Dropbox-API-Path-Root"] = JSON.stringify({ ".tag": "root", root: root.ns });
  return h;
}

async function send(url, init, tries = 3) {
  const r = await fetch(url, init);
  if (r.status === 429 && tries > 0) {
    const wait = (parseFloat(r.headers.get("Retry-After")) || 1) * 1000;
    await new Promise((res) => setTimeout(res, wait));
    return send(url, init, tries - 1);
  }
  if (!r.ok) {
    let summary = "";
    try { const j = await r.clone().json(); summary = j.error_summary || ""; } catch { summary = await r.text().catch(() => ""); }
    const e = new Error(`Dropbox error ${r.status}: ${summary}`);
    e.status = r.status; e.summary = summary;
    throw e;
  }
  return r;
}

export async function rpc(endpoint, args) {
  const r = await send(API + endpoint, {
    method: "POST",
    headers: await headers({ "Content-Type": "application/json" }),
    body: JSON.stringify(args),
  });
  return r.json();
}

/** Returns { blob, rev } */
export async function download(path) {
  const r = await send(CONTENT + "files/download", {
    method: "POST", headers: await headers({ "Dropbox-API-Arg": argHeader({ path }) }),
  });
  let rev = null;
  try { rev = JSON.parse(r.headers.get("Dropbox-API-Result") || "{}").rev || null; } catch { /* header not exposed */ }
  return { blob: await r.blob(), rev };
}

/** mode: "add" (never overwrites; renames on clash) or { update: rev } (fails if someone else saved first). */
export async function upload(path, data, mode = "add") {
  const m = mode === "add" ? { ".tag": "add" } : { ".tag": "update", update: mode.update };
  const r = await send(CONTENT + "files/upload", {
    method: "POST",
    headers: await headers({
      "Content-Type": "application/octet-stream",
      "Dropbox-API-Arg": argHeader({ path, mode: m, autorename: mode === "add", mute: true }),
    }),
    body: data,
  });
  return r.json();
}

export async function listAll(path) {
  let res = await rpc("files/list_folder", { path, recursive: true, include_deleted: false, limit: 2000 });
  const entries = [...res.entries];
  while (res.has_more) {
    res = await rpc("files/list_folder/continue", { cursor: res.cursor });
    entries.push(...res.entries);
  }
  return entries;
}

/** Dropbox search (names only) under a folder. Returns file and folder metadata. */
export async function search(query, path, maxPages = 2) {
  let res = await rpc("files/search_v2", {
    query, options: { path, max_results: 1000, file_status: "active", filename_only: true },
  });
  const out = res.matches.map((m) => m.metadata && m.metadata.metadata).filter(Boolean);
  let pages = 1;
  while (res.has_more && pages < maxPages) {
    res = await rpc("files/search/continue_v2", { cursor: res.cursor });
    out.push(...res.matches.map((m) => m.metadata && m.metadata.metadata).filter(Boolean));
    pages++;
  }
  return out;
}

/** Large preview (max 2048x1536) of an image, as base64 — used if a full-size image is too big to insert. */
export async function bigThumbnail(path) {
  const r = await send(CONTENT + "files/get_thumbnail_v2", {
    method: "POST",
    headers: await headers({ "Dropbox-API-Arg": argHeader({ resource: { ".tag": "path", path }, format: "png", size: "w2048h1536", mode: "fitone_bestfit" }) }),
  });
  return r.blob();
}

export async function getMetadata(path) {
  try { return await rpc("files/get_metadata", { path }); }
  catch (e) { if (e.status === 409 && /not_found/.test(e.summary)) return null; throw e; }
}

export async function ensureFolder(path) {
  try { await rpc("files/create_folder_v2", { path, autorename: false }); }
  catch (e) { if (!(e.status === 409 && /conflict/.test(e.summary))) throw e; }
}

/** Moves within the library only (used for "Remove", which goes to _Removed — never a delete). */
export async function move(fromPath, toPath) {
  return rpc("files/move_v2", { from_path: fromPath, to_path: toPath, autorename: true });
}

/** Up to 25 per call. Returns Map(path_lower → base64 PNG). */
export async function thumbnails(paths) {
  const out = new Map();
  for (let i = 0; i < paths.length; i += 25) {
    const chunk = paths.slice(i, i + 25);
    const r = await send(CONTENT + "files/get_thumbnail_batch", {
      method: "POST",
      headers: await headers({ "Content-Type": "application/json" }),
      body: JSON.stringify({ entries: chunk.map((p) => ({ path: p, format: "png", size: "w256h256", mode: "fitone_bestfit" })) }),
    });
    const j = await r.json();
    j.entries.forEach((e, k) => { if (e[".tag"] === "success") out.set(chunk[k].toLowerCase(), e.thumbnail); });
  }
  return out;
}
