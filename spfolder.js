/* ==========================================================================
   MIDU-Team Hub — SharePoint folder mode (spfolder.js) · Update 125 (30 Nov 2026)
   --------------------------------------------------------------------------
   The Hub's data already lives in SharePoint: site MIDU Logistics › Documents › MIDU Hub Data.
   Until now every PC opened it through the OneDrive-synced copy (File System Access API).
   This file lets the Hub open the SAME folder directly in SharePoint, through Microsoft
   sign-in (app "MIDU Team Hub", delegated User.Read + Sites.Selected, granted by IT on the
   MIDU Logistics site only). Nothing is copied or moved: same files, same JSON, same Excel.

   How: SPDir / SPFile below behave like the browser's folder / file handles
   (getDirectoryHandle, getFileHandle, entries, removeEntry, getFile, createWritable …),
   so local.js works unchanged. Turned on per PC with "☁ Connect with Microsoft"
   (remembered in localStorage "midu-sp"); "Close folder" turns it off again.
   ========================================================================== */
const HUBSP = {
  on: false, app: null, acc: null, drive: "", err: "",
  clientId: "a33dabca-cf36-4556-b493-426d16d6f26b",
  tenantId: (typeof M365_CONFIG !== "undefined" && M365_CONFIG.tenantId) || "464e5e59-26fe-4715-ac16-9efb6ccf733f",
  site: "mblaec.sharepoint.com:/sites/MIDULogistics", folder: "MIDU Hub Data",
  scopes: ["User.Read", "Sites.Selected"]
};
HUBSP.flag = () => { try { return localStorage.getItem("midu-sp") === "1"; } catch (e) { return false; } };
HUBSP.setFlag = v => { try { v ? localStorage.setItem("midu-sp", "1") : localStorage.removeItem("midu-sp"); } catch (e) {} };

/* ---------- sign-in ---------- */
HUBSP.msal = async function () {
  if (HUBSP.app) return HUBSP.app;
  if (typeof msal === "undefined") throw new Error("Microsoft sign-in library not loaded.");
  HUBSP.app = new msal.PublicClientApplication({
    auth: { clientId: HUBSP.clientId, authority: "https://login.microsoftonline.com/" + HUBSP.tenantId, redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: "localStorage" }
  });
  if (HUBSP.app.initialize) await HUBSP.app.initialize();
  const r = await HUBSP.app.handleRedirectPromise().catch(e => { console.warn("[hub] sign-in", e); HUBSP.err = e.errorMessage || e.message; return null; });
  if (r && r.account) HUBSP.setFlag(true);
  HUBSP.acc = (r && r.account) || HUBSP.app.getAllAccounts()[0] || null;
  if (HUBSP.acc) HUBSP.app.setActiveAccount(HUBSP.acc);
  return HUBSP.app;
};
/* Update 145: ONE token for all parallel calls (kept until 5 min before it expires), a quiet retry when renewal fails,
   and no automatic jump to the Microsoft page while the Hub is in use (that looked like "the page refreshes by itself /
   goes back to Demo, then signs in by itself" and lost unsaved work). While the Hub is still opening, the redirect stays automatic. */
HUBSP.tok = null; HUBSP.tokExp = 0; HUBSP.tokP = null;
HUBSP.token = async function () {
  if (HUBSP.tok && Date.now() < HUBSP.tokExp - 5 * 60 * 1000) return HUBSP.tok;
  if (HUBSP.tokP) return HUBSP.tokP;
  HUBSP.tokP = (async () => {
    const app = await HUBSP.msal(); const req = { scopes: HUBSP.scopes, account: HUBSP.acc };
    let r = null, last = null;
    for (const extra of [{}, { forceRefresh: true }]) {
      try { r = await app.acquireTokenSilent(Object.assign({}, req, extra)); if (r && r.accessToken) break; } catch (e) { last = e; r = null; }
      await new Promise(ok => setTimeout(ok, 800));
    }
    if (r && r.accessToken) { HUBSP.tok = r.accessToken; HUBSP.tokExp = r.expiresOn ? +new Date(r.expiresOn) : Date.now() + 50 * 60 * 1000; return HUBSP.tok; }
    try { localStorage.setItem("midu-sp-why", new Date().toISOString() + " " + ((last && (last.errorCode || last.message)) || "no token")); } catch (e) {}
    if (!HUBSP.on || !(typeof LOCAL !== "undefined" && LOCAL.connected)) { await app.acquireTokenRedirect(req); throw new Error("Signing in again with Microsoft …"); }
    HUBSP.expiredBar(); const e = new Error("Microsoft sign-in expired – press \"Sign in again\" at the top (unsaved changes: note them first)."); e.status = 401; throw e;
  })().finally(() => { HUBSP.tokP = null; });
  return HUBSP.tokP;
};
HUBSP.expiredBar = function () {
  if (document.getElementById("spExp")) return;
  const b = document.createElement("div"); b.id = "spExp";
  b.style.cssText = "position:fixed;left:0;right:0;top:0;z-index:9999;background:#B45309;color:#fff;padding:9px 14px;font:13px/1.45 Segoe UI,Arial,sans-serif;display:flex;gap:10px;align-items:center;flex-wrap:wrap;box-shadow:0 2px 10px rgba(0,0,0,.3)";
  b.innerHTML = `<b>☁ Microsoft sign-in expired.</b><span>Saving to SharePoint is paused. Press <b>Sign in again</b> (the Hub reloads – anything not yet saved must be entered again).</span><span style="flex:1"></span><button id="spExpGo" style="background:#fff;color:#B45309;border:0;border-radius:6px;padding:5px 10px;font-weight:700;cursor:pointer">Sign in again</button>`;
  document.body.appendChild(b);
  b.querySelector("#spExpGo").onclick = async () => { try { const app = await HUBSP.msal(); await app.acquireTokenRedirect({ scopes: HUBSP.scopes, account: HUBSP.acc }); } catch (e) { alert(e.message); } };
};
/** Button "☁ Connect with Microsoft": sign in (once), then open MIDU Hub Data from SharePoint. */
HUBSP.connect = async function () {
  await HUBSP.msal(); HUBSP.setFlag(true);
  if (!HUBSP.acc) { await HUBSP.app.loginRedirect({ scopes: HUBSP.scopes, prompt: "select_account" }); return; }
  location.reload();
};

/* ---------- Microsoft Graph ---------- */
HUBSP.g = async function (method, url, body, opt = {}) {
  const full = /^https:/.test(url) ? url : "https://graph.microsoft.com/v1.0" + url;
  for (let i = 0; i < 6; i++) {
    const headers = { Authorization: "Bearer " + await HUBSP.token() };
    let payload = body;
    if (body !== undefined && !(body instanceof Blob) && !(body instanceof ArrayBuffer)) { headers["Content-Type"] = "application/json"; payload = JSON.stringify(body); }
    if (opt.type) headers["Content-Type"] = opt.type;
    let r;
    try { r = await fetch(full, { method, headers, body: payload }); }
    catch (e) { if (i < 5) { await new Promise(ok => setTimeout(ok, 1000 * (i + 1))); continue; } throw new Error("No connection to SharePoint – check the internet and try again."); }
    if (r.status === 401 && i === 0) { HUBSP.tok = null; HUBSP.tokExp = 0; continue; }   // kept token refused: get a fresh one once
    if (r.status === 429 || r.status === 503 || r.status === 504) { await new Promise(ok => setTimeout(ok, (+r.headers.get("Retry-After") || 2 ** i) * 1000)); continue; }
    if (opt.raw) { if (!r.ok) { const e = new Error("SharePoint " + r.status); e.status = r.status; throw e; } return r; }
    if (r.status === 204) return null;
    const j = await r.json().catch(() => ({}));
    if (!r.ok) { const e = new Error((j.error && j.error.message) || ("SharePoint error " + r.status)); e.status = r.status; e.code = j.error && j.error.code; throw e; }
    return j;
  }
  throw new Error("SharePoint is busy – try again in a minute.");
};
const spEnc = n => encodeURIComponent(n).replace(/'/g, "%27");
const spNotFound = n => { try { return new DOMException("\"" + n + "\" was not found.", "NotFoundError"); } catch (e) { const x = new Error("\"" + n + "\" was not found."); x.name = "NotFoundError"; return x; } };
const spTypeErr = n => { try { return new DOMException("\"" + n + "\" is not the expected type.", "TypeMismatchError"); } catch (e) { const x = new Error(n); x.name = "TypeMismatchError"; return x; } };
const SP_SEL = "$select=id,name,folder,file,size,lastModifiedDateTime,parentReference";
/* Speed (SharePoint answers in ~0.4 s per call, the Hub reads ~30 files one after another):
   - folder listings are remembered for HUBSP.TTL ms, so looking up a file does not cost a call;
   - listings include each file's direct download link, so reading a file is one download;
   - on connect, all JSON data files are downloaded in parallel once (HUBSP.prefetch); each prefetched
     copy is used ONE time only (the first read), later reads – e.g. the re-read before saving – are live. */
HUBSP.TTL = 20000; HUBSP.lc = {}; HUBSP.pre = {};
/* Update 138 (2 Dec 2026): a download link always serves the file's CURRENT content and stays valid about an hour,
   so a link from a listing is reused for 30 min instead of asking SharePoint for the file again before every read.
   And every full load (after the PIN, and the automatic reload after 5 minutes) first refreshes the listings and
   downloads all data files in parallel (HUBSP.prefetch), unless that was just done – before, the files were read
   one after another (~16 s for 39 calls) once the 20-second listing cache had expired while the user typed the PIN. */
HUBSP.UTTL = 30 * 60 * 1000; HUBSP.preT = 0;
HUBSP.forget = id => { delete HUBSP.lc[id]; };
/* Update 143 (2 Dec 2026): people who were given only SOME folders (e.g. the HSE manager: 07 HSE, 00 System, Signatures) cannot open
   "MIDU Hub Data" itself. The Hub then uses a virtual top folder: each sub-folder is reached directly by its path
   (MIDU Hub Data/07 HSE …), which only needs access to that sub-folder. Before, "Connect with Microsoft" silently stayed in Demo. */
const spPath = p => String(p).split("/").map(spEnc).join("/");
HUBSP.TOP = () => Object.values(typeof AREAS !== "undefined" ? AREAS : {}).concat(["Signatures", "Backups"]);
HUBSP.list = async function (dir) {
  if (!dir.id) {   // virtual top folder: try every known sub-folder by path, in parallel
    const c0 = HUBSP.lc["p:" + dir.path]; if (c0 && Date.now() - c0.t < HUBSP.TTL) return c0.items;
    const found = (await Promise.all(HUBSP.TOP().map(n => dir._child(n).catch(() => null)))).filter(Boolean);
    const now = Date.now(); found.forEach(x => { x._t = now; }); HUBSP.lc["p:" + dir.path] = { t: now, items: found }; return found;
  }
  const c = HUBSP.lc[dir.id]; if (c && Date.now() - c.t < HUBSP.TTL) return c.items;
  const items = []; let u = `/drives/${dir.drive}/items/${dir.id}/children?$top=999`;
  while (u) { const j = await HUBSP.g("GET", u); items.push(...(j.value || [])); u = j["@odata.nextLink"] || null; }
  const now = Date.now(); items.forEach(x => { x._t = now; });            // Update 138: the listing's download link is reused for HUBSP.UTTL
  HUBSP.lc[dir.id] = { t: now, items }; return items;
};
async function spPool(list, n, fn) { const q = list.slice(); await Promise.all(Array.from({ length: Math.min(n, q.length) }, async () => { while (q.length) { const x = q.shift(); try { await fn(x); } catch (e) { console.warn("[hub] prefetch", e); } } })); }

/* ---------- folder / file handles (same shape as the browser's) ---------- */
class SPDir {
  constructor(it, path) { this.kind = "directory"; this.name = it.name; this.id = it.id || null; this.drive = (it.parentReference && it.parentReference.driveId) || HUBSP.drive; this.sp = true; this.path = path || null; }
  async queryPermission() { return "granted"; }
  async requestPermission() { return "granted"; }
  async isSameEntry(o) { return !!o && o.id === this.id; }
  async _child(name) {
    if (!this.id) {   // virtual top folder: look the child up by its full path
      const c0 = HUBSP.lc["p:" + this.path]; if (c0 && Date.now() - c0.t < HUBSP.TTL) { const low = String(name).toLowerCase(), f = c0.items.find(x => String(x.name).toLowerCase() === low); if (f) return f; }
      try { return await HUBSP.g("GET", `/drives/${this.drive}/root:/${spPath(this.path + "/" + name)}?${SP_SEL}`); }
      catch (e) { if (e.status === 404 || e.status === 403) return null; throw e; }
    }
    const c = HUBSP.lc[this.id];
    if (c && Date.now() - c.t < HUBSP.TTL) { const low = String(name).toLowerCase(); return c.items.find(x => String(x.name).toLowerCase() === low) || null; }
    try { return await HUBSP.g("GET", `/drives/${this.drive}/items/${this.id}:/${spEnc(name)}`); }
    catch (e) { if (e.status === 404) return null; throw e; }
  }
  async getDirectoryHandle(name, o = {}) {
    let it = await this._child(name);
    if (!it) {
      if (!o.create) throw spNotFound(name);
      const base = this.id ? `/drives/${this.drive}/items/${this.id}/children` : `/drives/${this.drive}/root:/${spPath(this.path)}:/children`;
      try { it = await HUBSP.g("POST", base, { name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }); }
      catch (e) { if (e.status === 409) { HUBSP.forget(this.id || "p:" + this.path); it = await this._child(name); } else throw e; }
      HUBSP.forget(this.id || "p:" + this.path);
    }
    if (!it.folder) throw spTypeErr(name);
    return new SPDir(it, this.path ? this.path + "/" + name : null);
  }
  async getFileHandle(name, o = {}) {
    const it = await this._child(name);
    if (!it) { if (!o.create) throw spNotFound(name); return new SPFile({ name }, this); }
    if (it.folder) throw spTypeErr(name);
    return new SPFile(it, this);
  }
  async removeEntry(name) {
    const it = await this._child(name); if (!it) throw spNotFound(name);
    await HUBSP.g("DELETE", `/drives/${this.drive}/items/${it.id}`); HUBSP.forget(this.id);
  }
  async *entries() {
    // listings come from the cache (≤ HUBSP.TTL old): the Hub lists _data to look for OneDrive conflict copies, which do not happen in SharePoint
    for (const it of await HUBSP.list(this)) yield [it.name, it.folder ? new SPDir(it) : new SPFile(it, this)];
  }
  async *values() { for await (const [, h] of this.entries()) yield h; }
  async *keys() { for await (const [n] of this.entries()) yield n; }
  [Symbol.asyncIterator]() { return this.entries(); }
}
class SPFile {
  constructor(it, parent) { this.kind = "file"; this.name = it.name; this.id = it.id || null; this.it = it.id ? it : null; this.parent = parent; this.drive = parent.drive; this.sp = true; }
  async queryPermission() { return "granted"; }
  async requestPermission() { return "granted"; }
  async isSameEntry(o) { return !!o && !!this.id && o.id === this.id; }
  async getFile() {
    if (!this.id) { const it = await this.parent._child(this.name); if (!it) throw spNotFound(this.name); this.id = it.id; this.it = it; }
    const p = HUBSP.pre[this.id];
    if (p) { delete HUBSP.pre[this.id]; return p; }                       // prefetched copy, used once
    let it = this.it, r = null;
    if (!it || !it["@microsoft.graph.downloadUrl"] || Date.now() - (it._t || 0) > HUBSP.UTTL) { it = await HUBSP.g("GET", `/drives/${this.drive}/items/${this.id}`); it._t = Date.now(); this.it = it; }
    const url = it["@microsoft.graph.downloadUrl"];
    r = url ? await fetch(url, { cache: "no-store" }) : await HUBSP.g("GET", `/drives/${this.drive}/items/${this.id}/content`, undefined, { raw: true });
    if (!r.ok) throw new Error(this.name + ": SharePoint " + r.status);
    const blob = await r.blob();
    return new File([blob], this.name, { type: (it.file && it.file.mimeType) || blob.type || "", lastModified: Date.parse(it.lastModifiedDateTime) || Date.now() });
  }
  async createWritable() {
    const parts = [], self = this;
    return {
      async write(d) { if (d && typeof d === "object" && d.type === "write") d = d.data; if (d !== undefined && d !== null) parts.push(d); },
      async seek() {}, async truncate() {}, async abort() { parts.length = 0; },
      async close() { const it = await HUBSP.upload(self.parent, self.name, new Blob(parts)); self.id = it.id; self.it = null; delete HUBSP.pre[it.id]; HUBSP.forget(self.parent.id); }
    };
  }
}
/** Save a file into a SharePoint folder (simple upload ≤ 4 MB, upload session above). */
HUBSP.upload = async function (dir, name, blob) {
  const base = dir.id ? `/drives/${dir.drive}/items/${dir.id}:/${spEnc(name)}:` : `/drives/${dir.drive}/root:/${spPath(dir.path + "/" + name)}:`;
  if (blob.size <= 4 * 1024 * 1024) return HUBSP.g("PUT", base + "/content", blob, { type: blob.type || "application/octet-stream" });
  const s = await HUBSP.g("POST", base + "/createUploadSession", { item: { "@microsoft.graph.conflictBehavior": "replace" } });
  const chunk = 10 * 320 * 1024; let last = null;
  for (let o = 0; o < blob.size; o += chunk) {
    const part = blob.slice(o, Math.min(o + chunk, blob.size));
    const r = await fetch(s.uploadUrl, { method: "PUT", headers: { "Content-Range": `bytes ${o}-${o + part.size - 1}/${blob.size}` }, body: part });
    if (!r.ok && r.status !== 202) throw new Error(name + ": upload failed (" + r.status + ")");
    last = await r.json().catch(() => null);
  }
  return last || {};
};
/** On connect: list the area folders and download every JSON data file in parallel (8 at a time). */
HUBSP.prefetch = async function (root) {
  const t0 = Date.now();
  /* Update 145: list the top folder, every area folder and every area's _data folder AT THE SAME TIME (by path),
     instead of level after level (top → area → _data: ~3.3 s). The listings fill the cache, so the look-ups that follow cost nothing. */
  if (root.path) {
    const now = Date.now(), d = root.drive, areas = HUBSP.TOP().filter(n => /^\d\d /.test(n));
    const lp = p => HUBSP.g("GET", `/drives/${d}/root:/${spPath(p)}:/children?$top=999`).then(j => (j && j.value) || []).catch(() => null);
    await Promise.all([HUBSP.list(root).catch(() => null)].concat(areas.map(async a => {
      const [kids, dat] = await Promise.all([lp(root.path + "/" + a), lp(root.path + "/" + a + "/_data")]);
      [kids, dat].forEach(L => { if (L && L.length) { L.forEach(x => { x._t = now; }); const pid = L[0].parentReference && L[0].parentReference.id; if (pid) HUBSP.lc[pid] = { t: now, items: L }; } });
    })));
  }
  const top = await HUBSP.list(root), data = [];
  await spPool(top.filter(x => x.folder && /^\d\d /.test(x.name)), 6, async a => {
    const area = new SPDir(a), kids = await HUBSP.list(area), d = kids.find(x => x.folder && x.name === "_data"); if (!d) return;
    const dd = new SPDir(d); (await HUBSP.list(dd)).filter(x => x.file && /\.json$/i.test(x.name)).forEach(x => data.push(x));
  });
  await spPool(data, 16, async x => {
    const u = x["@microsoft.graph.downloadUrl"]; if (!u) return; const r = await fetch(u, { cache: "no-store" }); if (!r.ok) return;
    HUBSP.pre[x.id] = new File([await r.blob()], x.name, { type: "application/json", lastModified: Date.parse(x.lastModifiedDateTime) || Date.now() });
  });
  HUBSP.preT = Date.now(); HUBSP.root = root;
  console.log("[hub] SharePoint prefetch: " + data.length + " files in " + (Date.now() - t0) + " ms");
};/** The MIDU Hub Data folder in SharePoint, as a folder handle. */
HUBSP.rootDir = async function () {
  HUBSP.step = "open the MIDU Logistics site";
  const site = await HUBSP.g("GET", `/sites/${HUBSP.site}?$select=id`);
  HUBSP.step = "open the Documents library";
  const drv = await HUBSP.g("GET", `/sites/${site.id}/drive?$select=id`); HUBSP.drive = drv.id;
  HUBSP.step = "open the folder " + HUBSP.folder;
  let it = null;
  try { it = await HUBSP.g("GET", `/drives/${drv.id}/root:/${spEnc(HUBSP.folder)}?${SP_SEL}`); }
  catch (e) { if (e.status !== 404 && e.status !== 403) throw e; }
  if (it) return new SPDir(it, HUBSP.folder);
  console.log("[hub] no access to \"" + HUBSP.folder + "\" itself – using its sub-folders directly");
  return new SPDir({ name: HUBSP.folder, parentReference: { driveId: drv.id } }, HUBSP.folder);
};

/* ---------- plug into local.js ---------- */
if (typeof LOCAL !== "undefined" && typeof localGetAll === "function") {
  const GA = localGetAll;
  localGetAll = async function () {   // eslint-disable-line no-global-assign
    if (HUBSP.on && HUBSP.root && Date.now() - HUBSP.preT > HUBSP.TTL) { HUBSP.pre = {}; await HUBSP.prefetch(HUBSP.root).catch(e => console.warn("[hub] prefetch", e)); }
    return GA.apply(this, arguments);
  };
}
if (typeof LOCAL !== "undefined") {
  LOCAL.supported = LOCAL.supported || typeof msal !== "undefined";
  const SH = savedHandle;
  savedHandle = async function () {   // eslint-disable-line no-global-assign
    if (HUBSP.flag()) {
      try { HUBSP.step = "Microsoft sign-in"; await HUBSP.msal(); if (HUBSP.acc) { const d = await HUBSP.rootDir(); HUBSP.on = true; HUBSP.step = "read the Hub data"; await HUBSP.prefetch(d).catch(e => console.warn("[hub] prefetch", e)); return d; }
        HUBSP.err = HUBSP.err || "Not signed in with Microsoft on this browser."; }
      catch (e) { console.warn("[hub] SharePoint", e); HUBSP.err = (e.status ? "SharePoint " + e.status + (e.code ? " " + e.code : "") + ": " : "") + e.message; }
      return null;
    }
    const h = await SH(); return h && typeof h.queryPermission === "function" ? h : null;
  };
  const DC = LOCAL.disconnect;
  LOCAL.disconnect = async function () { HUBSP.setFlag(false); HUBSP.on = false; return DC(); };
  /* Update 144: when "Connect with Microsoft" was pressed but the Hub could not open the data, say WHY on screen
     (account, step, SharePoint's message) instead of silently staying in Demo. */
  const LI = LOCAL.init;
  LOCAL.init = async function () {
    let ok = false; try { ok = await LI.apply(this, arguments); } catch (e) { HUBSP.err = e.message; }
    if (!ok && HUBSP.flag()) {
      if (HUBSP.on && HUBSP.root && !HUBSP.err) { try { await checkFolder(HUBSP.root); } catch (e) { HUBSP.err = e.message; HUBSP.step = "find the Hub data (00 System › _data)"; } }
      HUBSP.showErr();
    }
    return ok;
  };
}
/* Update 147 (2 Dec 2026): the linked Excel workbooks (administrator only) were re-read every 30 s and re-written 4 s after every save.
   Through SharePoint each workbook is a large up/download (00 System - Hub data.xlsx took ~10 s) that competed with loading and
   saving. With SharePoint: check every 5 min (not while the window is in the background), first refresh 90 s after opening,
   and the write after saving waits 60 s so several saves go out as one update. Nothing changes in OneDrive-folder mode. */
if (typeof LOCAL !== "undefined") {
  const XC = LOCAL.xlCheck; let lastXc = 0;
  if (XC) LOCAL.xlCheck = function () {
    if (HUBSP.on && (document.hidden || Date.now() - lastXc < 5 * 60 * 1000)) return Promise.resolve();
    lastXc = Date.now(); return XC.apply(this, arguments);
  };
  const XD = LOCAL.xlDaily;
  if (XD) LOCAL.xlDaily = function () { const a = arguments, self = this; if (!HUBSP.on) return XD.apply(self, a); lastXc = Date.now(); return new Promise(ok => setTimeout(() => ok(XD.apply(self, a)), 90000)); };
  if (typeof xlSchedule === "function") {
    xlSchedule = function (areas, months) {   // eslint-disable-line no-global-assign
      areas.forEach(a => LOCAL.xlDirty[a] = 1); (months || []).forEach(m => LOCAL.xlMonths.add(m));
      clearTimeout(LOCAL.xlTimer);
      LOCAL.xlTimer = setTimeout(() => { const a = Object.keys(LOCAL.xlDirty), m = LOCAL.xlMonths; LOCAL.xlDirty = {}; LOCAL.xlMonths = new Set(); LOCAL.xlRefresh(a, m); }, HUBSP.on ? 60000 : 4000);
    };
  }
}
HUBSP.showErr = function () {
  const show = () => {
    if (document.getElementById("spErr")) return;
    const acc = HUBSP.acc ? (HUBSP.acc.username || HUBSP.acc.name || "") : "";
    const b = document.createElement("div"); b.id = "spErr";
    b.style.cssText = "position:fixed;left:0;right:0;top:0;z-index:9999;background:#B91C1C;color:#fff;padding:10px 14px;font:13px/1.45 Segoe UI,Arial,sans-serif;display:flex;gap:10px;align-items:center;flex-wrap:wrap;box-shadow:0 2px 10px rgba(0,0,0,.3)";
    const esc_ = s => String(s || "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
    b.innerHTML = `<b>☁ Connect with Microsoft did not work.</b><span>Account: <b>${esc_(acc || "not signed in")}</b> · Step: <b>${esc_(HUBSP.step || "?")}</b> · ${esc_(HUBSP.err || "unknown error")}</span><span style="flex:1"></span>`
      + `<button id="spErrRetry" style="background:#fff;color:#B91C1C;border:0;border-radius:6px;padding:5px 10px;font-weight:700;cursor:pointer">Try again</button>`
      + `<button id="spErrOther" style="background:transparent;color:#fff;border:1px solid #fff;border-radius:6px;padding:5px 10px;cursor:pointer">Sign in with another account</button>`
      + `<button id="spErrX" style="background:transparent;color:#fff;border:0;font-size:16px;cursor:pointer">✕</button>`;
    document.body.appendChild(b);
    b.querySelector("#spErrRetry").onclick = () => location.reload();
    b.querySelector("#spErrOther").onclick = async () => { try { await HUBSP.msal(); await HUBSP.app.loginRedirect({ scopes: HUBSP.scopes, prompt: "select_account" }); } catch (e) { alert(e.message); } };
    b.querySelector("#spErrX").onclick = () => b.remove();
  };
  if (document.body) show(); else addEventListener("DOMContentLoaded", show);
};
