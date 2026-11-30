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
HUBSP.token = async function () {
  const app = await HUBSP.msal(); const req = { scopes: HUBSP.scopes, account: HUBSP.acc };
  try { const r = await app.acquireTokenSilent(req); if (r && r.accessToken) return r.accessToken; throw new Error("empty token"); }
  catch (e) { await app.acquireTokenRedirect(req); throw new Error("Signing in again with Microsoft …"); }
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

/* ---------- folder / file handles (same shape as the browser's) ---------- */
class SPDir {
  constructor(it) { this.kind = "directory"; this.name = it.name; this.id = it.id; this.drive = (it.parentReference && it.parentReference.driveId) || HUBSP.drive; this.sp = true; }
  async queryPermission() { return "granted"; }
  async requestPermission() { return "granted"; }
  async isSameEntry(o) { return !!o && o.id === this.id; }
  async _child(name) {
    try { return await HUBSP.g("GET", `/drives/${this.drive}/items/${this.id}:/${spEnc(name)}?${SP_SEL}`); }
    catch (e) { if (e.status === 404) return null; throw e; }
  }
  async getDirectoryHandle(name, o = {}) {
    let it = await this._child(name);
    if (!it) {
      if (!o.create) throw spNotFound(name);
      try { it = await HUBSP.g("POST", `/drives/${this.drive}/items/${this.id}/children`, { name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }); }
      catch (e) { if (e.status === 409) it = await this._child(name); else throw e; }
    }
    if (!it.folder) throw spTypeErr(name);
    return new SPDir(it);
  }
  async getFileHandle(name, o = {}) {
    const it = await this._child(name);
    if (!it) { if (!o.create) throw spNotFound(name); return new SPFile({ name }, this); }
    if (it.folder) throw spTypeErr(name);
    return new SPFile(it, this);
  }
  async removeEntry(name) {
    const it = await this._child(name); if (!it) throw spNotFound(name);
    await HUBSP.g("DELETE", `/drives/${this.drive}/items/${it.id}`);
  }
  async *entries() {
    let u = `/drives/${this.drive}/items/${this.id}/children?$top=999&${SP_SEL}`;
    while (u) {
      const j = await HUBSP.g("GET", u);
      for (const it of (j.value || [])) yield [it.name, it.folder ? new SPDir(it) : new SPFile(it, this)];
      u = j["@odata.nextLink"] || null;
    }
  }
  async *values() { for await (const [, h] of this.entries()) yield h; }
  async *keys() { for await (const [n] of this.entries()) yield n; }
  [Symbol.asyncIterator]() { return this.entries(); }
}
class SPFile {
  constructor(it, parent) { this.kind = "file"; this.name = it.name; this.id = it.id || null; this.parent = parent; this.drive = parent.drive; this.sp = true; }
  async queryPermission() { return "granted"; }
  async requestPermission() { return "granted"; }
  async isSameEntry(o) { return !!o && !!this.id && o.id === this.id; }
  async getFile() {
    if (!this.id) { const it = await this.parent._child(this.name); if (!it) throw spNotFound(this.name); this.id = it.id; }
    const meta = await HUBSP.g("GET", `/drives/${this.drive}/items/${this.id}?$select=id,name,size,lastModifiedDateTime,file,@microsoft.graph.downloadUrl`);
    const url = meta["@microsoft.graph.downloadUrl"];
    const r = url ? await fetch(url) : await HUBSP.g("GET", `/drives/${this.drive}/items/${this.id}/content`, undefined, { raw: true });
    if (!r.ok) throw new Error(this.name + ": SharePoint " + r.status);
    const blob = await r.blob();
    return new File([blob], this.name, { type: (meta.file && meta.file.mimeType) || blob.type || "", lastModified: Date.parse(meta.lastModifiedDateTime) || Date.now() });
  }
  async createWritable() {
    const parts = [], self = this;
    return {
      async write(d) { if (d && typeof d === "object" && d.type === "write") d = d.data; if (d !== undefined && d !== null) parts.push(d); },
      async seek() {}, async truncate() {}, async abort() { parts.length = 0; },
      async close() { const it = await HUBSP.upload(self.parent, self.name, new Blob(parts)); self.id = it.id; }
    };
  }
}
/** Save a file into a SharePoint folder (simple upload ≤ 4 MB, upload session above). */
HUBSP.upload = async function (dir, name, blob) {
  const base = `/drives/${dir.drive}/items/${dir.id}:/${spEnc(name)}:`;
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
/** The MIDU Hub Data folder in SharePoint, as a folder handle. */
HUBSP.rootDir = async function () {
  const site = await HUBSP.g("GET", `/sites/${HUBSP.site}?$select=id`);
  const drv = await HUBSP.g("GET", `/sites/${site.id}/drive?$select=id`); HUBSP.drive = drv.id;
  const it = await HUBSP.g("GET", `/drives/${drv.id}/root:/${spEnc(HUBSP.folder)}?${SP_SEL}`);
  return new SPDir(it);
};

/* ---------- plug into local.js ---------- */
if (typeof LOCAL !== "undefined") {
  LOCAL.supported = LOCAL.supported || typeof msal !== "undefined";
  const SH = savedHandle;
  savedHandle = async function () {   // eslint-disable-line no-global-assign
    if (HUBSP.flag()) {
      try { await HUBSP.msal(); if (HUBSP.acc) { const d = await HUBSP.rootDir(); HUBSP.on = true; return d; } }
      catch (e) { console.warn("[hub] SharePoint", e); HUBSP.err = e.message; }
      return null;
    }
    const h = await SH(); return h && typeof h.queryPermission === "function" ? h : null;
  };
  const DC = LOCAL.disconnect;
  LOCAL.disconnect = async function () { HUBSP.setFlag(false); HUBSP.on = false; return DC(); };
}
