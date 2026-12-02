/* Dropbox access for Activity Entry for iPhone: sign-in (OAuth with PKCE - no password or secret is kept
   in the app), token refresh, and the few file calls the app needs. Works with team ("Business") Dropbox
   accounts by addressing the team's root folder. */
(function (root) {
  "use strict";

  const cfg = () => Object.assign({
    authUrl: "https://www.dropbox.com/oauth2/authorize",
    tokenUrl: "https://api.dropboxapi.com/oauth2/token",
    api: "https://api.dropboxapi.com/2",
    content: "https://content.dropboxapi.com/2",
  }, root.AE_TEST_DROPBOX || {});

  const LS = {
    get(k) { try { return JSON.parse(localStorage.getItem("ae." + k)); } catch (e) { return null; } },
    set(k, v) { try { localStorage.setItem("ae." + k, JSON.stringify(v)); } catch (e) { /* storage full or blocked */ } },
    del(k) { try { localStorage.removeItem("ae." + k); } catch (e) { /* ignore */ } },
  };

  class DropboxError extends Error {
    constructor(message, status, summary) { super(message); this.status = status; this.summary = summary || ""; }
    get notFound() { return this.status === 409 && /not_found/.test(this.summary); }
    get conflict() { return this.status === 409 && /conflict/.test(this.summary); }
    get offline() { return this.status === 0; }
    get signedOut() { return this.status === 401 || /invalid_grant/.test(this.summary); }
  }

  // Dropbox-API-Arg must be plain ASCII: escape anything else as \uXXXX
  const asciiJson = (o) => JSON.stringify(o).replace(/[\u007f-￿]/g, (c) => "\\u" + c.charCodeAt(0).toString(16).padStart(4, "0"));

  function b64url(bytes) {
    let s = "";
    bytes.forEach((b) => { s += String.fromCharCode(b); });
    return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  }

  /* Sign-in uses Dropbox's "copy this code" page rather than a redirect back to the app: a web app on the
     iPhone home screen opens Dropbox in a separate browser view, so the code is pasted back by hand (once). */
  async function startSignIn(appKey) {
    const verifier = b64url(crypto.getRandomValues(new Uint8Array(48)));
    const challenge = b64url(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))));
    LS.set("oauth", { verifier, appKey });
    const q = new URLSearchParams({ client_id: appKey, response_type: "code", code_challenge: challenge,
      code_challenge_method: "S256", token_access_type: "offline" });
    return `${cfg().authUrl}?${q}`;
  }

  /** Swap the code Dropbox showed for tokens. Returns the Dropbox account id. */
  async function finishSignIn(code) {
    const pending = LS.get("oauth");
    if (!pending) throw new DropboxError("Tap 'Open Dropbox sign-in' first.", 400);
    const body = new URLSearchParams({ code: code.trim(), grant_type: "authorization_code", client_id: pending.appKey,
      code_verifier: pending.verifier });
    let r;
    try { r = await fetch(cfg().tokenUrl, { method: "POST", body }); }
    catch (e) { throw new DropboxError("No connection to Dropbox.", 0); }
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !j.refresh_token) throw new DropboxError(`That code didn't work (${j.error_description || j.error || r.status}). Open the sign-in again and copy the new code.`, r.status);
    LS.del("oauth");
    const old = LS.get("dbx") || {};
    LS.set("dbx", { appKey: pending.appKey, refresh: j.refresh_token, access: j.access_token,
      expires: Date.now() + (j.expires_in || 14400) * 1000 - 60000, account: j.account_id,
      rootNs: old.account === j.account_id ? old.rootNs : null });
    return j.account_id;
  }

  const signedIn = () => !!(LS.get("dbx") || {}).refresh;
  function signOut() { const d = LS.get("dbx") || {}; LS.set("dbx", { appKey: d.appKey, account: d.account }); }

  async function accessToken(force) {
    const d = LS.get("dbx");
    if (!d || !d.refresh) throw new DropboxError("Not signed in to Dropbox.", 401);
    if (!force && d.access && Date.now() < d.expires) return d.access;
    let r;
    try {
      r = await fetch(cfg().tokenUrl, { method: "POST",
        body: new URLSearchParams({ grant_type: "refresh_token", refresh_token: d.refresh, client_id: d.appKey }) });
    } catch (e) { throw new DropboxError("No connection to Dropbox.", 0); }
    const j = await r.json().catch(() => ({}));
    if (!r.ok) throw new DropboxError(`Dropbox sign-in has expired (${j.error_description || j.error || r.status}).`, r.status === 400 ? 401 : r.status, j.error || "");
    d.access = j.access_token;
    d.expires = Date.now() + (j.expires_in || 14400) * 1000 - 60000;
    LS.set("dbx", d);
    return d.access;
  }

  function pathRootHeader() {
    const ns = (LS.get("dbx") || {}).rootNs;
    return ns ? { "Dropbox-API-Path-Root": JSON.stringify({ ".tag": "root", root: ns }) } : {};
  }

  async function call(base, endpoint, { arg, body, rpc = true, root: useRoot = true, raw = false } = {}) {
    for (let attempt = 0; attempt < 2; attempt++) {
      const token = await accessToken(attempt > 0);
      const headers = Object.assign({ Authorization: `Bearer ${token}` }, useRoot ? pathRootHeader() : {});
      let reqBody;
      if (rpc) {
        if (arg !== undefined) { headers["Content-Type"] = "application/json"; reqBody = JSON.stringify(arg); }
      } else {
        headers["Dropbox-API-Arg"] = asciiJson(arg);
        if (body !== undefined) { headers["Content-Type"] = "application/octet-stream"; reqBody = body; }
      }
      let r;
      try { r = await fetch(base + endpoint, { method: "POST", headers, body: reqBody }); }
      catch (e) { throw new DropboxError("No connection to Dropbox.", 0); }
      if (r.status === 401 && attempt === 0) continue;
      if (!r.ok) {
        const t = await r.text().catch(() => "");
        let summary = t;
        try { summary = JSON.parse(t).error_summary || t; } catch (e) { /* plain text */ }
        throw new DropboxError(`Dropbox: ${summary || r.status}`, r.status, summary);
      }
      if (raw) return { response: r, meta: JSON.parse(r.headers.get("Dropbox-API-Result") || "{}") };
      return r.json();
    }
    throw new DropboxError("Dropbox sign-in has expired.", 401);
  }

  /** After sign-in: who is this, and which root folder to use (team space for Business accounts). */
  async function account() {
    const a = await call(cfg().api, "/users/get_current_account", { root: false });
    const d = LS.get("dbx");
    d.rootNs = (a.root_info && a.root_info.root_namespace_id) || null;
    d.email = a.email;
    d.name = a.name && a.name.display_name;
    LS.set("dbx", d);
    return a;
  }

  async function listFolder(path) {
    let res = await call(cfg().api, "/files/list_folder", { arg: { path, recursive: false, include_deleted: false } });
    const entries = [...res.entries];
    while (res.has_more) {
      res = await call(cfg().api, "/files/list_folder/continue", { arg: { cursor: res.cursor } });
      entries.push(...res.entries);
    }
    return entries;
  }

  async function metadata(path) {
    try { return await call(cfg().api, "/files/get_metadata", { arg: { path } }); }
    catch (e) { if (e.notFound) return null; throw e; }
  }

  async function download(path) {
    const { response, meta } = await call(cfg().content, "/files/download", { arg: { path }, rpc: false, raw: true });
    return { buffer: await response.arrayBuffer(), meta };
  }

  /** Write a file. rev = the version we last saw (null = must not exist yet); throws .conflict if it changed. */
  async function upload(path, text, rev) {
    const mode = rev ? { ".tag": "update", update: rev } : { ".tag": "add" };
    return call(cfg().content, "/files/upload", { arg: { path, mode, autorename: false, mute: true, strict_conflict: true },
      body: new TextEncoder().encode(text), rpc: false });
  }

  async function search(query) {
    const r = await call(cfg().api, "/files/search_v2", { arg: { query, options: { filename_only: true, max_results: 50 } } });
    return (r.matches || []).map((m) => m.metadata && m.metadata.metadata).filter(Boolean);
  }

  root.AEDropbox = { startSignIn, finishSignIn, signedIn, signOut, account, listFolder, metadata, download, upload,
    search, DropboxError, info: () => LS.get("dbx") || {}, LS };
})(typeof globalThis !== "undefined" ? globalThis : this);
