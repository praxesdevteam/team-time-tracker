// Team Time Tracker - saving time records to a separate "log" workbook in OneDrive / SharePoint.
// Signs in with the person's own Microsoft 365 account (delegated permissions), so it can only
// reach files that person can already open.
/* global Office, msal, PTT_CONFIG */
(function (root) {
  "use strict";
  const cfg = () => (root.PTT_CONFIG && root.PTT_CONFIG.cloud) || {};
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const SCOPES = ["Files.ReadWrite.All", "User.Read"];
  let token = null, tokenExp = 0, pca = null, pcaKind = "", naaBroken = false;

  const ready = () => !!(cfg().clientId && cfg().tenantId);
  const authority = () => "https://login.microsoftonline.com/" + cfg().tenantId;
  const base = () => location.href.replace(/[^/]*$/, "");

  // ---------- sign-in ----------
  async function naaClient() {
    if (pca && pcaKind === "naa") return pca;
    pca = await msal.createNestablePublicClientApplication({
      auth: { clientId: cfg().clientId, authority: authority() }
    });
    pcaKind = "naa";
    return pca;
  }

  function naaSupported() {
    try { return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1"); } catch (e) { return false; }
  }

  // fallback: sign in through a small Office dialog (auth.html)
  function dialogToken() {
    return new Promise((resolve, reject) => {
      Office.context.ui.displayDialogAsync(base() + "auth.html", { height: 60, width: 30 }, res => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) { reject(new Error("Could not open the sign-in window")); return; }
        const dlg = res.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, a => {
          dlg.close();
          try {
            const m = JSON.parse(a.message);
            if (m.error) reject(new Error(m.error)); else resolve({ accessToken: m.token, expiresOn: new Date(m.exp) });
          } catch (e) { reject(new Error("Sign-in failed")); }
        });
        dlg.addEventHandler(Office.EventType.DialogEventReceived, () => reject(new Error("The sign-in window was closed")));
      });
    });
  }

  // interactive = true only after the person clicks a button (pop-ups need a click)
  async function getToken(interactive) {
    if (token && Date.now() < tokenExp - 120000) return token;
    if (!ready()) throw new Error("The log workbook is not set up yet");
    let r = null;
    // 1. silent sign-in inside Excel (needs the brk-multihub redirect URI on the app registration)
    if (naaSupported() && !naaBroken) {
      try {
        const c = await naaClient();
        try { r = await c.acquireTokenSilent({ scopes: SCOPES }); }
        catch (e) { r = null; }       // no pop-up here: the sign-in window below handles it
      } catch (e) {
        naaBroken = true;              // not set up for this app: use the sign-in window from now on
      }
    }
    // 2. otherwise: the sign-in window (auth.html), only after a click
    if (!r) {
      if (!interactive) throw new Error("Please sign in (Report tab > Log workbook)");
      r = await dialogToken();
    }
    token = r.accessToken;
    tokenExp = r.expiresOn ? new Date(r.expiresOn).getTime() : Date.now() + 50 * 60000;
    return token;
  }

  // ---------- Microsoft Graph ----------
  async function graph(method, path, body, interactive) {
    const t = await getToken(interactive);
    const res = await fetch(GRAPH + path, {
      method,
      headers: { Authorization: "Bearer " + t, "Content-Type": "application/json" },
      body: body === undefined ? undefined : JSON.stringify(body)
    });
    if (res.status === 401) { token = null; }
    if (!res.ok) {
      let msg = res.status + "";
      try { const j = await res.json(); msg = (j.error && (j.error.message || j.error.code)) || msg; } catch (e) { /* ignore */ }
      const err = new Error(msg); err.status = res.status; throw err;
    }
    return res.status === 204 ? null : res.json();
  }

  // a sharing link (Share > Copy link) -> the file's drive and item ids
  function shareId(link) {
    const b64 = btoa(unescape(encodeURIComponent(link.trim()))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
    return "u!" + b64;
  }
  async function resolveLink(link, interactive) {
    const it = await graph("GET", "/shares/" + shareId(link) + "/driveItem?$select=id,name,parentReference,webUrl", undefined, interactive);
    return { driveId: it.parentReference.driveId, itemId: it.id, name: it.name, webUrl: it.webUrl };
  }

  const wb = f => "/drives/" + f.driveId + "/items/" + f.itemId + "/workbook";
  const sheetPath = (f, name) => wb(f) + "/worksheets('" + encodeURIComponent(name.replace(/'/g, "''")) + "')";
  const colLetter = n => { let x = ""; while (n > 0) { const m = (n - 1) % 26; x = String.fromCharCode(65 + m) + x; n = Math.floor((n - 1) / 26); } return x; };

  // tidy look for a tab: navy header, Calibri, even column widths, top row frozen (never stops a save)
  async function styleSheet(f, name, cols) {
    const last = colLetter(cols), p = sheetPath(f, name);
    const tries = [
      ["PATCH", p + "/range(address='A:" + last + "')/format", { columnWidth: 95, horizontalAlignment: "Left" }],
      ["PATCH", p + "/range(address='A:" + last + "')/format/font", { name: "Calibri", size: 11 }],
      ["PATCH", p + "/range(address='A1:" + last + "1')/format/fill", { color: "#1F4E79" }],
      ["PATCH", p + "/range(address='A1:" + last + "1')/format/font", { name: "Calibri", size: 11, bold: true, color: "#FFFFFF" }],
      ["POST", p + "/freezePanes/freezeRows", { count: 1 }]
    ];
    for (const t of tries) { try { await graph(t[0], t[1], t[2]); } catch (e) { /* looks only */ } }
  }

  // make sure a tab exists and is visible
  async function ensureSheet(f, name, hdr) {
    try {
      const ws = await graph("GET", sheetPath(f, name) + "?$select=name,visibility");
      if (ws && ws.visibility && ws.visibility !== "Visible") {
        try { await graph("PATCH", sheetPath(f, name), { visibility: "Visible" }); } catch (e) { /* ignore */ }
      }
      return false;
    } catch (e) {
      if (e.status !== 404) throw e;
      await graph("POST", wb(f) + "/worksheets/add", { name });
      if (hdr) {
        await graph("PATCH", sheetPath(f, name) + "/range(address='A1:" + colLetter(hdr.length) + "1')", { values: [hdr] });
        await styleSheet(f, name, hdr.length);
      }
      return true;
    }
  }

  // add rows under whatever is already on the sheet
  async function appendRows(f, name, hdr, fmt, rows) {
    if (!rows.length) return;
    await ensureSheet(f, name, hdr);
    const u = await graph("GET", sheetPath(f, name) + "/usedRange(valuesOnly=true)?$select=address,rowCount,rowIndex");
    const next = (u && u.rowCount ? u.rowIndex + u.rowCount : 1) + 1;     // 1-based Excel row
    const w = hdr.length;
    const fixed = rows.map(r => { const x = r.slice(0, w); while (x.length < w) x.push(""); return x.map(v => v === null || v === undefined ? "" : v); });
    const addr = "A" + next + ":" + colLetter(w) + (next + fixed.length - 1);
    await graph("PATCH", sheetPath(f, name) + "/range(address='" + addr + "')", { values: fixed, numberFormat: fixed.map(() => fmt) });
  }

  // first-time setup of the log workbook: an info tab, and the list of tracker sheets for the case tabs
  async function writeInfo(f, trackerSheets) {
    await ensureSheet(f, "TT_Info", null);
    const rows = [["Team Time Tracker log workbook"],
                  ["Time records are saved here automatically. Open Time Tracker in this workbook to create reports. Please do not edit the TT_ tabs."],
                  ["Tracker sheets:"], ...trackerSheets.map(s => [s])];
    while (rows.length < 30) rows.push([""]);
    await graph("PATCH", sheetPath(f, "TT_Info") + "/range(address='A1:A30')", { values: rows.slice(0, 30) });
    const p = sheetPath(f, "TT_Info");
    const tries = [
      ["PATCH", p + "/range(address='A:A')/format", { columnWidth: 520, wrapText: true, verticalAlignment: "Top" }],
      ["PATCH", p + "/range(address='A1:A30')/format/font", { name: "Calibri", size: 11 }],
      ["PATCH", p + "/range(address='A1')/format/font", { name: "Calibri", size: 14, bold: true, color: "#1F4E79" }],
      ["PATCH", p + "/range(address='A3')/format/font", { name: "Calibri", size: 11, bold: true }]
    ];
    for (const t of tries) { try { await graph(t[0], t[1], t[2]); } catch (e) { /* looks only */ } }
  }

  root.PTTCloud = { ready, getToken, resolveLink, appendRows, writeInfo, signedIn: () => !!token && Date.now() < tokenExp };
})(typeof window !== "undefined" ? window : this);
