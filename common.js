/* Společné pomocné funkce pro panel i dialog. */

/* ---------- Motiv (světlý / tmavý) ---------- */

function setTheme(dark) { document.documentElement.dataset.theme = dark ? "dark" : "light"; }

/* Před načtením Office: parametr ?t= z URL, jinak nastavení systému. */
function applyThemeEarly() {
  const t = new URLSearchParams(location.search).get("t");
  if (t === "dark" || t === "light") return setTheme(t === "dark");
  try { setTheme(window.matchMedia("(prefers-color-scheme: dark)").matches); } catch (e) { setTheme(false); }
}

function isDarkColor(hex) {
  const m = String(hex || "").replace("#", "").match(/^([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i);
  if (!m) return null;
  const [r, g, b] = m.slice(1).map(x => parseInt(x, 16) / 255);
  return (0.2126 * r + 0.7152 * g + 0.0722 * b) < 0.5;
}

/* Po načtení Office: motiv Outlooku (Mailbox 1.14), jinak ponechá dřívější volbu. */
function applyOfficeTheme() {
  try {
    const th = Office.context.officeTheme;
    const d = th && isDarkColor(th.bodyBackgroundColor);
    if (d !== null && d !== undefined) setTheme(d);
  } catch (e) { /* ponechat */ }
  return document.documentElement.dataset.theme;
}

/* ---------- Rozbalovací bloky: pamatuje si stav ---------- */

function initBlocks() {
  document.querySelectorAll("details.block[data-key]").forEach(d => {
    const k = "blok-" + d.dataset.key;
    try { const v = localStorage.getItem(k); if (v !== null) d.open = v === "1"; } catch (e) {}
    d.addEventListener("toggle", () => { try { localStorage.setItem(k, d.open ? "1" : "0"); } catch (e) {} });
  });
}

/* ---------- Sestavení .eml z rozepsaného e-mailu ---------- */

function utf8B64(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

function buildEml({ subject, html, from }) {
  const lines = [
    "MIME-Version: 1.0",
    "Date: " + new Date().toUTCString(),
    "Subject: =?utf-8?B?" + utf8B64(subject || "") + "?="
  ];
  if (from) lines.push("From: =?utf-8?B?" + utf8B64(from) + "?=");
  lines.push("Content-Type: text/html; charset=utf-8", "Content-Transfer-Encoding: base64", "", utf8B64(html || "").replace(/.{76}/g, "$&\r\n"));
  return lines.join("\r\n");
}

function stripPrefixes(subject) {
  let s = String(subject || "");
  for (let i = 0; i < 5; i++) s = s.replace(/^\s*(fw|fwd|re|odp|vs|přep|předat)\s*:\s*/i, "");
  return s.trim();
}

function b64ToBytes(b64) {
  const bin = atob(b64.replace(/\s+/g, ""));
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

/* Bezpečný název souboru pro Windows. */
function safeName(name) {
  let n = String(name || "soubor").replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_").replace(/\s+/g, " ").trim();
  n = n.replace(/[. ]+$/, "");
  if (n.length > 150) {
    const dot = n.lastIndexOf(".");
    const ext = dot > 0 && n.length - dot <= 8 ? n.slice(dot) : "";
    n = n.slice(0, 150 - ext.length) + ext;
  }
  return n || "soubor";
}

/* Najde volný název ve složce (soubor.pdf -> soubor (2).pdf). */
async function uniqueName(dir, name) {
  const dot = name.lastIndexOf(".");
  const base = dot > 0 ? name.slice(0, dot) : name;
  const ext = dot > 0 ? name.slice(dot) : "";
  let candidate = name;
  for (let i = 2; i < 100; i++) {
    try { await dir.getFileHandle(candidate); } catch (e) { return candidate; }
    candidate = `${base} (${i})${ext}`;
  }
  return candidate;
}

/* Zapíše soubory {name, b64 | text} do vybrané složky. Vrátí seznam zapsaných názvů. */
async function writeFilesToDir(dir, files) {
  const written = [];
  for (const f of files) {
    const name = await uniqueName(dir, f.name);
    const fh = await dir.getFileHandle(name, { create: true });
    const w = await fh.createWritable();
    await w.write(f.b64 != null ? b64ToBytes(f.b64) : new Blob([f.text], { type: "message/rfc822" }));
    await w.close();
    written.push(name);
  }
  return written;
}

/* ---------- Jednoduchý parser .eml ---------- */

function decodeBytes(bytes, charset) {
  try { return new TextDecoder((charset || "utf-8").toLowerCase()).decode(bytes); }
  catch (e) { return new TextDecoder("utf-8").decode(bytes); }
}

function latin1Bytes(str) {
  const b = new Uint8Array(str.length);
  for (let i = 0; i < str.length; i++) b[i] = str.charCodeAt(i) & 0xff;
  return b;
}

function qpToBytes(str) {
  const s = str.replace(/=\r?\n/g, "");
  const out = [];
  for (let i = 0; i < s.length; i++) {
    if (s[i] === "=" && /^[0-9A-Fa-f]{2}$/.test(s.substr(i + 1, 2))) { out.push(parseInt(s.substr(i + 1, 2), 16)); i += 2; }
    else out.push(s.charCodeAt(i) & 0xff);
  }
  return new Uint8Array(out);
}

function decodeWords(str) {
  return String(str || "").replace(/=\?([^?]+)\?([BbQq])\?([^?]*)\?=(\s+(?==\?))?/g, (m, cs, enc, txt) => {
    try {
      const bytes = enc.toUpperCase() === "B" ? b64ToBytes(txt) : qpToBytes(txt.replace(/_/g, " "));
      return decodeBytes(bytes, cs);
    } catch (e) { return m; }
  });
}

function splitHeadBody(raw) {
  const m = raw.match(/\r?\n\r?\n/);
  if (!m) return { head: raw, body: "" };
  return { head: raw.slice(0, m.index), body: raw.slice(m.index + m[0].length) };
}

function parseHeaders(head) {
  const unfolded = head.replace(/\r?\n[ \t]+/g, " ");
  const h = {};
  for (const line of unfolded.split(/\r?\n/)) {
    const i = line.indexOf(":");
    if (i > 0) {
      const k = line.slice(0, i).trim().toLowerCase();
      if (!(k in h)) h[k] = line.slice(i + 1).trim();
    }
  }
  return h;
}

function headerParam(value, param) {
  const m = String(value || "").match(new RegExp(param + '\\s*=\\s*"?([^";]+)"?', "i"));
  return m ? m[1] : null;
}

/* Vrátí {plain, html} z MIME části (rekurzivně). Vstup je "binární" řetězec (latin1). */
function extractText(head, body) {
  const h = parseHeaders(head);
  const ct = (h["content-type"] || "text/plain").toLowerCase();
  if (ct.startsWith("multipart/")) {
    const boundary = headerParam(h["content-type"], "boundary");
    if (!boundary) return {};
    const parts = body.split("--" + boundary).slice(1);
    const res = {};
    for (const p of parts) {
      if (p.startsWith("--")) break;
      const { head: ph, body: pb } = splitHeadBody(p.replace(/^\r?\n/, ""));
      const r = extractText(ph, pb);
      if (r.plain && !res.plain) res.plain = r.plain;
      if (r.html && !res.html) res.html = r.html;
    }
    return res;
  }
  if (!ct.startsWith("text/")) return {};
  const enc = (h["content-transfer-encoding"] || "").toLowerCase();
  const charset = headerParam(h["content-type"], "charset") || "utf-8";
  let text;
  if (enc === "base64") text = decodeBytes(b64ToBytes(body), charset);
  else if (enc === "quoted-printable") text = decodeBytes(qpToBytes(body), charset);
  else if (/[^\x00-\xff]/.test(body)) text = body; /* už dekódovaný text */
  else text = decodeBytes(latin1Bytes(body), charset);
  return ct.startsWith("text/html") ? { html: text } : { plain: text };
}

function htmlToText(html) {
  const doc = new DOMParser().parseFromString(html, "text/html");
  doc.querySelectorAll("script,style").forEach(e => e.remove());
  doc.querySelectorAll("br").forEach(e => e.replaceWith("\n"));
  doc.querySelectorAll("p,div,li,tr,h1,h2,h3").forEach(e => e.append("\n"));
  return (doc.body ? doc.body.textContent : "").replace(/\n{3,}/g, "\n\n").trim();
}

function bytesToLatin1(bytes) {
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return s;
}

/* raw = obsah .eml jako "binární" řetězec (nebo už dekódovaný text). */
function parseEml(raw) {
  const { head, body } = splitHeadBody(raw);
  const h = parseHeaders(head);
  const t = extractText(head, body);
  return {
    from: decodeWords(h["from"]),
    to: decodeWords(h["to"]),
    subject: decodeWords(h["subject"]),
    date: h["date"] || "",
    html: t.html || null,
    text: t.plain || (t.html ? htmlToText(t.html) : "")
  };
}
