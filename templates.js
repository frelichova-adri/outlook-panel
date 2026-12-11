/* Odevzdání zakázky – šablony a práce s předmětem.
   Texty šablon se dají upravit tady (lines = řádky mezi „Ahoj,“ a cestou; '' = prázdný řádek). */

const TEMPLATES = {
  SK:     { typ: "spádové klíny",     lines: ["posílám spádové klíny. V příloze emailu najdeš <i>doplň_dle_reality</i>."] },
  RADON:  { typ: "radon",             lines: ["v příloze posílám připravený radon.", "", "Vyjde 1xGLASTEK / GLASTEK+ELASTEK / ALKORPLAN tl. 2 mm"] },
  FIX:    { typ: "fixace",            lines: ["v příloze posílám návrh fixace střechy.", "", "Kotvy Kokeš/EJOT/TOPKRAFT", "Folie DEKPLAN 76, 1,5 mm, šířka 1,6 m"] },
  TOPDEK: { typ: "TOPDEK",            lines: ["v příloze posílám výpočet TOPDEKu.", "", "Poznámky"] },
  POZAR:  { typ: "požární ujištění",  lines: ["v příloze posílám připravené požární ujištění."] }
};

const CODE_PLACEHOLDER = () => new Date().getFullYear() + "-xxxxxx-yyy";
const PATH_PLACEHOLDER = "cesta do složky";

/* Prefixy odpovědí/přeposlání v různých jazycích a variantách. */
const REPLY_RE = /^\s*(re|odp|odpověď|fw|fwd|vs|aw|wg|sv|tr|rv|enc|přep|přeposlat|předat|antw)\s*(\[\d+\])?\s*[:：]\s*/i;

function stripReply(s) {
  let prev;
  s = String(s || "");
  do { prev = s; s = s.replace(REPLY_RE, ""); } while (s !== prev);
  return s;
}

/* Rozloží předmět na: URGENT, stav (Ke kontrole / Rozpracované), číslo + typ, zbytek (původní předmět). */
function parseSubject(subject) {
  let s = stripReply(String(subject || "").trim());
  const p = { urgent: false, status: null, code: null, typ: null, rest: "" };
  let m;
  for (let k = 0; k < 3; k++) {
    if ((m = s.match(/^URGENT\b\s*(?:-\s*)?/i))) { p.urgent = true; s = stripReply(s.slice(m[0].length)); continue; }
    if ((m = s.match(/^(Ke kontrole|Rozpracovan[ée]|Kontrola VO)\s*-\s*/i))) {
      p.status = /^ke/i.test(m[1]) ? "Ke kontrole" : /^kontrola/i.test(m[1]) ? "Kontrola VO" : "Rozpracované";
      s = stripReply(s.slice(m[0].length)); continue;
    }
    break;
  }
  if ((m = s.match(/^(\d{4}-(?:\d{6}|x{6})-[^\s|]+)\s*[-–]\s*([^|]+?)\s*\|\s*/i))) {
    p.code = m[1]; p.typ = m[2]; s = s.slice(m[0].length);
  }
  p.rest = stripReply(s).trim();
  return p;
}

function buildSubject(p) {
  let out = "";
  if (p.urgent) out += "URGENT ";
  if (p.status) out += p.status + " - ";
  if (p.typ) out += (p.code || CODE_PLACEHOLDER()) + " - " + p.typ + " | ";
  return (out + p.rest).trim();
}

/* Číslo zakázky z cesty, např. ...\2026-023687-FA Rezidence → 2026-023687-FA (libovolná zkratka). */
function codeFromPath(path) {
  const all = [...String(path || "").matchAll(/(\d{4}-\d{6}-[^\s\\\/,._;|]+)/g)];
  return all.length ? all[all.length - 1][1] : null;
}

function cleanPath(path) {
  return String(path || "").trim().replace(/^["']+|["']+$/g, "").trim();
}

function escHtml(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/* Styl písma z rozepsaného e-mailu (první prvek s font-family), aby text vypadal jako zbytek e-mailu. */
function detectFontStyle(html) {
  const m = String(html || "").match(/style\s*=\s*"([^"]*font-family\s*:[^"]*)"/i);
  if (!m) return "";
  const st = m[1].replace(/&quot;/g, "'");
  const pick = re => { const x = st.match(re); return x ? x[1].trim() : ""; };
  const ff = pick(/font-family\s*:\s*([^;]+)/i);
  const fs = pick(/font-size\s*:\s*([^;]+)/i);
  return [ff && "font-family:" + ff, fs && "font-size:" + fs].filter(Boolean).join(";");
}

/* HTML textu šablony (+ podpis z Nastavení, pokud je vyplněný). */
function buildBodyHtml(tpl, path, fontStyle, signatureHtml) {
  const st = fontStyle ? ' style="' + fontStyle.replace(/"/g, "'") + '"' : "";
  const pathHtml = "<i>" + escHtml(path || PATH_PLACEHOLDER) + "</i>";
  const lines = ["Ahoj,", "", ...tpl.lines, "", pathHtml, "", "Měj se hezky,"];
  if (signatureHtml) lines.push("");
  let out = lines.map(l => "<div" + st + ">" + (l === "" ? "<br>" : l) + "</div>").join("");
  if (signatureHtml) out += "<div" + st + ">" + signatureHtml + "</div>";
  return out;
}

/* Řádek podpisu, podle kterého poznám, že podpis už v e-mailu je (první řádek s aspoň 4 písmeny). */
function signatureKey(signatureHtml) {
  const t = htmlToText(signatureHtml || "");
  return (t.split(/\n/).map(x => x.trim()).find(x => /\p{L}{4,}/u.test(x)) || "").trim();
}

/* Pro kontrolu, jestli už text šablony v e-mailu je. */
function plainFirstLine(tpl) { return tpl.lines[0].replace(/<[^>]+>/g, ""); }

/* ---------- Úpravy předmětu (blok Šablony) ---------- */

const PREFIX_TOKEN_RE = /^(re|odp|odpověď|fw|fwd|vs|aw|wg|sv|tr|rv|enc|přep|přeposlat|předat|antw)\s*(\[\d+\])?\s*[:：]/i;
const LEAD_JUNK_RE = /^[\s\-–—:]+/;

/* Rozloží začátek předmětu na prefixy (RE:, FW: …) a zbytek. */
function splitPrefixes(subject) {
  let s = String(subject || "").replace(LEAD_JUNK_RE, "");
  const tokens = [];
  let m;
  while ((m = s.match(PREFIX_TOKEN_RE))) {
    tokens.push(m[0].replace(/\s+/g, "").replace("：", ":"));
    s = s.slice(m[0].length).replace(LEAD_JUNK_RE, "");
  }
  return { tokens, rest: s.trim() };
}

/* Nechá jen první prefix zleva. */
function keepFirstPrefix(subject) {
  const { tokens, rest } = splitPrefixes(subject);
  return (tokens.length ? tokens[0] + " " : "") + rest;
}

/* Smaže všechny prefixy. */
function removeAllPrefixes(subject) {
  return splitPrefixes(subject).rest;
}

/* Smaže prefixy i URGENT, Ke kontrole, Rozpracované, Kontrola VO (na začátku, v libovolném pořadí). */
function cleanSubject(subject) {
  let s = String(subject || ""), prev;
  do {
    prev = s;
    s = removeAllPrefixes(s);
    s = s.replace(/^(URGENT|Ke kontrole|Rozpracovan[ée]|Kontrola VO)(?=[\s\-–—:|]|$)/i, "").replace(LEAD_JUNK_RE, "");
  } while (s !== prev);
  return s.trim();
}

/* ---------- Docházka (blok Šablony) ---------- */

const MESICE = ["leden", "únor", "březen", "duben", "květen", "červen", "červenec", "srpen", "září", "říjen", "listopad", "prosinec"];

/* Počet pracovních dní z e-mailu nadřízeného („…bylo 22 prac. dnů“). */
function workDaysFromText(text) {
  const t = String(text || "");
  const m = t.match(/bylo\s+(\d{1,2})\s*prac/i) || t.match(/(\d{1,2})\s*prac(?:ovních|ovnich|\.)?\s*dn/i);
  return m ? m[1] : "";
}

function buildDochazkaHtml(kind, days, fontStyle, signatureHtml) {
  const st = fontStyle ? ' style="' + fontStyle.replace(/"/g, "'") + '"' : "";
  const row = (label, val) => "<b>- " + label + "</b>: " + val;
  const rows = kind === "TEST"
    ? [row("odpracováno [hodiny]", ""), row("dovolená [hodiny]", "0")]
    : [row("odpracováno", days || ""), row("dovolená", "0"), row("nemoc", "0"), row("sickday", "0")];
  const lines = ["Ahoj,", "", ...rows, "", "Měj se hezky,"];
  if (signatureHtml) lines.push("");
  let out = lines.map(l => "<div" + st + ">" + (l === "" ? "<br>" : l) + "</div>").join("");
  if (signatureHtml) out += "<div" + st + ">" + signatureHtml + "</div>";
  return out;
}
