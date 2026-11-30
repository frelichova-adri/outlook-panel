/* Blok Kontrola zakázky – zpracování přeposlaného e-mailu studenta (Kontrola SK / TZ). */

const KONTROLA_GREEN = "#0C882A";
const BEZ_KONTROLY_RED = "rgb(200,38,19)";
const KONTROLA_FONT = "font-family:Aptos,Aptos_EmbeddedFont,Aptos_MSFontService,Calibri,Helvetica,sans-serif;font-size:14pt;font-weight:bold";
const DEFAULT_FONT = "font-family:Aptos,Aptos_EmbeddedFont,Aptos_MSFontService,Calibri,Helvetica,sans-serif;font-size:11pt";
const TA_PRAHA = "ta.praha@atelier-dek.cz";

function kontrolaText() {
  const k = String(getSetting("kontrolor", "") || "").trim();
  return "KONTROLA" + (k ? " " + k : "");
}
function kontrolaSpan() {
  return '<span style="' + KONTROLA_FONT + ";color:" + KONTROLA_GREEN + '">' + escHtml(kontrolaText()) + "</span>";
}
function bezKontrolySpan() {
  return '<span style="' + KONTROLA_FONT + ";color:" + BEZ_KONTROLY_RED + '">BEZ KONTROLY</span>';
}

/* ---------- Hlavičky e-mailů (Od: / Odesláno: / Předmět:) ---------- */

const HEADER_RE = /^\s*(Od|From)\s*:[\s\S]{0,400}?(Odesláno|Sent|Datum|Date)\s*:[\s\S]{0,400}?(Předmět|Subject)\s*:/i;

/* Nejmenší prvky, jejichž text je hlavička přeposlané/citované zprávy (v pořadí dokumentu). */
function findHeaders(doc) {
  const all = [...doc.body.querySelectorAll("div,p,td,span,font")].filter(el => {
    const t = el.textContent.replace(/ /g, " ");
    return t.length < 1500 && HEADER_RE.test(t);
  });
  return all.filter(el => !all.some(o => o !== el && el.contains(o)));
}

function parseAddress(s) {
  const m = String(s || "").match(/([^<\n]*?)\s*<\s*([^>\s]+@[^>\s]+)\s*>/);
  if (m) return { name: m[1].replace(/["']/g, "").trim(), email: m[2].trim() };
  const e = String(s || "").match(/[^\s<>"]+@[^\s<>"]+/);
  return e ? { name: "", email: e[0] } : { name: String(s || "").trim(), email: "" };
}

function headerFrom(el) {
  const t = el.textContent.replace(/ /g, " ");
  const m = t.match(/(?:Od|From)\s*:\s*([^\n]*?)(?=\s*(?:Odesláno|Sent|Datum|Date)\s*:|\n|$)/i);
  return parseAddress(m ? m[1] : "");
}

/* Všichni odesílatelé „Od:“ v textu, v pořadí. */
function sendersInText(text) {
  const out = [];
  const re = /(?:^|\n)\s*(?:Od|From)\s*:\s*([^\n]+)/gi;
  let m;
  while ((m = re.exec(String(text || "")))) out.push(parseAddress(m[1].replace(/\s*(Odesláno|Sent)\s*:.*$/i, "")));
  return out;
}

const localPart = e => String(e || "").toLowerCase().split("@")[0];

/* První odesílatel, který není ta.praha, já ani student. */
function findTvR(senders, exclude) {
  const ex = new Set(exclude.filter(Boolean).map(localPart));
  return senders.find(s => s.email && !ex.has(localPart(s.email))) || null;
}

/* ---------- Převod HTML → řádky (se zachováním odkazů) ---------- */

const BLOCK_TAGS = /^(DIV|P|LI|TR|H[1-6]|UL|OL|TABLE|BLOCKQUOTE|HR|SECTION|ARTICLE)$/;

function domToLines(root) {
  const lines = [[]];
  const curLine = () => lines[lines.length - 1];
  const nl = () => lines.push([]);
  (function walk(n) {
    for (const c of n.childNodes) {
      if (c.nodeType === 3) {
        const t = c.nodeValue.replace(/[\s ]+/g, " ").replace(/​/g, "");
        if (t) curLine().push({ text: t });
      } else if (c.nodeType === 1) {
        const tag = c.tagName;
        if (tag === "BR") { nl(); continue; }
        if (/^(SCRIPT|STYLE|IMG|HEAD|TITLE|META)$/.test(tag)) continue;
        if (tag === "A" && c.getAttribute("href") && !/^mailto:/i.test(c.getAttribute("href"))) {
          const t = c.textContent.replace(/[\s ]+/g, " ").replace(/​/g, "");
          if (t.trim()) curLine().push({ text: t, href: c.getAttribute("href") });
          continue;
        }
        const block = BLOCK_TAGS.test(tag);
        if (block && curLine().length) nl();
        if (tag === "LI") curLine().push({ text: "• " });
        walk(c);
        if (block && curLine().length) nl();
      }
    }
  })(root);
  /* „•“ samostatně na řádku (odrážka s vnořeným blokem) spojit s dalším řádkem */
  for (let i = 0; i < lines.length - 1; i++) {
    const only = lines[i].map(s => s.text).join("").trim();
    if (only === "•") {
      let j = i + 1;
      while (j < lines.length && !lines[j].map(s => s.text).join("").trim()) j++;
      if (j < lines.length) { lines[j].unshift({ text: "• " }); lines.splice(i, j - i); i--; }
    }
  }
  return lines.map(segs => {
    while (segs.length && !segs[0].href && !segs[0].text.trim()) segs.shift();
    while (segs.length && !segs[segs.length - 1].href && !segs[segs.length - 1].text.trim()) segs.pop();
    if (segs.length) {
      if (!segs[0].href) segs[0] = { text: segs[0].text.replace(/^\s+/, "") };
      const l = segs.length - 1;
      if (!segs[l].href) segs[l] = { text: segs[l].text.replace(/\s+$/, "") };
    }
    return { segs, text: segs.map(s => s.text).join("").trim() };
  });
}

function autolink(escapedText) {
  return escapedText.replace(/(https?:\/\/[^\s<>"]+[^\s<>".,;:!?)\]])/g, '<a href="$1">$1</a>');
}

function segsToHtml(segs) {
  return segs.map(s => s.href
    ? '<a href="' + escHtml(s.href) + '">' + escHtml(s.text) + "</a>"
    : autolink(escHtml(s.text))).join("");
}

/* Řádek → HTML. style = doplňkový styl (tučně, kurzíva…). raw = hotové HTML místo segmentů. */
function lineHtml(F, line, extra, raw) {
  if (!line && !raw) return '<div style="' + F + '"><br></div>';
  const inner = raw != null ? raw : segsToHtml(line.segs);
  if (!inner) return '<div style="' + F + '"><br></div>';
  return '<div style="' + F + (extra ? ";" + extra : "") + '">' + inner + "</div>";
}

/* Sloučí opakované prázdné řádky a ořízne prázdné na začátku/konci. */
function tidy(items) {
  const out = [];
  for (const it of items) {
    const empty = it.blank;
    if (empty && (!out.length || out[out.length - 1].blank)) continue;
    out.push(it);
  }
  while (out.length && out[out.length - 1].blank) out.pop();
  return out;
}

const isPathLine = t => /^\s*(?:[A-Za-z]:\\|\\\\)[^\n]+$/.test(t);
const isNoteLabel = t => /^\s*interní\s+poznámka\s*:?\s*$/i.test(t);
const isKontrolaLine = t => /^\s*(BEZ\s+KONTROLY|KONTROLA(\s+\S.*)?)\s*$/.test(t);

/* Index začátku podpisu studenta („--“, jinak řádek se jménem). */
function signatureStart(lines, studentName) {
  const i = lines.findIndex(l => /^-{2,}\s*$/.test(l.text));
  if (i >= 0) return i;
  const parts = String(studentName || "").toLowerCase().split(/\s+/).filter(p => p.length > 2);
  if (parts.length >= 2) {
    for (let k = lines.length - 1; k > 0; k--) {
      const t = lines[k].text.toLowerCase();
      if (parts.every(p => t.includes(p)) && t.length < 60) return k;
    }
  }
  return -1;
}

function rangeFragment(doc, startAfter, endBefore) {
  const r = doc.createRange();
  if (startAfter) r.setStartAfter(startAfter); else r.setStart(doc.body, 0);
  if (endBefore) r.setEndBefore(endBefore); else r.setEnd(doc.body, doc.body.childNodes.length);
  const box = doc.createElement("div");
  box.appendChild(r.cloneContents());
  return box;
}

/* Najde <hr> těsně před hlavičkou (aby citace začínala oddělovací čarou). */
function hrBefore(doc, header, after) {
  const hrs = [...doc.body.querySelectorAll("hr")].filter(h =>
    (h.compareDocumentPosition(header) & Node.DOCUMENT_POSITION_FOLLOWING) &&
    (!after || (after.compareDocumentPosition(h) & Node.DOCUMENT_POSITION_FOLLOWING)));
  const h = hrs[hrs.length - 1];
  if (!h) return header;
  const between = rangeFragment(doc, h, header).textContent.replace(/[\s ​]+/g, "");
  return between.length < 5 ? h : header;
}

/* ---------- Kontrola SK / TZ – analýza (nic nemění) ---------- */

/* kind = "SK" | "TZ". Vrací { fatal, problems, subject, to, bodyHtml, notes }. */
function analyzeKontrola(kind, html, subject, opts) {
  const res = { fatal: null, problems: [], subject: null, to: null, bodyHtml: null };
  const doc = new DOMParser().parseFromString(html, "text/html");
  const headers = findHeaders(doc);
  if (!headers.length) { res.fatal = "Nenašla jsem hlavičku přeposlaného e-mailu (Od / Odesláno / Předmět). Použij Přeposlat u e-mailu studenta."; return res; }
  const h1 = headers[0], h2 = headers[1] || null;
  const student = headerFrom(h1);
  const F = detectFontStyle(html) || DEFAULT_FONT;

  /* Část studenta */
  const quoteStart = h2 ? hrBefore(doc, h2, h1) : null;
  let lines = domToLines(rangeFragment(doc, h1, quoteStart));
  const iAhoj = lines.findIndex(l => /^ahoj\b/i.test(l.text));
  if (iAhoj < 0) { res.fatal = "V e-mailu studenta jsem nenašla „Ahoj,“ – uprav e-mail ručně."; return res; }
  lines = lines.slice(iAhoj);

  const iSig = signatureStart(lines, student.name);
  if (iSig > 0) lines = lines.slice(0, iSig);
  else res.problems.push("podpis studenta jsem nenašla – zkontroluj konec textu");

  const replaced = lines.some(l => isKontrolaLine(l.text));
  lines = lines.filter(l => !isKontrolaLine(l.text));
  if (replaced) res.problems.push("v e-mailu bylo KONTROLA / BEZ KONTROLY – nahradila jsem ho");

  const pathIdx = lines.findIndex(l => isPathLine(l.text));
  if (pathIdx < 0) res.problems.push("cesta do složky v e-mailu není");

  /* Sestavení řádků: { html } nebo { blank:true } */
  const B = { blank: true };
  const L = (line, extra) => line.text ? { html: lineHtml(F, line, extra) } : B;
  let items = [];

  if (kind === "SK") {
    const pathLine = pathIdx >= 0 ? lines[pathIdx] : null;
    /* bez cesty a bez prázdných řádků mezi „Sdílený odkaz…“ a samotným odkazem */
    const rest = lines.filter((l, i) => {
      if (i === pathIdx) return false;
      if (l.text) return true;
      let k = i - 1;
      while (k >= 0 && (!lines[k].text || k === pathIdx)) k--;
      return !(k >= 0 && /^sdílený odkaz/i.test(lines[k].text));
    });
    const iNote = rest.findIndex(l => isNoteLabel(l.text));
    const iLink = rest.findIndex(l => /^sdílený odkaz/i.test(l.text));
    const kontrolaItems = [B, { html: lineHtml(F, null, "", kontrolaSpan()) }, B];

    if (iNote >= 0) {
      const noteEnd = iLink > iNote ? iLink : rest.length;
      rest.slice(0, iNote).forEach(l => items.push(L(l)));
      items.push(...kontrolaItems);
      items.push(L(rest[iNote]));
      rest.slice(iNote + 1, noteEnd).forEach(l => items.push(L(l, "font-weight:bold;color:#000000")));
      if (pathLine) items.push(B, L(pathLine, "font-style:italic"), B);
      rest.slice(noteEnd).forEach(l => items.push(L(l)));
    } else {
      res.problems.push("„interní poznámka:“ jsem nenašla – KONTROLA je za prvním odstavcem");
      let k = rest.findIndex((l, i) => i > 0 && l.text && /plán\.?$|\.$/.test(l.text));
      if (k < 0) k = Math.min(1, rest.length - 1);
      rest.slice(0, k + 1).forEach(l => items.push(L(l)));
      items.push(...kontrolaItems);
      const tail = rest.slice(k + 1);
      const iL = tail.findIndex(l => /^sdílený odkaz/i.test(l.text));
      tail.slice(0, iL >= 0 ? iL : tail.length).forEach(l => items.push(L(l)));
      if (pathLine) items.push(B, L(pathLine, "font-style:italic"), B);
      if (iL >= 0) tail.slice(iL).forEach(l => items.push(L(l)));
    }
  } else {
    /* TZ: KONTROLA za „Ahoj,“, cesta kurzívou, jinak beze změn */
    const zpracoval = student.name ? '<span style="color:' + KONTROLA_GREEN + '"> - zpracoval ' + escHtml(student.name) + "</span>" : "";
    if (!student.name) res.problems.push("jméno studenta jsem nenašla");
    items.push(L(lines[0]), B, { html: lineHtml(F, null, "", kontrolaSpan() + zpracoval) }, B);
    lines.slice(1).forEach((l, i) => items.push(L(l, i + 1 === pathIdx ? "font-style:italic" : "")));
  }

  /* Podpis z Nastavení */
  const sig = getSetting("podpis", "") || "";
  if (sig) items.push(B, { html: '<div style="' + F + '">' + sig + "</div>" });
  else res.problems.push("podpis v Nastavení není vyplněný");

  items = tidy(items);
  let body = items.map(it => it.blank ? lineHtml(F, null) : it.html).join("");

  /* Citace / zadání */
  const me = opts.myEmail;
  if (kind === "TZ") {
    if (h2) {
      const qBox = doc.createElement("div");
      const r = doc.createRange(); r.setStartBefore(quoteStart); r.setEnd(doc.body, doc.body.childNodes.length);
      qBox.appendChild(r.cloneContents());
      body += lineHtml(F, null) + qBox.innerHTML;
      const qText = htmlToText(qBox.innerHTML);
      res.to = findTvR(sendersInText(qText), [TA_PRAHA, me, student.email]);
      /* původní předmět = předmět e-mailu technika v citaci */
      if (res.to) {
        const h = headersInText(qText).find(x => localPart(x.from.email) === localPart(res.to.email));
        if (h && h.subject) res.origSubject = cleanSubject(h.subject);
      }
    } else res.problems.push("pod e-mailem studenta není citované zadání");
  } else {
    if (opts.zadani) {
      body += lineHtml(F, null) + '<hr style="display:inline-block;width:98%">' + opts.zadani.html;
      res.to = findTvR(opts.zadani.senders, [TA_PRAHA, me, student.email]);
    } else res.problems.push("v přílohách není zadávací e-mail (.eml) – zadání ani technika jsem nedoplnila");
  }
  if (!res.to) res.problems.push("technika (TvR) jsem nenašla – doplň Komu ručně");
  res.bodyHtml = body;

  /* Předmět */
  const urgent = /\bURGENT\b/i.test(String(subject).split(/\d{4}-\d{6}/)[0]);
  const idx = String(subject).search(/\d{4}-\d{6}-/);
  if (kind === "TZ") {
    /* Vzor: [URGENT ]číslo - typ | původní předmět */
    const p = parseSubject(cleanSubject(subject));
    if (p.code && p.typ && !/x{6}/i.test(p.code)) {
      res.subject = (urgent ? "URGENT " : "") + p.code + " - " + p.typ + " | " + p.rest;
    } else {
      const allText = lines.map(l => l.text).join("\n");
      const code = (String(subject).match(/\d{4}-\d{6}-[^\s,|]+/) || [])[0] || codeFromPath(allText);
      const tpl = Object.values(TEMPLATES).find(t => allText.includes(plainFirstLine(t)));
      const orig = res.origSubject || origFromStudentSubject(subject);
      if (code && tpl && orig) res.subject = (urgent ? "URGENT " : "") + code + " - " + tpl.typ + " | " + orig;
      else res.problems.push("předmět neodpovídá vzoru a nejde doplnit (" +
        (!code ? "chybí číslo zakázky" : !tpl ? "nepoznám typ zakázky" : "nenašla jsem původní předmět") + ") – uprav ho ručně");
    }
  } else if (idx >= 0) {
    res.subject = (urgent ? "URGENT " : "") + String(subject).slice(idx).trim();
  } else {
    res.problems.push("v předmětu není číslo zakázky – uprav ho ručně");
  }
  res.student = student;
  return res;
}

/* Hlavičky v textu: [{ from, subject }] v pořadí. */
function headersInText(text) {
  const out = [];
  const re = /(?:^|\n)\s*(?:Od|From)\s*:\s*([^\n]+)[\s\S]{0,600}?\n\s*(?:Předmět|Subject)\s*:\s*([^\n]*)/gi;
  let m;
  while ((m = re.exec(String(text || "")))) out.push({ from: parseAddress(m[1].replace(/\s*(Odesláno|Sent)\s*:.*$/i, "")), subject: m[2].trim() });
  return out;
}

/* Původní předmět ze špatně napsaného předmětu studenta: text za posledním RE:/FW:, jinak vyčištěný předmět bez čísla zakázky. */
function origFromStudentSubject(subject) {
  const s = String(subject || "");
  const re = /(?:^|[\s,;|–-])(?:re|odp|fw|fwd|vs|aw|wg)\s*:\s*/gi;
  let last = -1, m;
  while ((m = re.exec(s))) last = m.index + m[0].length;
  if (last > 0) return cleanSubject(s.slice(last));
  return cleanSubject(s).replace(/^\d{4}-\d{6}-\S+\s*/, "").replace(/^[\s\-–|,]+/, "").trim();
}

/* Zadání z přílohy .eml: HTML od první hlavičky technika + seznam odesílatelů. */
function zadaniFromEml(raw) {
  const e = parseEml(raw);
  const html = e.html || "<pre>" + escHtml(e.text || "") + "</pre>";
  const doc = new DOMParser().parseFromString(html, "text/html");
  const hs = findHeaders(doc);
  let out;
  if (hs.length) {
    const r = doc.createRange(); r.setStartBefore(hs[0]); r.setEnd(doc.body, doc.body.childNodes.length);
    const box = doc.createElement("div"); box.appendChild(r.cloneContents());
    out = box.innerHTML;
  } else {
    const hdr = "<b>Od:</b> " + escHtml(e.from) + "<br><b>Odesláno:</b> " + escHtml(e.date) +
      "<br><b>Komu:</b> " + escHtml(e.to) + "<br><b>Předmět:</b> " + escHtml(e.subject);
    out = '<div style="' + DEFAULT_FONT + '">' + hdr + "</div><br>" + doc.body.innerHTML;
  }
  const senders = sendersInText(htmlToText(out));
  if (!hs.length && e.from) senders.unshift(parseAddress(e.from));
  return { html: out, senders };
}
