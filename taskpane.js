/* Atelier DEK | Zakázky – panel (v0.7, testovací) */

const $ = id => document.getElementById(id);
const log = m => { $("log").textContent += m + "\n"; };
const clearLog = () => { $("log").textContent = ""; };

/* Office.js callback -> Promise */
function call(obj, method, ...args) {
  return new Promise((resolve, reject) => {
    obj[method](...args, r => r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error));
  });
}
const supports = v => Office.context.requirements.isSetSupported("Mailbox", v);
const errText = e => (e && (e.message || e.name)) || String(e);
const cur = () => Office.context.mailbox.item;          // vždy aktuální e-mail
const isReadItem = it => it && typeof it.subject === "string";

Office.onReady(() => {
  applyOfficeTheme();
  try { Office.context.mailbox.addHandlerAsync(Office.EventType.OfficeThemeChanged, () => applyOfficeTheme()); } catch (e) {}
  /* Připnutý panel: při přepnutí e-mailu obnovit stav. */
  try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => { clearLog(); attWatch = false; listWatch = false; refreshUi(); }); } catch (e) {}
  initBlocks();

  initUlozeni();
  initNastaveni();
  $("btnDiag").onclick = onDiag;
  initOdevzdani();
  initKontrola();
  initSablony();
  refreshUi();
});

function refreshUi() {
  const it = cur();
  const read = isReadItem(it);
  $("fromWarn").innerHTML = "";
  document.querySelectorAll(".compose-only").forEach(b => { b.disabled = !it || read; });
  hidePathBox();
  hideSavePathBox();
  $("attWarn").hidden = true;
  $("attList").hidden = true;
  $("attChooser").hidden = true;
  $("kontrolaNotes").hidden = true;
  if (it && !read) checkFrom(it);
}

/* ---------- Sběr souborů ---------- */

const FMT = () => Office.MailboxEnums.AttachmentContentFormat;

function contentToFile(name, c) {
  if (c.format === FMT().Base64) return { name: safeName(name), b64: c.content };
  if (c.format === FMT().Eml) return { name: safeName(/\.eml$/i.test(name) ? name : name + ".eml"), text: c.content };
  if (c.format === FMT().ICalendar) return { name: safeName(name + ".ics"), text: c.content };
  throw new Error("příloha je jen odkaz do cloudu");
}

/* Načte jednu přílohu; při neplatném ID jednou zopakuje s čerstvým seznamem příloh. */
async function fetchAttachment(it, a, freshList) {
  try {
    return contentToFile(a.name, await call(it, "getAttachmentContentAsync", a.id));
  } catch (e) {
    if (cur() !== it) throw new Error("mezitím jsi přepnula e-mail");
    const list = await freshList();
    const again = list.find(x => x.name === a.name && x.size === a.size && x.id !== a.id) || list.find(x => x.name === a.name);
    if (!again) throw e;
    await new Promise(r => setTimeout(r, 300));
    return contentToFile(again.name, await call(it, "getAttachmentContentAsync", again.id));
  }
}

/* Vrátí { files, errors }. mode: "all" | "email" | "att". Přílohy se načítají souběžně. */
async function collectFiles(it, mode = "all") {
  const read = isReadItem(it);
  const wantEmail = mode !== "att", wantAtt = mode !== "email";
  const files = [], errors = [];

  const listAtts = read
    ? async () => (cur().attachments || [])
    : async () => await call(it, "getAttachmentsAsync");
  const atts = wantAtt ? (await listAtts()).filter(a => !a.isInline) : [];

  /* 1) samotný e-mail */
  const emailTask = !wantEmail ? null : (async () => {
    if (read) {
      if (!supports("1.14")) throw new Error("uložení e-mailu tu není podporováno");
      return { name: safeName(it.subject || "email") + ".eml", b64: await call(it, "getAsFileAsync") };
    }
    const subject = stripPrefixes(await call(it.subject, "getAsync")) || "email";
    const html = await call(it.body, "getAsync", Office.CoercionType.Html);
    const m = htmlToText(html).match(/(?:^|\n)\s*(?:Od|From)\s*:\s*([^\n]+)/i);
    return { name: safeName(subject) + ".eml", text: buildEml({ subject, html, from: m ? m[1].trim() : "" }) };
  })();

  /* 2) přílohy – souběžně, max. 3 najednou */
  let active = 0; const queue = [];
  const limit = fn => new Promise((res, rej) => {
    const run = () => { active++; fn().then(res, rej).finally(() => { active--; if (queue.length) queue.shift()(); }); };
    active < 3 ? run() : queue.push(run);
  });
  const attTasks = atts.map(a => limit(() => fetchAttachment(it, a, listAtts)).then(f => ({ ok: f }), e => ({ err: a.name + ": " + errText(e) })));

  if (emailTask) { try { files.push(await emailTask); } catch (e) { errors.push("e-mail: " + errText(e)); } }
  for (const r of await Promise.all(attTasks)) r.ok ? files.push(r.ok) : errors.push(r.err);
  if (wantAtt && !atts.length) errors.push(read ? "e-mail nemá přílohy" : "koncept nemá přílohy (u Odpovědět se nepřenášejí – použij Přeposlat)");
  return { files, errors };
}

/* ---------- Uložení přes samostatné okno ---------- */

let pendingSave = null;

function initUlozeni() {
  $("podkladyChk").checked = getSetting("podklady", true) !== false;
  $("podkladyChk").onchange = () => { setSetting("podklady", $("podkladyChk").checked); updateSavePathFound(); };
  document.querySelectorAll(".save-btn").forEach(b => { b.onclick = () => showSavePathBox(b.dataset.save); });
  const inp = $("savePathInput");
  inp.oninput = updateSavePathFound;
  inp.onkeydown = e => {
    if (e.key === "Enter") { e.preventDefault(); confirmSavePath(); }
    else if (e.key === "Escape") { e.preventDefault(); hideSavePathBox(); }
  };
  $("savePathOk").onclick = confirmSavePath;
  $("savePathPick").onclick = () => { const m = pendingSave; hideSavePathBox(); if (m) startSave(m, null); };
}

function showSavePathBox(mode) {
  pendingSave = mode;
  document.querySelectorAll(".save-btn").forEach(b => b.classList.toggle("active", b.dataset.save === mode));
  $("savePathBox").hidden = false;
  $("savePathInput").value = "";
  updateSavePathFound();
  $("savePathInput").focus();
}

function hideSavePathBox() {
  pendingSave = null;
  $("savePathBox").hidden = true;
  document.querySelectorAll(".save-btn").forEach(b => b.classList.remove("active"));
}

function lastSegment(path) {
  const segs = String(path).split(/[\\/]+/).filter(Boolean);
  return segs.length ? segs[segs.length - 1] : "";
}

function updateSavePathFound() {
  const el = $("savePathFound");
  const v = cleanPath($("savePathInput").value);
  if (!v) { el.textContent = "Vlož cestu, nebo použij Vybrat ve složkách…"; el.className = "found none"; return; }
  const last = lastSegment(v);
  const podklady = $("podkladyChk").checked && last.toUpperCase() !== "PODKLADY";
  el.textContent = "✔ Složka: " + last + (podklady ? " \\ PODKLADY" : "");
  el.className = "found";
}

function confirmSavePath() {
  const v = cleanPath($("savePathInput").value);
  if (!v) { $("savePathInput").focus(); return; }
  const m = pendingSave;
  hideSavePathBox();
  if (m) startSave(m, v);
}

/* Uloží podle režimu. path = cesta z pole (okno uloží samo), null = ruční výběr v okně. */
async function startSave(mode, path) {
  clearLog();
  const it = cur();
  if (!it) { log("Otevři nějaký e-mail."); return; }
  if (!Office.context.requirements.isSetSupported("DialogApi", "1.2")) { log("! Okno pro ukládání tu není podporováno."); return; }

  /* Načítání souborů začne hned – běží, zatímco se otevírá okno. */
  const collecting = collectFiles(it, mode);
  collecting.catch(() => {});

  const url = new URL("dialog.html", window.location.href);
  url.searchParams.set("t", document.documentElement.dataset.theme || "light");
  url.searchParams.set("podklady", $("podkladyChk").checked ? "1" : "0");
  if (path) {
    url.searchParams.set("path", path);
  } else {
    const subject = isReadItem(it) ? it.subject : await call(it.subject, "getAsync").catch(() => "");
    const m = String(subject || "").match(/\d{4}-\d{6}/);
    if (m) url.searchParams.set("q", m[0]);
  }
  log(path ? "Ukládám…" : "Vyber složku v okně…");

  Office.context.ui.displayDialogAsync(url.href, { height: 60, width: 35, displayInIframe: false, promptBeforeOpen: false }, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) { log("Okno nejde otevřít: " + res.error.message); return; }
    const dialog = res.value;
    let errors = [];
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, async arg => {
      let msg; try { msg = JSON.parse(arg.message); } catch (e) { return; }
      if (msg.type === "ready") {
        clearLog(); log("Ukládám do: " + msg.dir + " …");
        try {
          const res2 = await collecting;
          errors = res2.errors;
          if (!res2.files.length) throw new Error("nepodařilo se načíst žádný soubor");
          const CH = 100000;
          for (const [fi, f] of res2.files.entries()) {
            const data = f.b64 != null ? f.b64 : f.text;
            const total = Math.max(1, Math.ceil(data.length / CH));
            for (let i = 0; i < total; i++) {
              dialog.messageChild(JSON.stringify({ type: "chunk", fi, name: f.name, kind: f.b64 != null ? "b64" : "text", i, total, data: data.slice(i * CH, (i + 1) * CH) }));
            }
          }
          dialog.messageChild(JSON.stringify({ type: "done", count: res2.files.length, errors }));
        } catch (e) {
          log("CHYBA: " + errText(e));
          dialog.messageChild(JSON.stringify({ type: "abort", message: errText(e) }));
        }
      } else if (msg.type === "finished") {
        if (!errors.length) dialog.close();
        clearLog();
        log("✔ Uloženo " + msg.written.length + " souborů do „" + msg.dir + "“:\n• " + msg.written.join("\n• "));
        if (errors.length) log("\n✖ NEULOŽENO:\n• " + errors.join("\n• ") + "\n\nZkus uložit znovu (okno můžeš zavřít).");
        else if (!isReadItem(it)) log("\nKoncept můžeš zahodit.");
      } else if (msg.type === "manual") {
        clearLog(); log(msg.message + "\n→ Vyber složku v okně.");
      } else if (msg.type === "error") {
        log("CHYBA v okně: " + msg.message);
      }
    });
    dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {});
  });
}

/* ---------- Testovací funkce ---------- */

async function checkFrom(it) {
  if (!supports("1.7")) return;
  try {
    const from = await call(it.from, "getAsync");
    const addr = (from && from.emailAddress) || "";
    $("fromWarn").innerHTML = /ta\.praha@/i.test(addr)
      ? '<div class="warn">⚠ Odesíláš z ta.praha! ⚠</div>' : "";
  } catch (e) {}
}

function onDiag() {
  clearLog();
  const d = Office.context.diagnostics || {};
  let th = "?";
  try { th = JSON.stringify(Office.context.officeTheme); } catch (e) {}
  log("Aplikace: " + d.host + " | " + d.platform + " | " + d.version);
  log("Účet: " + Office.context.mailbox.userProfile.emailAddress);
  log("Režim: " + (isReadItem(cur()) ? "čtení" : "psaní") + " | motiv: " + document.documentElement.dataset.theme);
  log("officeTheme: " + th);
  const sets = ["1.8", "1.12", "1.13", "1.14", "1.15"].map(v => v + "=" + (supports(v) ? "ano" : "ne"));
  log("Mailbox: " + sets.join(", "));
  let rs = "?", ls = "?";
  try { const v = Office.context.roamingSettings.get("podpis"); rs = v ? v.length + " znaků" : "prázdné"; } catch (e) { rs = "nedostupné"; }
  try { const v = localStorage.getItem("set-podpis"); ls = v ? JSON.parse(v).length + " znaků" : "prázdné"; } catch (e) { ls = "nedostupné"; }
  log("Podpis – Outlook: " + rs + " | prohlížeč: " + ls);
}

/* ---------- Odevzdání zakázky ---------- */

let pendingTpl = null;

function initOdevzdani() {
  $("btnUrgent").onclick = () => editSubject(p => {
    if (p.urgent) return "URGENT už v předmětu je.";
    p.urgent = true;
  });
  $("btnKeKontrole").onclick = () => editSubject(p => {
    if (p.status === "Ke kontrole") return "„Ke kontrole“ už v předmětu je.";
    p.status = "Ke kontrole";
  });
  $("btnRozpracovane").onclick = () => editSubject(p => {
    if (p.status === "Rozpracované") return "„Rozpracované“ už v předmětu je.";
    p.status = "Rozpracované";
  });
  $("btnKontrolaVO").onclick = () => editSubject(p => {
    if (p.status === "Kontrola VO") return "„Kontrola VO“ už v předmětu je.";
    p.status = "Kontrola VO";
  });
  document.querySelectorAll(".tpl").forEach(b => { b.onclick = () => showPathBox(b.dataset.tpl); });

  const inp = $("pathInput");
  inp.oninput = updatePathFound;
  inp.onkeydown = e => {
    if (e.key === "Enter") { e.preventDefault(); confirmPath(true); }
    else if (e.key === "Escape") { e.preventDefault(); confirmPath(false); }
  };
  $("pathOk").onclick = () => confirmPath(true);
  $("pathSkip").onclick = () => confirmPath(false);
}

/* Upraví předmět rozepsaného e-mailu. fn vrátí text = nic neměnit (jen hláška). */
async function editSubject(fn) {
  clearLog();
  const it = cur();
  if (!it || isReadItem(it)) return;
  try {
    const before = await call(it.subject, "getAsync");
    const p = parseSubject(before);
    const msg = fn(p);
    if (msg) { log(msg); return; }
    const after = buildSubject(p);
    if (after !== before) await call(it.subject, "setAsync", after);
  } catch (e) { log("CHYBA: " + errText(e)); }
}

function showPathBox(key) {
  pendingTpl = key;
  document.querySelectorAll(".tpl").forEach(b => b.classList.toggle("active", b.dataset.tpl === key));
  $("pathBox").hidden = false;
  $("pathInput").value = "";
  updatePathFound();
  $("pathInput").focus();
}

function hidePathBox() {
  pendingTpl = null;
  $("pathBox").hidden = true;
  document.querySelectorAll(".tpl").forEach(b => b.classList.remove("active"));
}

function updatePathFound() {
  const v = cleanPath($("pathInput").value);
  const el = $("pathFound");
  if (!v) { el.textContent = "Bez cesty se vloží místa k doplnění."; el.className = "found none"; return; }
  const code = codeFromPath(v);
  el.textContent = code ? "✔ Číslo zakázky: " + code : "Číslo zakázky v cestě nenalezeno – vloží se " + CODE_PLACEHOLDER();
  el.className = code ? "found" : "found none";
}

async function confirmPath(usePath) {
  const key = pendingTpl;
  const path = usePath ? cleanPath($("pathInput").value) : "";
  hidePathBox();
  if (key) await applyTemplate(key, path);
}

async function applyTemplate(key, path) {
  clearLog();
  const it = cur();
  const tpl = TEMPLATES[key];
  if (!it || isReadItem(it) || !tpl) return;
  try {
    /* Předmět */
    const before = await call(it.subject, "getAsync");
    const p = parseSubject(before);
    const keep = p.code && !/x{6}/i.test(p.code) ? p.code : null;   // už zadané číslo neztratit
    p.code = (path && codeFromPath(path)) || keep || CODE_PLACEHOLDER();
    p.typ = tpl.typ;
    await call(it.subject, "setAsync", buildSubject(p));

    /* Text – jen pokud tam ještě není */
    const html = await call(it.body, "getAsync", Office.CoercionType.Html);
    const text = htmlToText(html);
    const existing = Object.values(TEMPLATES).find(t => text.includes(plainFirstLine(t)));
    if (existing) {
      log(existing === tpl
        ? "Předmět upraven. Text šablony už v e-mailu je – nevkládám ho znovu."
        : "Předmět upraven. V e-mailu už je text jiné šablony – nový jsem nevložila. Smaž starý text a klikni znovu.");
    } else {
      /* Podpis z Nastavení – jen když je vyplněný a v nové části e-mailu (nad citací) ještě není */
      let sig = getSetting("podpis", "") || "";
      const key = signatureKey(sig);
      if (!sig) log("Pozn.: podpis v Nastavení není vyplněný – vkládám bez podpisu.");
      else if (key && ownPart(text).includes(key)) { sig = ""; log("Podpis už v e-mailu je – nevkládám ho podruhé."); }
      const type = await call(it.body, "getTypeAsync");
      if (type === Office.CoercionType.Html) {
        await call(it.body, "prependAsync", buildBodyHtml(tpl, path, detectFontStyle(html), sig), { coercionType: Office.CoercionType.Html });
      } else {
        const txt = htmlToText(buildBodyHtml(tpl, path, "", sig));
        await call(it.body, "prependAsync", txt + "\n\n", { coercionType: Office.CoercionType.Text });
      }
    }
    watchAttachments(it);
  } catch (e) { log("CHYBA: " + errText(e)); }
}

/* Text nad citací původního e-mailu (před první hlavičkou „Od:“ / „From:“ nebo oddělovačem). */
function ownPart(text) {
  const t = String(text || "");
  const cuts = [/(^|\n)\s*(Od|From)\s*:\s/i, /(^|\n)\s*_{10,}/, /(^|\n)\s*-{5,}\s*(Původní|Original)/i]
    .map(re => { const m = t.match(re); return m ? m.index : -1; }).filter(i => i >= 0);
  return cuts.length ? t.slice(0, Math.min(...cuts)) : t;
}

/* ---------- Upozornění „Připoj přílohy!“ ---------- */

let attWatch = false, listWatch = false, attHandlerFor = null;

async function checkAttachments(it) {
  if (!it || it !== cur() || isReadItem(it)) { $("attWarn").hidden = true; $("attList").hidden = true; return; }
  try {
    const atts = (await call(it, "getAttachmentsAsync")).filter(a => !a.isInline);
    $("attWarn").hidden = !attWatch || atts.length > 0;
    if (listWatch) renderAttList(atts);
  } catch (e) { /* nevadí */ }
}

function ensureAttHandler(it) {
  if (attHandlerFor !== it) {
    attHandlerFor = it;
    try { it.addHandlerAsync(Office.EventType.AttachmentsChanged, () => checkAttachments(cur())); } catch (e) {}
  }
}

function watchAttachments(it) {
  attWatch = true;
  ensureAttHandler(it);
  checkAttachments(it);
}

/* Seznam příloh k odeslání (blok Kontrola). */
function renderAttList(atts) {
  const box = $("attList");
  box.hidden = false;
  if (!atts.length) { box.innerHTML = '<div class="warn">⚠ Žádné přílohy! ⚠</div>'; return; }
  const rows = atts.map(a => {
    const ext = (String(a.name).match(/\.([a-z0-9]{1,5})$/i) || ["", "?"])[1].toLowerCase();
    return '<div class="row"><span class="ext ' + escHtml(ext) + '">' + escHtml(ext.toUpperCase()) + "</span><span>" + escHtml(a.name) + "</span></div>";
  }).join("");
  box.innerHTML = '<div class="ttl">Přílohy k odeslání (' + atts.length + ")</div>" + rows;
}

/* ---------- Kontrola zakázky ---------- */

function initKontrola() {
  $("btnKontrola").onclick = () => insertAtCursor(kontrolaSpan());
  $("btnBezKontroly").onclick = () => insertAtCursor(bezKontrolySpan());
  $("btnKontrolaSK").onclick = () => runKontrola("SK");
  $("btnKontrolaTZ").onclick = () => runKontrola("TZ");
  document.querySelectorAll('input[name="attMode"]').forEach(r => { r.onchange = updateAttMode; });
  $("attChooserOk").onclick = confirmAttChooser;
  $("attChooser").addEventListener("keydown", e => {
    if (e.key === "Enter") { e.preventDefault(); confirmAttChooser(); }
    else if (e.key === "Escape") { e.preventDefault(); $("attChooser").hidden = true; }
  });
}

async function insertAtCursor(spanHtml) {
  clearLog();
  const it = cur();
  if (!it || isReadItem(it)) return;
  try {
    await call(it.body, "setSelectedDataAsync", spanHtml + "&nbsp;", { coercionType: Office.CoercionType.Html });
  } catch (e) { log("CHYBA: " + errText(e) + "\n(Klikni nejdřív do textu e-mailu na místo, kam se má text vložit.)"); }
}

function showNotes(problems) {
  const box = $("kontrolaNotes");
  if (!problems.length) { box.hidden = true; return; }
  box.innerHTML = "<b>⚠ Zkontroluj:</b><ul>" + problems.map(p => "<li>" + escHtml(p) + "</li>").join("") + "</ul>";
  box.hidden = false;
}

async function runKontrola(kind) {
  clearLog();
  $("kontrolaNotes").hidden = true;
  $("attChooser").hidden = true;
  const it = cur();
  if (!it || isReadItem(it)) return;
  try {
    const html = await call(it.body, "getAsync", Office.CoercionType.Html);
    const subject = await call(it.subject, "getAsync");
    const atts = (await call(it, "getAttachmentsAsync")).filter(a => !a.isInline);

    /* Zadání z přílohy .eml (jen SK) */
    let zadani = null;
    if (kind === "SK") {
      const emlAtt = atts.find(a => /\.eml$/i.test(a.name) || a.attachmentType === Office.MailboxEnums.AttachmentType.Item);
      if (emlAtt) {
        try {
          const c = await call(it, "getAttachmentContentAsync", emlAtt.id);
          const raw = c.format === FMT().Base64 ? bytesToLatin1(b64ToBytes(c.content)) : c.content;
          zadani = zadaniFromEml(raw);
        } catch (e) { log("Zadání (.eml) nejde načíst: " + errText(e)); }
      }
    }

    const res = analyzeKontrola(kind, html, subject, { myEmail: Office.context.mailbox.userProfile.emailAddress, zadani });
    if (res.fatal) { log("✖ NIC JSEM NEZMĚNILA: " + res.fatal); return; }

    if (res.subject) await call(it.subject, "setAsync", res.subject);
    if (res.to) await call(it.to, "setAsync", [{ displayName: res.to.name || res.to.email, emailAddress: res.to.email }]);
    await call(it.body, "setAsync", res.bodyHtml, { coercionType: Office.CoercionType.Html });
    showNotes(res.problems);
    log("✔ Kontrola " + kind + " hotová." + (res.problems.length ? " Projdi žlutá upozornění." : ""));

    listWatch = true;
    ensureAttHandler(it);
    showAttChooser(atts);
    checkAttachments(it);
  } catch (e) { log("CHYBA: " + errText(e)); }
}

/* ---------- Výběr příloh k odebrání ---------- */

let chooserAtts = [];

function showAttChooser(atts) {
  chooserAtts = atts;
  if (!atts.length) { $("attChooser").hidden = true; return; }
  document.querySelector('input[name="attMode"][value="all"]').checked = true;
  $("attPickList").innerHTML = atts.map((a, i) =>
    '<label><input type="checkbox" data-i="' + i + '" checked> ' + escHtml(a.name) + "</label>").join("");
  updateAttMode();
  $("attChooser").hidden = false;
  $("attChooserOk").focus();
}

function updateAttMode() {
  const mode = document.querySelector('input[name="attMode"]:checked').value;
  $("attPickList").hidden = mode !== "pick";
}

async function confirmAttChooser() {
  const it = cur();
  const mode = document.querySelector('input[name="attMode"]:checked').value;
  $("attChooser").hidden = true;
  if (!it || isReadItem(it) || mode === "none") return;
  const chosen = mode === "all" ? chooserAtts
    : [...$("attPickList").querySelectorAll("input:checked")].map(c => chooserAtts[+c.dataset.i]);
  const failed = [];
  for (const a of chosen) {
    try { await call(it, "removeAttachmentAsync", a.id); } catch (e) { failed.push(a.name); }
  }
  /* Uložit koncept a znovu načíst přílohy – ověření, že jsou opravdu pryč */
  try { await call(it, "saveAsync"); } catch (e) {}
  await new Promise(r => setTimeout(r, 500));
  try {
    const now = (await call(it, "getAttachmentsAsync")).filter(a => !a.isInline);
    const still = chosen.filter(a => now.some(n => n.name === a.name && n.size === a.size));
    if (still.length || failed.length) {
      log("⚠ Tyto přílohy se nepodařilo odebrat – odeber je ručně:\n• " + [...new Set([...failed, ...still.map(a => a.name)])].join("\n• "));
    } else log("✔ Odebráno příloh: " + chosen.length + ". Připoj své přílohy.");
    renderAttList(now);
  } catch (e) { log("CHYBA: " + errText(e)); }
}

/* ---------- Šablony ---------- */

function initSablony() {
  $("btnPrefix1").onclick = () => setSubject(keepFirstPrefix);
  $("btnPrefix0").onclick = () => setSubject(removeAllPrefixes);
  $("btnClean").onclick = () => setSubject(cleanSubject);
  $("btnDochTA").onclick = () => insertDochazka("TA");
  $("btnDochTEST").onclick = () => insertDochazka("TEST");
}

async function setSubject(fn) {
  clearLog();
  const it = cur();
  if (!it || isReadItem(it)) return;
  try {
    const before = await call(it.subject, "getAsync");
    const after = fn(before);
    if (after !== before) await call(it.subject, "setAsync", after);
  } catch (e) { log("CHYBA: " + errText(e)); }
}

async function insertDochazka(kind) {
  clearLog();
  const it = cur();
  if (!it || isReadItem(it)) return;
  try {
    const subject = await call(it.subject, "getAsync");
    if (!subject.trim()) await call(it.subject, "setAsync", "docházka " + MESICE[new Date().getMonth()]);

    const html = await call(it.body, "getAsync", Office.CoercionType.Html);
    const text = htmlToText(html);
    if (/-\s*odpracováno/i.test(ownPart(text))) { log("Docházka už v e-mailu je – nevkládám ji znovu."); return; }
    const days = kind === "TA" ? workDaysFromText(text) : "";
    if (kind === "TA" && !days) log("Počet pracovních dní jsem v e-mailu nenašla – doplň ho ručně.");

    let sig = getSetting("podpis", "") || "";
    const key = signatureKey(sig);
    if (sig && key && ownPart(text).includes(key)) sig = "";

    const type = await call(it.body, "getTypeAsync");
    const block = buildDochazkaHtml(kind, days, detectFontStyle(html), sig);
    if (type === Office.CoercionType.Html) await call(it.body, "prependAsync", block, { coercionType: Office.CoercionType.Html });
    else await call(it.body, "prependAsync", htmlToText(block) + "\n\n", { coercionType: Office.CoercionType.Text });
  } catch (e) { log("CHYBA: " + errText(e)); }
}

/* ---------- Nastavení ---------- */

function initNastaveni() {
  const ed = $("sigEditor");
  ed.innerHTML = getSetting("podpis", "") || "";
  $("kontrolorInput").value = getSetting("kontrolor", "") || "";
  const dirty = () => { $("settingsState").textContent = "neuloženo"; $("settingsState").className = "state"; };
  ed.addEventListener("input", dirty);
  $("kontrolorInput").addEventListener("input", dirty);
  $("btnSaveSettings").onclick = async () => {
    const sig = sanitizeHtml(ed.innerHTML);
    if (sig.length > 30000) {
      $("settingsState").textContent = "Podpis je moc velký (obrázky?) – zkus ho bez obrázků.";
      $("settingsState").className = "state bad";
      return;
    }
    ed.innerHTML = sig;
    const r1 = await setSetting("podpis", sig);
    const r2 = await setSetting("kontrolor", $("kontrolorInput").value.trim());
    const ok = r1 === "ok" && r2 === "ok";
    $("settingsState").textContent = ok ? "✔ Uloženo" : "✔ Uloženo jen v tomto počítači";
    $("settingsState").className = "state ok";
  };
}
