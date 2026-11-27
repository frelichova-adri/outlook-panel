/* Atelier DEK | Zakázky – panel (v0.3, testovací) */

let item, isRead = true;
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

Office.onReady(() => {
  applyOfficeTheme();
  try {
    Office.context.mailbox.addHandlerAsync(Office.EventType.OfficeThemeChanged, () => applyOfficeTheme());
  } catch (e) { /* starší verze */ }
  initBlocks();

  item = Office.context.mailbox.item;
  if (!item) { $("mode").textContent = "Otevři nějaký e-mail."; return; }
  isRead = typeof item.subject === "string";

  if (isRead) {
    $("mode").textContent = "Přijatý e-mail";
    $("saveHint").textContent = "Uloží e-mail (.eml) a všechny přílohy do vybrané složky.";
  } else {
    $("mode").textContent = "Rozepsaný e-mail";
    $("saveHint").textContent = "Ve sdílené schránce: použij Přeposlat. Uloží přílohy a text e-mailu (.eml), pak koncept zahoď.";
    checkFrom();
  }
  document.querySelectorAll("[data-mode]").forEach(b => { b.hidden = b.dataset.mode === "compose" ? isRead : !isRead; });

  $("btnSave").onclick = () => { clearLog(); saveViaDialog(); };
  $("btnDownload").onclick = onDownload;
  $("btnEml").onclick = onReadEml;
  $("btnKontrola").onclick = onKontrola;
  $("btnSubject").onclick = onSubject;
  $("btnDiag").onclick = onDiag;
});

/* ---------- Sběr souborů ---------- */

const F = () => Office.MailboxEnums.AttachmentContentFormat;

async function attachmentToFile(a, getContent) {
  const c = await getContent(a.id);
  if (c.format === F().Base64) return { name: safeName(a.name), b64: c.content };
  if (c.format === F().Eml) return { name: safeName(/\.eml$/i.test(a.name) ? a.name : a.name + ".eml"), text: c.content };
  if (c.format === F().ICalendar) return { name: safeName(a.name + ".ics"), text: c.content };
  log("! " + a.name + " je jen odkaz do cloudu – přeskočeno.");
  return null;
}

/* Přijatý e-mail: originál .eml + přílohy. */
async function collectRead() {
  const files = [];
  if (supports("1.14")) {
    files.push({ name: safeName(item.subject || "email") + ".eml", b64: await call(item, "getAsFileAsync") });
  } else log("! Uložení celého e-mailu tady není podporováno.");
  for (const a of item.attachments || []) {
    if (a.isInline) continue;
    const f = await attachmentToFile(a, id => call(item, "getAttachmentContentAsync", id));
    if (f) files.push(f);
  }
  return files;
}

/* Rozepsaný e-mail (Přeposlat): přílohy konceptu + text e-mailu sestavený do .eml. */
async function collectCompose() {
  const files = [];
  const atts = await call(item, "getAttachmentsAsync");
  for (const a of atts) {
    if (a.isInline) continue;
    const f = await attachmentToFile(a, id => call(item, "getAttachmentContentAsync", id));
    if (f) files.push(f);
  }
  const subject = stripPrefixes(await call(item.subject, "getAsync")) || "email";
  const html = await call(item.body, "getAsync", Office.CoercionType.Html);
  /* Odesílatel původního e-mailu z hlavičky přeposlání („Od: …“). */
  const m = htmlToText(html).match(/(?:^|\n)\s*(?:Od|From)\s*:\s*([^\n]+)/i);
  files.unshift({ name: safeName(subject) + ".eml", text: buildEml({ subject, html, from: m ? m[1].trim() : "" }) });
  if (!atts.filter(a => !a.isInline).length) log("Pozn.: koncept nemá přílohy. U odpovědi se přílohy nepřenáší – použij Přeposlat.");
  return files;
}

const collectFiles = () => isRead ? collectRead() : collectCompose();

/* ---------- Uložení přes samostatné okno ---------- */

async function currentSubject() {
  return isRead ? (item.subject || "") : await call(item.subject, "getAsync").catch(() => "");
}

async function saveViaDialog() {
  if (!Office.context.requirements.isSetSupported("DialogApi", "1.2")) { log("! Okno pro ukládání tu není podporováno."); return; }
  const url = new URL("dialog.html", window.location.href);
  const m = String(await currentSubject()).match(/\d{4}-\d{6}/);
  if (m) url.searchParams.set("q", m[0]);
  url.searchParams.set("t", document.documentElement.dataset.theme || "light");
  log("Otevírám okno pro výběr složky…");

  Office.context.ui.displayDialogAsync(url.href, { height: 60, width: 35, displayInIframe: false, promptBeforeOpen: false }, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) { log("Okno nejde otevřít: " + res.error.message); return; }
    const dialog = res.value;
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, async arg => {
      let msg; try { msg = JSON.parse(arg.message); } catch (e) { return; }
      if (msg.type === "ready") {
        log("Složka: " + msg.dir + " – načítám soubory…");
        try {
          const files = await collectFiles();
          const CH = 30000;
          for (const f of files) {
            const data = f.b64 != null ? f.b64 : f.text;
            const total = Math.max(1, Math.ceil(data.length / CH));
            for (let i = 0; i < total; i++) {
              dialog.messageChild(JSON.stringify({ type: "chunk", name: f.name, kind: f.b64 != null ? "b64" : "text", i, total, data: data.slice(i * CH, (i + 1) * CH) }));
            }
          }
          dialog.messageChild(JSON.stringify({ type: "done" }));
        } catch (e) {
          log("CHYBA: " + errText(e));
          dialog.messageChild(JSON.stringify({ type: "abort", message: errText(e) }));
        }
      } else if (msg.type === "finished") {
        dialog.close();
        clearLog();
        log("✔ Uloženo " + msg.written.length + " souborů do „" + msg.dir + "“:\n• " + msg.written.join("\n• "));
        if (!isRead) log("\nTeď můžeš koncept zahodit.");
      } else if (msg.type === "error") {
        log("CHYBA v okně: " + msg.message);
      }
    });
    dialog.addEventHandler(Office.EventType.DialogEventReceived, () => log("Okno zavřeno."));
  });
}

/* ---------- Testovací funkce ---------- */

async function onDownload() {
  clearLog();
  try {
    const files = await collectFiles();
    for (const f of files) {
      const blob = f.b64 != null ? new Blob([b64ToBytes(f.b64)]) : new Blob([f.text]);
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob); a.download = f.name;
      document.body.appendChild(a); a.click(); a.remove();
      await new Promise(r => setTimeout(r, 400));
    }
    log("Odesláno ke stažení: " + files.length + " souborů.");
  } catch (e) { log("CHYBA: " + errText(e)); }
}

async function onReadEml() {
  clearLog();
  try {
    const atts = isRead ? (item.attachments || []) : await call(item, "getAttachmentsAsync");
    const att = atts.find(a => /\.eml$/i.test(a.name) || a.attachmentType === Office.MailboxEnums.AttachmentType.Item);
    if (!att) { log("V e-mailu není příloha .eml."); return; }
    const c = await call(item, "getAttachmentContentAsync", att.id);
    const raw = c.format === F().Base64 ? bytesToLatin1(b64ToBytes(c.content)) : c.content;
    const e = parseEml(raw);
    log("Od (TvR):  " + e.from + "\nPředmět:   " + e.subject + "\nDatum:     " + e.date);
    log("\n--- začátek textu ---\n" + e.text.slice(0, 800) + (e.text.length > 800 ? "\n…" : ""));
  } catch (err) { log("CHYBA: " + errText(err)); }
}

async function checkFrom() {
  const box = $("fromWarn");
  if (!supports("1.7")) return;
  try {
    const from = await call(item.from, "getAsync");
    const addr = (from && from.emailAddress) || "";
    box.innerHTML = /ta\.praha@/i.test(addr)
      ? '<div class="warn">⚠ Odesíláš z ta.praha – před odesláním přepni pole Od na svůj e-mail.</div>'
      : "";
  } catch (e) { /* nevadí */ }
}

async function onKontrola() {
  clearLog();
  try {
    const type = await call(item.body, "getTypeAsync");
    if (type === Office.CoercionType.Html) {
      await call(item.body, "prependAsync", '<p style="font-family:Aptos,Calibri,sans-serif;font-size:11pt;color:#c82613"><b>KONTROLA ADRI</b></p>', { coercionType: Office.CoercionType.Html });
    } else {
      await call(item.body, "prependAsync", "KONTROLA ADRI\n\n", { coercionType: Office.CoercionType.Text });
    }
    log("Vloženo.");
    checkFrom();
  } catch (e) { log("CHYBA: " + errText(e)); }
}

async function onSubject() {
  clearLog();
  try {
    const s = await call(item.subject, "getAsync");
    const n = s.replace(/^((?:(?:fw|fwd|re)\s*:\s*)*(?:URGENT\s*-\s*)?)Ke kontrole\s*-\s*/i, "$1");
    if (n === s) { log("V předmětu není „Ke kontrole - “."); return; }
    await call(item.subject, "setAsync", n);
    log("Předmět upraven:\n" + n);
  } catch (e) { log("CHYBA: " + errText(e)); }
}

function onDiag() {
  clearLog();
  const d = Office.context.diagnostics || {};
  let th = "?";
  try { th = JSON.stringify(Office.context.officeTheme); } catch (e) {}
  log("Aplikace: " + d.host + " | " + d.platform + " | " + d.version);
  log("Účet: " + Office.context.mailbox.userProfile.emailAddress);
  log("Režim: " + (isRead ? "čtení" : "psaní") + " | motiv: " + document.documentElement.dataset.theme);
  log("officeTheme: " + th);
  const sets = ["1.8", "1.12", "1.13", "1.14", "1.15"].map(v => v + "=" + (supports(v) ? "ano" : "ne"));
  log("Mailbox: " + sets.join(", "));
}
