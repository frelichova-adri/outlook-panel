/* Panel zakázek – TESTOVACÍ VERZE */

let item;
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

Office.onReady(() => {
  item = Office.context.mailbox.item;
  if (!item) { $("mode").textContent = "Otevři nějaký e-mail."; return; }
  const isRead = typeof item.subject === "string";
  if (isRead) {
    $("mode").textContent = "Režim: čtení e-mailu";
    $("read").hidden = false;
  } else {
    $("mode").textContent = "Režim: psaní e-mailu";
    $("compose").hidden = false;
    checkFrom();
  }
  $("btnSave").onclick = onSaveToFolder;
  $("btnDownload").onclick = onDownload;
  $("btnEml").onclick = onReadEml;
  $("btnKontrola").onclick = onKontrola;
  $("btnSubject").onclick = onSubject;
  $("btnDiag").onclick = onDiag;
});

/* ---------- ČTENÍ: sběr e-mailu a příloh ---------- */

async function collectFiles() {
  const files = [];
  const subj = item.subject || "email";
  if (supports("1.14")) {
    log("Načítám samotný e-mail…");
    const b64 = await call(item, "getAsFileAsync");
    files.push({ name: safeName(subj) + ".eml", b64 });
  } else {
    log("! Uložení celého e-mailu (.eml) tady není podporováno (Mailbox 1.14).");
  }
  for (const a of item.attachments || []) {
    if (a.isInline) continue;
    log("Načítám přílohu: " + a.name);
    const c = await call(item, "getAttachmentContentAsync", a.id);
    const F = Office.MailboxEnums.AttachmentContentFormat;
    if (c.format === F.Base64) files.push({ name: safeName(a.name), b64: c.content });
    else if (c.format === F.Eml) files.push({ name: safeName(/\.eml$/i.test(a.name) ? a.name : a.name + ".eml"), text: c.content });
    else if (c.format === F.ICalendar) files.push({ name: safeName(a.name + ".ics"), text: c.content });
    else log("! Příloha " + a.name + " je jen odkaz do cloudu, přeskakuji.");
  }
  return files;
}

/* Hlavní test: výběr složky přímo v panelu, jinak přes dialogové okno. */
async function onSaveToFolder() {
  clearLog();
  if (!("showDirectoryPicker" in window)) {
    log("Panel nepodporuje výběr složky → zkouším samostatné okno.");
    return saveViaDialog();
  }
  let dir;
  try {
    dir = await window.showDirectoryPicker({ id: "zakazky", mode: "readwrite" });
  } catch (e) {
    if (e.name === "AbortError") { log("Zrušeno."); return; }
    log("Výběr složky v panelu nejde (" + e.name + ": " + e.message + ")");
    log("→ zkouším samostatné okno.");
    return saveViaDialog();
  }
  try {
    log("Vybraná složka: " + dir.name);
    const files = await collectFiles();
    const written = await writeFilesToDir(dir, files);
    log("\nHOTOVO – uloženo " + written.length + " souborů (metoda: panel):\n• " + written.join("\n• "));
  } catch (e) {
    log("CHYBA: " + (e.message || e.name || e));
  }
}

/* Záložní cesta: dialogové okno Office (samostatné okno). */
function saveViaDialog() {
  if (!Office.context.requirements.isSetSupported("DialogApi", "1.2")) {
    log("! Dialogové okno s předáváním dat není podporováno (DialogApi 1.2).");
    return;
  }
  const url = new URL("dialog.html", window.location.href).href;
  Office.context.ui.displayDialogAsync(url, { height: 40, width: 30, displayInIframe: false }, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) { log("Okno nejde otevřít: " + res.error.message); return; }
    const dialog = res.value;
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, async arg => {
      let msg; try { msg = JSON.parse(arg.message); } catch (e) { return; }
      if (msg.type === "ready") {
        log("Okno: složka vybrána (" + msg.dir + "), posílám soubory…");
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
        } catch (e) { log("CHYBA: " + (e.message || e)); }
      } else if (msg.type === "finished") {
        log("\nHOTOVO – uloženo " + msg.written.length + " souborů (metoda: okno):\n• " + msg.written.join("\n• "));
        dialog.close();
      } else if (msg.type === "error") {
        log("CHYBA v okně: " + msg.message);
      }
    });
    dialog.addEventHandler(Office.EventType.DialogEventReceived, arg => log("Okno zavřeno (" + arg.error + ")."));
  });
}

/* Záloha: stažení jednotlivých souborů do Stažených souborů. */
async function onDownload() {
  clearLog();
  try {
    const files = await collectFiles();
    for (const f of files) {
      const blob = f.b64 != null ? new Blob([b64ToBytes(f.b64)]) : new Blob([f.text]);
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = f.name;
      document.body.appendChild(a); a.click(); a.remove();
      await new Promise(r => setTimeout(r, 400));
    }
    log("\nOdesláno ke stažení: " + files.length + " souborů. Zkontroluj složku Stažené soubory.");
  } catch (e) { log("CHYBA: " + (e.message || e)); }
}

/* Test: načtení přiloženého zadávacího e-mailu. */
async function onReadEml() {
  clearLog();
  const att = (item.attachments || []).find(a => /\.eml$/i.test(a.name) || a.attachmentType === Office.MailboxEnums.AttachmentType.Item);
  if (!att) { log("V e-mailu není příloha .eml."); return; }
  try {
    log("Čtu přílohu: " + att.name);
    const c = await call(item, "getAttachmentContentAsync", att.id);
    const raw = c.format === Office.MailboxEnums.AttachmentContentFormat.Base64 ? bytesToLatin1(b64ToBytes(c.content)) : c.content;
    const e = parseEml(raw);
    log("Od (TvR):  " + e.from);
    log("Předmět:   " + e.subject);
    log("Datum:     " + e.date);
    log("\n--- začátek textu ---\n" + e.text.slice(0, 800) + (e.text.length > 800 ? "\n…" : ""));
  } catch (err) { log("CHYBA: " + (err.message || err)); }
}

/* ---------- PSANÍ ---------- */

async function checkFrom() {
  const box = $("fromWarn");
  if (!supports("1.7")) { box.innerHTML = ""; return; }
  try {
    const from = await call(item.from, "getAsync");
    const addr = (from && from.emailAddress) || "";
    if (/ta\.praha@/i.test(addr)) box.innerHTML = '<div class="warn">⚠ Odesíláš z ta.praha! Přepni pole Od na svůj e-mail.</div>';
    else box.innerHTML = '<div class="ok">Odesílatel: ' + addr + "</div>";
  } catch (e) { box.textContent = "Odesílatele nejde zjistit: " + e.message; }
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
  } catch (e) { log("CHYBA: " + e.message); }
}

async function onSubject() {
  clearLog();
  try {
    const s = await call(item.subject, "getAsync");
    const n = s.replace(/^((?:URGENT\s*-\s*)?)Ke kontrole\s*-\s*/i, "$1");
    if (n === s) { log("V předmětu není „Ke kontrole - “."); return; }
    await call(item.subject, "setAsync", n);
    log("Předmět upraven:\n" + n);
  } catch (e) { log("CHYBA: " + e.message); }
}

/* ---------- Diagnostika ---------- */

function onDiag() {
  clearLog();
  const d = Office.context.diagnostics || {};
  log("Aplikace: " + d.host + " | platforma: " + d.platform + " | verze: " + d.version);
  log("Účet: " + Office.context.mailbox.userProfile.emailAddress);
  log("V iframe: " + (window.self !== window.top));
  log("showDirectoryPicker: " + ("showDirectoryPicker" in window));
  log("DialogApi 1.2: " + Office.context.requirements.isSetSupported("DialogApi", "1.2"));
  const sets = ["1.7", "1.8", "1.10", "1.12", "1.13", "1.14", "1.15"].map(v => v + "=" + (supports(v) ? "ano" : "ne"));
  log("Mailbox: " + sets.join(", "));
}
