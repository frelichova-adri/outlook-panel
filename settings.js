/* Nastavení uživatele (podpis, kontrolor, PODKLADY).
   Ukládá se do nastavení doplňku v Outlooku (roamingSettings – platí pro tvůj účet na všech zařízeních),
   záložně do prohlížeče (localStorage). */

function getSetting(key, def) {
  try {
    const v = Office.context.roamingSettings.get(key);
    if (v !== undefined && v !== null) return v;
  } catch (e) {}
  try {
    const v = localStorage.getItem("set-" + key);
    if (v !== null) return JSON.parse(v);
  } catch (e) {}
  return def;
}

function setSetting(key, value) {
  try { localStorage.setItem("set-" + key, JSON.stringify(value)); } catch (e) {}
  return new Promise(resolve => {
    try {
      const rs = Office.context.roamingSettings;
      rs.set(key, value);
      rs.saveAsync(r => resolve(r.status === Office.AsyncResultStatus.Succeeded ? "ok" : "local"));
    } catch (e) { resolve("local"); }
  });
}

/* Očistí vložený podpis: ponechá formátování, odstraní skripty a nebezpečné atributy. */
function sanitizeHtml(html) {
  const doc = new DOMParser().parseFromString(String(html || ""), "text/html");
  doc.querySelectorAll("script,style,meta,link,iframe,object,embed,form,input,button,textarea,select,title").forEach(e => e.remove());
  doc.body.querySelectorAll("*").forEach(el => {
    [...el.attributes].forEach(a => {
      const n = a.name.toLowerCase();
      if (n.startsWith("on") || n === "id" || n === "class" || n === "contenteditable" ||
          ((n === "href" || n === "src") && /^\s*javascript:/i.test(a.value))) el.removeAttribute(a.name);
    });
  });
  const out = doc.body.innerHTML.trim();
  /* prázdný obsah (jen <br>, mezery) = žádný podpis */
  return htmlToText(out).trim() || /<img/i.test(out) ? out : "";
}
