// V-Office – Hauptlogik (Login, SharePoint, KI-Mitarbeiter, Ansichten)
(function () {
  const C = window.VO_CONFIG;
  // Noch nicht eingerichtet (Platzhalter in config.js) oder ?demo → Vorschau mit Beispieldaten zeigen
  if (/^DEINE-/.test(C.clientId) || /^DEINE-/.test(C.tenantId) || new URLSearchParams(location.search).has("demo")) {
    location.replace("demo/vorschau.html" + location.hash);
    return;
  }
  const SCOPES = ["User.Read", "Sites.ReadWrite.All"];
  const LISTS = { aufgaben: "VO_Aufgaben", chat: "VO_Chat", wissen: "VO_Wissen" };
  const STATUS = ["Offen", "In Arbeit", "Zur Freigabe", "Erledigt", "Abgelehnt"];

  const state = { me: null, account: null, siteId: null, aufgaben: [], wissen: [], busy: {} };
  const $ = (s, r = document) => r.querySelector(s);
  const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  // ---------- Login (MSAL) ----------
  window.addEventListener("error", e => {
    const v = document.getElementById("view");
    if (v && !v.innerHTML.trim()) v.innerHTML = `<div class="card err">Fehler beim Laden: ${esc(e.message)}</div>`;
  });
  if (!window.msalLib || !window.msalLib.PublicClientApplication) {
    document.getElementById("view").innerHTML = `<div class="card err">Die Microsoft-Login-Bibliothek konnte nicht geladen werden (Internet, Adblocker oder Firmen-Proxy?). Seite neu laden oder <a href="demo/vorschau.html">Vorschau öffnen</a>.</div>`;
    return;
  }
  const msal = new msalLib.PublicClientApplication({
    auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId, redirectUri: C.redirectUri },
    cache: { cacheLocation: "localStorage" }
  });

  async function token(scopes = SCOPES) {
    try {
      const r = await msal.acquireTokenSilent({ scopes, account: state.account });
      return r.accessToken;
    } catch (e) {
      if (scopes !== SCOPES) {
        // Zusätzliche Berechtigung (z. B. Mail.ReadWrite): im Popup bestätigen, Seite bleibt erhalten
        const r = await msal.acquireTokenPopup({ scopes, account: state.account });
        return r.accessToken;
      }
      await msal.acquireTokenRedirect({ scopes, account: state.account });
      throw e;
    }
  }

  // ---------- Microsoft Graph / SharePoint ----------
  async function graph(path, opt = {}) {
    const res = await fetch("https://graph.microsoft.com/v1.0" + path, {
      method: opt.method || "GET",
      headers: { Authorization: "Bearer " + await token(opt.scopes || SCOPES), "Content-Type": "application/json" },
      body: opt.body ? JSON.stringify(opt.body) : undefined
    });
    if (!res.ok) throw new Error("Graph " + res.status + ": " + await res.text());
    return res.status === 204 ? null : res.json();
  }

  async function siteId() {
    if (!state.siteId) state.siteId = (await graph(`/sites/${C.spHost}:${C.spSitePath}`)).id;
    return state.siteId;
  }

  async function listItems(list) {
    let url = `/sites/${await siteId()}/lists/${list}/items?expand=fields&$top=999`, out = [];
    while (url) {
      const r = await graph(url);
      out = out.concat(r.value.map(i => Object.assign({ id: i.id, erstellt: i.createdDateTime }, i.fields)));
      url = r["@odata.nextLink"] ? r["@odata.nextLink"].replace("https://graph.microsoft.com/v1.0", "") : null;
    }
    return out;
  }
  const addItem = async (list, fields) => graph(`/sites/${await siteId()}/lists/${list}/items`, { method: "POST", body: { fields } });
  const updItem = async (list, id, fields) => graph(`/sites/${await siteId()}/lists/${list}/items/${id}/fields`, { method: "PATCH", body: fields });
  const delItem = async (list, id) => graph(`/sites/${await siteId()}/lists/${list}/items/${id}`, { method: "DELETE" });

  // ---------- Daten aus der Rechnungs-App (rechnung.ein-facher.de) ----------
  const rCache = {};
  async function rechnungSiteId() {
    if (!state.rSiteId) state.rSiteId = (await graph(`/sites/${C.spHost}:${C.rechnungSitePath}`)).id;
    return state.rSiteId;
  }
  async function rListe(name) {
    const c = rCache[name];
    if (c && Date.now() - c.t < 5 * 60 * 1000) return c.d;
    let url = `/sites/${await rechnungSiteId()}/lists/${encodeURIComponent(name)}/items?expand=fields&$top=999`, out = [];
    while (url) {
      const r = await graph(url);
      out = out.concat(r.value.map(i => Object.assign({ _id: i.id }, i.fields)));
      url = r["@odata.nextLink"] ? r["@odata.nextLink"].replace("https://graph.microsoft.com/v1.0", "") : null;
    }
    rCache[name] = { t: Date.now(), d: out };
    return out;
  }
  const euro = n => (Number(n) || 0).toLocaleString("de-DE", { style: "currency", currency: "EUR" });
  async function rechnungsDaten(agent) {
    if (!agent.daten || !C.rechnungSitePath) return "";
    let txt = "";
    try {
      if (agent.daten.includes("preise")) {
        const art = (await rListe("EF_Artikel")).sort((a, b) => String(a.Artikelnummer || "").localeCompare(String(b.Artikelnummer || ""), "de", { numeric: true }));
        txt += "\n\n## Aktuelle Preisliste (aus der Rechnungs-App – maßgeblich, geht vor dem Firmenwissen)\n| Nr. | Kategorie | Leistung | Einheit | Preis |\n|---|---|---|---|---|\n" +
          art.map(a => `| ${a.Artikelnummer || ""} | ${a.Kategorie || ""} | ${a.Title || ""}${a.Beschreibung ? " – " + String(a.Beschreibung).replace(/\s+/g, " ").slice(0, 140) : ""} | ${a.Einheit || ""} | ${euro(a.Preis)} |`).join("\n");
      }
      if (agent.daten.includes("offenePosten")) {
        const heute = new Date().toISOString().slice(0, 10);
        const belege = (await rListe("EF_Belege")).filter(b => b.Typ === "Rechnung" && ["Offen", "Versendet"].includes(b.Status));
        const kunde = b => { try { const k = JSON.parse(b.KundeJson || "{}"); return k.Title || k.Name || k.Firma || ""; } catch (e) { return ""; } };
        txt += `\n\n## Offene Rechnungen (aus der Rechnungs-App, Stand ${new Date().toLocaleDateString("de-DE")})\n` + (belege.length
          ? "| Nummer | Firma | Kunde | Datum | Fällig | Betrag | Status |\n|---|---|---|---|---|---|---|\n" +
            belege.sort((a, b) => String(a.Faellig || "").localeCompare(String(b.Faellig || ""))).map(b =>
              `| ${b.Title} | ${b.Firma || "Ein-Facher"} | ${kunde(b)} | ${b.Datum || ""} | ${b.Faellig || ""} | ${euro(b.Summe)} | ${b.Faellig && b.Faellig < heute ? "ÜBERFÄLLIG" : b.Status} |`).join("\n") +
            `\nSumme offen: ${euro(belege.reduce((s, b) => s + (Number(b.Summe) || 0), 0))}`
          : "Keine offenen Rechnungen.");
      }
    } catch (e) {
      txt += `\n\n## Rechnungs-App\n(Daten konnten nicht geladen werden: ${String(e.message).slice(0, 200)}. Sag das dem Chef, statt Preise zu raten.)`;
    }
    return txt;
  }

  // ---------- Entwurf in der Rechnungs-App anlegen (nur Entwurf, nie festschreiben/senden) ----------
  const isoHeute = () => { const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 10); };
  const plusTage = (iso, n) => { const d = new Date(iso + "T12:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
  const deDatum = iso => iso.split("-").reverse().join(".");
  const hatBeleg = (agent, text) => !!(agent && agent.beleg && C.rechnungSitePath && /€|EF-\d{3}/.test(String(text || "")));

  async function belegDialog(agent, text) {
    const typ = agent.beleg;
    toast(agent.name + " bereitet den " + typ + "sentwurf vor …");
    let art, kunden, vorschlag;
    try {
      [art, kunden] = await Promise.all([rListe("EF_Artikel"), rListe("EF_Kunden")]);
      const antwort = await askAgent(Object.assign({}, agent, { web: false }), [{ role: "user", content:
        `Übertrage diesen Text in einen ${typ}sentwurf für die Rechnungs-App.\n\nTEXT:\n${text}\n\n` +
        `KUNDEN (id | Name | Ort):\n${kunden.map(k => `${k._id} | ${k.Title || ""} | ${k.Ort || ""}`).join("\n") || "(keine)"}\n\n` +
        `Regeln: Nutze für Positionen möglichst die Artikelnummer aus der Preisliste. Erfinde keine Kunden: passt keiner eindeutig, setze kundeId auf null. ` +
        `Antworte NUR mit JSON: {"kundeId": "id oder null", "positionen": [{"artikelnummer": "EF-... oder null", "bezeichnung": "...", "beschreibung": "...", "menge": 1, "einheit": "Stk.", "preis": 0}], "notiz": "kurz oder leer"}` }], 3000);
      vorschlag = JSON.parse(antwort.slice(antwort.indexOf("{"), antwort.lastIndexOf("}") + 1));
    } catch (e) { return toast("Entwurf konnte nicht vorbereitet werden: " + e.message, true); }

    // Preise IMMER aus der Rechnungs-App, nicht von der KI
    const pos = (vorschlag.positionen || []).map(p => {
      const a = p.artikelnummer && art.find(x => String(x.Artikelnummer || "").toLowerCase() === String(p.artikelnummer).toLowerCase());
      return a ? { Bezeichnung: a.Title, Beschreibung: a.Beschreibung || "", Menge: Number(p.menge) || 1, Einheit: a.Einheit || "Stk.", Preis: Number(a.Preis) || 0, _nr: a.Artikelnummer }
               : { Bezeichnung: p.bezeichnung || "", Beschreibung: p.beschreibung || "", Menge: Number(p.menge) || 1, Einheit: p.einheit || "Stk.", Preis: Number(p.preis) || 0, _frei: true };
    });
    if (!pos.length) pos.push({ Bezeichnung: "", Beschreibung: "", Menge: 1, Einheit: "Stk.", Preis: 0, _frei: true });

    const d = document.createElement("div");
    d.className = "modal";
    const zeile = (p, i) => `<tr data-i="${i}"><td>${p._nr ? `<small>${esc(p._nr)}</small><br>` : `<small class="warn">⚠️ freie Position</small><br>`}
      <input class="pB" value="${esc(p.Bezeichnung)}"></td>
      <td><input class="pM" type="number" step="0.25" value="${p.Menge}"></td><td><input class="pE" value="${esc(p.Einheit)}"></td>
      <td><input class="pP" type="number" step="0.01" value="${p.Preis}"></td><td class="pS r"></td><td><button class="btn sm ghost pX">✕</button></td></tr>`;
    d.innerHTML = `<div class="modalbox card wide">
      <h3>🧾 ${typ}sentwurf in der Rechnungs-App</h3>
      <p class="muted">Wird als <b>Entwurf</b> in rechnung.ein-facher.de angelegt. Nummer, Festschreiben und Versand machst du dort selbst.</p>
      <label>Kunde<select id="bK"><option value="">– noch kein Kunde –</option>${kunden.sort((a, b) => String(a.Title).localeCompare(String(b.Title), "de"))
        .map(k => `<option value="${k._id}" ${String(k._id) === String(vorschlag.kundeId) ? "selected" : ""}>${esc(k.Title || "")}${k.Ort ? " (" + esc(k.Ort) + ")" : ""}</option>`).join("")}</select></label>
      <div class="tblwrap"><table class="btab"><thead><tr><th>Position</th><th>Menge</th><th>Einheit</th><th>Preis €</th><th class="r">Gesamt</th><th></th></tr></thead><tbody id="bPos"></tbody></table></div>
      <button class="btn sm" id="bAdd">+ Position</button>
      <p class="r"><b>Summe: <span id="bSum"></span></b><br><small class="muted">Gemäß § 19 UStG wird keine Umsatzsteuer berechnet.</small></p>
      <label>Notiz<textarea id="bNotiz" rows="2">${esc(vorschlag.notiz || "")}</textarea></label>
      <div class="tact"><button class="btn pri" id="bSave">Entwurf in Rechnungs-App speichern</button><button class="btn" id="bAbbr">Abbrechen</button></div>
    </div>`;
    document.body.appendChild(d);
    const zeichnen = () => {
      $("#bPos", d).innerHTML = pos.map(zeile).join("");
      let sum = 0;
      d.querySelectorAll("#bPos tr").forEach(tr => {
        const p = pos[+tr.dataset.i];
        const upd = () => { p.Bezeichnung = $(".pB", tr).value; p.Menge = Number($(".pM", tr).value) || 0; p.Einheit = $(".pE", tr).value; p.Preis = Number($(".pP", tr).value) || 0;
          $(".pS", tr).textContent = euro(p.Menge * p.Preis); $("#bSum", d).textContent = euro(pos.reduce((s, x) => s + x.Menge * x.Preis, 0)); };
        tr.querySelectorAll("input").forEach(inp => inp.oninput = upd);
        $(".pX", tr).onclick = () => { pos.splice(+tr.dataset.i, 1); zeichnen(); };
        $(".pS", tr).textContent = euro(p.Menge * p.Preis); sum += p.Menge * p.Preis;
      });
      $("#bSum", d).textContent = euro(sum);
    };
    zeichnen();
    $("#bAdd", d).onclick = () => { pos.push({ Bezeichnung: "", Beschreibung: "", Menge: 1, Einheit: "Stk.", Preis: 0, _frei: true }); zeichnen(); };
    $("#bAbbr", d).onclick = () => d.remove();
    d.onclick = e => { if (e.target === d) d.remove(); };
    $("#bSave", d).onclick = async () => {
      const btn = $("#bSave", d); btn.disabled = true; btn.textContent = "Speichere …";
      try {
        const k = kunden.find(x => String(x._id) === $("#bK", d).value);
        const heute = isoHeute();
        const positionen = pos.filter(p => p.Bezeichnung.trim()).map(p => ({ Bezeichnung: p.Bezeichnung, Beschreibung: p.Beschreibung, Menge: p.Menge, Einheit: p.Einheit, Preis: p.Preis }));
        const summe = Math.round(positionen.reduce((s, p) => s + p.Menge * p.Preis, 0) * 100) / 100;
        const notiz = [$("#bNotiz", d).value.trim(), `Entwurf von ${agent.name} (V-Office), ${new Date().toLocaleString("de-DE")}`].filter(Boolean).join("\n");
        const r = await graph(`/sites/${await rechnungSiteId()}/lists/EF_Belege/items`, { method: "POST", body: { fields: {
          Title: "Entwurf", Typ: typ, Status: "Entwurf", KundeId: k ? Number(k._id) : 0,
          KundeJson: JSON.stringify(k ? { Title: k.Title || "", Kundennummer: k.Kundennummer || "", Ansprechpartner: k.Ansprechpartner || "", Strasse: k.Strasse || "",
            PLZ: k.PLZ || "", Ort: k.Ort || "", Land: k.Land || "", Email: k.Email || "" } : {}),
          Datum: heute, Faellig: plusTage(heute, typ === "Angebot" ? 30 : 14), Leistungsdatum: typ === "Angebot" ? "" : deDatum(heute),
          Positionen: JSON.stringify(positionen), Summe: summe, Notiz: notiz, Firma: "ef", UstSatz: 0 } } });
        delete rCache.EF_Belege;
        d.remove();
        toast(typ + "sentwurf angelegt – jetzt in der Rechnungs-App prüfen");
        window.open("https://rechnung.ein-facher.de/#/beleg/" + r.id, "_blank");
      } catch (e) {
        toast(/403|accessDenied/i.test(e.message) ? "Keine Schreibrechte auf der Rechnungs-App-Site." : e.message, true);
        btn.disabled = false; btn.textContent = "Entwurf in Rechnungs-App speichern";
      }
    };
  }

  // ---------- KI-Mitarbeiter ----------
  function systemPrompt(agent, zusatz = "") {
    const wissen = state.wissen.map(w => `### ${w.Title}${w.Bereich ? " (" + w.Bereich + ")" : ""}\n${w.Inhalt || ""}`).join("\n\n");
    return `${window.VO_BASIS_PROMPT}\n- ${agent.web ? window.VO_WEB_JA : window.VO_WEB_NEIN}\n\nDein Name: ${agent.name}. ${agent.prompt}\n\nHeutiges Datum: ${new Date().toLocaleDateString("de-DE")}\n\n## Firmenwissen\n${wissen || "(noch leer)"}${zusatz}`;
  }

  async function askAgent(agent, messages, maxTokens) {
    const tok = await token();
    let res;
    try {
      res = await fetch(C.agentEndpoint, {
        method: "POST",
        headers: { Authorization: "Bearer " + tok, "Content-Type": "application/json" },
        body: JSON.stringify({ system: systemPrompt(agent, await rechnungsDaten(agent)), messages, max_tokens: maxTokens || 4000, web: !!agent.web })
      });
    } catch (e) {
      throw new Error("KI nicht erreichbar – ist die Supabase-Funktion 'voffice-agent' bereitgestellt und VO_ORIGIN richtig gesetzt?");
    }
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.error || ("Agent-Fehler " + res.status));
    if (agent.web) {
      if (data.version === undefined) toast("Hinweis: Die KI-Funktion in Supabase ist veraltet – bitte 'supabase functions deploy voffice-agent' erneut ausführen.", true);
      else if (!data.web) toast("Hinweis: " + agent.name + " hatte kein Internet. Grund: " + (data.web_fehler || "unbekannt"), true);
      else if (data.stufe === 1) toast(agent.name + " hatte nur Websuche (kein Seitenabruf): " + (data.web_fehler || ""), true);
      else toast("🌐 " + agent.name + " hat im Internet recherchiert (" + (data.usage?.web_searches || 0) + " Suchen)");
    }
    return data.text;
  }

  // ---------- Hilfen ----------
  function toast(msg, err) {
    const t = $("#toast");
    t.textContent = msg; t.className = "toast show" + (err ? " err" : "");
    clearTimeout(t._t); t._t = setTimeout(() => t.className = "toast", err ? 12000 : 4000);
  }
  const badge = s => `<span class="badge st-${esc(s).replace(/\s/g, "")}">${esc(s)}</span>`;
  const avatar = a => `<span class="ava" style="background:${a.farbe}">${a.icon}</span>`;
  function md(text) {
    // sehr einfache Markdown-Darstellung (Überschriften, fett, Listen, Tabellen)
    let h = esc(text);
    h = h.replace(/^### (.*)$/gm, "<h4>$1</h4>").replace(/^## (.*)$/gm, "<h3>$1</h3>").replace(/^# (.*)$/gm, "<h3>$1</h3>");
    h = h.replace(/\*\*(.+?)\*\*/g, "<b>$1</b>");
    h = h.replace(/((?:^\|.*\|\s*$\n?)+)/gm, block => {
      const rows = block.trim().split("\n").filter(r => !/^\|\s*:?-{2,}/.test(r));
      return "<table>" + rows.map((r, i) => "<tr>" + r.replace(/^\||\|$/g, "").split("|").map(c => i ? `<td>${c.trim()}</td>` : `<th>${c.trim()}</th>`).join("") + "</tr>").join("") + "</table>\n";
    });
    h = h.replace(/^(?:- |\* )(.*)$/gm, "<li>$1</li>").replace(/<\/li>\n/g, "</li>").replace(/<\/(h3|h4|table)>\n/g, "</$1>");
    return `<div class="md">${h}</div>`;
  }
  async function reload() {
    [state.aufgaben, state.wissen] = await Promise.all([listItems(LISTS.aufgaben), listItems(LISTS.wissen)]);
  }

  // ---------- Ansichten ----------
  const views = {};

  // ---------- Menschen & Freigaben ----------
  const canApprove = t => state.me.leitet.includes("*") || state.me.leitet.includes(t.Agent);
  function freigeberText(t) {
    const leiter = window.VO_TEAM.filter(p => p.leitet.includes(t.Agent));
    return (leiter.length ? leiter : window.VO_TEAM.filter(p => p.leitet.includes("*"))).map(p => p.name).join(" / ");
  }
  const initialen = p => `<span class="ava mensch" style="background:${p.farbe}">${esc(p.name.slice(0, 1))}</span>`;

  function agentStatus(a) {
    const meine = state.aufgaben.filter(t => t.Agent === a.id);
    if (meine.some(t => t.Status === "In Arbeit")) return { cls: "arbeitet", txt: "arbeitet <i class='dots'><b></b><b></b><b></b></i>" };
    const fr = meine.filter(t => t.Status === "Zur Freigabe").length;
    if (fr) return { cls: "wartet", txt: `${fr}× wartet auf Freigabe` };
    const of = meine.filter(t => ["Offen", "Abgelehnt"].includes(t.Status)).length;
    if (of) return { cls: "offen", txt: `${of} Aufgabe${of > 1 ? "n" : ""} offen` };
    return { cls: "frei", txt: "frei ☕" };
  }

  function raum(r) {
    const menschen = window.VO_TEAM.filter(p => p.raum === r.id);
    const agents = r.agents.map(id => window.VO_agentById(id));
    let tische = "";
    for (const p of menschen) {
      const n = state.aufgaben.filter(t => t.Status === "Zur Freigabe" && (p.leitet.includes("*") || p.leitet.includes(t.Agent))).length;
      tische += `<div class="platz ${p.email === state.me.email ? "ich" : ""}">
        <div class="person">${initialen(p)}</div><div class="tisch">🖥️</div>
        <div class="pname">${esc(p.name)}${p.email === state.me.email ? " (du)" : ""}</div><div class="prolle">${esc(p.rolle)}</div>
        <div class="status ${n ? "wartet" : "frei"}">${n ? n + " zur Freigabe" : "alles erledigt"}</div></div>`;
    }
    for (const a of agents) {
      const st = agentStatus(a);
      tische += `<a class="platz" href="#/agent/${a.id}">
        <div class="person">${avatar(a)}<span class="ki">KI</span></div><div class="tisch">💻</div>
        <div class="pname">${a.name}</div><div class="prolle">${a.rolle}</div>
        <div class="status ${st.cls}">${st.txt}</div></a>`;
    }
    if (r.id === "meeting") {
      const aktiv = state.aufgaben.filter(t => t.Status !== "Erledigt").length;
      tische = `<a class="platz meetingtisch" href="#/meeting"><div class="tisch gross">🎙️</div>
        <div class="pname">Meeting starten</div><div class="prolle">${aktiv} aktive Aufgaben</div></a>`;
    }
    const farbe = (agents[0] && agents[0].farbe) || (menschen[0] && menschen[0].farbe) || "#94a3b8";
    return `<div class="raum" style="--c:${farbe}"><div class="tuer"><span>${r.icon}</span> ${r.name}</div><div class="boden">${tische}</div></div>`;
  }

  function raumDaten(r) {
    const menschen = window.VO_TEAM.filter(p => p.raum === r.id);
    const agents = r.agents.map(id => window.VO_agentById(id));
    const plaetze = [];
    for (const p of menschen) {
      const n = state.aufgaben.filter(t => t.Status === "Zur Freigabe" && (p.leitet.includes("*") || p.leitet.includes(t.Agent))).length;
      plaetze.push({ typ: "mensch", name: p.name, rolle: p.rolle, farbe: p.farbe, ich: p.email === state.me.email, href: null,
        status: n ? { cls: "wartet", text: n + " zur Freigabe" } : { cls: "frei", text: "alles erledigt" } });
    }
    for (const a of agents) {
      const st = agentStatus(a);
      plaetze.push({ typ: "ki", name: a.name, rolle: a.rolle, farbe: a.farbe, ich: false, href: "#/agent/" + a.id,
        status: { cls: st.cls, text: st.txt.replace(/<[^>]+>/g, "").replace("arbeitet ", "arbeitet …").trim() } });
    }
    const farbe = (agents[0] && agents[0].farbe) || (menschen[0] && menschen[0].farbe) || "#94a3b8";
    const meeting = r.id === "meeting" ? { text: "🎙️ Meeting starten", href: "#/meeting" } : null;
    return { id: r.id, name: r.name, icon: r.icon, farbe, plaetze, meeting };
  }

  function ansicht() { try { return localStorage.getItem("vo_ansicht") || "3d"; } catch (e) { return "3d"; } }

  views.buero = async () => {
    const freigabe = state.aufgaben.filter(t => t.Status === "Zur Freigabe" && canApprove(t));
    return `
      <section class="hero">
        <h2>Guten Tag, ${esc(state.me.name)} 👋</h2>
        <p>${state.me.leitet.includes("*") ? "Gib Clara ein Ziel – sie verteilt die Aufgaben an das Team." : "Du bist " + esc(state.me.rolle) + ". Hier siehst du, was dein Team erledigt."}</p>
        <div class="row">
          <textarea id="ziel" rows="3" placeholder="z. B. Wir wollen im Dezember 3 neue Kunden für Microsoft-365-Einrichtung in Bergheim gewinnen."></textarea>
          <button class="btn pri" id="verteilen">🧭 Auftrag verteilen</button>
        </div>
      </section>
      <section><div class="bar"><h3>🏢 Dein Büro</h3>
        <div class="umschalter"><button data-ansicht="3d" class="${ansicht() === "3d" ? "on" : ""}">3D</button><button data-ansicht="2d" class="${ansicht() === "2d" ? "on" : ""}">2D</button></div></div>
        ${ansicht() === "3d"
          ? `<div id="office3d" class="office3d"><p class="muted lade3d">3D-Büro wird geladen …</p><div class="hilfe3d">☝️ Ziehen = drehen · Zwei Finger/Mausrad = zoomen · Tippen auf Mitarbeiter = Chat</div></div>`
          : `<div class="grundriss">${window.VO_RAEUME.map(raum).join("")}</div>`}
      </section>
      ${freigabe.length ? `<section><h3>Wartet auf deine Freigabe (${freigabe.length})</h3><div class="list">${freigabe.map(taskRow).join("")}</div></section>` : ""}`;
  };
  async function aufgabenAnlegen(ziel, plan) {
    const heute = new Date().toISOString().slice(0, 10);
    const txt = await askAgent(window.VO_agentById("leitung"), [{ role: "user", content:
      (plan ? `Hier ist dein Plan:\n\n${plan}\n\nÜbernimm genau die Aufgaben aus diesem Plan (gleiche Zuständigen, Inhalte und Fristen).`
            : `Ziel vom Chef: ${ziel}\n\nZerlege das Ziel in 3–8 konkrete Aufgaben für das Team.`) +
      ` Heute ist ${heute}. Antworte NUR mit JSON in dieser Form:\n` +
      `[{"agent":"sales|marketing|buchhaltung|projekt|support|recht","titel":"kurz","beschreibung":"was genau zu liefern ist","prioritaet":"Hoch|Mittel|Niedrig","faellig":"YYYY-MM-DD oder leer"}]` }], 4000);
    const json = JSON.parse(txt.slice(txt.indexOf("["), txt.lastIndexOf("]") + 1));
    for (const t of json) {
      const f = { Title: t.titel, Agent: window.VO_agentById(t.agent).id, Beschreibung: t.beschreibung,
        Prioritaet: ["Hoch", "Mittel", "Niedrig"].includes(t.prioritaet) ? t.prioritaet : "Mittel", Status: "Offen", Ziel: ziel || "Plan von Clara" };
      if (/^\d{4}-\d{2}-\d{2}$/.test(t.faellig || "")) f.Faellig = t.faellig + "T00:00:00Z";
      await addItem(LISTS.aufgaben, f);
    }
    await reload();
    return json.length;
  }

  // ---------- E-Mail-Entwurf in Outlook ----------
  function mailAusText(text) {
    const zeilen = String(text || "").split("\n");
    const clean = z => z.replace(/\*\*/g, "").replace(/^#+\s*/, "").trim();
    let betreff = "", an = [], start = 0;
    zeilen.forEach((z, i) => {
      const c = clean(z);
      const mb = c.match(/^Betreff\s*:\s*(.+)$/i);
      if (mb && !betreff) { betreff = mb[1].trim(); start = i + 1; }
      const ma = c.match(/^(An|Empfänger)\s*:\s*(.+)$/i);
      if (ma) an = an.concat(ma[2].match(/[\w.+-]+@[\w-]+\.[\w.-]+/g) || []);
    });
    let body = zeilen.slice(start);
    const ende = body.findIndex(z => /^(#+\s*)?\**\s*(Rückfragen|Nächster Schritt|Hinweis für|Notiz)/i.test(z.trim()));
    if (ende > -1) body = body.slice(0, ende);
    body = body.map(z => z.replace(/\*\*/g, "")).join("\n").replace(/^\s*---\s*$/gm, "").trim();
    return { betreff, an: [...new Set(an)], body };
  }
  const hatMail = text => /Betreff\s*:/i.test(String(text || "").replace(/\*\*/g, ""));

  function outlookDialog(text) {
    const m = mailAusText(text);
    const d = document.createElement("div");
    d.className = "modal";
    d.innerHTML = `<div class="modalbox card">
      <h3>📧 Als Entwurf in Outlook speichern</h3>
      <p class="muted">Der Entwurf landet im Ordner <b>Entwürfe</b> deines Postfachs. Gesendet wird nichts – du prüfst und sendest selbst in Outlook.</p>
      <label>An (mehrere mit Komma)<input id="mAn" value="${esc(m.an.join(", "))}" placeholder="kunde@beispiel.de"></label>
      <label>Betreff<input id="mBetreff" value="${esc(m.betreff)}"></label>
      <label>Text<textarea id="mText" rows="12">${esc(m.body)}</textarea></label>
      <p class="muted klein">⚠️ Werbe-E-Mails nur an Kontakte mit Einwilligung oder bestehender Geschäftsbeziehung (§ 7 UWG).</p>
      <div class="tact"><button class="btn pri" id="mSave">In Outlook speichern</button><button class="btn" id="mAbbr">Abbrechen</button></div>
    </div>`;
    document.body.appendChild(d);
    const zu = () => d.remove();
    d.onclick = e => { if (e.target === d) zu(); };
    $("#mAbbr", d).onclick = zu;
    $("#mSave", d).onclick = async () => {
      const an = $("#mAn", d).value.split(/[,;\s]+/).map(x => x.trim()).filter(Boolean);
      const falsch = an.filter(x => !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x));
      if (falsch.length) return toast("Ungültige Adresse: " + falsch.join(", "), true);
      const btn = $("#mSave", d); btn.disabled = true; btn.textContent = "Speichere …";
      try {
        const r = await graph("/me/messages", { method: "POST", scopes: ["Mail.ReadWrite"], body: {
          subject: $("#mBetreff", d).value,
          body: { contentType: "Text", content: $("#mText", d).value },
          toRecipients: an.map(a => ({ emailAddress: { address: a } }))
        } });
        zu();
        toast("Entwurf in Outlook gespeichert");
        if (r && r.webLink) window.open(r.webLink, "_blank");
      } catch (e) {
        toast(/403|Authorization_RequestDenied|consent/i.test(e.message) ? "Keine Berechtigung: Mail.ReadWrite in der App-Registrierung ergänzen und Zustimmung erteilen." : e.message, true);
        btn.disabled = false; btn.textContent = "In Outlook speichern";
      }
    };
  }

  views.buero.bind = () => {
    document.querySelectorAll("[data-ansicht]").forEach(b => b.onclick = () => {
      try { localStorage.setItem("vo_ansicht", b.dataset.ansicht); } catch (e) {}
      render();
    });
    const box3d = $("#office3d");
    if (box3d) {
      const auf2d = grund => {
        console.warn("3D nicht verfügbar:", grund);
        box3d.outerHTML = `<p class="muted klein">3D ist auf diesem Gerät gerade nicht verfügbar – hier die 2D-Ansicht. (Tipp: andere Browser-Tabs schließen.)</p><div class="grundriss">${window.VO_RAEUME.map(raum).join("")}</div>`;
      };
      const webglOk = () => { try { const c = document.createElement("canvas"); const gl = c.getContext("webgl2") || c.getContext("webgl"); if (!gl) return false; gl.getExtension("WEBGL_lose_context")?.loseContext(); return true; } catch (e) { return false; } };
      const starten = () => {
        if (!document.body.contains(box3d)) return;
        if (!webglOk()) return auf2d("kein WebGL");
        $(".lade3d", box3d)?.remove();
        try {
          state.cleanup3d = window.VO_Office3D.render(box3d, {
            raeume: window.VO_RAEUME.map(raumDaten),
            onClick: href => { location.hash = href; }
          });
        } catch (e) {
          box3d.querySelectorAll("canvas").forEach(c => c.remove());
          auf2d(e.message);
        }
      };
      if (window.VO_Office3D) starten();
      else {
        window.addEventListener("vo-3d-bereit", starten, { once: true });
        setTimeout(() => { if (!window.VO_Office3D && document.body.contains(box3d)) box3d.innerHTML = "<p class='muted lade3d'>3D konnte nicht geladen werden – bitte 2D nutzen.</p>"; }, 8000);
      }
    }
    $("#verteilen").onclick = async () => {
      const ziel = $("#ziel").value.trim();
      if (!ziel) return toast("Bitte ein Ziel eingeben", true);
      const btn = $("#verteilen"); btn.disabled = true; btn.textContent = "Clara plant …";
      try {
        const n = await aufgabenAnlegen(ziel);
        toast(n + " Aufgaben angelegt");
        location.hash = "#/aufgaben";
      } catch (e) { toast(e.message, true); }
      btn.disabled = false; btn.textContent = "🧭 Auftrag verteilen";
    };
    bindTaskButtons();
  };

  function taskRow(t) {
    const a = window.VO_agentById(t.Agent);
    return `<div class="task" data-id="${t.id}">
      <div class="thead">${avatar(a)}<div class="tt"><b>${esc(t.Title)}</b><small>${a.name} · ${a.rolle} · Priorität ${esc(t.Prioritaet || "Mittel")}${t.Faellig ? " · fällig " + new Date(t.Faellig).toLocaleDateString("de-DE") : ""} · Freigabe: ${esc(freigeberText(t))}</small></div>${badge(t.Status)}</div>
      ${t.Beschreibung ? `<p class="desc">${esc(t.Beschreibung)}</p>` : ""}
      ${t.Feedback ? `<p class="fb">💬 Feedback: ${esc(t.Feedback)}</p>` : ""}
      ${t.Ergebnis ? `<details ${t.Status === "Zur Freigabe" ? "open" : ""}><summary>Ergebnis anzeigen</summary>${md(t.Ergebnis)}
        <button class="btn sm" data-act="kopieren">📋 Kopieren</button>${hatMail(t.Ergebnis) ? ` <button class="btn sm" data-act="outlook">📧 Als Outlook-Entwurf</button>` : ""}${hatBeleg(a, t.Ergebnis) ? ` <button class="btn sm" data-act="beleg">🧾 Als ${a.beleg}sentwurf</button>` : ""}</details>` : ""}
      <div class="tact">
        ${["Offen", "Abgelehnt"].includes(t.Status) ? `<button class="btn sm pri" data-act="arbeiten">▶️ ${a.name} bearbeiten lassen</button>` : ""}
        ${t.Status === "Zur Freigabe" ? (canApprove(t) ? `<button class="btn sm ok" data-act="freigeben">✅ Freigeben</button><button class="btn sm" data-act="nacharbeit">↩️ Nacharbeiten</button>` : `<span class="muted">⏳ Freigabe durch ${esc(freigeberText(t))}</span>`) : ""}
        <button class="btn sm ghost" data-act="loeschen">🗑️</button>
      </div></div>`;
  }

  function bindTaskButtons() {
    document.querySelectorAll(".task [data-act]").forEach(b => b.onclick = async () => {
      const id = b.closest(".task").dataset.id, t = state.aufgaben.find(x => x.id === id), act = b.dataset.act;
      try {
        if (act === "kopieren") { await navigator.clipboard.writeText(t.Ergebnis); return toast("Kopiert"); }
        if (act === "outlook") return outlookDialog(t.Ergebnis);
        if (act === "beleg") return belegDialog(window.VO_agentById(t.Agent), t.Ergebnis);
        if (act === "loeschen") { if (!confirm("Aufgabe löschen?")) return; await delItem(LISTS.aufgaben, id); }
        if (act === "freigeben") await updItem(LISTS.aufgaben, id, { Status: "Erledigt" });
        if (act === "nacharbeit") {
          const fb = prompt("Was soll geändert werden?"); if (!fb) return;
          await updItem(LISTS.aufgaben, id, { Status: "Abgelehnt", Feedback: state.me.name + ": " + fb });
        }
        if (act === "arbeiten") {
          const a = window.VO_agentById(t.Agent);
          b.disabled = true; b.textContent = a.name + " arbeitet …";
          await updItem(LISTS.aufgaben, id, { Status: "In Arbeit" });
          let auftrag = `Aufgabe: ${t.Title}\n\nBeschreibung: ${t.Beschreibung || "-"}`;
          if (t.Ziel) auftrag += `\n\nÜbergeordnetes Ziel: ${t.Ziel}`;
          if (t.Ergebnis && t.Feedback) auftrag += `\n\nDein bisheriges Ergebnis:\n${t.Ergebnis}\n\nFeedback (bitte überarbeiten):\n${t.Feedback}`;
          auftrag += `\n\nLiefere das fertige Arbeitsergebnis. Am Ende: Abschnitt "Rückfragen" (falls nötig) und "Nächster Schritt".`;
          try {
            const erg = await askAgent(a, [{ role: "user", content: auftrag }], 12000);
            await updItem(LISTS.aufgaben, id, { Status: "Zur Freigabe", Ergebnis: erg });
            toast(a.name + " ist fertig – bitte prüfen");
          } catch (e) { await updItem(LISTS.aufgaben, id, { Status: "Offen" }); throw e; }
        }
        await reload(); render();
      } catch (e) { toast(e.message, true); render(); }
    });
  }

  views.aufgaben = async () => {
    const f = sessionStorage.getItem("vo_filter") || "Aktiv";
    const liste = state.aufgaben
      .filter(t => f === "Alle" || (f === "Aktiv" ? !["Erledigt"].includes(t.Status) : t.Status === f))
      .sort((x, y) => ({ Hoch: 0, Mittel: 1, Niedrig: 2 }[x.Prioritaet] ?? 1) - ({ Hoch: 0, Mittel: 1, Niedrig: 2 }[y.Prioritaet] ?? 1) || (y.erstellt || "").localeCompare(x.erstellt || ""));
    return `
      <section><div class="bar"><h3>Aufgaben</h3>
        <select id="filter">${["Aktiv", "Alle", ...STATUS].map(s => `<option ${s === f ? "selected" : ""}>${s}</option>`).join("")}</select></div>
        <details class="card"><summary>➕ Neue Aufgabe direkt vergeben</summary>
          <div class="form">
            <input id="nTitel" placeholder="Titel">
            <select id="nAgent">${window.VO_AGENTS.filter(a => a.id !== "leitung").map(a => `<option value="${a.id}">${a.name} – ${a.rolle}</option>`).join("")}</select>
            <select id="nPrio"><option>Hoch</option><option selected>Mittel</option><option>Niedrig</option></select>
            <textarea id="nBeschr" rows="3" placeholder="Was genau soll geliefert werden?"></textarea>
            <button class="btn pri" id="nAdd">Aufgabe anlegen</button>
          </div></details>
        <div class="list">${liste.map(taskRow).join("") || "<p class='muted'>Keine Aufgaben.</p>"}</div>
      </section>`;
  };
  views.aufgaben.bind = () => {
    $("#filter").onchange = e => { sessionStorage.setItem("vo_filter", e.target.value); render(); };
    $("#nAdd").onclick = async () => {
      const titel = $("#nTitel").value.trim(); if (!titel) return toast("Titel fehlt", true);
      try {
        await addItem(LISTS.aufgaben, { Title: titel, Agent: $("#nAgent").value, Prioritaet: $("#nPrio").value, Beschreibung: $("#nBeschr").value, Status: "Offen" });
        await reload(); render(); toast("Aufgabe angelegt");
      } catch (e) { toast(e.message, true); }
    };
    bindTaskButtons();
  };

  views.agent = async (id) => {
    const a = window.VO_agentById(id);
    const verlauf = (await listItems(LISTS.chat)).filter(m => m.Agent === a.id).sort((x, y) => x.erstellt.localeCompare(y.erstellt)).slice(-40);
    state.verlauf = verlauf;
    const auf = state.aufgaben.filter(t => t.Agent === a.id && t.Status !== "Erledigt");
    return `
      <section class="chatwrap">
        <div class="ahead big">${avatar(a)}<div><b>${a.name}</b><small>${a.rolle} – ${a.kurz}</small></div>
          <button class="btn sm ghost" id="chatLeeren">Verlauf leeren</button></div>
        <div id="chat" class="chat">
          ${verlauf.map((m, i) => `<div class="msg ${m.Rolle}">${m.Rolle === "assistant" ? md(m.Inhalt) +
            `<div class="msgact"><button class="btn sm ghost" data-m="${i}" data-mact="kopieren">📋</button>` +
            (hatMail(m.Inhalt) ? `<button class="btn sm" data-m="${i}" data-mact="outlook">📧 Als Outlook-Entwurf</button>` : "") +
            (hatBeleg(a, m.Inhalt) ? `<button class="btn sm" data-m="${i}" data-mact="beleg">🧾 Als ${a.beleg}sentwurf</button>` : "") +
            (a.id === "leitung" ? `<button class="btn sm" data-m="${i}" data-mact="aufgaben">📋 Als Aufgaben übernehmen</button>` : "") + `</div>`
            : esc(m.Inhalt)}</div>`).join("") || `<p class="muted">Schreib ${a.name} eine Nachricht.</p>`}
        </div>
        <div class="row"><textarea id="msg" rows="2" placeholder="Nachricht an ${a.name} … (Strg+Enter senden)"></textarea><button class="btn pri" id="senden">Senden</button></div>
        ${auf.length ? `<h3>Aufgaben von ${a.name}</h3><div class="list">${auf.map(taskRow).join("")}</div>` : ""}
      </section>`;
  };
  views.agent.bind = (id) => {
    const a = window.VO_agentById(id), chat = $("#chat");
    chat.scrollTop = chat.scrollHeight;
    const senden = async () => {
      const text = $("#msg").value.trim(); if (!text) return;
      $("#msg").value = ""; $("#senden").disabled = true;
      chat.insertAdjacentHTML("beforeend", `<div class="msg user pending">${esc(text)}</div><div class="msg assistant typing">${a.name} schreibt …</div>`);
      chat.scrollTop = chat.scrollHeight;
      try {
        const msgs = state.verlauf.map(m => ({ role: m.Rolle, content: m.Inhalt })).concat([{ role: "user", content: text }]);
        const antwort = await askAgent(a, msgs);
        await addItem(LISTS.chat, { Title: a.id + " " + new Date().toISOString(), Agent: a.id, Rolle: "user", Inhalt: text });
        await addItem(LISTS.chat, { Title: a.id + " " + new Date().toISOString(), Agent: a.id, Rolle: "assistant", Inhalt: antwort });
        render();
      } catch (e) {
        toast(e.message, true);
        $(".typing")?.remove(); $(".msg.pending")?.remove();
        $("#msg").value = text; $("#senden").disabled = false;
      }
    };
    $("#senden").onclick = senden;
    document.querySelectorAll("[data-mact]").forEach(b => b.onclick = async () => {
      const m = state.verlauf[+b.dataset.m]; if (!m) return;
      if (b.dataset.mact === "kopieren") { await navigator.clipboard.writeText(m.Inhalt); return toast("Kopiert"); }
      if (b.dataset.mact === "outlook") return outlookDialog(m.Inhalt);
      if (b.dataset.mact === "beleg") return belegDialog(a, m.Inhalt);
      if (b.dataset.mact === "aufgaben") {
        b.disabled = true; b.textContent = "Clara legt an …";
        try { const n = await aufgabenAnlegen("", m.Inhalt); toast(n + " Aufgaben angelegt"); location.hash = "#/aufgaben"; }
        catch (e) { toast(e.message, true); b.disabled = false; b.textContent = "📋 Als Aufgaben übernehmen"; }
      }
    });
    $("#msg").onkeydown = e => { if (e.key === "Enter" && e.ctrlKey) senden(); };
    $("#chatLeeren").onclick = async () => {
      if (!confirm("Chatverlauf mit " + a.name + " löschen?")) return;
      for (const m of state.verlauf) await delItem(LISTS.chat, m.id);
      render();
    };
    bindTaskButtons();
  };

  // ---------- Meeting-Raum: sprechen, zuhören, Protokoll ----------
  const STIMME = { leitung: ["w", 1.0], sales: ["w", 1.12], marketing: ["m", 0.95], buchhaltung: ["w", 1.2], projekt: ["m", 0.85], support: ["m", 1.05], recht: ["m", 0.75] };
  const meet = { vorlesen: true, freihand: false, rec: null, hoert: false };
  try { meet.vorlesen = localStorage.getItem("vo_vorlesen") !== "0"; } catch (e) {}
  // Firefox meldet SpeechRecognition, liefert aber keinen Text → dort Windows-Diktat (Win+H) empfehlen
  const SR = /firefox/i.test(navigator.userAgent) ? null : (window.SpeechRecognition || window.webkitSpeechRecognition);

  function deStimmen() {
    const v = (window.speechSynthesis ? speechSynthesis.getVoices() : []).filter(x => /^de/i.test(x.lang));
    const w = v.filter(x => /hedda|katja|anna|petra|marlene|vicki|helena|female|frau|seraphina|amala|louisa/i.test(x.name));
    const m = v.filter(x => /stefan|conrad|markus|yannick|hans|male|mann|florian|killian/i.test(x.name));
    return { w: w.length ? w : v, m: m.length ? m : v };
  }
  function sprich(teile) {
    return new Promise(res => {
      if (!meet.vorlesen || !window.speechSynthesis || !teile.length) return res();
      speechSynthesis.cancel();
      setTimeout(res, 15000 + teile.reduce((n, t) => n + t.text.length, 0) * 90); // Sicherheitsnetz, falls der Browser kein Ende meldet
      const st = deStimmen();
      teile.forEach((t, i) => {
        const [g, pitch] = STIMME[t.agent] || ["w", 1];
        const u = new SpeechSynthesisUtterance(t.text.replace(/[*#_`>|]/g, ""));
        u.lang = "de-DE"; u.rate = 1.05; u.pitch = pitch;
        const liste = st[g]; if (liste.length) u.voice = liste[Object.keys(STIMME).indexOf(t.agent) % liste.length] || liste[0];
        u.onstart = () => document.querySelectorAll(".msg.spricht").forEach(e => e.classList.remove("spricht")) || document.querySelector(`.msg[data-sp="${t.key}"]`)?.classList.add("spricht");
        if (i === teile.length - 1) u.onend = u.onerror = () => { document.querySelectorAll(".msg.spricht").forEach(e => e.classList.remove("spricht")); res(); };
        speechSynthesis.speak(u);
      });
    });
  }
  const sprecher = inhalt => { const m = /^\[\[(\w+)\]\]\s*/.exec(inhalt || ""); return m ? { id: m[1], text: inhalt.slice(m[0].length) } : { id: "leitung", text: inhalt }; };

  views.meeting = async () => {
    const verlauf = (await listItems(LISTS.chat)).filter(m => m.Agent === "meeting").sort((x, y) => x.erstellt.localeCompare(y.erstellt)).slice(-60);
    state.meet = verlauf;
    let teiln; try { teiln = JSON.parse(localStorage.getItem("vo_meet_tn") || "null"); } catch (e) {}
    teiln = teiln || window.VO_AGENTS.map(a => a.id);
    return `
      <section class="chatwrap">
        <div class="bar"><h3>🎙️ Meeting-Raum</h3>
          <div class="tact"><button class="btn sm" id="mVorlesen">${meet.vorlesen ? "🔊 Vorlesen an" : "🔇 Vorlesen aus"}</button>
          <button class="btn sm" id="mProto">📋 Protokoll &amp; Aufgaben</button><button class="btn sm ghost" id="mEnde">Meeting beenden</button></div></div>
        <div class="teiln">${window.VO_AGENTS.map(a => `<label class="tn"><input type="checkbox" value="${a.id}" ${teiln.includes(a.id) ? "checked" : ""}>${avatar(a)} ${a.name}</label>`).join("")}</div>
        <div id="chat" class="chat">
          ${verlauf.map(m => { if (m.Rolle === "user") return `<div class="msg user">${esc(m.Inhalt)}</div>`;
            const sp = sprecher(m.Inhalt), a = window.VO_agentById(sp.id);
            return `<div class="msg assistant meet" data-sp="${m.id}"><div class="wer">${avatar(a)} <b>${a.name}</b> <small>${a.rolle}</small></div>${md(sp.text)}</div>`; }).join("")
            || `<p class="muted">Sag oder schreib, worum es geht – z. B. „Wie gewinnen wir diesen Monat drei neue Microsoft-365-Kunden?“ Clara moderiert, das Team antwortet.</p>`}
        </div>
        <div class="row">
          ${SR ? `<button class="btn mic" id="mMic" title="Sprechen">🎤</button>` : ""}
          <textarea id="msg" rows="2" placeholder="${SR ? "Auf 🎤 tippen und sprechen – oder schreiben …" : "Schreiben – oder diktieren: Windows-Taste + H (Handy: Mikrofon auf der Tastatur)"}"></textarea>
          <button class="btn pri" id="senden">Senden</button></div>
        ${SR ? `<label class="muted klein"><input type="checkbox" id="mFrei" ${meet.freihand ? "checked" : ""}> Freihand: nach den Antworten automatisch wieder zuhören</label>` : `<p class="muted klein">Dein Browser kann nicht selbst zuhören (z. B. Firefox). Diktieren geht mit Windows-Taste + H; in Edge/Chrome erscheint hier ein 🎤-Knopf.</p>`}
      </section>`;
  };

  views.meeting.bind = () => {
    const chat = $("#chat"); chat.scrollTop = chat.scrollHeight;
    const teilnehmer = () => [...document.querySelectorAll(".teiln input:checked")].map(i => i.value);
    document.querySelectorAll(".teiln input").forEach(i => i.onchange = () => { try { localStorage.setItem("vo_meet_tn", JSON.stringify(teilnehmer())); } catch (e) {} });
    $("#mVorlesen").onclick = () => { meet.vorlesen = !meet.vorlesen; try { localStorage.setItem("vo_vorlesen", meet.vorlesen ? "1" : "0"); } catch (e) {} if (!meet.vorlesen && window.speechSynthesis) speechSynthesis.cancel(); $("#mVorlesen").textContent = meet.vorlesen ? "🔊 Vorlesen an" : "🔇 Vorlesen aus"; };
    if ($("#mFrei")) $("#mFrei").onchange = e => meet.freihand = e.target.checked;

    const zuhoeren = () => {
      if (!SR || meet.hoert) return;
      const r = new SR(); meet.rec = r; r.lang = "de-DE"; r.interimResults = true; r.continuous = false;
      const basis = $("#msg").value ? $("#msg").value + " " : "";
      let gehoert = false;
      const wache = setTimeout(() => { if (!gehoert && meet.hoert) { r.abort(); toast("Ich höre nichts an. Prüfe das Mikrofon – oder diktiere mit Windows-Taste + H.", true); } }, 10000);
      r.onresult = e => { gehoert = true; $("#msg").value = basis + [...e.results].map(x => x[0].transcript).join(" "); };
      r.onstart = () => { meet.hoert = true; $("#mMic")?.classList.add("an"); };
      r.addEventListener("end", () => clearTimeout(wache));
      r.onend = () => { meet.hoert = false; $("#mMic")?.classList.remove("an"); if ($("#msg") && $("#msg").value.trim()) senden(); };
      r.onerror = ev => { meet.hoert = false; $("#mMic")?.classList.remove("an"); if (ev.error === "not-allowed") toast("Mikrofon nicht erlaubt – bitte im Browser freigeben.", true); };
      r.start();
    };
    if ($("#mMic")) $("#mMic").onclick = () => { if (meet.hoert) meet.rec.stop(); else { if (window.speechSynthesis) speechSynthesis.cancel(); zuhoeren(); } };

    const senden = async () => {
      const text = $("#msg").value.trim(); if (!text) return;
      const tn = teilnehmer(); if (!tn.length) return toast("Bitte mindestens einen Teilnehmer auswählen", true);
      $("#msg").value = ""; $("#senden").disabled = true;
      chat.insertAdjacentHTML("beforeend", `<div class="msg user">${esc(text)}</div><div class="msg assistant typing">Das Team überlegt …</div>`);
      chat.scrollTop = chat.scrollHeight;
      try {
        const runde = window.VO_AGENTS.filter(a => tn.includes(a.id)).map(a => `- ${a.id} = ${a.name}, ${a.rolle}: ${a.kurz}`).join("\n");
        const bisher = state.meet.slice(-30).map(m => m.Rolle === "user" ? `Mohammed: ${m.Inhalt}` : (sp => `${window.VO_agentById(sp.id).name}: ${sp.text}`)(sprecher(m.Inhalt))).join("\n");
        const antwort = await askAgent(Object.assign({}, window.VO_agentById("leitung"), { web: false }), [{ role: "user", content:
          `Wir sind in einem gesprochenen Teammeeting. Du moderierst als Clara.\nTeilnehmer:\n${runde}\n\nBisheriger Verlauf:\n${bisher || "(Start)"}\n\nChef (${state.me.name}) sagt jetzt: "${text}"\n\n` +
          `Lass 1–4 passende Teilnehmer antworten (nur die, die wirklich etwas beitragen; Clara darf zusammenfassen oder nachfragen). Jeder spricht wie in einem echten Meeting: natürlich, 1–3 kurze Sätze, keine Listen, keine Tabellen, keine Markdown-Zeichen. ` +
          `Bleibt bei Fakten aus dem Firmenwissen, nichts erfinden. Antworte NUR mit JSON: [{"agent":"id","text":"..."}]` }], 1500);
        const teile = JSON.parse(antwort.slice(antwort.indexOf("["), antwort.lastIndexOf("]") + 1)).filter(t => t && t.text);
        await addItem(LISTS.chat, { Title: "meeting " + new Date().toISOString(), Agent: "meeting", Rolle: "user", Inhalt: text });
        const neu = [];
        for (const t of teile) {
          const id = window.VO_agentById(t.agent).id;
          const r = await addItem(LISTS.chat, { Title: "meeting " + new Date().toISOString(), Agent: "meeting", Rolle: "assistant", Inhalt: `[[${id}]] ${t.text}` });
          neu.push({ agent: id, text: t.text, key: r && r.id });
        }
        await render();
        await sprich(neu);
        if (meet.freihand && location.hash.startsWith("#/meeting")) setTimeout(() => $("#mMic") && zuhoeren(), 300);
      } catch (e) {
        toast(e.message, true); $(".typing")?.remove(); $("#msg").value = text; $("#senden").disabled = false;
      }
    };
    $("#senden").onclick = senden;
    $("#msg").onkeydown = e => { if (e.key === "Enter" && e.ctrlKey) senden(); };

    $("#mProto").onclick = async () => {
      if (!state.meet.length) return toast("Noch nichts besprochen", true);
      const b = $("#mProto"); b.disabled = true; b.textContent = "Clara schreibt Protokoll …";
      try {
        const verlauf = state.meet.map(m => m.Rolle === "user" ? `${state.me.name}: ${m.Inhalt}` : (sp => `${window.VO_agentById(sp.id).name}: ${sp.text}`)(sprecher(m.Inhalt))).join("\n");
        const proto = await askAgent(window.VO_agentById("leitung"), [{ role: "user", content:
          `Schreibe ein kurzes Meeting-Protokoll (Datum, Teilnehmer, Ergebnisse, Entscheidungen, offene Fragen) und eine Tabelle "Aufgaben" mit Wer | Was | Bis.\n\nVerlauf:\n${verlauf}` }], 3000);
        await addItem(LISTS.chat, { Title: "leitung " + new Date().toISOString(), Agent: "leitung", Rolle: "assistant", Inhalt: "# Meeting-Protokoll\n\n" + proto });
        const n = await aufgabenAnlegen("Meeting vom " + new Date().toLocaleDateString("de-DE"), proto);
        toast(`Protokoll bei Clara gespeichert, ${n} Aufgaben angelegt`);
        location.hash = "#/aufgaben";
      } catch (e) { toast(e.message, true); b.disabled = false; b.textContent = "📋 Protokoll & Aufgaben"; }
    };
    $("#mEnde").onclick = async () => {
      if (!confirm("Meeting beenden und Verlauf leeren? (Vorher ggf. Protokoll erstellen.)")) return;
      if (window.speechSynthesis) speechSynthesis.cancel();
      for (const m of state.meet) await delItem(LISTS.chat, m.id);
      render();
    };
  };

  views.wissen = async () => `
    <section><h3>Firmenwissen</h3>
      <p class="muted">Alles hier lesen alle KI-Mitarbeiter bei jeder Aufgabe mit: Leistungen, Preise, Tonfall, Regeln, Kunden-Typen.</p>
      <div class="list">${state.wissen.map(w => `
        <div class="card wissen" data-id="${w.id}">
          <input class="wT" value="${esc(w.Title)}"><input class="wB" value="${esc(w.Bereich || "")}" placeholder="Bereich">
          <textarea class="wI" rows="5">${esc(w.Inhalt || "")}</textarea>
          <div class="tact"><button class="btn sm pri" data-w="save">Speichern</button><button class="btn sm ghost" data-w="del">🗑️</button></div>
        </div>`).join("")}</div>
      <button class="btn" id="wNeu">➕ Eintrag hinzufügen</button>
    </section>`;
  views.wissen.bind = () => {
    document.querySelectorAll("[data-w]").forEach(b => b.onclick = async () => {
      const box = b.closest(".wissen"), id = box.dataset.id;
      try {
        if (b.dataset.w === "del") { if (!confirm("Eintrag löschen?")) return; await delItem(LISTS.wissen, id); }
        else await updItem(LISTS.wissen, id, { Title: $(".wT", box).value, Bereich: $(".wB", box).value, Inhalt: $(".wI", box).value });
        await reload(); render(); toast("Gespeichert");
      } catch (e) { toast(e.message, true); }
    });
    $("#wNeu").onclick = async () => {
      try { await addItem(LISTS.wissen, { Title: "Neuer Eintrag", Bereich: "Allgemein", Inhalt: "" }); await reload(); render(); }
      catch (e) { toast(e.message, true); }
    };
  };

  // ---------- Router ----------
  async function render() {
    const [, view = "buero", param] = (location.hash || "#/buero").split("/");
    const v = views[view] || views.buero;
    document.querySelectorAll("nav a").forEach(a => a.classList.toggle("act", a.getAttribute("href").startsWith("#/" + view)));
    const main = $("#view");
    if (state.cleanup3d) { try { state.cleanup3d(); } catch (e) {} state.cleanup3d = null; }
    if (view !== "meeting" && window.speechSynthesis) speechSynthesis.cancel();
    try {
      main.innerHTML = await v(param);
      v.bind && v.bind(param);
    } catch (e) { main.innerHTML = `<div class="card err">Fehler: ${esc(e.message)}</div>`; }
  }

  // ---------- Start ----------
  async function start() {
    let r;
    try {
      await msal.initialize();
      r = await msal.handleRedirectPromise();
    } catch (e) {
      $("#view").innerHTML = `<div class="card err">Anmeldung fehlgeschlagen: ${esc(e.message)}</div><p><button class="btn pri" onclick="localStorage.clear();location.href=location.pathname">Erneut versuchen</button></p>`;
      return;
    }
    state.account = (r && r.account) || msal.getAllAccounts()[0];
    if (!state.account) {
      $("#view").innerHTML = `<div class="login card"><h2>Ein-Facher V-Office</h2><p>Dein virtuelles Büro mit KI-Team.</p><button class="btn pri" id="login">Mit Microsoft anmelden</button><p><a href="demo/vorschau.html">Vorschau ohne Anmeldung ansehen</a></p></div>`;
      $("#login").onclick = () => msal.loginRedirect({ scopes: SCOPES });
      return;
    }
    const mail = String(state.account.username || "").toLowerCase();
    state.me = window.VO_TEAM.find(p => p.email.toLowerCase() === mail) ||
      { email: mail, name: (state.account.name || mail).split(" ")[0], rolle: "Gast", leitet: [], farbe: "#94a3b8" };
    $("#user").textContent = state.me.name + " · " + state.me.rolle;
    $("#logout").hidden = false;
    $("#logout").onclick = () => msal.logoutRedirect({ account: state.account });
    $("#view").innerHTML = `<p class="muted">Lade Büro …</p>`;
    try { await reload(); } catch (e) { $("#view").innerHTML = `<div class="card err">SharePoint nicht erreichbar: ${esc(e.message)}</div>`; return; }
    window.addEventListener("hashchange", render);
    render();
  }

  window.EFVOffice = { _test: { md, esc } };
  start();
})();
