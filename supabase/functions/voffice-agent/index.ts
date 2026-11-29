// V-Office – KI-Proxy (Supabase Edge Function)
// Prüft den Microsoft-Login des Aufrufers und leitet die Anfrage an die Claude-API weiter.
// Der API-Schlüssel bleibt hier auf dem Server und ist nie im Browser sichtbar.
//
// Secrets (supabase secrets set ...):
//   ANTHROPIC_API_KEY   = sk-ant-...
//   VO_ALLOWED_USERS    = mohammed.babat@ein-facher.de,habiba.masoud@ein-facher.de
//   VO_ORIGIN           = https://mohammedbabat.github.io
//   VO_MODEL            = claude-sonnet-5-5   (optional)
//   VO_WEB_MAX          = 5                   (optional: max. Websuchen/Abrufe pro Anfrage)

const ALLOWED = (Deno.env.get("VO_ALLOWED_USERS") || "").toLowerCase().split(",").map((s) => s.trim()).filter(Boolean);
const ORIGIN = Deno.env.get("VO_ORIGIN") || "*";
const MODEL = Deno.env.get("VO_MODEL") || "claude-sonnet-5-5";
const API_KEY = Deno.env.get("ANTHROPIC_API_KEY") || "";
const WEB_MAX = Math.min(Math.max(Number(Deno.env.get("VO_WEB_MAX")) || 5, 1), 10);

const cors = {
  "Access-Control-Allow-Origin": ORIGIN,
  "Access-Control-Allow-Headers": "authorization, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};

type Msg = { role: string; content: unknown };
type Block = { type: string; text?: string; citations?: { url?: string; title?: string }[] };

function antwort(body: unknown, status = 200) {
  return new Response(JSON.stringify(body), { status, headers: { ...cors, "Content-Type": "application/json" } });
}

// Werkzeug-Stufen: erst Websuche + Webseiten abrufen, dann nur Websuche, dann ohne Werkzeuge
function werkzeuge(stufe: number) {
  const suche = { type: "web_search_20250305", name: "web_search", max_uses: WEB_MAX, user_location: { type: "approximate", country: "DE", city: "Bergheim", timezone: "Europe/Berlin" } };
  const abruf = { type: "web_fetch_20250910", name: "web_fetch", max_uses: WEB_MAX };
  if (stufe === 0) return { tools: [suche, abruf], beta: "web-fetch-2025-09-10" };
  if (stufe === 1) return { tools: [suche], beta: "" };
  return { tools: [], beta: "" };
}

async function claude(system: string, messages: Msg[], maxTokens: number, stufe: number) {
  const w = werkzeuge(stufe);
  const headers: Record<string, string> = { "x-api-key": API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json" };
  if (w.beta) headers["anthropic-beta"] = w.beta;
  const body: Record<string, unknown> = { model: MODEL, max_tokens: maxTokens, system, messages };
  if (w.tools.length) body.tools = w.tools;
  const r = await fetch("https://api.anthropic.com/v1/messages", { method: "POST", headers, body: JSON.stringify(body) });
  const data = await r.json();
  return { ok: r.ok, status: r.status, data };
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: cors });
  if (req.method !== "POST") return antwort({ error: "Nur POST erlaubt" }, 405);
  if (!API_KEY) return antwort({ error: "ANTHROPIC_API_KEY fehlt" }, 500);

  // 1) Microsoft-Token prüfen: Graph /me mit dem Token des Benutzers aufrufen
  const auth = req.headers.get("authorization") || "";
  if (!auth.startsWith("Bearer ")) return antwort({ error: "Nicht angemeldet" }, 401);
  const me = await fetch("https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName", { headers: { Authorization: auth } });
  if (!me.ok) return antwort({ error: "Microsoft-Anmeldung ungültig" }, 401);
  const user = await me.json();
  const mail = String(user.mail || user.userPrincipalName || "").toLowerCase();
  if (!ALLOWED.includes(mail)) return antwort({ error: "Kein Zugriff für " + mail }, 403);

  // 2) Anfrage prüfen
  let body: { system?: string; messages?: { role: string; content: string }[]; max_tokens?: number; web?: boolean };
  try { body = await req.json(); } catch { return antwort({ error: "Ungültiges JSON" }, 400); }
  const messages: Msg[] = (body.messages || [])
    .filter((m) => (m.role === "user" || m.role === "assistant") && typeof m.content === "string" && m.content.trim())
    .slice(-40);
  if (!messages.length || messages[messages.length - 1].role !== "user") return antwort({ error: "Keine Nachricht" }, 400);
  const maxTokens = Math.min(Math.max(Number(body.max_tokens) || 4000, 256), 16000);
  const system = String(body.system || "").slice(0, 60000);

  // 3) Claude aufrufen (mit Websuche, falls gewünscht; bei Nicht-Unterstützung schrittweise ohne)
  let stufe = body.web ? 0 : 2;
  const webFehler: string[] = [];
  let res = await claude(system, messages, maxTokens, stufe);
  while (!res.ok && stufe < 2 && res.status >= 400 && res.status < 500) {
    const grund = res.data?.error?.message || String(res.status);
    webFehler.push(`Stufe ${stufe}: ${grund}`);
    console.log("V-Office: Werkzeug-Stufe " + (stufe + 1) + " wegen: " + grund);
    stufe++;
    res = await claude(system, messages, maxTokens, stufe);
  }

  // Bei langen Recherchen pausiert die API (pause_turn) → fortsetzen.
  // Bei Längenlimit (max_tokens) → bis zu 2× "weiterschreiben" lassen.
  const verlauf = [...messages];
  let runden = 0, weiter = 0, abgeschnitten = false;
  const bloecke: Block[] = [];
  let usageIn = 0, usageOut = 0, suchen = 0;
  while (res.ok) {
    const d = res.data;
    bloecke.push(...(d.content || []));
    usageIn += d.usage?.input_tokens || 0;
    usageOut += d.usage?.output_tokens || 0;
    suchen += d.usage?.server_tool_use?.web_search_requests || 0;
    if (d.stop_reason === "pause_turn" && ++runden <= 3) {
      verlauf.push({ role: "assistant", content: d.content });
    } else if (d.stop_reason === "max_tokens" && weiter < 2) {
      weiter++;
      verlauf.push({ role: "assistant", content: d.content });
      verlauf.push({ role: "user", content: "Deine Antwort wurde wegen des Längenlimits abgeschnitten. Schreibe exakt an der Stelle weiter, an der du aufgehört hast – ohne Wiederholung, ohne Einleitung." });
    } else {
      abgeschnitten = d.stop_reason === "max_tokens";
      break;
    }
    res = await claude(system, verlauf, maxTokens, stufe);
  }
  if (!res.ok) {
    const m = res.data?.error?.message || String(res.status);
    return antwort({ error: "KI-Fehler: " + m }, 502);
  }

  // 4) Text zusammensetzen + Quellen anhängen
  let text = bloecke.filter((c) => c.type === "text").map((c) => c.text || "").join("");
  if (abgeschnitten) text += "\n\n> ⚠️ Die Antwort war zu lang und wurde abgeschnitten. Bitte die Aufgabe kleiner aufteilen.";
  const quellen = new Map<string, string>();
  for (const c of bloecke) for (const z of c.citations || []) if (z.url && !quellen.has(z.url)) quellen.set(z.url, z.title || z.url);
  if (quellen.size && !/Quellen\s*:?\s*\n/i.test(text.slice(-2000))) {
    text += "\n\n## Quellen\n" + [...quellen].slice(0, 15).map(([u, t]) => `- ${t}: ${u}`).join("\n");
  }

  console.log(`V-Office: ${mail} · ${usageIn} in / ${usageOut} out · Websuchen: ${suchen} · Stufe ${stufe}`);
  return antwort({ text, usage: { input_tokens: usageIn, output_tokens: usageOut, web_searches: suchen },
    version: 3, web_angefragt: !!body.web, web: stufe < 2, stufe, web_fehler: webFehler.join(" | ") });
});
