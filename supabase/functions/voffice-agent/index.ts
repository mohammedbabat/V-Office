// V-Office – KI-Proxy (Supabase Edge Function)
// Prüft den Microsoft-Login des Aufrufers und leitet die Anfrage an die Claude-API weiter.
// Der API-Schlüssel bleibt hier auf dem Server und ist nie im Browser sichtbar.
//
// Secrets (supabase secrets set ...):
//   ANTHROPIC_API_KEY   = sk-ant-...
//   VO_ALLOWED_USERS    = mohammed.babat@ein-facher.de,habiba.masoud@ein-facher.de
//   VO_ORIGIN           = https://office.ein-facher.de
//   VO_MODEL            = claude-sonnet-5-5   (optional)

const ALLOWED = (Deno.env.get("VO_ALLOWED_USERS") || "").toLowerCase().split(",").map((s) => s.trim()).filter(Boolean);
const ORIGIN = Deno.env.get("VO_ORIGIN") || "*";
const MODEL = Deno.env.get("VO_MODEL") || "claude-sonnet-5-5";
const API_KEY = Deno.env.get("ANTHROPIC_API_KEY") || "";

const cors = {
  "Access-Control-Allow-Origin": ORIGIN,
  "Access-Control-Allow-Headers": "authorization, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};

function antwort(body: unknown, status = 200) {
  return new Response(JSON.stringify(body), { status, headers: { ...cors, "Content-Type": "application/json" } });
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
  let body: { system?: string; messages?: { role: string; content: string }[]; max_tokens?: number };
  try { body = await req.json(); } catch { return antwort({ error: "Ungültiges JSON" }, 400); }
  const messages = (body.messages || [])
    .filter((m) => (m.role === "user" || m.role === "assistant") && typeof m.content === "string" && m.content.trim())
    .slice(-40);
  if (!messages.length || messages[messages.length - 1].role !== "user") return antwort({ error: "Keine Nachricht" }, 400);
  const maxTokens = Math.min(Math.max(Number(body.max_tokens) || 4000, 256), 8000);

  // 3) Claude-API aufrufen
  const r = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "x-api-key": API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json" },
    body: JSON.stringify({ model: MODEL, max_tokens: maxTokens, system: String(body.system || "").slice(0, 60000), messages }),
  });
  const data = await r.json();
  if (!r.ok) return antwort({ error: "KI-Fehler: " + (data?.error?.message || r.status) }, 502);

  const text = (data.content || []).filter((c: { type: string }) => c.type === "text").map((c: { text: string }) => c.text).join("\n");
  console.log(`V-Office: ${mail} · ${data.usage?.input_tokens} in / ${data.usage?.output_tokens} out`);
  return antwort({ text, usage: data.usage });
});
