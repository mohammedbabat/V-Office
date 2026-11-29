// V-Office – Konfiguration
// Werte aus deiner App-Registrierung (Entra ID) und Supabase eintragen.
window.VO_CONFIG = {
  tenantId: "69a7d3e4-6d53-43dd-a016-dc755b1f684b",            // Entra ID → Übersicht → Mandanten-ID
  clientId: "4c131eb5-395e-4cbc-8c6d-66667e2f03b1",            // App-Registrierung "Ein-Facher V-Office" (SPA)
  redirectUri: window.location.origin + window.location.pathname,
  spHost: "6zxkpr.sharepoint.com",        // SharePoint-Host von ein-facher.de
  spSitePath: "/sites/ein-facher-v-office",
  rechnungSitePath: "/sites/ein-facher-Rechnung-system",   // Rechnungs-App (rechnung.ein-facher.de): Artikel & Belege
  agentEndpoint: "https://kystliugkxbhcnftfpxr.supabase.co/functions/v1/voffice-agent",
  firma: "Ein-Facher"
};
