// V-Office – Konfiguration
// Werte aus deiner App-Registrierung (Entra ID) und Supabase eintragen.
window.VO_CONFIG = {
  tenantId: "DEINE-TENANT-ID",            // Entra ID → Übersicht → Mandanten-ID
  clientId: "DEINE-CLIENT-ID",            // App-Registrierung "Ein-Facher V-Office" (SPA)
  redirectUri: window.location.origin + window.location.pathname,
  spHost: "6zxkpr.sharepoint.com",        // SharePoint-Host von ein-facher.de
  spSitePath: "/sites/ein-facher-v-office",
  agentEndpoint: "https://kystliugkxbhcnftfpxr.supabase.co/functions/v1/voffice-agent",
  firma: "Ein-Facher"
};
