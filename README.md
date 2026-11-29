# Ein-Facher V-Office

Virtuelles Büro mit KI-Mitarbeitern: Clara (Büroleitung), Lena (Sales), Marco (Marketing), Sophie (Buchhaltung), Jonas (Projektmanagement), Tim (Support).

**Ablauf:** Du gibst Clara ein Ziel → sie verteilt Aufgaben → jeder Mitarbeiter liefert einen Entwurf → du gibst frei oder schickst zur Nacharbeit zurück. Kein Agent sendet selbst etwas nach außen.

## Aufbau
| Teil | Wo | Zweck |
|---|---|---|
| Web-App (`index.html`, `js/`, `css/`) | GitHub Pages → `office.ein-facher.de` | Oberfläche, Microsoft-Login |
| Daten | SharePoint-Site `/sites/ein-facher-v-office` | Listen `VO_Aufgaben`, `VO_Chat`, `VO_Wissen` |
| KI-Proxy | Supabase Edge Function `voffice-agent` | Prüft Login, ruft die Claude-API auf, API-Schlüssel bleibt geheim |

## Einrichtung

### 1. App-Registrierung (Entra ID)
1. **Neue Registrierung** „Ein-Facher V-Office“ → Plattform **Single-Page-Anwendung**, Umleitungs-URI `https://office.ein-facher.de/` (zum Testen zusätzlich `http://localhost:8080/`).
2. **Delegierte Berechtigungen:** `User.Read`, `Sites.ReadWrite.All`, `Mail.ReadWrite` (für Outlook-Entwürfe) → Administratorzustimmung erteilen. `Mail.Send` wird bewusst **nicht** benötigt: Die App speichert nur Entwürfe, gesendet wird selbst in Outlook.
3. Für das Setup-Skript (bestehende Admin-App oder neue App) **Anwendungsberechtigungen:** `Group.ReadWrite.All`, `Sites.FullControl.All`, `User.Read.All` + Zustimmung + Geheimnis.

### 2. SharePoint einrichten
```powershell
.\setup\Setup-VOffice.ps1 -TenantId "<Tenant-ID>" -ClientId "<Admin-Client-ID>" -Owner "mohammed.babat@ein-facher.de"
```
PowerShell fragt das Client-Secret dann ab – so landet es nicht im Verlauf oder im Repo.
Danach die Gruppe/Site für Habiba freigeben, falls sie mitarbeiten soll.

### 3. KI-Proxy (Supabase)
```bash
supabase functions deploy voffice-agent --no-verify-jwt --project-ref kystliugkxbhcnftfpxr
supabase secrets set --project-ref kystliugkxbhcnftfpxr \
  ANTHROPIC_API_KEY=sk-ant-... \
  VO_ALLOWED_USERS=mohammed.babat@ein-facher.de,habiba.masoud@ein-facher.de \
  VO_ORIGIN=https://office.ein-facher.de
```
API-Schlüssel: console.anthropic.com → API Keys. Dort ein **monatliches Ausgabenlimit** setzen.
`--no-verify-jwt` ist richtig: Die Funktion prüft selbst den Microsoft-Login und die Benutzerliste.

### Automatische Bereitstellung (GitHub Actions)
Änderungen unter `supabase/functions/` werden automatisch nach Supabase deployt (`.github/workflows/deploy-supabase.yml`).
Einmalig nötig: Repo → Settings → Secrets and variables → Actions → **New repository secret** `SUPABASE_ACCESS_TOKEN` (Supabase → Account → Access Tokens).
Manuell starten: Repo → Actions → „Supabase-Funktion bereitstellen“ → Run workflow.

### 4. Web-App veröffentlichen
1. `js/config.js` ausfüllen (`tenantId`, `clientId` der SPA-App).
2. Neues GitHub-Repo `V-Office` → Dateien hochladen → Settings → Pages → Branch `main`.
3. Custom Domain `office.ein-facher.de` → bei Wix CNAME `office` → `mohammedbabat.github.io`.

Lokal testen: `python -m http.server 8080` im Projektordner.

**Vorschau ohne Login:** `demo/vorschau.html` (Beispieldaten, simulierte KI).

## Anpassen
- **Mitarbeiter/Rollen:** `js/agents.js` – neuen Eintrag hinzufügen (z. B. HR, Einkauf für sicher-tl.de).
- **Firmenwissen:** direkt in der App unter „Firmenwissen“ – alle Agenten lesen es bei jeder Aufgabe.
- **Modell:** Secret `VO_MODEL` in Supabase.
