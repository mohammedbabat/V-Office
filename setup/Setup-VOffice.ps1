<#
.SYNOPSIS
  Richtet die SharePoint-Datenbank für das Ein-Facher V-Office ein.

.DESCRIPTION
  - Legt (falls nicht vorhanden) die Microsoft-365-Gruppe "Ein-Facher V-Office" an → SharePoint-Site /sites/ein-facher-v-office
  - Erstellt die Listen VO_Aufgaben, VO_Chat, VO_Wissen mit allen Spalten
  - Füllt VO_Wissen mit Startwissen (Leistungen, Preise, § 19 UStG, Tonfall)
  Arbeitet nur mit Microsoft Graph (REST) über deine App-Registrierung (Client-Credentials).

  Benötigte Anwendungsberechtigungen (mit Administratorzustimmung):
    Group.ReadWrite.All, Sites.FullControl.All, User.Read.All

.EXAMPLE
  .\Setup-VOffice.ps1 -TenantId "69a7d3e4-6d53-43dd-a016-dc755b1f684b" -ClientId "<Client-ID>" -Owner "mohammed.babat@ein-facher.de"
  (Das Secret wird danach verdeckt abgefragt.)
#>
param(
    [Parameter(Mandatory)] [string] $TenantId,
    [Parameter(Mandatory)] [string] $ClientId,
    [string] $ClientSecret,
    [Parameter(Mandatory)] [string] $Owner,
    [string] $SpHost      = "6zxkpr.sharepoint.com",
    [string] $SiteAlias   = "ein-facher-v-office",
    [string] $SiteName    = "Ein-Facher V-Office",
    [switch] $OhneStartwissen
)

$ErrorActionPreference = "Stop"

# ---------- Eingaben prüfen ----------
$TenantId = $TenantId.Trim().Trim('"', "'", '<', '>')
$ClientId = $ClientId.Trim().Trim('"', "'", '<', '>')
$Owner    = $Owner.Trim()
$guid = [guid]::Empty
if (-not [guid]::TryParse($TenantId, [ref]$guid)) { throw "TenantId '$TenantId' ist keine gültige ID (Format: xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx)." }
if (-not [guid]::TryParse($ClientId, [ref]$guid)) { throw "ClientId '$ClientId' ist keine gültige ID. Bitte die 'Anwendungs-ID (Client)' der Setup-App eintragen – keinen Platzhalter." }

if ([string]::IsNullOrWhiteSpace($ClientSecret)) {
    $sec = Read-Host "Client-Secret (der WERT, nicht die Geheimnis-ID) einfügen" -AsSecureString
    $ClientSecret = [System.Net.NetworkCredential]::new("", $sec).Password
}
$ClientSecret = $ClientSecret.Trim()
if ([string]::IsNullOrWhiteSpace($ClientSecret)) { throw "Client-Secret ist leer. Tipp: in PowerShell mit Rechtsklick einfügen." }
if ([guid]::TryParse($ClientSecret, [ref]$guid)) {
    Write-Warning "Das Secret sieht aus wie eine GUID – das ist vermutlich die 'Geheimnis-ID'. Benötigt wird der 'Wert' (wird nur direkt nach dem Erstellen angezeigt)."
}
Write-Host "Tenant: $TenantId | App: $ClientId | Secret: $($ClientSecret.Length) Zeichen" -ForegroundColor DarkGray

# ---------- Token holen ----------
function Get-GraphToken {
    $body = @{
        client_id     = $ClientId
        client_secret = $ClientSecret
        scope         = "https://graph.microsoft.com/.default"
        grant_type    = "client_credentials"
    }
    try {
        (Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" -Body $body -ContentType "application/x-www-form-urlencoded").access_token
    } catch {
        $msg = "$($_.ErrorDetails.Message) $($_.Exception.Message)"
        $hinweis = switch -Regex ($msg) {
            "AADSTS7000215" { "Falsches Secret: bitte den WERT des Geheimnisses verwenden, nicht die Geheimnis-ID."; break }
            "AADSTS7000222" { "Das Secret ist abgelaufen: in der App-Registrierung ein neues Geheimnis erstellen."; break }
            "AADSTS700016"  { "Die App (ClientId) wurde in diesem Tenant nicht gefunden: ClientId und TenantId prüfen."; break }
            "AADSTS90002|AADSTS900023" { "Tenant nicht gefunden: TenantId prüfen."; break }
            "AADSTS90013|AADSTS900144" { "Ungültige oder leere Eingabe: ClientId/Secret prüfen (keine Platzhalter, keine Leerzeichen)."; break }
            default { "Anmeldung der App fehlgeschlagen." }
        }
        throw "$hinweis`n$msg"
    }
}
$script:Token = Get-GraphToken

function Invoke-Graph {
    param([string] $Method = "GET", [string] $Path, $Body)
    $p = @{
        Method  = $Method
        Uri     = "https://graph.microsoft.com/v1.0$Path"
        Headers = @{ Authorization = "Bearer $script:Token" }
    }
    if ($Body) {
        $p.Body        = [System.Text.Encoding]::UTF8.GetBytes(($Body | ConvertTo-Json -Depth 10))
        $p.ContentType = "application/json; charset=utf-8"
    }
    Invoke-RestMethod @p
}

# ---------- 1) Site finden oder über M365-Gruppe anlegen ----------
Write-Host "1) Prüfe SharePoint-Site /sites/$SiteAlias ..." -ForegroundColor Cyan
$site = $null
try { $site = Invoke-Graph -Path "/sites/${SpHost}:/sites/$SiteAlias" } catch { $site = $null }

if (-not $site) {
    Write-Host "   Site nicht gefunden – lege Microsoft-365-Gruppe '$SiteName' an ..." -ForegroundColor Yellow
    $ownerObj = Invoke-Graph -Path "/users/$Owner"
    $group = Invoke-Graph -Method POST -Path "/groups" -Body @{
        displayName         = $SiteName
        description         = "Virtuelles Büro von Ein-Facher mit KI-Mitarbeitern"
        mailNickname        = $SiteAlias
        mailEnabled         = $true
        securityEnabled     = $false
        groupTypes          = @("Unified")
        visibility          = "Private"
        "owners@odata.bind" = @("https://graph.microsoft.com/v1.0/users/$($ownerObj.id)")
        "members@odata.bind"= @("https://graph.microsoft.com/v1.0/users/$($ownerObj.id)")
    }
    Write-Host "   Gruppe angelegt ($($group.id)). Warte auf SharePoint-Site (kann einige Minuten dauern) ..."
    for ($i = 1; $i -le 30 -and -not $site; $i++) {
        Start-Sleep -Seconds 20
        try { $site = Invoke-Graph -Path "/groups/$($group.id)/sites/root" } catch { Write-Host "   ... Versuch $i/30" }
    }
    if (-not $site) { throw "Site wurde nicht rechtzeitig bereitgestellt. Skript in ein paar Minuten erneut starten." }
}
$siteId = $site.id
Write-Host "   Site OK: $($site.webUrl)" -ForegroundColor Green

# ---------- 2) Listen anlegen ----------
function New-VOList {
    param([string] $Name, [string] $Beschreibung, [array] $Spalten)
    $vorhanden = (Invoke-Graph -Path "/sites/$siteId/lists?`$select=id,displayName").value | Where-Object displayName -eq $Name
    if ($vorhanden) {
        Write-Host "   Liste $Name existiert bereits – prüfe Spalten ..." -ForegroundColor DarkGray
        $cols = (Invoke-Graph -Path "/sites/$siteId/lists/$($vorhanden.id)/columns").value.name
        foreach ($s in $Spalten) {
            if ($cols -notcontains $s.name) {
                Invoke-Graph -Method POST -Path "/sites/$siteId/lists/$($vorhanden.id)/columns" -Body $s | Out-Null
                Write-Host "     + Spalte $($s.name)"
            }
        }
        return $vorhanden.id
    }
    $l = Invoke-Graph -Method POST -Path "/sites/$siteId/lists" -Body @{
        displayName = $Name
        description = $Beschreibung
        list        = @{ template = "genericList" }
        columns     = $Spalten
    }
    Write-Host "   Liste $Name angelegt" -ForegroundColor Green
    return $l.id
}

$txt   = { param($n) @{ name = $n; text = @{} } }
$multi = { param($n) @{ name = $n; text = @{ allowMultipleLines = $true; linesForEditing = 8; textType = "plain" } } }
$wahl  = { param($n, $c, $d) @{ name = $n; choice = @{ choices = $c; displayAs = "dropDownMenu" }; defaultValue = @{ value = $d } } }

Write-Host "2) Lege Listen an ..." -ForegroundColor Cyan
$null = New-VOList -Name "VO_Aufgaben" -Beschreibung "Aufgaben der KI-Mitarbeiter" -Spalten @(
    (& $txt   "Agent"),
    (& $multi "Beschreibung"),
    (& $wahl  "Status" @("Offen", "In Arbeit", "Zur Freigabe", "Erledigt", "Abgelehnt") "Offen"),
    (& $wahl  "Prioritaet" @("Hoch", "Mittel", "Niedrig") "Mittel"),
    (& $multi "Ergebnis"),
    (& $multi "Feedback"),
    (& $multi "Ziel"),
    @{ name = "Faellig"; dateTime = @{ format = "dateOnly" } }
)
$null = New-VOList -Name "VO_Chat" -Beschreibung "Chatverlauf mit den KI-Mitarbeitern" -Spalten @(
    (& $txt   "Agent"),
    (& $wahl  "Rolle" @("user", "assistant") "user"),
    (& $multi "Inhalt")
)
$wissenId = New-VOList -Name "VO_Wissen" -Beschreibung "Firmenwissen, das alle KI-Mitarbeiter lesen" -Spalten @(
    (& $txt   "Bereich"),
    (& $multi "Inhalt")
)

# ---------- 3) Startwissen ----------
if (-not $OhneStartwissen) {
    Write-Host "3) Fülle Firmenwissen ..." -ForegroundColor Cyan
    $bestehend = (Invoke-Graph -Path "/sites/$siteId/lists/$wissenId/items?expand=fields&`$top=999").value.fields.Title
    $wissen = @(
        @{ Title = "Firmendaten"; Bereich = "Allgemein"; Inhalt = @"
Firma: Ein-Facher, IT-Dienstleistungen
Web: www.ein-facher.de
E-Mail: info@ein-facher.de (bitte prüfen/anpassen)
Region: Remote deutschlandweit; vor Ort Bergheim, Rhein-Erft-Kreis, Köln
Motto: Microsoft 365 – ein-facher gemacht.
"@ },
        @{ Title = "Umsatzsteuer"; Bereich = "Buchhaltung"; Inhalt = @"
Ein-Facher ist Kleinunternehmer nach § 19 UStG. Auf Angeboten und Rechnungen wird keine Umsatzsteuer ausgewiesen.
Pflichthinweis: "Gemäß § 19 UStG wird keine Umsatzsteuer berechnet."
Zahlung per Überweisung (kostenlos für Kunden), Zahlungsziel 14 Tage.
"@ },
        @{ Title = "Leistungen & Preise"; Bereich = "Sales"; Inhalt = @"
Support & Beratung: IT-Support vor Ort/remote 79 €/Std. (15-Min.-Takt) · IT-Beratung & Konzeption 89 €/Std. · Anfahrt Zone 1 (bis 20 km) 25 € · Zone 2 (20–50 km) 45 € · Zuschlag Notfall/Wochenende 35 €/Std.
Microsoft 365: Grundeinrichtung (bis 5 Benutzer) 390 € · Benutzer einrichten 29 €/Stk. · E-Mail-Migration 59 €/Postfach · Freigegebenes Postfach/Verteiler 25 € · SharePoint-Struktur 290 € · Entra-ID-Sicherheitspaket 349 € · Intune-Grundeinrichtung 490 € · Gerät in Intune aufnehmen 39 €/Stk. · M365-Betreuung 12 €/Benutzer/Monat
Automatisierung: Prozess-Workshop & Konzept 299 € · Power Automate Flow einfach 249 € / komplex 590 € · Power-Apps-Entwicklung 85 €/Std. · Schulung 69 €/Std.
Arbeitsplatz & Netzwerk: Arbeitsplatz einrichten 149 € · Datenübernahme alter PC 69 € · Drucker/MFP einrichten 59 € · WLAN einrichten & absichern 129 € · Firewall/VPN 249 €
On-Premises: Windows Server Installation 690 € · Active Directory einrichten 490 € · Virtualisierung Hyper-V/VMware 390 €
(Preise mit der Rechnungs-App abgleichen, falls geändert.)
"@ },
        @{ Title = "Zielkunden"; Bereich = "Sales"; Inhalt = @"
Unternehmen jeder Größe und Branche in ganz Deutschland, die mit Microsoft 365 arbeiten oder umsteigen wollen. Remote deutschlandweit, vor Ort in der Region Köln/Bergheim.
Typische Probleme: unsichere Passwörter ohne MFA, E-Mails noch bei alten Anbietern, keine Backups, Daten verstreut auf USB-Sticks/PCs, viel Papierkram.
"@ },
        @{ Title = "Tonfall & Marke"; Bereich = "Marketing"; Inhalt = @"
Du-Form in Social Media, Sie-Form in E-Mails und Angeboten an Kunden.
Farben: Lila und Orange. Schrift: Outfit.
Freundlich, nahbar, kein Fachchinesisch, konkrete Vorteile statt Technik (Zeit sparen, sicherer, weniger Ärger).
"@ }
    )
    foreach ($w in $wissen) {
        if ($bestehend -contains $w.Title) { Write-Host "   = $($w.Title) (bereits vorhanden)" -ForegroundColor DarkGray; continue }
        Invoke-Graph -Method POST -Path "/sites/$siteId/lists/$wissenId/items" -Body @{ fields = $w } | Out-Null
        Write-Host "   + $($w.Title)" -ForegroundColor Green
    }
}

Write-Host ""
Write-Host "Fertig. Site: $($site.webUrl)" -ForegroundColor Green
Write-Host "In js/config.js eintragen: spHost = '$SpHost', spSitePath = '/sites/$SiteAlias'"
