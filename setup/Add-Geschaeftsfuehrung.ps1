<#
.SYNOPSIS
  Gibt einer Person dieselben SharePoint-Rechte wie Mohammed:
  Besitzer + Mitglied der Microsoft-365-Gruppen hinter dem V-Office und der Rechnungs-App.

.DESCRIPTION
  - Ein-Facher V-Office      (Site /sites/ein-facher-v-office)
  - Rechnungs-App            (Site /sites/ein-facher-Rechnung-system)
  Bereits vorhandene Mitgliedschaften werden übersprungen.
  Anmeldung interaktiv mit deinem Admin-Konto (Microsoft Graph PowerShell).

.EXAMPLE
  .\Add-Geschaeftsfuehrung.ps1
  .\Add-Geschaeftsfuehrung.ps1 -Benutzer "habiba.masoud@ein-facher.de"
#>
param(
    [string]   $Benutzer   = "habiba.masoud@ein-facher.de",
    [string[]] $GruppenAlias = @("ein-facher-v-office", "ein-facher-Rechnung-system"),
    [string]   $SpHost     = "6zxkpr.sharepoint.com",
    [string]   $TenantId   = "69a7d3e4-6d53-43dd-a016-dc755b1f684b"   # Ein-Facher
)

$ErrorActionPreference = "Stop"

# ---------- Modul + Anmeldung ----------
if (-not (Get-Module -ListAvailable Microsoft.Graph.Groups)) {
    Write-Host "Installiere Microsoft.Graph (einmalig) ..." -ForegroundColor Yellow
    Install-Module Microsoft.Graph -Scope CurrentUser -Force -AllowClobber
}
Import-Module Microsoft.Graph.Groups, Microsoft.Graph.Users, Microsoft.Graph.Sites -ErrorAction Stop
# Immer frisch und fest im Ein-Facher-Tenant anmelden (nicht mit einem anderen, zwischengespeicherten Konto)
Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
Connect-MgGraph -TenantId $TenantId -Scopes "Group.ReadWrite.All", "User.Read.All", "Sites.Read.All" -NoWelcome
$ctx = Get-MgContext
Write-Host "Angemeldet als $($ctx.Account) im Tenant $($ctx.TenantId)" -ForegroundColor DarkGray
if ($ctx.TenantId -ne $TenantId) { throw "Falscher Tenant ($($ctx.TenantId)). Bitte mit mohammed.babat@ein-facher.de anmelden." }

$user = $null
try { $user = Get-MgUser -UserId $Benutzer -ErrorAction Stop } catch { }
if (-not $user) {
    # Fallback: nach Mail/Anzeigename suchen (z. B. wenn der Anmeldename anders lautet)
    $kurz = ($Benutzer -split "@")[0].Split(".")[0]
    $treffer = Get-MgUser -Filter "startswith(displayName,'$kurz') or startswith(mail,'$kurz') or startswith(userPrincipalName,'$kurz')" -ConsistencyLevel eventual -CountVariable n -All
    if (-not $treffer) { throw "Benutzer '$Benutzer' gibt es in diesem Tenant nicht. Bitte im Microsoft 365 Admin Center prüfen, wie ihr Konto heißt." }
    Write-Host "Gefundene Konten:" -ForegroundColor Yellow
    $treffer | ForEach-Object { Write-Host "  - $($_.DisplayName)  <$($_.UserPrincipalName)>" }
    if (@($treffer).Count -ne 1) { throw "Mehrere Treffer – bitte Skript mit -Benutzer '<genauer Anmeldename>' erneut starten." }
    $user = @($treffer)[0]
}
Write-Host "Benutzer: $($user.DisplayName) <$($user.UserPrincipalName)>" -ForegroundColor Cyan

function Find-Gruppe([string]$Alias) {
    # 1) über den Mail-Alias der Gruppe
    $g = Get-MgGroup -Filter "mailNickname eq '$Alias'" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($g) { return $g }
    # 2) über die SharePoint-Site: Gruppe mit gleichem Anzeigenamen wie die Site
    try {
        $site = Get-MgSite -SiteId "${SpHost}:/sites/$Alias"
        $g = Get-MgGroup -Filter "displayName eq '$($site.DisplayName.Replace("'", "''"))'" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($g) { return $g }
    } catch { }
    return $null
}

foreach ($alias in $GruppenAlias) {
    Write-Host ""
    Write-Host "== $alias ==" -ForegroundColor Cyan
    $g = Find-Gruppe $alias
    if (-not $g) {
        Write-Warning "Keine Microsoft-365-Gruppe zu '$alias' gefunden. Bitte in SharePoint unter Website-Berechtigungen manuell als Besitzer hinzufügen: https://$SpHost/sites/$alias"
        continue
    }
    Write-Host "Gruppe: $($g.DisplayName) ($($g.Id))"

    $mitglieder = (Get-MgGroupMember -GroupId $g.Id -All).Id
    if ($mitglieder -contains $user.Id) { Write-Host "  = bereits Mitglied" -ForegroundColor DarkGray }
    else { New-MgGroupMember -GroupId $g.Id -DirectoryObjectId $user.Id; Write-Host "  + als Mitglied hinzugefügt" -ForegroundColor Green }

    $besitzer = (Get-MgGroupOwner -GroupId $g.Id -All).Id
    if ($besitzer -contains $user.Id) { Write-Host "  = bereits Besitzer" -ForegroundColor DarkGray }
    else {
        New-MgGroupOwnerByRef -GroupId $g.Id -BodyParameter @{ "@odata.id" = "https://graph.microsoft.com/v1.0/users/$($user.Id)" }
        Write-Host "  + als Besitzer hinzugefügt" -ForegroundColor Green
    }
}

Write-Host ""
Write-Host "Fertig. Rechte in SharePoint greifen meist nach wenigen Minuten (selten bis zu 1 Stunde)." -ForegroundColor Green
Write-Host "Noch in der Rechnungs-App erledigen: Einstellungen -> Benutzer -> $Benutzer -> Rolle 'Administrator' (+ Finanzen-Haken)."
Disconnect-MgGraph | Out-Null
