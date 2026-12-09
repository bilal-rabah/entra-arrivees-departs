<#
    JmlCommon.psm1 - Fonctions communes aux scripts d'arrivée et de départ.

    JML = Joiner / Mover / Leaver : arrivée, changement de poste, départ.

    Deux modes de fonctionnement :
      - Réel       : les actions sont faites dans Microsoft Entra ID via Microsoft Graph PowerShell.
      - Simulation : les actions sont jouées sur un tenant fictif (fichier JSON), sans aucune connexion.

    Dans les deux modes, chaque action est écrite dans un journal CSV horodaté,
    et une empreinte SHA-256 du journal est calculée en fin d'exécution.
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:Ctx = $null
$script:GroupCache = @{}

$script:LogColumns = 'Horodatage', 'RunId', 'Mode', 'Operateur', 'Ticket', 'Action', 'Cible', 'Resultat', 'Detail'

# ---------------------------------------------------------------------------
# Journal d'audit
# ---------------------------------------------------------------------------

function Protect-JmlCsvValue {
    # Empêche l'injection de formules quand le journal est ouvert dans Excel
    # (une valeur commençant par = + - @ serait interprétée comme une formule).
    param([AllowEmptyString()][string]$Value)
    if ($Value -match '^[=+\-@\t\r]') { return "'$Value" }
    return $Value
}

function Write-JmlLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Ticket,
        [Parameter(Mandatory)][string]$Cible,
        [Parameter(Mandatory)][string]$Action,
        [Parameter(Mandatory)][ValidateSet('OK', 'ERREUR', 'IGNORE', 'INFO')][string]$Resultat,
        [AllowEmptyString()][string]$Detail = ''
    )
    if (-not $script:Ctx) { throw "Start-JmlRun doit être appelé avant d'écrire dans le journal." }

    $entry = [ordered]@{
        Horodatage = (Get-Date).ToString('yyyy-MM-ddTHH:mm:sszzz')
        RunId      = $script:Ctx.RunId
        Mode       = $script:Ctx.Mode
        Operateur  = $script:Ctx.Operateur
        Ticket     = $Ticket
        Action     = $Action
        Cible      = $Cible
        Resultat   = $Resultat
        Detail     = $Detail
    }
    foreach ($key in @($entry.Keys)) { $entry[$key] = Protect-JmlCsvValue $entry[$key] }

    # Ajout d'une ligne au CSV (en-tête déjà écrit par Start-JmlRun)
    $line = [pscustomobject]$entry | ConvertTo-Csv -Delimiter ';' -UseQuotes AsNeeded | Select-Object -Skip 1
    Add-Content -Path $script:Ctx.LogPath -Value $line -Encoding utf8

    $color = @{ OK = 'Green'; ERREUR = 'Red'; IGNORE = 'DarkYellow'; INFO = 'Cyan' }[$Resultat]
    Write-Host ('[{0,-6}] {1,-22} {2,-38} {3}' -f $Resultat, $Action, $Cible, $Detail) -ForegroundColor $color
}

function Invoke-JmlStep {
    <#
        Exécute une étape et la journalise : OK si elle réussit, ERREUR sinon.
        En cas d'erreur, l'exception est relancée : c'est le script appelant
        qui décide s'il continue ou s'il passe à la personne suivante.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Ticket,
        [Parameter(Mandatory)][string]$Cible,
        [Parameter(Mandatory)][string]$Action,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [string]$Detail = ''
    )
    try {
        $output = & $ScriptBlock
        Write-JmlLog -Ticket $Ticket -Cible $Cible -Action $Action -Resultat 'OK' -Detail $Detail
        return $output
    }
    catch {
        $message = (@($Detail, $_.Exception.Message) | Where-Object { $_ }) -join ' | '
        Write-JmlLog -Ticket $Ticket -Cible $Cible -Action $Action -Resultat 'ERREUR' -Detail $message
        throw
    }
}

# ---------------------------------------------------------------------------
# Début / fin d'exécution
# ---------------------------------------------------------------------------

function Read-JmlConfig {
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path $Path)) { throw "Fichier de configuration introuvable : $Path" }
    return Get-Content -Raw -Path $Path -Encoding utf8 | ConvertFrom-Json -AsHashtable
}

function Start-JmlRun {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('ARRIVEES', 'DEPARTS')][string]$TypeExecution,
        [Parameter(Mandatory)][string]$FichierSource,
        [Parameter(Mandatory)][string]$DossierJournaux,
        [switch]$Simulation
    )
    if (-not (Test-Path $DossierJournaux)) { New-Item -ItemType Directory -Path $DossierJournaux | Out-Null }

    $runId = [guid]::NewGuid().ToString()
    $mode = if ($Simulation) { 'SIMULATION' } else { 'REEL' }
    $fileName = '{0}_{1}_{2}_{3}.csv' -f (Get-Date -Format 'yyyy-MM-dd_HHmmss'), $TypeExecution.ToLower(), $mode.ToLower(), $runId.Substring(0, 8)
    $logPath = Join-Path $DossierJournaux $fileName

    # En-tête avec BOM UTF-8 : Excel affiche alors correctement les accents
    Set-Content -Path $logPath -Value (($script:LogColumns | ForEach-Object { "`"$_`"" }) -join ';') -Encoding utf8BOM

    $script:GroupCache = @{}
    $script:Ctx = [pscustomobject]@{
        RunId         = $runId
        TypeExecution = $TypeExecution
        Mode          = $mode
        Simulation    = [bool]$Simulation
        LogPath       = $logPath
        Operateur     = [Environment]::UserName
        Tenant        = $null
        Connected     = $false
    }

    # L'empreinte du fichier RH relie le journal au fichier exact qui a été traité
    $sourceHash = (Get-FileHash -Algorithm SHA256 -Path $FichierSource).Hash.ToLower()
    Write-JmlLog -Ticket '(execution)' -Cible '(execution)' -Action 'DEBUT_EXECUTION' -Resultat 'INFO' `
        -Detail ("{0} | fichier source : {1} | SHA-256 : {2}" -f $TypeExecution, (Split-Path $FichierSource -Leaf), $sourceHash)
    return $script:Ctx
}

function Assert-JmlGraphModules {
    $required = 'Microsoft.Graph.Authentication', 'Microsoft.Graph.Users', 'Microsoft.Graph.Users.Actions', 'Microsoft.Graph.Groups'
    $missing = $required | Where-Object { -not (Get-Module -ListAvailable -Name $_) }
    if ($missing) {
        throw ("Modules manquants : {0}. Installation : Install-Module {1} -Scope CurrentUser" -f ($missing -join ', '), ($required -join ', '))
    }
}

function Connect-JmlTenant {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string[]]$Scopes,
        [string]$TenantId,
        [string]$TenantSimulation
    )
    if ($script:Ctx.Simulation) {
        if (-not (Test-Path $TenantSimulation)) { throw "Tenant de simulation introuvable : $TenantSimulation" }
        $script:Ctx.Tenant = Get-Content -Raw -Path $TenantSimulation -Encoding utf8 | ConvertFrom-Json -AsHashtable
        $script:Ctx.Operateur = "$([Environment]::UserName) (simulation)"
        Write-JmlLog -Ticket '(execution)' -Cible '(execution)' -Action 'CONNEXION' -Resultat 'INFO' `
            -Detail ("Tenant fictif : {0} | permissions qui seraient demandées : {1}" -f (Split-Path $TenantSimulation -Leaf), ($Scopes -join ', '))
        return
    }

    Assert-JmlGraphModules
    $params = @{ Scopes = $Scopes; NoWelcome = $true }
    if ($TenantId) { $params.TenantId = $TenantId }
    Connect-MgGraph @params
    $context = Get-MgContext
    $script:Ctx.Operateur = $context.Account
    $script:Ctx.Connected = $true
    Write-JmlLog -Ticket '(execution)' -Cible '(execution)' -Action 'CONNEXION' -Resultat 'INFO' `
        -Detail ("Tenant : {0} | permissions : {1}" -f $context.TenantId, ($context.Scopes -join ', '))
}

function Complete-JmlRun {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Bilan)

    $summary = ($Bilan.GetEnumerator() | Sort-Object Key | ForEach-Object { '{0} : {1}' -f $_.Key, $_.Value }) -join ' | '
    Write-JmlLog -Ticket '(execution)' -Cible '(execution)' -Action 'FIN_EXECUTION' -Resultat 'INFO' -Detail $summary

    if ($script:Ctx.Connected) { Disconnect-MgGraph | Out-Null }

    # Empreinte au format sha256sum : à joindre au ticket. Si le journal est modifié
    # après coup, l'empreinte ne correspond plus.
    $hash = (Get-FileHash -Algorithm SHA256 -Path $script:Ctx.LogPath).Hash.ToLower()
    $hashPath = "$($script:Ctx.LogPath).sha256"
    Set-Content -Path $hashPath -Value ('{0}  {1}' -f $hash, (Split-Path $script:Ctx.LogPath -Leaf)) -Encoding ascii

    Write-Host ''
    Write-Host "Journal   : $($script:Ctx.LogPath)"
    Write-Host "SHA-256   : $hash"
    Write-Host "Bilan     : $summary"
    return [pscustomobject]@{ LogPath = $script:Ctx.LogPath; HashPath = $hashPath; Hash = $hash }
}

# ---------------------------------------------------------------------------
# Outils
# ---------------------------------------------------------------------------

function ConvertTo-JmlUpnPart {
    <#
        Transforme un prénom ou un nom en partie d'identifiant :
        "Hélène" -> "helene", "Dupré-Laurent" -> "dupre-laurent",
        "García Núñez" -> "garcia-nunez", "Lætitia" -> "laetitia", "N'Diaye" -> "ndiaye"
    #>
    param([Parameter(Mandatory)][string]$Text)
    $s = $Text.Trim().ToLowerInvariant() -replace 'œ', 'oe' -replace 'æ', 'ae' -replace 'ß', 'ss'
    $decomposed = $s.Normalize([Text.NormalizationForm]::FormD)
    $sb = [Text.StringBuilder]::new()
    foreach ($c in $decomposed.ToCharArray()) {
        # On retire les accents (caractères combinants séparés par la décomposition)
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($c) -ne [Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($c)
        }
    }
    $s = $sb.ToString() -replace "['’]", '' -replace '\s+', '-' -replace '[^a-z0-9.-]', '' -replace '-{2,}', '-'
    return $s.Trim([char[]]@('-', '.'))
}

function New-JmlTemporaryPassword {
    # Mot de passe aléatoire (générateur cryptographique), au moins un caractère de
    # chaque famille. Les caractères ambigus (0/O, 1/l/I) sont exclus pour faciliter la remise.
    param([ValidateRange(12, 64)][int]$Length = 16)
    $sets = 'ABCDEFGHJKLMNPQRSTUVWXYZ', 'abcdefghijkmnopqrstuvwxyz', '23456789', '!#$%*?-+'
    $all = -join $sets
    $rng = [Security.Cryptography.RandomNumberGenerator]
    $chars = [Collections.Generic.List[char]]::new()
    foreach ($set in $sets) { $chars.Add($set[$rng::GetInt32($set.Length)]) }
    while ($chars.Count -lt $Length) { $chars.Add($all[$rng::GetInt32($all.Length)]) }
    # Mélange de Fisher-Yates, pour que les familles ne soient pas toujours au début
    for ($i = $chars.Count - 1; $i -gt 0; $i--) {
        $j = $rng::GetInt32($i + 1)
        $tmp = $chars[$i]; $chars[$i] = $chars[$j]; $chars[$j] = $tmp
    }
    return -join $chars
}

# ---------------------------------------------------------------------------
# Accès à l'annuaire : chaque fonction a une branche simulation et une branche Graph.
# Les scripts d'arrivée et de départ ne parlent qu'à ces fonctions.
# ---------------------------------------------------------------------------

function ConvertTo-JmlSimUser($u) {
    [pscustomobject]@{
        Id = $u.id; UserPrincipalName = $u.userPrincipalName; DisplayName = $u.displayName
        EmployeeId = $u.employeeId; AccountEnabled = [bool]$u.accountEnabled
    }
}

function ConvertTo-JmlSimGroup($g) {
    [pscustomobject]@{
        Id = $g.id; DisplayName = $g.displayName; GroupTypes = @($g.groupTypes)
        MailEnabled = [bool]$g.mailEnabled; SecurityEnabled = [bool]$g.securityEnabled
    }
}

function Get-JmlUser {
    param([Parameter(Mandatory)][string]$UserPrincipalName)
    if ($script:Ctx.Simulation) {
        $u = $script:Ctx.Tenant.users | Where-Object { $_.userPrincipalName -eq $UserPrincipalName } | Select-Object -First 1
        if ($u) { return ConvertTo-JmlSimUser $u } else { return $null }
    }
    $escaped = $UserPrincipalName -replace "'", "''"
    $u = Get-MgUser -Filter "userPrincipalName eq '$escaped'" -Property Id, UserPrincipalName, DisplayName, EmployeeId, AccountEnabled
    if (-not $u) { return $null }
    return [pscustomobject]@{
        Id = $u.Id; UserPrincipalName = $u.UserPrincipalName; DisplayName = $u.DisplayName
        EmployeeId = $u.EmployeeId; AccountEnabled = [bool]$u.AccountEnabled
    }
}

function New-JmlUser {
    param([Parameter(Mandatory)][hashtable]$Properties)
    if ($script:Ctx.Simulation) {
        $u = @{
            id = [guid]::NewGuid().ToString(); userPrincipalName = $Properties.UserPrincipalName
            displayName = $Properties.DisplayName; employeeId = $Properties.EmployeeId
            accountEnabled = $Properties.AccountEnabled; memberOf = @()
        }
        $script:Ctx.Tenant.users = @($script:Ctx.Tenant.users) + $u
        return ConvertTo-JmlSimUser $u
    }
    $u = New-MgUser @Properties
    return [pscustomobject]@{
        Id = $u.Id; UserPrincipalName = $u.UserPrincipalName; DisplayName = $u.DisplayName
        EmployeeId = $Properties.EmployeeId; AccountEnabled = $true
    }
}

function Get-JmlGroup {
    # Recherche d'un groupe par son nom exact, avec cache pour limiter les appels Graph
    param([Parameter(Mandatory)][string]$DisplayName)
    if ($script:GroupCache.ContainsKey($DisplayName)) { return $script:GroupCache[$DisplayName] }

    if ($script:Ctx.Simulation) {
        $found = @($script:Ctx.Tenant.groups | Where-Object { $_.displayName -eq $DisplayName } | ForEach-Object { ConvertTo-JmlSimGroup $_ })
    }
    else {
        $escaped = $DisplayName -replace "'", "''"
        $found = @(Get-MgGroup -Filter "displayName eq '$escaped'" -Property Id, DisplayName, GroupTypes, MailEnabled, SecurityEnabled -All |
            ForEach-Object { [pscustomobject]@{ Id = $_.Id; DisplayName = $_.DisplayName; GroupTypes = @($_.GroupTypes); MailEnabled = [bool]$_.MailEnabled; SecurityEnabled = [bool]$_.SecurityEnabled } })
    }
    if ($found.Count -gt 1) { throw "Nom de groupe ambigu : $($found.Count) groupes s'appellent '$DisplayName'" }
    $group = if ($found.Count -eq 1) { $found[0] } else { $null }
    $script:GroupCache[$DisplayName] = $group
    return $group
}

function Get-JmlUserGroup {
    # Groupes dont l'utilisateur est membre direct
    param([Parameter(Mandatory)][string]$UserId)
    if ($script:Ctx.Simulation) {
        $u = $script:Ctx.Tenant.users | Where-Object { $_.id -eq $UserId } | Select-Object -First 1
        $ids = @($u.memberOf)
        return @($script:Ctx.Tenant.groups | Where-Object { $_.id -in $ids } | ForEach-Object { ConvertTo-JmlSimGroup $_ })
    }
    return @(Get-MgUserMemberOfAsGroup -UserId $UserId -All -Property Id, DisplayName, GroupTypes, MailEnabled, SecurityEnabled |
        ForEach-Object { [pscustomobject]@{ Id = $_.Id; DisplayName = $_.DisplayName; GroupTypes = @($_.GroupTypes); MailEnabled = [bool]$_.MailEnabled; SecurityEnabled = [bool]$_.SecurityEnabled } })
}

function Add-JmlGroupMember {
    param([Parameter(Mandatory)][string]$GroupId, [Parameter(Mandatory)][string]$UserId)
    if ($script:Ctx.Simulation) {
        $u = $script:Ctx.Tenant.users | Where-Object { $_.id -eq $UserId } | Select-Object -First 1
        $u.memberOf = @($u.memberOf) + $GroupId
        return
    }
    # Un compte qui vient d'être créé peut mettre quelques secondes à être visible
    # partout dans l'annuaire : on réessaie avant de déclarer l'erreur.
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try { New-MgGroupMember -GroupId $GroupId -DirectoryObjectId $UserId; return }
        catch {
            if ($attempt -eq 3) { throw }
            Start-Sleep -Seconds (2 * $attempt)
        }
    }
}

function Remove-JmlGroupMember {
    param([Parameter(Mandatory)][string]$GroupId, [Parameter(Mandatory)][string]$UserId)
    if ($script:Ctx.Simulation) {
        $u = $script:Ctx.Tenant.users | Where-Object { $_.id -eq $UserId } | Select-Object -First 1
        $u.memberOf = @($u.memberOf | Where-Object { $_ -ne $GroupId })
        return
    }
    Remove-MgGroupMemberByRef -GroupId $GroupId -DirectoryObjectId $UserId
}

function Disable-JmlUser {
    param([Parameter(Mandatory)][string]$UserId)
    if ($script:Ctx.Simulation) {
        $u = $script:Ctx.Tenant.users | Where-Object { $_.id -eq $UserId } | Select-Object -First 1
        $u.accountEnabled = $false
        return
    }
    Update-MgUser -UserId $UserId -AccountEnabled:$false
}

function Revoke-JmlUserSession {
    # Invalide les jetons d'actualisation : l'utilisateur doit se reconnecter partout
    param([Parameter(Mandatory)][string]$UserId)
    if ($script:Ctx.Simulation) { return }
    Revoke-MgUserSignInSession -UserId $UserId | Out-Null
}

Export-ModuleMember -Function Write-JmlLog, Invoke-JmlStep, Read-JmlConfig, Start-JmlRun, Connect-JmlTenant, Complete-JmlRun,
    ConvertTo-JmlUpnPart, New-JmlTemporaryPassword,
    Get-JmlUser, New-JmlUser, Get-JmlGroup, Get-JmlUserGroup, Add-JmlGroupMember, Remove-JmlGroupMember, Disable-JmlUser, Revoke-JmlUserSession
