<#
.SYNOPSIS
    Retire les accès des collaborateurs qui quittent le groupe, à partir d'un fichier RH.

.DESCRIPTION
    Pour chaque départ dont la date est atteinte :
      1. vérifie que le matricule du compte correspond au fichier RH ;
      2. désactive le compte (plus aucune connexion possible) ;
      3. révoque les sessions ouvertes (reconnexion exigée sur tous les appareils) ;
      4. note la liste des groupes, puis retire le compte de chacun d'eux,
         sauf les groupes de licence (la boîte aux lettres est conservée pendant la
         période de rétention) et les groupes non modifiables depuis Graph.

    Contrairement aux arrivées, une erreur sur une étape n'arrête pas les suivantes :
    un départ traité en partie vaut mieux qu'un départ non traité.

.PARAMETER FichierRH
    CSV séparé par des points-virgules : Ticket;Matricule;UserPrincipalName;DateDepart (jj/mm/aaaa)

.PARAMETER Simulation
    Joue le traitement sur le tenant fictif de simulation/tenant-demo.json, sans connexion.

.EXAMPLE
    ./src/Invoke-Departs.ps1 -FichierRH ./donnees-exemple/departs.csv -Simulation
#>
#Requires -Version 7.2
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$FichierRH,
    [switch]$Simulation,
    [string]$FichierConfig = (Join-Path $PSScriptRoot '..' 'config' 'config.json'),
    [string]$TenantSimulation = (Join-Path $PSScriptRoot '..' 'simulation' 'tenant-demo.json'),
    [string]$DossierJournaux = (Join-Path $PSScriptRoot '..' 'journaux'),
    [string]$TenantId
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'JmlCommon.psm1') -Force

# Moindre privilège : ce script n'a pas besoin de modifier les profils utilisateurs,
# seulement de les lire, de les désactiver, de couper leurs sessions et de gérer les groupes.
$scopes = 'User.Read.All', 'User.EnableDisableAccount.All', 'User.RevokeSessions.All', 'GroupMember.ReadWrite.All'

$config = Read-JmlConfig -Path $FichierConfig
if (-not (Test-Path $FichierRH)) { throw "Fichier RH introuvable : $FichierRH" }
$null = Start-JmlRun -TypeExecution 'DEPARTS' -FichierSource $FichierRH -DossierJournaux $DossierJournaux -Simulation:$Simulation
$bilan = @{ Terminees = 0; EnErreur = 0; Ignorees = 0 }
$aujourdhui = (Get-Date).Date

# ---------------------------------------------------------------------------
# 1. Contrôle du fichier RH, avant toute connexion et toute modification
# ---------------------------------------------------------------------------
$colonnes = 'Ticket', 'Matricule', 'UserPrincipalName', 'DateDepart'
$departs = @(Import-Csv -Path $FichierRH -Delimiter ';' -Encoding utf8)
$erreurs = [Collections.Generic.List[string]]::new()

if ($departs.Count -eq 0) {
    $erreurs.Add('ligne 1 : fichier vide')
}
else {
    $absentes = $colonnes | Where-Object { $_ -notin $departs[0].PSObject.Properties.Name }
    if ($absentes) { $erreurs.Add("ligne 1 : colonne(s) manquante(s) : $($absentes -join ', ')") }
}

if ($erreurs.Count -eq 0) {
    for ($i = 0; $i -lt $departs.Count; $i++) {
        $d = $departs[$i]; $ligne = $i + 2
        foreach ($c in $colonnes) {
            if ([string]::IsNullOrWhiteSpace($d.$c)) { $erreurs.Add("ligne $ligne : champ '$c' vide") }
        }
        if ($d.UserPrincipalName -and $d.UserPrincipalName -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
            $erreurs.Add("ligne $ligne : identifiant invalide '$($d.UserPrincipalName)'")
        }
        $date = [datetime]::MinValue
        if ($d.DateDepart -and -not [datetime]::TryParseExact($d.DateDepart, 'dd/MM/yyyy', [cultureinfo]::InvariantCulture, 'None', [ref]$date)) {
            $erreurs.Add("ligne $ligne : date '$($d.DateDepart)' invalide (format attendu : jj/mm/aaaa)")
        }
    }
    $doublons = $departs | Group-Object { $_.UserPrincipalName.Trim().ToLowerInvariant() } | Where-Object Count -gt 1
    foreach ($dbl in $doublons) { $erreurs.Add("identifiant '$($dbl.Name)' présent $($dbl.Count) fois") }
}

if ($erreurs.Count -gt 0) {
    foreach ($e in $erreurs) {
        Write-JmlLog -Ticket '(fichier)' -Cible (Split-Path $FichierRH -Leaf) -Action 'CONTROLE_FICHIER' -Resultat 'ERREUR' -Detail $e
    }
    Write-Host "`nFichier rejeté : aucune modification n'a été faite." -ForegroundColor Red
    $bilan.EnErreur = $departs.Count
    $null = Complete-JmlRun -Bilan $bilan
    exit 1
}
Write-JmlLog -Ticket '(fichier)' -Cible (Split-Path $FichierRH -Leaf) -Action 'CONTROLE_FICHIER' -Resultat 'OK' -Detail "$($departs.Count) départ(s) valide(s)"

# ---------------------------------------------------------------------------
# 2. Connexion (Graph en mode réel, tenant fictif en simulation)
# ---------------------------------------------------------------------------
Connect-JmlTenant -Scopes $scopes -TenantId $TenantId -TenantSimulation $TenantSimulation

function Get-RaisonConservation {
    # Renvoie la raison pour laquelle on ne retire pas le compte d'un groupe, ou $null
    param($Groupe)
    if ($Groupe.DisplayName.StartsWith($config.prefixeGroupesLicence, [StringComparison]::OrdinalIgnoreCase)) {
        return 'groupe de licence conservé : boîte aux lettres gardée pendant la rétention (retrait à J+30, voir procédure)'
    }
    if ($Groupe.GroupTypes -contains 'DynamicMembership') {
        return "groupe dynamique : l'appartenance découle des attributs du compte"
    }
    if ($Groupe.MailEnabled -and -not ($Groupe.GroupTypes -contains 'Unified')) {
        return 'liste de distribution ou groupe à extension messagerie : à retirer dans Exchange Online'
    }
    return $null
}

# ---------------------------------------------------------------------------
# 3. Traitement, personne par personne
# ---------------------------------------------------------------------------
foreach ($d in $departs) {
    $ticket = $d.Ticket
    $upn = $d.UserPrincipalName.Trim().ToLowerInvariant()
    $dateDepart = [datetime]::ParseExact($d.DateDepart, 'dd/MM/yyyy', [cultureinfo]::InvariantCulture)

    if ($dateDepart -gt $aujourdhui) {
        Write-JmlLog -Ticket $ticket -Cible $upn -Action 'CONTROLE_DATE' -Resultat 'IGNORE' -Detail "Départ prévu le $($d.DateDepart) : rien n'est fait avant cette date"
        $bilan.Ignorees++
        continue
    }

    try {
        $utilisateur = Get-JmlUser -UserPrincipalName $upn
    }
    catch {
        Write-JmlLog -Ticket $ticket -Cible $upn -Action 'RECHERCHE_COMPTE' -Resultat 'ERREUR' -Detail $_.Exception.Message
        $bilan.EnErreur++
        continue
    }
    if (-not $utilisateur) {
        Write-JmlLog -Ticket $ticket -Cible $upn -Action 'RECHERCHE_COMPTE' -Resultat 'ERREUR' -Detail 'Compte introuvable'
        $bilan.EnErreur++
        continue
    }

    # Garde-fou : on ne désactive jamais un compte dont le matricule ne correspond pas
    if ($utilisateur.EmployeeId -ne $d.Matricule) {
        Write-JmlLog -Ticket $ticket -Cible $upn -Action 'CONTROLE_MATRICULE' -Resultat 'ERREUR' `
            -Detail ("Matricule du compte '{0}' différent du fichier RH '{1}' : aucune action, vérification manuelle" -f $utilisateur.EmployeeId, $d.Matricule)
        $bilan.EnErreur++
        continue
    }

    $erreur = $false

    # Étape 1 : plus aucune nouvelle connexion
    if ($utilisateur.AccountEnabled) {
        try { Invoke-JmlStep -Ticket $ticket -Cible $upn -Action 'DESACTIVATION_COMPTE' -ScriptBlock { Disable-JmlUser -UserId $utilisateur.Id } }
        catch { $erreur = $true }
    }
    else {
        Write-JmlLog -Ticket $ticket -Cible $upn -Action 'DESACTIVATION_COMPTE' -Resultat 'IGNORE' -Detail 'Compte déjà désactivé'
    }

    # Étape 2 : couper les sessions déjà ouvertes (téléphone, navigateur, Outlook...)
    try {
        Invoke-JmlStep -Ticket $ticket -Cible $upn -Action 'REVOCATION_SESSIONS' -Detail 'Reconnexion exigée sur toutes les applications' `
            -ScriptBlock { Revoke-JmlUserSession -UserId $utilisateur.Id }
    }
    catch { $erreur = $true }

    # Étape 3 : retirer les droits, après avoir noté l'état de départ (preuve et retour arrière possible)
    try {
        $groupes = @(Get-JmlUserGroup -UserId $utilisateur.Id)
        Write-JmlLog -Ticket $ticket -Cible $upn -Action 'INVENTAIRE_GROUPES' -Resultat 'INFO' `
            -Detail ('{0} groupe(s) avant retrait : {1}' -f $groupes.Count, (($groupes | ForEach-Object DisplayName) -join ', '))

        foreach ($g in $groupes) {
            $raison = Get-RaisonConservation -Groupe $g
            if ($raison) {
                Write-JmlLog -Ticket $ticket -Cible $upn -Action 'RETRAIT_GROUPE' -Resultat 'IGNORE' -Detail "$($g.DisplayName) : $raison"
                continue
            }
            try {
                Invoke-JmlStep -Ticket $ticket -Cible $upn -Action 'RETRAIT_GROUPE' -Detail $g.DisplayName `
                    -ScriptBlock { Remove-JmlGroupMember -GroupId $g.Id -UserId $utilisateur.Id }
            }
            catch { $erreur = $true }
        }
    }
    catch {
        Write-JmlLog -Ticket $ticket -Cible $upn -Action 'INVENTAIRE_GROUPES' -Resultat 'ERREUR' -Detail $_.Exception.Message
        $erreur = $true
    }

    if ($erreur) { $bilan.EnErreur++ } else { $bilan.Terminees++ }
}

$null = Complete-JmlRun -Bilan $bilan
exit ([int]($bilan.EnErreur -gt 0))
