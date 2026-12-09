<#
.SYNOPSIS
    Crée les comptes Entra ID des nouveaux collaborateurs à partir d'un fichier RH.

.DESCRIPTION
    Pour chaque personne du fichier :
      1. calcule l'identifiant (prenom.nom@domaine-de-la-societe, sans accents) ;
      2. vérifie qu'il n'est pas déjà pris par une autre personne (contrôle du matricule) ;
      3. crée le compte avec un mot de passe temporaire à changer à la première connexion ;
      4. ajoute les groupes communs et les groupes du poste (droits, applications, licence).

    Le fichier est contrôlé en entier avant toute modification : une seule ligne invalide
    et rien n'est fait. Le script peut être relancé sans risque : un compte déjà créé
    (même matricule) n'est pas recréé, seuls les groupes manquants sont ajoutés.

.PARAMETER FichierRH
    CSV séparé par des points-virgules : Ticket;Matricule;Prenom;Nom;Poste;Service;Societe;Pays

.PARAMETER Simulation
    Joue le traitement sur le tenant fictif de simulation/tenant-demo.json, sans connexion.

.EXAMPLE
    ./src/Invoke-Arrivees.ps1 -FichierRH ./donnees-exemple/arrivees.csv -Simulation

.EXAMPLE
    ./src/Invoke-Arrivees.ps1 -FichierRH ./arrivees-2027-01.csv -TenantId contoso.onmicrosoft.com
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

# Permissions Graph demandées : création de comptes et gestion des appartenances,
# rien de plus (pas de Directory.ReadWrite.All ni de Group.ReadWrite.All).
$scopes = 'User.ReadWrite.All', 'GroupMember.ReadWrite.All'

$config = Read-JmlConfig -Path $FichierConfig
if (-not (Test-Path $FichierRH)) { throw "Fichier RH introuvable : $FichierRH" }
$null = Start-JmlRun -TypeExecution 'ARRIVEES' -FichierSource $FichierRH -DossierJournaux $DossierJournaux -Simulation:$Simulation
$bilan = @{ Terminees = 0; EnErreur = 0; Ignorees = 0 }

# ---------------------------------------------------------------------------
# 1. Contrôle du fichier RH, avant toute connexion et toute modification
# ---------------------------------------------------------------------------
$colonnes = 'Ticket', 'Matricule', 'Prenom', 'Nom', 'Poste', 'Service', 'Societe', 'Pays'
$personnes = @(Import-Csv -Path $FichierRH -Delimiter ';' -Encoding utf8)
$erreurs = [Collections.Generic.List[string]]::new()

if ($personnes.Count -eq 0) {
    $erreurs.Add('ligne 1 : fichier vide')
}
else {
    $absentes = $colonnes | Where-Object { $_ -notin $personnes[0].PSObject.Properties.Name }
    if ($absentes) { $erreurs.Add("ligne 1 : colonne(s) manquante(s) : $($absentes -join ', ')") }
}

if ($erreurs.Count -eq 0) {
    for ($i = 0; $i -lt $personnes.Count; $i++) {
        $p = $personnes[$i]; $ligne = $i + 2   # la ligne 1 est l'en-tête
        foreach ($c in $colonnes) {
            if ([string]::IsNullOrWhiteSpace($p.$c)) { $erreurs.Add("ligne $ligne : champ '$c' vide") }
        }
        if ($p.Poste -and -not $config.postes.Contains($p.Poste)) { $erreurs.Add("ligne $ligne : poste inconnu '$($p.Poste)' (à déclarer dans config.json)") }
        if ($p.Societe -and -not $config.societes.Contains($p.Societe)) { $erreurs.Add("ligne $ligne : société inconnue '$($p.Societe)'") }
        if ($p.Pays -and $p.Pays -notin $config.paysAutorises) { $erreurs.Add("ligne $ligne : pays '$($p.Pays)' non autorisé (attendu : $($config.paysAutorises -join ', '))") }
    }
    $doublons = $personnes | Group-Object Matricule | Where-Object Count -gt 1
    foreach ($d in $doublons) { $erreurs.Add("matricule '$($d.Name)' présent $($d.Count) fois") }
}

if ($erreurs.Count -gt 0) {
    foreach ($e in $erreurs) {
        Write-JmlLog -Ticket '(fichier)' -Cible (Split-Path $FichierRH -Leaf) -Action 'CONTROLE_FICHIER' -Resultat 'ERREUR' -Detail $e
    }
    Write-Host "`nFichier rejeté : aucune modification n'a été faite." -ForegroundColor Red
    $bilan.EnErreur = $personnes.Count
    $null = Complete-JmlRun -Bilan $bilan
    exit 1
}
Write-JmlLog -Ticket '(fichier)' -Cible (Split-Path $FichierRH -Leaf) -Action 'CONTROLE_FICHIER' -Resultat 'OK' -Detail "$($personnes.Count) arrivée(s) valide(s)"

# ---------------------------------------------------------------------------
# 2. Connexion (Graph en mode réel, tenant fictif en simulation)
# ---------------------------------------------------------------------------
Connect-JmlTenant -Scopes $scopes -TenantId $TenantId -TenantSimulation $TenantSimulation

# ---------------------------------------------------------------------------
# 3. Traitement, personne par personne
# ---------------------------------------------------------------------------
$remises = [Collections.Generic.List[object]]::new()

foreach ($p in $personnes) {
    $ticket = $p.Ticket
    $domaine = $config.societes[$p.Societe]
    $upn = '{0}.{1}@{2}' -f (ConvertTo-JmlUpnPart $p.Prenom), (ConvertTo-JmlUpnPart $p.Nom), $domaine
    $groupesAttendus = @($config.groupesCommuns) + @($config.postes[$p.Poste]) | Select-Object -Unique

    try {
        # Un identifiant déjà pris par un autre matricule = homonyme : on ne touche à rien
        $existant = Get-JmlUser -UserPrincipalName $upn
        if ($existant -and $existant.EmployeeId -ne $p.Matricule) {
            Write-JmlLog -Ticket $ticket -Cible $upn -Action 'CONTROLE_HOMONYME' -Resultat 'ERREUR' `
                -Detail "Identifiant déjà utilisé par le matricule '$($existant.EmployeeId)' : nommage à décider manuellement"
            $bilan.EnErreur++
            continue
        }

        if ($existant) {
            Write-JmlLog -Ticket $ticket -Cible $upn -Action 'COMPTE_EXISTANT' -Resultat 'INFO' `
                -Detail 'Même matricule : compte non recréé, ajout des groupes manquants uniquement'
            $utilisateur = $existant
            $groupesActuels = @(Get-JmlUserGroup -UserId $utilisateur.Id | ForEach-Object DisplayName)
        }
        else {
            $motDePasse = New-JmlTemporaryPassword
            $proprietes = @{
                AccountEnabled    = $true
                DisplayName       = "$($p.Prenom) $($p.Nom)"
                GivenName         = $p.Prenom
                Surname           = $p.Nom
                UserPrincipalName = $upn
                MailNickname      = $upn.Split('@')[0]
                EmployeeId        = $p.Matricule
                JobTitle          = $p.Poste
                Department        = $p.Service
                CompanyName       = $p.Societe
                UsageLocation     = $p.Pays   # obligatoire pour qu'une licence puisse être attribuée
                PasswordProfile   = @{ Password = $motDePasse; ForceChangePasswordNextSignIn = $true }
            }
            $utilisateur = Invoke-JmlStep -Ticket $ticket -Cible $upn -Action 'CREATION_COMPTE' `
                -Detail ('{0} / {1} / {2} / {3}' -f $p.Poste, $p.Service, $p.Societe, $p.Pays) `
                -ScriptBlock { New-JmlUser -Properties $proprietes }
            # Le mot de passe n'est jamais écrit dans le journal
            $remises.Add([pscustomobject]@{ Ticket = $ticket; Compte = $upn; MotDePasseTemporaire = $motDePasse })
            $groupesActuels = @()
        }

        $erreurGroupe = $false
        foreach ($nomGroupe in $groupesAttendus) {
            if ($nomGroupe -in $groupesActuels) {
                Write-JmlLog -Ticket $ticket -Cible $upn -Action 'AJOUT_GROUPE' -Resultat 'IGNORE' -Detail "$nomGroupe : déjà membre"
                continue
            }
            try {
                Invoke-JmlStep -Ticket $ticket -Cible $upn -Action 'AJOUT_GROUPE' -Detail $nomGroupe -ScriptBlock {
                    $groupe = Get-JmlGroup -DisplayName $nomGroupe
                    if (-not $groupe) { throw 'groupe introuvable dans le tenant' }
                    Add-JmlGroupMember -GroupId $groupe.Id -UserId $utilisateur.Id
                }
            }
            catch {
                $erreurGroupe = $true   # déjà journalisé ; on continue avec les autres groupes
            }
        }

        if ($erreurGroupe) { $bilan.EnErreur++ } else { $bilan.Terminees++ }
    }
    catch {
        # Erreur bloquante pour cette personne (ex. création du compte impossible) :
        # elle est journalisée et on passe à la suivante.
        Write-JmlLog -Ticket $ticket -Cible $upn -Action 'ARRIVEE_INTERROMPUE' -Resultat 'ERREUR' -Detail $_.Exception.Message
        $bilan.EnErreur++
    }
}

$null = Complete-JmlRun -Bilan $bilan

if ($remises.Count -gt 0) {
    Write-Host "`nMots de passe temporaires (non enregistrés dans le journal)." -ForegroundColor Yellow
    Write-Host "À remettre au manager par un canal séparé, jamais par e-mail au collaborateur." -ForegroundColor Yellow
    $remises | Format-Table -AutoSize | Out-String | Write-Host
}

exit ([int]($bilan.EnErreur -gt 0))
