<#
.SYNOPSIS
    Vérifie le comportement des scripts en mode simulation, sans tenant.

.DESCRIPTION
    Lance les scripts d'arrivée et de départ sur les données d'exemple et contrôle,
    ticket par ticket, ce qui a été écrit dans le journal. Exécuté automatiquement par
    GitHub Actions sous Windows et Linux ; peut aussi être lancé en local :
        ./tests/Test-Simulation.ps1
#>
#Requires -Version 7.2
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$racine = Split-Path $PSScriptRoot -Parent
$src = Join-Path $racine 'src'
$travail = Join-Path ([IO.Path]::GetTempPath()) ('jml-tests-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $travail | Out-Null

$script:total = 0
$script:echecs = 0

function Test-Condition([string]$Nom, [bool]$Condition) {
    $script:total++
    if ($Condition) { Write-Host "  [OK]    $Nom" -ForegroundColor Green }
    else { Write-Host "  [ECHEC] $Nom" -ForegroundColor Red; $script:echecs++ }
}

function Get-Lignes($Journal, [string]$Ticket, [string]$Action, [string]$Resultat) {
    @($Journal | Where-Object { $_.Ticket -eq $Ticket -and $_.Action -eq $Action -and (-not $Resultat -or $_.Resultat -eq $Resultat) })
}

function Get-Nombre($Journal, [string]$Ticket, [string]$Action, [string]$Resultat) {
    @(Get-Lignes $Journal $Ticket $Action $Resultat).Count
}

function Invoke-Simulation([string]$Script, [string]$FichierRH, [string]$Nom) {
    $dossier = Join-Path $travail $Nom
    # 6>&1 : récupère l'affichage console (Write-Host) pour le contrôler
    $sortie = & (Join-Path $src $Script) -FichierRH $FichierRH -Simulation -DossierJournaux $dossier 6>&1 | Out-String
    $code = $LASTEXITCODE
    $csv = @(Get-ChildItem -Path $dossier -Filter '*.csv')
    if ($csv.Count -ne 1) { throw "Un journal attendu dans $dossier, $($csv.Count) trouvé(s)" }
    [pscustomobject]@{
        Sortie  = $sortie
        Code    = $code
        Chemin  = $csv[0].FullName
        Journal = @(Import-Csv -Path $csv[0].FullName -Delimiter ';' -Encoding utf8)
    }
}

$tenantDemo = Join-Path $racine 'simulation' 'tenant-demo.json'
$empreinteTenant = (Get-FileHash $tenantDemo -Algorithm SHA256).Hash

# ---------------------------------------------------------------------------
Write-Host "`n== Fonctions utilitaires" -ForegroundColor Cyan
Import-Module (Join-Path $src 'JmlCommon.psm1') -Force

$cas = [ordered]@{
    'Hélène' = 'helene'; 'Dupré-Laurent' = 'dupre-laurent'; 'García Núñez' = 'garcia-nunez'
    'Lætitia' = 'laetitia'; 'Œuvray' = 'oeuvray'; "N'Diaye" = 'ndiaye'; '  De La  Tour ' = 'de-la-tour'
}
foreach ($c in $cas.GetEnumerator()) {
    $obtenu = ConvertTo-JmlUpnPart $c.Key
    Test-Condition "Identifiant : '$($c.Key)' -> '$($c.Value)' (obtenu : '$obtenu')" ($obtenu -ceq $c.Value)
}

$mdp = @(1..50 | ForEach-Object { New-JmlTemporaryPassword })
Test-Condition 'Mots de passe : 16 caractères' (@($mdp | Where-Object { $_.Length -ne 16 }).Count -eq 0)
Test-Condition 'Mots de passe : majuscule, minuscule, chiffre et symbole' (@($mdp | Where-Object {
            $_ -cnotmatch '[A-Z]' -or $_ -cnotmatch '[a-z]' -or $_ -notmatch '[0-9]' -or $_ -notmatch '[^A-Za-z0-9]' }).Count -eq 0)
Test-Condition 'Mots de passe : tous différents' (@($mdp | Select-Object -Unique).Count -eq 50)

# ---------------------------------------------------------------------------
Write-Host "`n== Arrivées (donnees-exemple/arrivees.csv)" -ForegroundColor Cyan
$a = Invoke-Simulation 'Invoke-Arrivees.ps1' (Join-Path $racine 'donnees-exemple' 'arrivees.csv') 'arrivees'
Write-Host $a.Sortie
$j = $a.Journal

Test-Condition 'Fichier RH accepté' ((Get-Nombre $j '(fichier)' 'CONTROLE_FICHIER' 'OK') -eq 1)

$l = @(Get-Lignes $j 'IT-101' 'CREATION_COMPTE' 'OK')
Test-Condition 'IT-101 : compte helene.dupre-laurent@bureaunova.example créé' ($l.Count -eq 1 -and $l[0].Cible -eq 'helene.dupre-laurent@bureaunova.example')
Test-Condition 'IT-101 : 5 groupes ajoutés' ((Get-Nombre $j 'IT-101' 'AJOUT_GROUPE' 'OK') -eq 5)

Test-Condition 'IT-102 : homonyme refusé' ((Get-Nombre $j 'IT-102' 'CONTROLE_HOMONYME' 'ERREUR') -eq 1)
Test-Condition 'IT-102 : aucun compte créé' ((Get-Nombre $j 'IT-102' 'CREATION_COMPTE') -eq 0)

$l = @(Get-Lignes $j 'IT-103' 'CREATION_COMPTE' 'OK')
Test-Condition 'IT-103 : compte lucia.garcia-nunez@bureaunova.example créé' ($l.Count -eq 1 -and $l[0].Cible -eq 'lucia.garcia-nunez@bureaunova.example')
Test-Condition 'IT-103 : 5 groupes ajoutés' ((Get-Nombre $j 'IT-103' 'AJOUT_GROUPE' 'OK') -eq 5)

Test-Condition 'IT-104 : compte existant reconnu (même matricule)' ((Get-Nombre $j 'IT-104' 'COMPTE_EXISTANT' 'INFO') -eq 1)
Test-Condition 'IT-104 : pas de doublon' ((Get-Nombre $j 'IT-104' 'CREATION_COMPTE') -eq 0)
Test-Condition 'IT-104 : 3 groupes manquants ajoutés' ((Get-Nombre $j 'IT-104' 'AJOUT_GROUPE' 'OK') -eq 3)
Test-Condition 'IT-104 : 2 groupes déjà présents ignorés' ((Get-Nombre $j 'IT-104' 'AJOUT_GROUPE' 'IGNORE') -eq 2)

$fin = @(Get-Lignes $j '(execution)' 'FIN_EXECUTION')
Test-Condition 'Bilan : 3 terminées, 1 en erreur' ($fin.Count -eq 1 -and $fin[0].Detail -eq 'EnErreur : 1 | Ignorees : 0 | Terminees : 3')
Test-Condition 'Code de sortie 1 (erreur volontaire IT-102)' ($a.Code -eq 1)

$remises = @([regex]::Matches($a.Sortie, '(?m)^(IT-\d+)\s+(\S+@\S+)\s+(\S+)\s*$'))
Test-Condition 'Mots de passe temporaires affichés pour les 2 comptes créés' ($remises.Count -eq 2)
$contenuJournal = Get-Content -Raw -Path $a.Chemin -Encoding utf8
Test-Condition 'Aucun mot de passe dans le journal' (@($remises | Where-Object { $contenuJournal.Contains($_.Groups[3].Value) }).Count -eq 0)

$octets = [IO.File]::ReadAllBytes($a.Chemin)
Test-Condition 'Journal en UTF-8 avec BOM (accents corrects dans Excel)' ($octets[0] -eq 0xEF -and $octets[1] -eq 0xBB -and $octets[2] -eq 0xBF)
$attendu = (Get-Content "$($a.Chemin).sha256").Split(' ')[0]
Test-Condition 'Empreinte SHA-256 du journal correcte' ($attendu -eq (Get-FileHash $a.Chemin -Algorithm SHA256).Hash.ToLower())

# ---------------------------------------------------------------------------
Write-Host "`n== Départs (donnees-exemple/departs.csv)" -ForegroundColor Cyan
# IT-202 doit rester dans le futur quelle que soit la date du test
$departsCsv = Join-Path $travail 'departs.csv'
$futur = (Get-Date).AddDays(60).ToString('dd/MM/yyyy', [cultureinfo]::InvariantCulture)
(Get-Content (Join-Path $racine 'donnees-exemple' 'departs.csv') -Encoding utf8) -replace '^(IT-202;[^;]*;[^;]*;).*$', "`${1}$futur" |
    Set-Content -Path $departsCsv -Encoding utf8

$d = Invoke-Simulation 'Invoke-Departs.ps1' $departsCsv 'departs'
Write-Host $d.Sortie
$j = $d.Journal

Test-Condition 'IT-201 : compte désactivé' ((Get-Nombre $j 'IT-201' 'DESACTIVATION_COMPTE' 'OK') -eq 1)
Test-Condition 'IT-201 : sessions révoquées' ((Get-Nombre $j 'IT-201' 'REVOCATION_SESSIONS' 'OK') -eq 1)
$l = @(Get-Lignes $j 'IT-201' 'INVENTAIRE_GROUPES' 'INFO')
Test-Condition 'IT-201 : inventaire des 8 groupes avant retrait' ($l.Count -eq 1 -and $l[0].Detail -like '8 groupe(s) avant retrait*')
Test-Condition 'IT-201 : 5 groupes retirés' ((Get-Nombre $j 'IT-201' 'RETRAIT_GROUPE' 'OK') -eq 5)
$conserves = @(Get-Lignes $j 'IT-201' 'RETRAIT_GROUPE' 'IGNORE')
Test-Condition 'IT-201 : licence, groupe dynamique et liste de distribution conservés' (
    $conserves.Count -eq 3 -and
    @($conserves | Where-Object { $_.Detail -like 'LIC-M365-BusinessPremium :*' }).Count -eq 1 -and
    @($conserves | Where-Object { $_.Detail -like 'DYN-Tous-France :*' }).Count -eq 1 -and
    @($conserves | Where-Object { $_.Detail -like 'Liste-Commerciaux-Nord :*' }).Count -eq 1)

Test-Condition 'IT-202 : départ futur ignoré' ((Get-Nombre $j 'IT-202' 'CONTROLE_DATE' 'IGNORE') -eq 1)
Test-Condition 'IT-202 : compte non désactivé' ((Get-Nombre $j 'IT-202' 'DESACTIVATION_COMPTE') -eq 0)

Test-Condition 'IT-203 : compte déjà désactivé, pas d''erreur' ((Get-Nombre $j 'IT-203' 'DESACTIVATION_COMPTE' 'IGNORE') -eq 1)
Test-Condition 'IT-203 : groupe de licence conservé' ((Get-Nombre $j 'IT-203' 'RETRAIT_GROUPE' 'IGNORE') -eq 1)

Test-Condition 'IT-204 : compte introuvable signalé' ((Get-Nombre $j 'IT-204' 'RECHERCHE_COMPTE' 'ERREUR') -eq 1)

Test-Condition 'IT-205 : matricule différent refusé' ((Get-Nombre $j 'IT-205' 'CONTROLE_MATRICULE' 'ERREUR') -eq 1)
Test-Condition 'IT-205 : compte non désactivé' ((Get-Nombre $j 'IT-205' 'DESACTIVATION_COMPTE') -eq 0)

$fin = @(Get-Lignes $j '(execution)' 'FIN_EXECUTION')
Test-Condition 'Bilan : 2 terminés, 1 ignoré, 2 en erreur' ($fin.Count -eq 1 -and $fin[0].Detail -eq 'EnErreur : 2 | Ignorees : 1 | Terminees : 2')

# ---------------------------------------------------------------------------
Write-Host "`n== Fichier RH invalide" -ForegroundColor Cyan
$invalide = Join-Path $travail 'arrivees-invalide.csv'
@(
    'Ticket;Matricule;Prenom;Nom;Poste;Service;Societe;Pays'
    'IT-901;M00901;Jean;;Commercial;Ventes;Bureau Nova;FR'
    'IT-902;M00902;Anne;Roux;Astronaute;Ventes;Bureau Nova;DE'
) | Set-Content -Path $invalide -Encoding utf8

$k = Invoke-Simulation 'Invoke-Arrivees.ps1' $invalide 'invalide'
Write-Host $k.Sortie
Test-Condition 'Les 3 erreurs sont détectées (nom vide, poste inconnu, pays non autorisé)' ((Get-Nombre $k.Journal '(fichier)' 'CONTROLE_FICHIER' 'ERREUR') -eq 3)
Test-Condition 'Aucune connexion ni création de compte' (@($k.Journal | Where-Object { $_.Action -in 'CONNEXION', 'CREATION_COMPTE' }).Count -eq 0)
Test-Condition 'Code de sortie 1' ($k.Code -eq 1)

# ---------------------------------------------------------------------------
Test-Condition 'Le mode simulation ne modifie pas tenant-demo.json' ($empreinteTenant -eq (Get-FileHash $tenantDemo -Algorithm SHA256).Hash)

Remove-Item -Path $travail -Recurse -Force
Write-Host ("`n{0}/{1} vérifications réussies" -f ($script:total - $script:echecs), $script:total) -ForegroundColor ($(if ($script:echecs) { 'Red' } else { 'Green' }))
if ($script:echecs -gt 0) { exit 1 }
exit 0
