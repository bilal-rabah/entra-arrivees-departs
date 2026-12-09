# Arrivées et départs dans Microsoft Entra ID

[![Tests (simulation)](https://github.com/bilal-rabah/entra-arrivees-departs/actions/workflows/tests.yml/badge.svg)](https://github.com/bilal-rabah/entra-arrivees-departs/actions/workflows/tests.yml)

Automatisation du cycle de vie des comptes (arrivée, départ) dans Microsoft Entra ID avec Microsoft Graph PowerShell. Chaque action est tracée dans un journal horodaté, utilisable comme preuve lors d'un audit.

> Projet personnel de démonstration. Toutes les données (sociétés, personnes, domaines) sont fictives.

## Le problème

Quand une entreprise recrute, ouvre des sites et rachète des sociétés, les arrivées et les départs faits à la main finissent par poser trois problèmes :

- **Des droits incohérents** : deux commerciaux arrivés le même mois n'ont pas les mêmes accès, selon la personne qui a créé leur compte.
- **Des comptes orphelins** : un ancien collaborateur garde un accès à sa messagerie ou au CRM plusieurs semaines après son départ.
- **Aucune preuve** : au moment de l'audit (interne, assurance cyber, commissaires aux comptes), impossible de montrer qui a fait quoi, quand, et à la demande de qui.

## Ce que fait le projet

| | Arrivée (`Invoke-Arrivees.ps1`) | Départ (`Invoke-Departs.ps1`) |
|---|---|---|
| Entrée | Fichier RH : ticket, matricule, nom, poste, service, société, pays | Fichier RH : ticket, matricule, identifiant, date de départ |
| Contrôles | Fichier validé en entier avant toute action · homonymes détectés par le matricule | Date de départ atteinte · matricule du compte identique au fichier RH |
| Actions | Création du compte (`prenom.nom@domaine-de-la-societe`, sans accents) · mot de passe temporaire à changer à la première connexion · groupes communs + groupes du poste | Désactivation · révocation des sessions ouvertes · inventaire puis retrait des groupes |
| Trace | Journal CSV horodaté, une ligne par action, avec le numéro de ticket · empreinte SHA-256 | Idem |

Les droits sont définis par poste dans [`config/config.json`](config/config.json) : on ne choisit plus les groupes à la main, on déclare un poste.

## Démo sans tenant (2 minutes)

Prérequis : [PowerShell 7.2 ou plus](https://learn.microsoft.com/powershell/scripting/install/installing-powershell). Le mode `-Simulation` joue le traitement sur un annuaire fictif ([`simulation/tenant-demo.json`](simulation/tenant-demo.json)), sans aucune connexion.

```powershell
git clone https://github.com/bilal-rabah/entra-arrivees-departs.git
cd entra-arrivees-departs
./src/Invoke-Arrivees.ps1 -FichierRH ./donnees-exemple/arrivees.csv -Simulation
./src/Invoke-Departs.ps1  -FichierRH ./donnees-exemple/departs.csv  -Simulation
```

Extrait de la sortie du script de départ (exécution réelle sur GitHub Actions, lignes raccourcies) :

```
[OK    ] DESACTIVATION_COMPTE   sophie.leroy@bureaunova.example
[OK    ] REVOCATION_SESSIONS    sophie.leroy@bureaunova.example   Reconnexion exigée sur toutes les applications
[INFO  ] INVENTAIRE_GROUPES     sophie.leroy@bureaunova.example   8 groupe(s) avant retrait : GRP-Tous-Collaborateurs, …
[OK    ] RETRAIT_GROUPE         sophie.leroy@bureaunova.example   GRP-Commerciaux
[IGNORE] RETRAIT_GROUPE         sophie.leroy@bureaunova.example   LIC-M365-BusinessPremium : groupe de licence conservé : …
[IGNORE] RETRAIT_GROUPE         sophie.leroy@bureaunova.example   Liste-Commerciaux-Nord : … à retirer dans Exchange Online
[IGNORE] CONTROLE_DATE          lucas.bernard@stockpro.example    Départ prévu le … : rien n'est fait avant cette date
[ERREUR] CONTROLE_MATRICULE     thomas.martin@stockpro.example    Matricule du compte 'M00388' différent du fichier RH 'M00111' : aucune action
```

Les fichiers d'exemple contiennent volontairement des cas difficiles :

| Ticket | Cas | Comportement attendu |
|---|---|---|
| IT-101 | Hélène Dupré-Laurent, nouvelle commerciale | Compte `helene.dupre-laurent@…` créé, 5 groupes ajoutés |
| IT-102 | Thomas Martin, alors qu'un autre Thomas Martin existe déjà | **Refusé** : identifiant pris par un autre matricule, rien n'est modifié |
| IT-103 | Lucía García Núñez, comptable en Espagne | Compte `lucia.garcia-nunez@…`, pays ES pour la licence |
| IT-104 | Julien Petit, compte déjà créé lors d'une exécution précédente | Pas de doublon : seuls les 3 groupes manquants sont ajoutés |
| IT-201 | Départ de Sophie Leroy | Compte désactivé, sessions révoquées, 5 groupes retirés, 3 conservés avec la raison notée |
| IT-202 | Départ prévu le 31/03/2027 | Ignoré tant que la date n'est pas atteinte |
| IT-203 | Compte déjà désactivé | Pas d'erreur : le script termine ce qui manque |
| IT-204 | Identifiant inexistant | Erreur journalisée, les autres départs continuent |
| IT-205 | Matricule différent de celui du compte | **Refusé** : protège contre la désactivation de la mauvaise personne |

Les deux scripts se terminent avec le code de sortie `1` sur ce jeu d'exemple : c'est normal, il contient des erreurs volontaires (IT-102, IT-204, IT-205).

### Tests automatisés

[`tests/Test-Simulation.ps1`](tests/Test-Simulation.ps1) rejoue les deux scripts et vérifie, ticket par ticket, ce qui est écrit dans le journal (plus de 40 contrôles) : identifiants générés, homonymes, absence de doublon, groupes conservés au départ, mots de passe absents du journal, empreinte SHA-256, rejet d'un fichier RH invalide sans aucune connexion. Le workflow [`.github/workflows/tests.yml`](.github/workflows/tests.yml) les exécute à chaque modification du dépôt.

```powershell
./tests/Test-Simulation.ps1
```

## Le journal d'audit

Chaque exécution crée dans `journaux/` un CSV (séparateur `;`, encodage UTF-8 avec BOM pour Excel) et son empreinte :

```
2026-12-10_201502_departs_simulation_3f2a9c1b.csv
2026-12-10_201502_departs_simulation_3f2a9c1b.csv.sha256
```

| Colonne | Contenu |
|---|---|
| `Horodatage` | Date et heure ISO 8601 avec fuseau |
| `RunId` | Identifiant unique de l'exécution |
| `Mode` | `REEL` ou `SIMULATION` |
| `Operateur` | Compte Entra ID qui a lancé le script |
| `Ticket` | Demande à l'origine de l'action (traçabilité demande → action) |
| `Action` / `Cible` | Ce qui a été fait, et sur quel compte |
| `Resultat` | `OK`, `ERREUR`, `IGNORE` (avec la raison) ou `INFO` |
| `Detail` | Groupe concerné, message d'erreur, etc. |

La première ligne contient l'empreinte SHA-256 du fichier RH traité, ce qui relie le journal au fichier exact. L'empreinte du journal est à joindre au ticket : si quelqu'un modifie le journal après coup, elle ne correspond plus.

```powershell
# Vérifier un journal (Windows)
(Get-FileHash .\journaux\<fichier>.csv -Algorithm SHA256).Hash
# Linux / macOS
sha256sum -c journaux/<fichier>.csv.sha256
```

## Choix de sécurité

- **Moindre privilège.** Chaque script ne demande que les permissions Graph nécessaires. Le script de départ n'a même pas le droit de modifier les profils : il peut seulement les lire, les désactiver, couper les sessions et gérer les groupes (`User.Read.All`, `User.EnableDisableAccount.All`, `User.RevokeSessions.All`, `GroupMember.ReadWrite.All`). Aucun des deux n'utilise `Directory.ReadWrite.All`. Côté Entra, le rôle *Administrateur d'utilisateurs* suffit, pas besoin d'*Administrateur général*.
- **Rien n'est fait sur un fichier douteux.** Le fichier RH est contrôlé en entier (colonnes, champs vides, postes et sociétés connus, pays autorisés, doublons) avant toute connexion.
- **Le matricule fait foi.** Un identifiant identique ne suffit pas : à l'arrivée comme au départ, le matricule RH doit correspondre au compte.
- **Mots de passe.** Générés avec un générateur cryptographique, changement imposé à la première connexion, jamais écrits dans le journal.
- **Licences par groupe** (*group-based licensing*). Au départ, les groupes `LIC-*` sont conservés : la boîte aux lettres reste disponible le temps de décider de son sort (voir la [procédure](docs/procedure-arrivee-depart.md)).
- **Relance sans risque.** Relancer un script sur le même fichier ne crée pas de doublon et termine ce qui manque.
- **Journal protégé contre l'injection de formules** quand on l'ouvre dans Excel (valeurs commençant par `=`, `+`, `-`, `@`).

## Utilisation sur un vrai tenant

```powershell
Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Users.Actions, Microsoft.Graph.Groups -Scope CurrentUser
./src/Invoke-Arrivees.ps1 -FichierRH ./arrivees.csv -TenantId <tenant>.onmicrosoft.com
```

Avant cela, adapter `config/config.json` : domaines des sociétés (sur un tenant de test, le domaine `*.onmicrosoft.com`) et noms des groupes, qui doivent exister dans le tenant.

## État du projet

- [x] Mode simulation : vérifié automatiquement à chaque modification par [`tests/Test-Simulation.ps1`](tests/Test-Simulation.ps1), sous Windows et Linux (GitHub Actions)
- [ ] Mode réel testé sur un tenant de test

## Limites et prochaines étapes

- **Changement de poste** (le « mover » du cycle *joiner / mover / leaver*) : recalculer les groupes à partir du nouveau poste et retirer les anciens droits. C'est là que les droits s'accumulent le plus souvent.
- **Temporary Access Pass** à la place du mot de passe temporaire, pour que le collaborateur enregistre directement sa MFA.
- **Appareils** : affectation dans l'inventaire à l'arrivée, effacement via Intune au départ.
- **Boîte aux lettres** : conversion en boîte partagée ou transfert au manager (Exchange Online), puis retrait de la licence à J+30.
- **Exécution planifiée** avec une identité d'application et un certificat, plutôt qu'un compte administrateur interactif.
- **Comptes administrateurs** : Entra exige un rôle plus élevé pour désactiver un compte qui détient un rôle privilégié. Ces départs restent à traiter à la main.
- **Comptes sans matricule** (créés avant la mise en place du script) : refusés par sécurité, à compléter d'abord.
- **Tests du mode réel** : une partie des tests pourrait viser un tenant de test dédié, avec une identité d'application à droits limités.

## Structure

```
config/config.json              Postes → groupes, sociétés → domaines, pays autorisés
donnees-exemple/                Fichiers RH fictifs (arrivées, départs)
docs/procedure-arrivee-depart.md  Procédure complète, dont les étapes non automatisées
simulation/tenant-demo.json     Annuaire fictif utilisé par -Simulation
src/JmlCommon.psm1              Journal, connexion, accès à l'annuaire (simulation ou Graph)
src/Invoke-Arrivees.ps1         Arrivées
src/Invoke-Departs.ps1          Départs
tests/Test-Simulation.ps1       Tests automatisés du mode simulation
.github/workflows/tests.yml     Exécution des tests (Windows et Linux) à chaque modification
journaux/                       Journaux générés (non versionnés)
```
