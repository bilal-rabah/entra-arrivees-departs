# Procédure : arrivée et départ d'un collaborateur

Version 1.0 · Données et noms fictifs · Les étapes marquées ⚙️ sont automatisées par les scripts du dépôt.

## Rôles

| Qui | Fait quoi |
|---|---|
| RH | Ouvre le ticket avec la fiche (matricule, poste, société, pays, date) et le fichier RH |
| Manager | Valide le poste, récupère le matériel au départ, décide du sort de la boîte aux lettres |
| IT | Exécute les scripts, prépare et récupère le matériel, joint les preuves au ticket |

Règle : **pas de ticket, pas de compte**. Toute création ou suppression d'accès part d'une demande RH tracée.

## Arrivée

**J-5 au plus tard**

1. RH ouvre le ticket et joint le fichier RH (`Ticket;Matricule;Prenom;Nom;Poste;Service;Societe;Pays`).
2. IT vérifie que le poste existe dans `config.json`. Sinon, le manager précise les droits nécessaires et la configuration est mise à jour avant la création (un poste n'est jamais « copié » sur un collègue).
3. ⚙️ IT lance `Invoke-Arrivees.ps1` d'abord avec `-Simulation` sur un fichier de test si la configuration a changé, puis en mode réel.
4. ⚙️ Le compte est créé avec ses groupes. Le mot de passe temporaire est remis au manager par un canal séparé (jamais par e-mail au collaborateur).
5. IT prépare le poste de travail :
   - [ ] image standard et mises à jour installées
   - [ ] chiffrement du disque actif (BitLocker), clé de récupération sauvegardée dans Entra ID
   - [ ] agent EDR présent et remontant dans la console
   - [ ] appareil étiqueté et affecté au collaborateur dans l'inventaire

**J0**

6. Remise du matériel contre signature (fiche de remise jointe au ticket).
7. Première connexion avec le collaborateur : changement du mot de passe, enregistrement de la MFA.
8. Inscription au parcours de sensibilisation (charte informatique, hameçonnage).
9. IT joint au ticket le journal d'exécution et son fichier `.sha256`, puis clôture le ticket.

## Départ

**Dès que la date est connue**

1. RH ouvre le ticket avec le fichier RH (`Ticket;Matricule;UserPrincipalName;DateDepart`).
2. Le manager indique ce qu'il advient de la boîte aux lettres et des fichiers (transfert, boîte partagée, archivage).

**Le dernier jour, après la fin de journée**

3. ⚙️ IT lance `Invoke-Departs.ps1` : désactivation, révocation des sessions, retrait des groupes. Le script ignore les départs dont la date n'est pas encore atteinte : il peut donc être planifié chaque soir.
4. IT vérifie dans le journal les lignes `IGNORE` et `ERREUR` et traite à la main ce qui doit l'être (listes de distribution dans Exchange Online, accès aux applications hors Entra ID, comptes à privilèges).
5. Récupération du matériel contre signature, mise à jour de l'inventaire, réinitialisation de l'appareil avant réaffectation.
6. Révocation des accès hors annuaire : badge, coffre de mots de passe partagés, comptes fournisseurs nominatifs.

**J+30**

7. Application de la décision du manager pour la boîte aux lettres, puis retrait du compte des groupes `LIC-*` (libération de la licence).
8. IT joint au ticket les journaux et leurs empreintes, puis clôture le ticket.

## Preuves conservées par ticket

- Fichier RH traité (son empreinte figure en première ligne du journal)
- Journal d'exécution `.csv` et son empreinte `.sha256`
- Fiche de remise ou de restitution du matériel signée
- Pour un départ : captures ou exports montrant les accès retirés hors Entra ID
