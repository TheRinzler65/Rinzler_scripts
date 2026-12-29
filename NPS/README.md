# Outils PowerShell pour logs NPS (RADIUS / 802.1X)

Deux scripts PowerShell autonomes pour lire en temps réel les journaux texte Microsoft NPS (`C:\Windows\system32\LogFiles\IN*.log`) dans une fenêtre Windows simple, sans module externe ni tableau de bord constructeur.

## Contenu du dépôt

| Fichier | Rôle |
| --- | --- |
| `NPS-Sessions.ps1` | Vue « qui est connecté » : affiche les sessions `EN LIGNE`, `Vu OK (sans Stop)` et `Deconnecte`, avec durée calculée en direct. |
| `NPS-Logs.ps1` | Journal chronologique des événements (`OK (Accept)`, `REFUS (Reject)`, `Debut (Start)`, `Fin (Stop)`), trié du plus récent au plus vieux. |

## Fonctionnalités

- Actualisation automatique toutes les 3 secondes par défaut (lecture incrémentale des seules nouvelles lignes complètes ajoutées aux fichiers).
- Détection automatique de la rotation des journaux : lit les 2 fichiers `IN*.log` les plus récents pour basculer d'un mois ou d'un jour à l'autre sans perdre les sessions déjà ouvertes.
- Reconstitution automatique des lignes : associe les réponses (`OK`, `REFUS`, `Start`, `Stop`) à leur demande d'origine via l'identifiant `Class` pour remplir l'utilisateur/PC, l'adresse MAC, le port, le média, la stratégie et le VLAN.
- Lecture en mode partagé (`FileShare.ReadWrite`) : fonctionne même pendant que le service NPS écrit dans le fichier.
- Gestion automatique de l'encodage (UTF-8 ou Windows-1252 pour les accents français) et normalisation des adresses MAC (`AA-BB-CC-DD-EE-FF`).
- Traduction en français des types de paquets, médias, codes de raison NPS et causes de fin de session.
- Interface Windows Forms native (aucune DLL à installer), filtre de recherche instantané, boutons `Pause` et `Actualiser`, copie directe avec `Ctrl+C`.
- `NPS-Sessions.ps1` : option **Masquer doublons PC** (active par défaut) pour ne pas afficher une ancienne ligne Ethernet déconnectée quand le même PC est déjà `EN LIGNE` en Wi-Fi (et inversement).
- `NPS-Logs.ps1` : case **Refus uniquement** pour isoler rapidement les échecs d'authentification.

## Prérequis

- Windows Server avec le rôle **NPS** (*Services de stratégie et d'accès réseau*).
- Journalisation fichier texte activée dans la console `nps.msc` : menu **Gestion** → **Propriétés du fichier journal** (dossier par défaut : `C:\Windows\system32\LogFiles`).
- Windows PowerShell 5.1 (intégré à Windows) ou PowerShell 7+.
- Exécution en **administrateur** pour accéder à `C:\Windows\system32\LogFiles`.
- Suivi RADIUS (**Accounting / Gestion**, port `UDP 1813`) activé sur les switchs et bornes Wi-Fi pour disposer des statuts `EN LIGNE` / `Deconnecte` et des volumes `Recu` / `Envoye`.

## Utilisation

Ouvrez PowerShell **en administrateur** sur le serveur NPS, placez-vous dans le dossier des scripts, puis lancez celui de votre choix :

```powershell
# Voir qui est connecté en temps réel
.\NPS-Sessions.ps1

# Voir le journal des OK, refus, Start et Stop en temps réel
.\NPS-Logs.ps1
```

Si Windows bloque l'exécution du script :

```powershell
# Option 1 : exécution ponctuelle sans modifier la politique Windows
powershell -ExecutionPolicy Bypass -File .\NPS-Sessions.ps1

# Option 2 : autoriser les scripts locaux pour votre compte
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

## Réglages rapides

Les paramètres se trouvent tout en haut de chaque fichier `.ps1` :

| Variable | Défaut | Script(s) | Effet |
| --- | --- | --- | --- |
| `$DossierLogs` | `"C:\Windows\system32\LogFiles"` | Les deux | Dossier contenant les fichiers `IN*.log`. |
| `$IntervalleSecondes` | `3` | Les deux | Délai (en secondes) entre deux lectures du fichier. |
| `$AfficherDecoDepart` | `$true` | `NPS-Sessions.ps1` | État initial de la case **Afficher les deconnectes**. |
| `$MasquerDoublonsDepart` | `$true` | `NPS-Sessions.ps1` | État initial de la case **Masquer doublons PC**. |

## Colonnes affichées

- **`NPS-Sessions.ps1`** : `N°`, `Utilisateur / PC`, `Statut`, `Depuis`, `Fin`, `Equipement`, `Media`, `VLAN`, `Strategie`, `Recu`, `Envoye`, `IP equipement`, `Session ID`, `Duree`, `Port`, `MAC`, `Cause fin`.
  - `N°` vaut `1` pour `EN LIGNE`, `2` pour `Vu OK (sans Stop)` et `3` pour `Deconnecte`.
- **`NPS-Logs.ps1`** : `Utilisateur / PC`, `Statut`, `Date / Heure`, `Equipement`, `Media`, `VLAN`, `Strategie`, `Recu`, `Envoye`, `IP equipement`, `Session ID`, `Raison`, `Duree`, `Port`, `MAC`, `Cause fin`, `Methode EAP`.

## Configuration côté équipements réseau (rappel)

Pour que les sessions passent en `EN LIGNE` / `Deconnecte` (au lieu de `Vu OK (sans Stop)`), le flux **`UDP 1813`** doit être autorisé sur le pare-feu réseau et dans le pare-feu Windows (`wf.msc`) vers le serveur NPS :

- **Switch Aruba CX (CLI)** :
  ```text
  configure terminal
  aaa accounting port-access start-stop group NPS
  end
  ```
  (Remplacez `NPS` par le nom de votre groupe de serveurs RADIUS.)
- **Borne Wi-Fi Aruba (Aruba Central)** : dans les paramètres du SSID → section **Gestion** → sélectionner **Utiliser les serveurs d'authentification** (avec un port de gestion à `1813` sur le serveur RADIUS). Régler **Intervalle de gestion** sur `5` ou `10 min` pour voir les volumes `Recu` / `Envoye` évoluer pendant la session.

## Limites connues

- **Statut `Vu OK (sans Stop)`** : s'affiche lorsqu'un équipement authentifie des clients mais n'envoie pas de paquets de suivi (`UDP 1813`). NPS ne sait alors pas quand l'appareil se déconnecte.
- **Colonnes `Recu` et `Envoye` vides pendant une session `EN LIGNE`** : le paquet `Start` ne contient pas de volume de données. Les volumes apparaissent uniquement lorsqu'un point intermédiaire (`Interim-Update`) ou un `Stop` est envoyé.
- **Sessions fantômes** : si un équipement perd un paquet `Stop` ou est coupé brutalement, une session peut rester `EN LIGNE` jusqu'à une nouvelle session sur la même prise/MAC ou un redémarrage de l'équipement (`Acct-On`).
- **Historique limité aux 2 derniers fichiers `IN*.log`** : si vous utilisez une rotation quotidienne des logs, seuls les deux derniers jours sont chargés en mémoire.
- **Mode `Masquer doublons PC`** : la déduplication se base sur le nom `Utilisateur / PC`. Si un même PC est réellement `EN LIGNE` en Wi-Fi et en Ethernet en même temps, les deux lignes actives restent affichées.

## Confidentialité avant publication

- Les scripts eux-mêmes ne contiennent aucune adresse IP, nom de domaine, secret partagé ni donnée interne.
- **Ne publiez jamais** de vrais fichiers `IN*.log`, d'exports CSV issus de votre serveur NPS, ni de captures d'écran ou documents internes sur un dépôt GitHub public.

## Licence

Ce projet est fourni tel quel pour un usage d'administration réseau. Ajoutez un fichier `LICENSE` (par exemple MIT) si vous souhaitez préciser les conditions de réutilisation sur GitHub.
