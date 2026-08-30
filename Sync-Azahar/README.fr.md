# Sync-Azahar

Un script PowerShell pour synchroniser ton dossier utilisateur [Azahar](https://azahar-emu.org/) (NAND, carte SD, cheats, load — saves et jeux installés compris) entre un PC et un drive externe (Proton Drive, ou tout autre dossier synchronisé/cloud).

Utile si tu joues sur plusieurs PC et que tu veux garder tes saves et jeux installés synchronisés sans copier les dossiers à la main.

> Le script (`Sync-Azahar.ps1`) est entièrement en anglais — ce README est juste sa traduction pour référence.

## Fonctionnalités

- Menu interactif : **Push** (local → drive) ou **Pull** (drive → local)
- Affiche depuis quel PC et à quelle date la dernière synchro a été faite, avant de te laisser choisir
- Prévient si la dernière synchro vient d'un autre PC (pour éviter d'écraser une progression récente)
- Refuse de tourner si Azahar est ouvert, pour éviter de corrompre les saves
- Utilise `robocopy /MIR` : seuls les fichiers nouveaux/modifiés sont vraiment copiés, et les suppressions sont aussi répercutées (miroir exact)
- Vérifie l'espace disque disponible avant de copier
- Journalise chaque exécution dans `sync-log.txt` à côté du script
- Demande confirmation avant un Pull, car ça peut écraser les données locales

## Prérequis

- Windows avec PowerShell (5.1 ou 7+)
- [Azahar](https://azahar-emu.org/) installé
- Un dossier de destination accessible via un chemin normal (un dossier de drive cloud fonctionne, tant qu'il est bien monté/synchronisé au moment où tu lances le script)

## Configuration

1. Copie `config.example.json` vers `config.json` (dans le même dossier que le script).
2. Édite `config.json` avec tes propres chemins :

```json
{
    "LocalAzaharPath": "%APPDATA%\\Azahar",
    "DrivePath": "C:\\Chemin\\Vers\\Ton\\Drive\\Azahar"
}
```

   - `LocalAzaharPath` : ton dossier utilisateur Azahar local (Azahar → Fichier → Ouvrir le dossier Azahar). `%APPDATA%\Azahar` est la valeur par défaut.
   - `DrivePath` : où tu veux stocker la copie synchronisée (ex : un dossier Proton Drive, Google Drive, ou Dropbox).

   Les variables d'environnement comme `%APPDATA%` sont automatiquement résolues.

3. `config.json` est propre à ta machine — ne le commite pas si tu utilises un gestionnaire de version. Garde `config.example.json` comme modèle à la place.

## Utilisation

Double-clique sur `Sync-Azahar.bat` pour lancer le script avec le menu interactif. Ça ouvre une fenêtre PowerShell et la garde ouverte à la fin pour que tu puisses lire le résumé.

Sinon, tu peux lancer le script directement depuis PowerShell :

```powershell
.\Sync-Azahar.ps1
```

Ou sauter le menu et forcer un mode directement :

```powershell
.\Sync-Azahar.ps1 -Mode Push   # sauvegarder : PC local -> drive
.\Sync-Azahar.ps1 -Mode Pull   # restaurer : drive -> PC local
```

## Fonctionnement

- **Push** : copie ton dossier Azahar local vers le drive.
- **Pull** : copie le contenu du drive vers ton dossier Azahar local (demande confirmation `y/n` avant, car ça écrase les données locales).
- Après chaque exécution, le script écrit un petit `sync-info.json` sur le drive qui note quel PC et utilisateur a synchronisé en dernier, et quand. La prochaine fois que toi (ou un autre PC) lances le script, cette info s'affiche avant que tu choisisses une action — pour savoir si tu risques d'écraser quelque chose de plus récent.
- La copie est gérée par `robocopy` en mode miroir (`/MIR`), donc seuls les fichiers nouveaux ou modifiés sont transférés, et les fichiers supprimés côté source sont aussi supprimés côté destination.

## Remarques

- Si robocopy ne produit aucune sortie alors qu'il le devrait, ça signifie généralement que le chemin du drive n'était pas réellement accessible au moment de l'exécution (fréquent avec les drives cloud virtuels "à la demande" pas encore montés) — le script le signale explicitement plutôt que de faussement rapporter un succès.
- `sync-info.json` et `sync-log.txt` sont exclus du miroir, donc jamais écrasés par la synchro elle-même.
