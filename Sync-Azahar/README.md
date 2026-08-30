# Sync-Azahar

A PowerShell script to sync your [Azahar](https://azahar-emu.org/) user folder (NAND, SD card, cheats, load files — saves and installed games included) between a PC and an external drive (e.g. Proton Drive, or any other synced/cloud folder).

Useful if you play on more than one PC and want to keep saves and installed games in sync without manually copying folders around.

## Features

- Interactive menu: **Push** (local → drive) or **Pull** (drive → local)
- Shows which PC last touched the drive and when, before you pick an action
- Warns you if the last sync came from a different PC (so you don't overwrite recent progress)
- Refuses to run while Azahar is open, to avoid corrupting save files
- Uses `robocopy /MIR` under the hood — only new/changed files are actually copied, deleted-locally files are mirrored too
- Checks available disk space before copying
- Logs every run to `sync-log.txt` next to the script
- Confirmation prompt before a Pull, since it can overwrite local data

## Requirements

- Windows with PowerShell (5.1 or 7+)
- [Azahar](https://azahar-emu.org/) installed
- A destination folder that's accessible as a normal path (a cloud drive folder works, as long as it's actually mounted/synced when you run the script)

## Setup

1. Copy `config.example.json` to `config.json` (in the same folder as the script).
2. Edit `config.json` with your own paths:

```json
{
    "LocalAzaharPath": "%APPDATA%\\Azahar",
    "DrivePath": "C:\\Path\\To\\Your\\Drive\\Azahar"
}
```

   - `LocalAzaharPath`: your local Azahar user folder (Azahar → File → Open Azahar Folder). `%APPDATA%\Azahar` is the default.
   - `DrivePath`: where you want to store the synced copy (e.g. a Proton Drive, Google Drive, or Dropbox folder).

   Environment variables like `%APPDATA%` are expanded automatically.

3. `config.json` is specific to your machine — don't commit it if you're using version control. Keep `config.example.json` as the template instead.

## Usage

Double-click `Sync-Azahar.bat` to launch the script with the interactive menu. This opens a PowerShell window and keeps it open afterwards so you can read the summary.

Alternatively, run the script directly from PowerShell:

```powershell
.\Sync-Azahar.ps1
```

Or skip the menu and force a mode directly:

```powershell
.\Sync-Azahar.ps1 -Mode Push   # back up: local PC -> drive
.\Sync-Azahar.ps1 -Mode Pull   # restore: drive -> local PC
```

## How it works

- **Push**: copies your local Azahar folder to the drive.
- **Pull**: copies the drive's contents back to your local Azahar folder (asks for `y/n` confirmation first, since it overwrites local data).
- After each run, the script writes a small `sync-info.json` on the drive recording which PC and user last synced and when. The next time you (or another PC) run the script, this is shown to you before you choose an action — so you know if you're about to overwrite something newer.
- Copying is handled by `robocopy` in mirror mode (`/MIR`), so only new or modified files are transferred, and files deleted on the source side are also removed on the destination.

## Notes

- If robocopy produces no output at all when it should, it usually means the drive path wasn't actually accessible when the script ran (common with on-demand/virtual cloud drives that haven't finished mounting) — the script will flag this explicitly rather than silently reporting success.
- `sync-info.json` and `sync-log.txt` are excluded from the mirrored copy, so they're never overwritten by the sync itself.
