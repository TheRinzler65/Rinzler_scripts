<#
.SYNOPSIS
    Syncs the Azahar user folder (nand, sdmc, cheats, load) between this PC and an external drive.

.DESCRIPTION
    Interactive menu: Backup (Push) or Restore (Pull).
    Shows which PC and when the last sync happened before letting you choose.
    Paths are read from config.json (see config.example.json).

.EXAMPLE
    .\Sync-Azahar.ps1
    (then choose 1 or 2 in the menu)

    .\Sync-Azahar.ps1 -Mode Push   # skip the menu and force a mode directly
#>

param(
    [ValidateSet("Push", "Pull")]
    [string]$Mode,

    [string]$ConfigPath = (Join-Path $PSScriptRoot "config.json")
)

$ErrorActionPreference = "Stop"

if ($PSVersionTable.PSVersion.Major -lt 6) {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    $OutputEncoding = [System.Text.Encoding]::UTF8
}

if (-not (Test-Path $ConfigPath)) {
    Write-Host "Config file not found: $ConfigPath" -ForegroundColor Red
    Write-Host "Copy config.example.json to config.json and fill in your paths." -ForegroundColor Yellow
    exit 1
}

try {
    $Config = Get-Content $ConfigPath -Raw | ConvertFrom-Json
}
catch {
    Write-Host "Invalid config in $ConfigPath : $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

$LocalAzaharPath = [System.Environment]::ExpandEnvironmentVariables($Config.LocalAzaharPath)
$DrivePath = [System.Environment]::ExpandEnvironmentVariables($Config.DrivePath)

if (-not $LocalAzaharPath -or -not $DrivePath) {
    Write-Host "Incomplete config: LocalAzaharPath and DrivePath are required in $ConfigPath" -ForegroundColor Red
    exit 1
}

$MetaFileName = "sync-info.json"
$LogFileName = "sync-log.txt"
$LogFilePath = Join-Path $PSScriptRoot $LogFileName

$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

function Write-Log($msg) {
    $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $msg"
    [System.IO.File]::AppendAllText($LogFilePath, "$line`r`n", $Utf8NoBom)
}

function Write-Step($msg)  { Write-Host "`n==> $msg" -ForegroundColor Cyan; Write-Log "STEP: $msg" }
function Write-Ok($msg)    { Write-Host "    OK: $msg" -ForegroundColor Green; Write-Log "OK: $msg" }
function Write-Warn2($msg) { Write-Host "    WARNING: $msg" -ForegroundColor Yellow; Write-Log "WARNING: $msg" }
function Write-Err2($msg)  { Write-Host "    ERROR: $msg" -ForegroundColor Red; Write-Log "ERROR: $msg" }

function Get-FolderSizeGB {
    param([string]$Path)
    if (-not (Test-Path $Path)) { return 0 }
    $bytes = (Get-ChildItem $Path -Recurse -File -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
    if (-not $bytes) { return 0 }
    return [math]::Round($bytes / 1GB, 2)
}

function Get-FreeSpaceGB {
    param([string]$Path)
    $existingPath = $Path
    while ($existingPath -and -not (Test-Path $existingPath)) {
        $existingPath = Split-Path $existingPath -Parent
    }
    if (-not $existingPath) { return $null }
    $drive = (Get-Item $existingPath -ErrorAction SilentlyContinue).PSDrive
    if ($drive -and $null -ne $drive.Free) {
        return [math]::Round($drive.Free / 1GB, 2)
    }
    return $null
}

Write-Log "===== New session ====="

function Get-SyncInfo {
    $metaPath = Join-Path $DrivePath $MetaFileName
    if (Test-Path $metaPath) {
        try {
            return Get-Content $metaPath -Raw | ConvertFrom-Json
        }
        catch {
            return $null
        }
    }
    return $null
}

function Set-SyncInfo {
    param([string]$Action)
    $metaPath = Join-Path $DrivePath $MetaFileName
    $info = [PSCustomObject]@{
        PcName    = $env:COMPUTERNAME
        UserName  = $env:USERNAME
        Action    = $Action
        DateTime  = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    }
    $info | ConvertTo-Json | Set-Content -Path $metaPath -Encoding UTF8
}

function Show-SyncStatus {
    Write-Step "Last known sync on the drive"
    if (-not (Test-Path $DrivePath)) {
        Write-Warn2 "No sync found on the drive (first run?)."
        return
    }
    $info = Get-SyncInfo
    if ($null -eq $info) {
        Write-Warn2 "No sync history found on the drive."
    }
    else {
        $verb = if ($info.Action -eq "Push") { "backed up from" } else { "restored to" }
        Write-Host "    Last action: $verb " -NoNewline
        Write-Host "$($info.PcName)" -ForegroundColor Magenta -NoNewline
        Write-Host " (user $($info.UserName)) on $($info.DateTime)"

        if ($info.PcName -eq $env:COMPUTERNAME) {
            Write-Ok "That was already this PC."
        }
        else {
            Write-Warn2 "That was a DIFFERENT PC ($($info.PcName)). Remember to Pull before playing if you've played there since."
        }
    }
}

if (-not $Mode) {
    Write-Host "=====================================" -ForegroundColor Cyan
    Write-Host "   Azahar Sync - $env:COMPUTERNAME" -ForegroundColor Cyan
    Write-Host "=====================================" -ForegroundColor Cyan

    Show-SyncStatus

    Write-Host "`nWhat do you want to do?"
    Write-Host "  [1] Backup (Push)   : Local PC --> Drive"
    Write-Host "  [2] Restore (Pull)  : Drive --> Local PC"
    Write-Host "  [3] Quit"
    $choice = Read-Host "`nYour choice"

    switch ($choice) {
        "1" { $Mode = "Push" }
        "2" { $Mode = "Pull" }
        default {
            Write-Host "Cancelled." -ForegroundColor Yellow
            exit 0
        }
    }
}

Write-Step "Checking that Azahar is not open"
$proc = Get-Process -Name "azahar" -ErrorAction SilentlyContinue
if ($proc) {
    Write-Err2 "Azahar is currently running (PID $($proc.Id)). Close it before syncing to avoid any corruption."
    exit 1
}
Write-Ok "Azahar is not running."

if ($Mode -eq "Push") {
    $Source = $LocalAzaharPath
    $Destination = $DrivePath
    Write-Step "PUSH mode (Backup): $Source  -->  $Destination"
}
else {
    $Source = $DrivePath
    $Destination = $LocalAzaharPath
    Write-Step "PULL mode (Restore): $Source  -->  $Destination"

    $info = Get-SyncInfo
    if ($info -and $info.PcName -eq $env:COMPUTERNAME -and $info.Action -eq "Push") {
        Write-Warn2 "The last sync already came from THIS PC. A Pull probably won't change anything."
    }
    $confirm = Read-Host "Confirm the Pull? This will overwrite local data (y/n)"
    if ($confirm -ne "y") {
        Write-Host "Cancelled." -ForegroundColor Yellow
        exit 0
    }
}

if (-not (Test-Path $Source)) {
    Write-Err2 "Source folder '$Source' does not exist. Check the paths in $ConfigPath."
    exit 1
}

Write-Step "Checking size and available disk space"
$sourceSizeGB = Get-FolderSizeGB -Path $Source
$freeSpaceGB = Get-FreeSpaceGB -Path (Split-Path $Destination -Parent)

Write-Host "    Total source size : $sourceSizeGB GB"
if ($null -ne $freeSpaceGB) {
    Write-Host "    Available space   : $freeSpaceGB GB"
    if ($freeSpaceGB -lt $sourceSizeGB) {
        Write-Warn2 "Available space ($freeSpaceGB GB) is lower than the total source size ($sourceSizeGB GB). Since robocopy only copies new/modified files, it will likely be fine if the destination already has most of the files. Still worth keeping an eye on."
    }
    else {
        Write-Ok "Enough disk space."
    }
}
else {
    Write-Warn2 "Could not determine available disk space (network/cloud drive?). Continuing anyway."
}

if (-not (Test-Path $Destination)) {
    Write-Warn2 "Destination '$Destination' not found, it will be created (first sync)."
    New-Item -ItemType Directory -Path $Destination -Force | Out-Null
}

Write-Step "Copying (this can take a while depending on the size of installed games)"

$totalStart = Get-Date
$hadErrors = $false

Write-Host "    Syncing the full Azahar folder (source: $sourceSizeGB GB)..." -ForegroundColor White
$robocopyOutput = & robocopy $Source $Destination /MIR /R:2 /W:5 /MT:8 /NFL /NDL /NJH /XF "$MetaFileName" "$LogFileName" 2>&1
$rc = $LASTEXITCODE

Write-Log "DEBUG: raw robocopy return code = $rc"
Write-Log "DEBUG: number of output lines = $(if ($robocopyOutput) { $robocopyOutput.Count } else { 0 })"

if (-not $robocopyOutput -or $robocopyOutput.Count -eq 0) {
    Write-Err2 "Robocopy produced NO output at all (return code $rc). This is not normal, even for a sync with nothing to do."
    Write-Err2 "Check that both paths are actually accessible RIGHT NOW (open them in File Explorer):"
    Write-Err2 "    Source      : $Source"
    Write-Err2 "    Destination : $Destination"
    Write-Warn2 "Likely cause: Proton Drive wasn't mounted/synced yet when the script ran (on-demand virtual drive), or robocopy was blocked (antivirus, permissions)."
    Write-Warn2 "To diagnose manually, open a PowerShell prompt and run directly:"
    Write-Warn2 "    robocopy `"$Source`" `"$Destination`" /L /E"
    Write-Warn2 "(/L does a dry run without copying or deleting anything, /E just lists what would be done)"
    $hadErrors = $true
}
else {
    $robocopyOutput | ForEach-Object {
        if ($_ -match '\d+%') {
            Write-Host "`r    $_" -NoNewline
        }
    }
    Write-Host ""
}

$summaryLines = $robocopyOutput | Where-Object { $_ -match '^\s*(Dirs|Files|Bytes|Times|R[ée]p|Fichiers|Octets|Heures)\s*:' }
if ($summaryLines) {
    Write-Log "ROBOCOPY SUMMARY:"
    foreach ($line in $summaryLines) {
        Write-Log "    $($line.Trim())"
    }
}
else {
    Write-Warn2 "Could not retrieve the robocopy summary from the output (nothing to parse)."
    Write-Log "RAW ROBOCOPY OUTPUT (for diagnostics):"
    $i = 0
    foreach ($line in $robocopyOutput) {
        Write-Log "    [$i] $line"
        $i++
    }
}

$filesCopied = $null
$filesTotal = $null
$filesLine = $summaryLines | Where-Object { $_ -match '^\s*(Files|Fichiers)\s*:' }
if ($filesLine -and ($filesLine -match '^\s*(?:Files|Fichiers)\s*:\s*(\d+)\s+(\d+)')) {
    $filesTotal = [int]$Matches[1]
    $filesCopied = [int]$Matches[2]
}

if (-not $hadErrors) {
    if ($rc -ge 8) {
        Write-Err2 "Robocopy error (code $rc)"
        $hadErrors = $true
    }
    else {
        Write-Ok "Azahar folder synced."
        if ($null -ne $filesTotal -and $filesTotal -eq 0 -and $sourceSizeGB -gt 0) {
            Write-Warn2 "0 files scanned even though the source is $sourceSizeGB GB. Check that the drive is properly mounted and accessible (on-demand Proton Drive?) before trusting this sync."
        }
        elseif ($null -ne $filesCopied) {
            if ($filesCopied -eq 0) {
                Write-Ok "Everything was already up to date ($filesTotal file(s) compared, no changes)."
            }
            else {
                Write-Ok "$filesCopied file(s) out of $filesTotal new/modified transferred."
            }
        }
    }
}

$totalDuration = (Get-Date) - $totalStart

Set-SyncInfo -Action $Mode

Write-Step "Summary"
if ($hadErrors) {
    Write-Err2 "The sync finished WITH errors. Check the folders involved before playing."
}
else {
    Write-Ok "Sync completed with no errors in $([math]::Round($totalDuration.TotalSeconds, 1))s."
}
Write-Host "    Source      : $Source"
Write-Host "    Destination : $Destination"
Write-Host "    PC          : $env:COMPUTERNAME"
Write-Host "    Log         : $LogFilePath"
Write-Host ""

Write-Log "===== End of session (mode $Mode, source $sourceSizeGB GB, $([math]::Round($totalDuration.TotalSeconds, 1))s, errors=$hadErrors) ====="
