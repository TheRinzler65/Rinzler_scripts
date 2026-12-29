<#
.SYNOPSIS
    NPS-Logs.ps1 - Journal RADIUS/802.1X en temps reel depuis les logs NPS (IN*.log).

.DESCRIPTION
    - Fenetre Windows Forms (DataGridView + Timer) avec actualisation automatique (remplace Out-GridView).
    - Lit automatiquement les 2 derniers fichiers IN*.log dans C:\Windows\system32\LogFiles
      (bascule toute seule sur un nouveau fichier ex. IN2701.log sans perdre l'historique recent).
    - Ne lit que les nouvelles lignes completes ajoutees au fichier (rapide, fluide, compatible PS 5.1 et 7+).
    - Trie automatiquement du plus recent au plus vieux.
    - Complete les lignes OK / REFUS / Suivi avec l'utilisateur, la MAC, le port, le VLAN et la strategie via Class.
    - Style Windows natif simple (colonnes essentielles en premier, couleur uniquement sur le texte du statut).
    - Barre de recherche instantanee, case "Refus uniquement", Pause auto et Actualiser.
#>

$DossierLogs        = "C:\Windows\system32\LogFiles"
$IntervalleSecondes = 3

# --- Chargement des composants Windows (.NET inclus dans Windows) ---
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Data

[System.Windows.Forms.Application]::EnableVisualStyles()

# --- Traductions simples en francais ---
$PacketTypes = @{
    "1"  = "Demande"
    "2"  = "OK (Accept)"
    "3"  = "REFUS (Reject)"
    "4"  = "Suivi (Acct)"
    "5"  = "Reponse Suivi"
    "11" = "Defi EAP"
}

$AcctTypes = @{
    "1" = "Debut (Start)"
    "2" = "Fin (Stop)"
    "3" = "En cours (Interim)"
    "7" = "Acct-On"
    "8" = "Acct-Off"
}

$TerminateCauses = @{
    "1"  = "Deconnexion client"
    "2"  = "Lien coupe"
    "3"  = "Service indisponible"
    "4"  = "Temps max atteint"
    "5"  = "Inactif"
    "6"  = "Reset admin / reauth"
    "7"  = "Redemarrage admin"
    "10" = "Erreur port"
    "11" = "Redemarrage equipement"
    "15" = "Demande equipement"
}

$MediaTypes = @{
    "5"  = "VPN"
    "15" = "Ethernet"
    "18" = "DSL"
    "19" = "Wi-Fi"
}

$ReasonCodes = @{
    "0"  = "Succes"
    "1"  = "Erreur interne NPS"
    "2"  = "Acces refuse (generique)"
    "3"  = "Requete RADIUS abimee"
    "4"  = "Catalogue global AD coupe"
    "5"  = "Domaine AD injoignable"
    "6"  = "Serveur indisponible"
    "7"  = "Domaine inexistant"
    "8"  = "Compte ou PC inexistant"
    "16" = "Mauvais identifiants ou badge"
    "17" = "Echec changement mot de passe"
    "18" = "Methode auth non supportee"
    "22" = "EAP impossible (badge serveur NPS / AD)"
    "23" = "Erreur EAP (badge client / CA / CRL / heure)"
    "32" = "Comptes locaux uniquement"
    "33" = "Mot de passe expire"
    "34" = "Compte ou PC desactive"
    "35" = "Compte expire"
    "36" = "Compte verrouille"
    "37" = "Hors horaires AD"
    "38" = "Restriction de compte AD"
    "48" = "Aucune strategie NPS ne correspond"
    "49" = "Aucune strategie de demande (CRP)"
    "64" = "Acces refuse sur la fiche AD (Appel entrant)"
    "65" = "Refuse par la strategie reseau"
    "66" = "Methode EAP non autorisee par la strategie"
    "69" = "Hors horaires de la strategie NPS"
    "70" = "Parametres IP / appel entrant invalides"
}

$CsvHeaders = 0..79 | ForEach-Object { "C$_" }

function Get-AnsiEncoding {
    try { return [System.Text.Encoding]::GetEncoding(1252) }
    catch { return [System.Text.Encoding]::Default }
}

function Test-HasNonAsciiByte {
    param([byte[]]$Buffer, [int]$StartIndex, [int]$Length)
    $end = $StartIndex + $Length
    for ($i = $StartIndex; $i -lt $end; $i++) {
        if ($Buffer[$i] -ge 0x80) { return $true }
    }
    return $false
}

function Decode-LogBytes {
    param(
        [byte[]]$Buffer,
        [int]$StartIndex,
        [int]$Length,
        [hashtable]$FileState
    )
    if ($Length -le 0) { return "" }

    $offset = $StartIndex
    $count  = $Length

    if ($FileState.Offset -eq 0 -and $StartIndex -eq 0 -and $count -ge 3 -and $Buffer[0] -eq 0xEF -and $Buffer[1] -eq 0xBB -and $Buffer[2] -eq 0xBF) {
        $FileState.Encoding = New-Object System.Text.UTF8Encoding($false)
        $offset = 3
        $count  = $count - 3
        if ($count -le 0) { return "" }
    }

    if ($FileState.Encoding) {
        return $FileState.Encoding.GetString($Buffer, $offset, $count)
    }

    # Si le bloc contient des accents (> 127), detecte UTF-8 strict sinon bascule en Windows-1252
    if (Test-HasNonAsciiByte -Buffer $Buffer -StartIndex $offset -Length $count) {
        try {
            $strictUtf8 = New-Object System.Text.UTF8Encoding($false, $true)
            $decoded = $strictUtf8.GetString($Buffer, $offset, $count)
            $FileState.Encoding = $strictUtf8
            return $decoded
        }
        catch {
            $ansi = Get-AnsiEncoding
            $FileState.Encoding = $ansi
            return $ansi.GetString($Buffer, $offset, $count)
        }
    }

    return [System.Text.Encoding]::ASCII.GetString($Buffer, $offset, $count)
}

function Read-NewCompleteLines {
    param(
        [string]$FilePath,
        [hashtable]$FileState
    )
    $fs = $null
    try {
        $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $len = [long]$fs.Length

        # Si le fichier a ete vide ou recree plus petit, demande une relecture complete
        if ($len -lt [long]$FileState.Offset) {
            return @{ Reset = $true; Lines = @() }
        }

        if ($len -eq [long]$FileState.Offset) {
            return @{ Reset = $false; Lines = @() }
        }

        $toReadLong = $len - [long]$FileState.Offset
        if ($toReadLong -gt [int]::MaxValue) {
            return @{ Reset = $true; Lines = @() }
        }

        $toRead = [int]$toReadLong
        $buffer = New-Object byte[] $toRead
        $null = $fs.Seek([long]$FileState.Offset, [System.IO.SeekOrigin]::Begin)

        $totalRead = 0
        while ($totalRead -lt $toRead) {
            $n = $fs.Read($buffer, $totalRead, $toRead - $totalRead)
            if ($n -le 0) { break }
            $totalRead += $n
        }

        if ($totalRead -le 0) {
            return @{ Reset = $false; Lines = @() }
        }

        # Ne lit que jusqu'au dernier saut de ligne (\n) pour eviter de couper une ligne en cours d'ecriture
        $lastLf = [Array]::LastIndexOf($buffer, [byte]10, $totalRead - 1, $totalRead)
        if ($lastLf -lt 0) {
            return @{ Reset = $false; Lines = @() }
        }

        $completeLen = $lastLf + 1
        $text = Decode-LogBytes -Buffer $buffer -StartIndex 0 -Length $completeLen -FileState $FileState
        $FileState.Offset = [long]$FileState.Offset + [long]$completeLen

        $lines = @($text -split "\r?\n" | Where-Object { $_ -and $_.Trim() -ne "" })
        return @{ Reset = $false; Lines = $lines }
    }
    finally {
        if ($fs) { $fs.Close() }
    }
}

function Format-Duration {
    param([string]$SecondsText)
    if ([string]::IsNullOrWhiteSpace($SecondsText)) { return "" }
    $sec = 0
    if (-not [int]::TryParse($SecondsText, [ref]$sec)) { return $SecondsText }
    if ($sec -lt 0) { $sec = 0 }
    $ts = [TimeSpan]::FromSeconds($sec)
    if ($ts.TotalDays -ge 1) {
        return "{0}j {1:D2}h {2:D2}m" -f [int][Math]::Floor($ts.TotalDays), $ts.Hours, $ts.Minutes
    }
    if ($ts.TotalHours -ge 1) {
        return "{0}h {1:D2}m {2:D2}s" -f [int][Math]::Floor($ts.TotalHours), $ts.Minutes, $ts.Seconds
    }
    if ($ts.TotalMinutes -ge 1) {
        return "{0}m {1:D2}s" -f $ts.Minutes, $ts.Seconds
    }
    return "{0}s" -f $ts.Seconds
}

function Format-Bytes {
    param([string]$BytesText)
    if ([string]::IsNullOrWhiteSpace($BytesText)) { return "" }
    $b = [double]0
    if (-not [double]::TryParse($BytesText, [ref]$b)) { return $BytesText }
    if ($b -ge 1GB) { return ("{0:N2} Go" -f ($b / 1GB)) }
    if ($b -ge 1MB) { return ("{0:N2} Mo" -f ($b / 1MB)) }
    if ($b -ge 1KB) { return ("{0:N1} Ko" -f ($b / 1KB)) }
    return ("{0:N0} o" -f $b)
}

function Format-Mac {
    param([string]$RawMac)
    if ([string]::IsNullOrWhiteSpace($RawMac)) { return "" }
    $hex = ($RawMac -replace "[^0-9A-Fa-f]", "").ToUpper()
    if ($hex.Length -eq 12) {
        return ($hex -replace "(.{2})(?=.)", '$1-')
    }
    return $RawMac.ToUpper()
}

function Parse-IasDate {
    param([string]$DateStr, [string]$TimeStr)
    if ([string]::IsNullOrWhiteSpace($DateStr)) { return $null }
    $combined = "$DateStr $TimeStr".Trim()
    $parsedDt = [datetime]::MinValue
    $styles   = [System.Globalization.DateTimeStyles]::None
    $enUS     = [System.Globalization.CultureInfo]::GetCultureInfo("en-US")
    $formats  = @("M/d/yyyy H:mm:ss", "MM/dd/yyyy HH:mm:ss", "M/d/yyyy HH:mm:ss", "yyyy-MM-dd HH:mm:ss")
    if ([datetime]::TryParseExact($combined, $formats, $enUS, $styles, [ref]$parsedDt)) { return $parsedDt }
    if ([datetime]::TryParse($combined, $enUS, $styles, [ref]$parsedDt)) { return $parsedDt }
    return $null
}

function Escape-RowFilterLike {
    param([string]$Value)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $Value.ToCharArray()) {
        if ($ch -eq [char]"'")     { $null = $sb.Append("''") }
        elseif ($ch -eq [char]"[") { $null = $sb.Append("[[]") }
        elseif ($ch -eq [char]"]") { $null = $sb.Append("[]]") }
        elseif ($ch -eq [char]"*") { $null = $sb.Append("[*]") }
        elseif ($ch -eq [char]"%") { $null = $sb.Append("[%]") }
        else                       { $null = $sb.Append($ch) }
    }
    return $sb.ToString()
}

# --- Etat en memoire ---
$script:AppState = @{
    FileSignature = ""
    FileNamesText = ""
    FileStates    = @{}
    ClassCache    = @{}
    Ordre         = [long]0
    NbOk          = 0
    NbRefus       = 0
    NbStart       = 0
    NbStop        = 0
    ColumnsSized  = $false
}

function Reset-ParserState {
    $script:AppState.FileStates = @{}
    $script:AppState.ClassCache = @{}
    $script:AppState.Ordre      = [long]0
    $script:AppState.NbOk       = 0
    $script:AppState.NbRefus    = 0
    $script:AppState.NbStart    = 0
    $script:AppState.NbStop     = 0
    $dataTable.Rows.Clear()
}

function Process-IasLines {
    param([string[]]$Lines)
    if (-not $Lines -or $Lines.Count -eq 0) { return 0 }

    $parsedRows = @($Lines | ConvertFrom-Csv -Header $CsvHeaders)
    $st = $script:AppState
    $ajoutes = 0

    $dataTable.BeginLoadData()
    try {
        foreach ($r in $parsedRows) {
            if (-not $r.C2 -or -not $r.C4) { continue }
            $st.Ordre++

            $pType    = [string]$r.C4
            $cls      = [string]$r.C26
            $userName = [string]$r.C5
            $fqdn     = [string]$r.C6
            $mac      = Format-Mac ([string]$r.C8)
            $port     = [string]$r.C13
            $clientIp = [string]$r.C15
            $clientNm = [string]$r.C16
            $mediaRaw = [string]$r.C19
            $policy   = [string]$r.C24
            $reasonNo = [string]$r.C25
            $eapType  = [string]$r.C30
            $acctRaw  = [string]$r.C31
            $inBytes  = [string]$r.C33
            $outBytes = [string]$r.C34
            $sessId   = [string]$r.C35
            $sessTime = [string]$r.C37
            $termRaw  = [string]$r.C40
            $tunType  = [string]$r.C44
            $vlanRaw  = [string]$r.C49

            # Memorise la demande (1) pour completer OK (2), REFUS (3) et Suivi (4)
            if ($pType -eq "1" -and $cls) {
                $st.ClassCache[$cls] = @{
                    User      = $userName
                    Fqdn      = $fqdn
                    Mac       = $mac
                    Port      = $port
                    Media     = $mediaRaw
                    Strategie = $policy
                    Vlan      = ""
                    Eap       = $eapType
                }
                continue
            }

            # Ignore les etapes intermediaires (Defi EAP = 11)
            if ($pType -eq "11") { continue }

            $parsedDate = Parse-IasDate -DateStr $r.C2 -TimeStr $r.C3
            $dateFr  = if ($parsedDate) { $parsedDate.ToString("dd/MM/yyyy HH:mm:ss") } else { "$($r.C2) $($r.C3)" }
            $dateTri = if ($parsedDate) { $parsedDate } else { [datetime]::MinValue }

            $vlanTxt = ""
            if ($vlanRaw) {
                if ($tunType -match "^13") { $vlanTxt = "VLAN $vlanRaw" } else { $vlanTxt = $vlanRaw }
            }

            if ($cls -and $st.ClassCache.ContainsKey($cls)) {
                $ctx = $st.ClassCache[$cls]
                if (-not $userName) { $userName = $ctx.User }
                if (-not $fqdn)     { $fqdn     = $ctx.Fqdn }
                if (-not $mac)      { $mac      = $ctx.Mac }
                if (-not $port)     { $port     = $ctx.Port }
                if (-not $mediaRaw) { $mediaRaw = $ctx.Media }
                if (-not $policy  -and $ctx.Strategie) { $policy  = $ctx.Strategie }
                if (-not $vlanTxt -and $ctx.Vlan)      { $vlanTxt = $ctx.Vlan }
                if (-not $eapType -and $ctx.Eap)       { $eapType = $ctx.Eap }

                if ($pType -eq "2") {
                    if ($policy)  { $ctx.Strategie = $policy }
                    if ($vlanTxt) { $ctx.Vlan      = $vlanTxt }
                    if ($eapType) { $ctx.Eap       = $eapType }
                }
            }
            elseif ($pType -eq "2" -and $cls) {
                $st.ClassCache[$cls] = @{
                    User      = $userName
                    Fqdn      = $fqdn
                    Mac       = $mac
                    Port      = $port
                    Media     = $mediaRaw
                    Strategie = $policy
                    Vlan      = $vlanTxt
                    Eap       = $eapType
                }
            }

            if (-not $userName -and $fqdn) {
                $userName = ($fqdn -split "/")[-1]
            }

            if ($pType -eq "4") {
                $acctTxt = if ($AcctTypes.ContainsKey($acctRaw)) { $AcctTypes[$acctRaw] } else { "Code $acctRaw" }
                $typeLabel = "Suivi: $acctTxt"
                if ($acctRaw -eq "1") { $st.NbStart++ }
                elseif ($acctRaw -eq "2") { $st.NbStop++ }
            }
            else {
                $typeLabel = if ($PacketTypes.ContainsKey($pType)) { $PacketTypes[$pType] } else { "Code $pType" }
                if ($pType -eq "2") { $st.NbOk++ }
                elseif ($pType -eq "3") { $st.NbRefus++ }
            }

            $mediaLabel = if ($MediaTypes.ContainsKey($mediaRaw)) { $MediaTypes[$mediaRaw] } else { $mediaRaw }

            $reasonLabel = ""
            if ($pType -ne "4" -and $reasonNo -ne "" -and $reasonNo -ne "0") {
                $txt = if ($ReasonCodes.ContainsKey($reasonNo)) { $ReasonCodes[$reasonNo] } else { "Voir Event Viewer" }
                $reasonLabel = "$reasonNo - $txt"
            }
            elseif ($pType -eq "2") {
                $reasonLabel = "OK"
            }

            $termLabel = if ($TerminateCauses.ContainsKey($termRaw)) { $TerminateCauses[$termRaw] } else { $termRaw }

            $dr = $dataTable.NewRow()
            $dr["DateTri"]       = $dateTri
            $dr["Ordre"]         = $st.Ordre
            $dr["DateHeure"]     = $dateFr
            $dr["Resultat"]      = $typeLabel
            $dr["Equipement"]    = $clientNm
            $dr["Media"]         = $mediaLabel
            $dr["Port"]          = $port
            $dr["UtilisateurPC"] = $userName
            $dr["MAC"]           = $mac
            $dr["Strategie"]     = $policy
            $dr["Raison"]        = $reasonLabel
            $dr["VLAN"]          = $vlanTxt
            $dr["Duree"]         = (Format-Duration $sessTime)
            $dr["Recu"]          = (Format-Bytes $inBytes)
            $dr["Envoye"]        = (Format-Bytes $outBytes)
            $dr["CauseFin"]      = $termLabel
            $dr["MethodeEAP"]    = $eapType
            $dr["IPEquipement"]  = $clientIp
            $dr["SessionID"]     = $sessId
            $dataTable.Rows.Add($dr)
            $ajoutes++
        }
        $dataTable.AcceptChanges()
    }
    finally {
        $dataTable.EndLoadData()
    }

    return $ajoutes
}

function Apply-SearchFilter {
    try {
        $conditions = @()

        if ($chkRefusSeuls.Checked) {
            $conditions += "([Resultat] LIKE 'REFUS%')"
        }

        $q = $txtFilter.Text.Trim()
        if (-not [string]::IsNullOrEmpty($q)) {
            $esc = Escape-RowFilterLike $q
            $cols = @("DateHeure", "Resultat", "Equipement", "Media", "Port", "UtilisateurPC", "MAC", "Strategie", "Raison", "VLAN", "CauseFin", "MethodeEAP", "IPEquipement", "SessionID")
            $orParts = @($cols | ForEach-Object { "[$_] LIKE '%$esc%'" })
            $conditions += "(" + ($orParts -join " OR ") + ")"
        }

        $dataTable.DefaultView.RowFilter = ($conditions -join " AND ")
    }
    catch {
        $dataTable.DefaultView.RowFilter = ""
    }
}

function Update-StatsHeader {
    $st = $script:AppState
    $lblStats.Text = ("OK : {0}   |   REFUS : {1}   |   Start : {2}   |   Stop : {3}   |   Total affiche : {4}" -f $st.NbOk, $st.NbRefus, $st.NbStart, $st.NbStop, $dataTable.DefaultView.Count)
    $form.Text = "NPS-Logs - $($st.FileNamesText) - $($dataTable.Rows.Count) lignes"
}

function Update-Monitor {
    param([switch]$ForceFullReload)
    $wasTimerEnabled = $false
    if ($timer) {
        $wasTimerEnabled = $timer.Enabled
        if ($wasTimerEnabled) { $timer.Stop() }
    }
    try {
        $fichiers = @(
            Get-ChildItem -Path (Join-Path $DossierLogs "IN*.log") -File -ErrorAction SilentlyContinue |
                Sort-Object LastWriteTime, Name |
                Select-Object -Last 2
        )

        if ($fichiers.Count -eq 0) {
            $lblStatus.Text = "Aucun fichier IN*.log trouve dans $DossierLogs (lancez PowerShell en administrateur)."
            $lblStatus.ForeColor = [System.Drawing.Color]::Firebrick
            return
        }

        $signature = ($fichiers | ForEach-Object { $_.FullName }) -join "|"
        $st = $script:AppState
        $st.FileNamesText = ($fichiers.Name -join ", ")

        # Si nouveau fichier detecte (ex. IN2701.log) ou clic sur Actualiser : relecture complete
        if ($ForceFullReload -or $signature -ne $st.FileSignature) {
            Reset-ParserState
            $st.FileSignature = $signature
        }

        $besoinReset = $false
        $nbNouveaux  = 0

        foreach ($f in $fichiers) {
            if (-not $st.FileStates.ContainsKey($f.FullName)) {
                $st.FileStates[$f.FullName] = @{ Offset = [long]0; Encoding = $null }
            }
            $res = Read-NewCompleteLines -FilePath $f.FullName -FileState $st.FileStates[$f.FullName]
            if ($res.Reset) {
                $besoinReset = $true
                break
            }
            if ($res.Lines.Count -gt 0) {
                $nbNouveaux += (Process-IasLines -Lines $res.Lines)
            }
        }

        if ($besoinReset) {
            Reset-ParserState
            foreach ($f in $fichiers) {
                $st.FileStates[$f.FullName] = @{ Offset = [long]0; Encoding = $null }
                $res = Read-NewCompleteLines -FilePath $f.FullName -FileState $st.FileStates[$f.FullName]
                if ($res.Lines.Count -gt 0) {
                    $nbNouveaux += (Process-IasLines -Lines $res.Lines)
                }
            }
        }

        if (-not $st.ColumnsSized -and $dataTable.Rows.Count -gt 0) {
            $grid.AutoResizeColumns([System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells)
            foreach ($col in $grid.Columns) {
                if (-not $col.Visible) { continue }
                if ($col.Width -gt 220) { $col.Width = 220 }
                if ($col.Width -lt 58)  { $col.Width = 58 }
            }
            $st.ColumnsSized = $true
        }

        Update-StatsHeader

        $etatTxt = if ($chkPause.Checked) { "PAUSE" } else { "Auto : ${IntervalleSecondes}s" }
        $infoMaj = if ($nbNouveaux -gt 0) { "+$nbNouveaux entree(s)" } elseif ($ForceFullReload) { "relecture terminee" } else { "a jour" }
        $lblStatus.Text = ("Fichier(s) : {0}   |   Derniere verif : {1} ({2})   |   {3}" -f $st.FileNamesText, (Get-Date).ToString("HH:mm:ss"), $infoMaj, $etatTxt)
        $lblStatus.ForeColor = [System.Drawing.SystemColors]::ControlText
    }
    catch {
        $lblStatus.Text = "Erreur de lecture : $($_.Exception.Message)"
        $lblStatus.ForeColor = [System.Drawing.Color]::Firebrick
    }
    finally {
        if ($wasTimerEnabled -and $timer -and $form -and -not $form.IsDisposed) {
            $timer.Start()
        }
    }
}

# --- Table de donnees ---
$dataTable = New-Object System.Data.DataTable
$null = $dataTable.Columns.Add("UtilisateurPC", [string])
$null = $dataTable.Columns.Add("Resultat",      [string])
$null = $dataTable.Columns.Add("DateHeure",     [string])
$null = $dataTable.Columns.Add("Equipement",    [string])
$null = $dataTable.Columns.Add("Media",         [string])
$null = $dataTable.Columns.Add("VLAN",          [string])
$null = $dataTable.Columns.Add("Strategie",     [string])
$null = $dataTable.Columns.Add("Recu",          [string])
$null = $dataTable.Columns.Add("Envoye",        [string])
$null = $dataTable.Columns.Add("IPEquipement",  [string])
$null = $dataTable.Columns.Add("SessionID",     [string])
$null = $dataTable.Columns.Add("Raison",        [string])
$null = $dataTable.Columns.Add("Duree",         [string])
$null = $dataTable.Columns.Add("Port",          [string])
$null = $dataTable.Columns.Add("MAC",           [string])
$null = $dataTable.Columns.Add("CauseFin",      [string])
$null = $dataTable.Columns.Add("MethodeEAP",    [string])
# Colonnes internes placees a la fin (non affichees)
$null = $dataTable.Columns.Add("DateTri",       [datetime])
$null = $dataTable.Columns.Add("Ordre",         [long])
$dataTable.DefaultView.Sort = "DateTri DESC, Ordre DESC"

# --- Interface Windows simple (style natif sobre) ---
$form = New-Object System.Windows.Forms.Form
$form.Text = "NPS-Logs"
$form.Size = New-Object System.Drawing.Size(1360, 680)
$form.MinimumSize = New-Object System.Drawing.Size(900, 420)
$form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

# Barre du haut
$topPanel = New-Object System.Windows.Forms.Panel
$topPanel.Dock = [System.Windows.Forms.DockStyle]::Top
$topPanel.Height = 62
$topPanel.BackColor = [System.Drawing.SystemColors]::Control

$lblStats = New-Object System.Windows.Forms.Label
$lblStats.Location = New-Object System.Drawing.Point(10, 8)
$lblStats.Size = New-Object System.Drawing.Size(900, 18)
$lblStats.ForeColor = [System.Drawing.SystemColors]::ControlText
$lblStats.Text = "Chargement..."

$lblFilter = New-Object System.Windows.Forms.Label
$lblFilter.Location = New-Object System.Drawing.Point(10, 34)
$lblFilter.Size = New-Object System.Drawing.Size(55, 20)
$lblFilter.Text = "Filtrer :"

$txtFilter = New-Object System.Windows.Forms.TextBox
$txtFilter.Location = New-Object System.Drawing.Point(65, 31)
$txtFilter.Size = New-Object System.Drawing.Size(280, 22)

$chkRefusSeuls = New-Object System.Windows.Forms.CheckBox
$chkRefusSeuls.Location = New-Object System.Drawing.Point(360, 31)
$chkRefusSeuls.Size = New-Object System.Drawing.Size(150, 22)
$chkRefusSeuls.Text = "Refus uniquement"
$chkRefusSeuls.Checked = $false

$chkPause = New-Object System.Windows.Forms.CheckBox
$chkPause.Location = New-Object System.Drawing.Point(520, 31)
$chkPause.Size = New-Object System.Drawing.Size(90, 22)
$chkPause.Text = "Pause"
$chkPause.Checked = $false

$btnRefresh = New-Object System.Windows.Forms.Button
$btnRefresh.Location = New-Object System.Drawing.Point(620, 29)
$btnRefresh.Size = New-Object System.Drawing.Size(95, 25)
$btnRefresh.Text = "Actualiser"

$topPanel.Controls.AddRange(@($lblStats, $lblFilter, $txtFilter, $chkRefusSeuls, $chkPause, $btnRefresh))

# Barre du bas
$bottomPanel = New-Object System.Windows.Forms.Panel
$bottomPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
$bottomPanel.Height = 24
$bottomPanel.BackColor = [System.Drawing.SystemColors]::Control

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Dock = [System.Windows.Forms.DockStyle]::Fill
$lblStatus.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
$lblStatus.Padding = New-Object System.Windows.Forms.Padding(8, 0, 8, 0)
$lblStatus.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
$lblStatus.ForeColor = [System.Drawing.SystemColors]::ControlText
$lblStatus.Text = "Initialisation..."
$bottomPanel.Controls.Add($lblStatus)

# Tableau principal (style Windows par defaut)
$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock = [System.Windows.Forms.DockStyle]::Fill
$grid.ReadOnly = $true
$grid.AllowUserToAddRows = $false
$grid.AllowUserToDeleteRows = $false
$grid.AllowUserToResizeRows = $false
$grid.MultiSelect = $true
$grid.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
$grid.RowHeadersVisible = $false
$grid.BackgroundColor = [System.Drawing.SystemColors]::Window
$grid.BorderStyle = [System.Windows.Forms.BorderStyle]::Fixed3D
$grid.CellBorderStyle = [System.Windows.Forms.DataGridViewCellBorderStyle]::Single
$grid.GridColor = [System.Drawing.Color]::FromArgb(224, 224, 224)
$grid.EnableHeadersVisualStyles = $true
$grid.RowTemplate.Height = 22
$grid.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::EnableWithAutoHeaderText

# Double-buffering pour supprimer le scintillement
try {
    $prop = $grid.GetType().GetProperty("DoubleBuffered", [System.Reflection.BindingFlags]::Instance -bor [System.Reflection.BindingFlags]::NonPublic)
    if ($prop) { $prop.SetValue($grid, $true, $null) }
}
catch { }

# Colonnes explicites : garantit l'ordre exact et masque DateTri / Ordre
$grid.AutoGenerateColumns = $false
$colonnesAffichees = @(
    @{ Prop = "UtilisateurPC"; Titre = "Utilisateur / PC" }
    @{ Prop = "Resultat";      Titre = "Statut" }
    @{ Prop = "DateHeure";     Titre = "Date / Heure" }
    @{ Prop = "Equipement";    Titre = "Equipement" }
    @{ Prop = "Media";         Titre = "Media" }
    @{ Prop = "VLAN";          Titre = "VLAN" }
    @{ Prop = "Strategie";     Titre = "Strategie" }
    @{ Prop = "Recu";          Titre = "Recu" }
    @{ Prop = "Envoye";        Titre = "Envoye" }
    @{ Prop = "IPEquipement";  Titre = "IP equipement" }
    @{ Prop = "SessionID";     Titre = "Session ID" }
    @{ Prop = "Raison";        Titre = "Raison" }
    @{ Prop = "Duree";         Titre = "Duree" }
    @{ Prop = "Port";          Titre = "Port" }
    @{ Prop = "MAC";           Titre = "MAC" }
    @{ Prop = "CauseFin";      Titre = "Cause fin" }
    @{ Prop = "MethodeEAP";    Titre = "Methode EAP" }
)
foreach ($def in $colonnesAffichees) {
    $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $c.Name             = $def.Prop
    $c.DataPropertyName = $def.Prop
    $c.HeaderText       = $def.Titre
    $c.ReadOnly         = $true
    $null = $grid.Columns.Add($c)
}

$grid.DataSource = $dataTable.DefaultView

# Couleur discrete uniquement sur le texte de la colonne Statut
$colorOkFg    = [System.Drawing.Color]::DarkGreen
$colorRefusFg = [System.Drawing.Color]::Firebrick
$colorStartFg = [System.Drawing.Color]::FromArgb(0, 75, 160)
$colorStopFg  = [System.Drawing.Color]::DimGray
$fontBold     = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)

$grid.Add_CellFormatting({
    param($sender, $e)
    if ($e.RowIndex -lt 0 -or $e.RowIndex -ge $grid.Rows.Count) { return }
    if (-not $grid.Columns.Contains("Resultat")) { return }
    if ($grid.Columns[$e.ColumnIndex].Name -ne "Resultat") { return }
    $resObj = $grid.Rows[$e.RowIndex].Cells["Resultat"].Value
    if ($null -eq $resObj -or $resObj -is [System.DBNull]) { return }
    $resVal = [string]$resObj

    if ($resVal -eq "OK (Accept)") {
        $e.CellStyle.ForeColor = $colorOkFg
        $e.CellStyle.Font = $fontBold
    }
    elseif ($resVal -eq "REFUS (Reject)") {
        $e.CellStyle.ForeColor = $colorRefusFg
        $e.CellStyle.Font = $fontBold
    }
    elseif ($resVal -like "*Start*") {
        $e.CellStyle.ForeColor = $colorStartFg
    }
    elseif ($resVal -like "*Stop*") {
        $e.CellStyle.ForeColor = $colorStopFg
    }
})

$form.Controls.Add($grid)
$form.Controls.Add($topPanel)
$form.Controls.Add($bottomPanel)

# --- Evenements ---
$txtFilter.Add_TextChanged({ Apply-SearchFilter; Update-StatsHeader })
$chkRefusSeuls.Add_CheckedChanged({ Apply-SearchFilter; Update-StatsHeader })
$btnRefresh.Add_Click({ Update-Monitor -ForceFullReload })

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = [Math]::Max(1, $IntervalleSecondes) * 1000
$timer.Add_Tick({
    if (-not $chkPause.Checked) {
        Update-Monitor
    }
})

$form.Add_Shown({
    Update-Monitor -ForceFullReload
    $timer.Start()
})

$form.Add_FormClosing({
    $timer.Stop()
    $timer.Dispose()
    $fontBold.Dispose()
})

[void]$form.ShowDialog()
