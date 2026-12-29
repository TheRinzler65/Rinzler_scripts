<#
.SYNOPSIS
    NPS-Sessions.ps1 - Sessions RADIUS/802.1X en temps reel depuis les logs NPS (IN*.log).

.DESCRIPTION
    - Remplace Out-GridView (qui est fige) par une fenetre Windows Forms (DataGridView + Timer).
    - Lit automatiquement les 2 derniers fichiers IN*.log dans C:\Windows\system32\LogFiles
      (gere le changement de mois ex. IN2701.log sans perdre les sessions deja ouvertes).
    - Ne lit que les nouvelles lignes ajoutees au fichier (rapide, fluide, faible charge CPU).
    - Met a jour la duree des sessions EN LIGNE toutes les 3 secondes.
    - Style Windows natif simple (colonnes essentielles en premier, couleur uniquement sur le texte du statut).
    - Barre de recherche, cases "Afficher les deconnectes" et "Masquer doublons PC", Pause et Actualiser.
    - Compatible Windows PowerShell 5.1 et PowerShell 7+.
#>

$DossierLogs           = "C:\Windows\system32\LogFiles"
$IntervalleSecondes    = 3
$AfficherDecoDepart    = $true
$MasquerDoublonsDepart = $true

# --- Chargement des composants Windows (.NET inclus dans Windows) ---
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Data

[System.Windows.Forms.Application]::EnableVisualStyles()

# --- Traductions simples ---
$MediaTypes = @{
    "5"  = "VPN"
    "15" = "Ethernet"
    "18" = "DSL"
    "19" = "Wi-Fi"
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

    # Si le bloc contient des accents (> 127), on detecte UTF-8 strict sinon Windows-1252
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

        # Si le fichier a ete vide ou recree plus petit, on demande une relecture complete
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

        # Ne lit que jusqu'au dernier saut de ligne (\n) pour ne pas couper une ligne que NPS est en train d'ecrire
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
    param([double]$Seconds)
    if ($Seconds -lt 0) { $Seconds = 0 }
    $ts = [TimeSpan]::FromSeconds([Math]::Floor($Seconds))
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
    FileSignature        = ""
    FileNamesText        = ""
    FileStates           = @{}
    ClassCache           = @{}
    SessionsParCle       = @{}
    SessionsActives      = @{}
    DernierOkSansSuivi   = @{}
    EquipementsAvecSuivi = @{}
    Ordre                = [long]0
    RowMap               = @{}
    ColumnsSized         = $false
}

function Reset-ParserState {
    $script:AppState.FileStates           = @{}
    $script:AppState.ClassCache           = @{}
    $script:AppState.SessionsParCle       = @{}
    $script:AppState.SessionsActives      = @{}
    $script:AppState.DernierOkSansSuivi   = @{}
    $script:AppState.EquipementsAvecSuivi = @{}
    $script:AppState.Ordre                = [long]0
    $script:AppState.RowMap               = @{}
    $dataTable.Rows.Clear()
}

function Process-IasLines {
    param([string[]]$Lines)
    if (-not $Lines -or $Lines.Count -eq 0) { return }

    $parsedRows = @($Lines | ConvertFrom-Csv -Header $CsvHeaders)
    $st = $script:AppState

    foreach ($r in $parsedRows) {
        if (-not $r.C2 -or -not $r.C4) { continue }
        $st.Ordre++
        $ordreCourant = $st.Ordre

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
        $eapType  = [string]$r.C30
        $acctRaw  = [string]$r.C31
        $inBytes  = [string]$r.C33
        $outBytes = [string]$r.C34
        $sessId   = [string]$r.C35
        $sessTime = [string]$r.C37
        $termRaw  = [string]$r.C40
        $tunType  = [string]$r.C44
        $vlanRaw  = [string]$r.C49

        $parsedDate = Parse-IasDate -DateStr $r.C2 -TimeStr $r.C3
        if (-not $parsedDate) { continue }

        # Demande (1) : memorise les infos pour completer OK (2) et Start/Stop (4)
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

        if ($pType -eq "11" -or $pType -eq "3") { continue }

        # OK (Accept = 2)
        if ($pType -eq "2") {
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
                if ($policy)  { $ctx.Strategie = $policy }
                if ($vlanTxt) { $ctx.Vlan      = $vlanTxt }
                if ($eapType) { $ctx.Eap       = $eapType }
            }
            elseif ($cls) {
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

            if (-not $userName -and $fqdn) { $userName = ($fqdn -split "/")[-1] }
            $mediaLabel = if ($MediaTypes.ContainsKey($mediaRaw)) { $MediaTypes[$mediaRaw] } else { $mediaRaw }

            $cleOk = "$clientIp|$mac|$port"
            $st.DernierOkSansSuivi[$cleOk] = @{
                ClientIP   = $clientIp
                Equipement = $clientNm
                Media      = $mediaLabel
                Port       = $port
                User       = $userName
                Mac        = $mac
                Strategie  = $policy
                Vlan       = $vlanTxt
                Eap        = $eapType
                DateOK     = $parsedDate
                Ordre      = $ordreCourant
            }
            continue
        }

        # Suivi Accounting (PacketType = 4)
        if ($pType -eq "4") {
            # Accounting-On (7) / Off (8) : redemarrage equipement
            if ($acctRaw -eq "7" -or $acctRaw -eq "8") {
                $clesAFermer = @($st.SessionsActives.Keys | Where-Object { $_ -like "$clientIp|*" })
                foreach ($k in $clesAFermer) {
                    $s = $st.SessionsActives[$k]
                    $s.Statut   = "Deconnecte"
                    $s.DateFin  = $parsedDate
                    $s.CauseFin = "Redemarrage equipement"
                    $s.Ordre    = $ordreCourant
                    $st.SessionsActives.Remove($k)
                }
                continue
            }

            $st.EquipementsAvecSuivi[$clientIp] = $true

            $strat   = ""
            $vlanTxt = ""
            $eap     = $eapType
            if ($cls -and $st.ClassCache.ContainsKey($cls)) {
                $ctx = $st.ClassCache[$cls]
                if (-not $userName) { $userName = $ctx.User }
                if (-not $mac)      { $mac      = $ctx.Mac }
                if (-not $port)     { $port     = $ctx.Port }
                if (-not $mediaRaw) { $mediaRaw = $ctx.Media }
                $strat   = $ctx.Strategie
                $vlanTxt = $ctx.Vlan
                if (-not $eap) { $eap = $ctx.Eap }
            }

            $mediaLabel = if ($MediaTypes.ContainsKey($mediaRaw)) { $MediaTypes[$mediaRaw] } else { $mediaRaw }
            $cleSess    = if ($sessId) { "$clientIp|$sessId" } else { "$clientIp|$mac|$port" }
            $cleDevice  = "$clientIp|$mac|$port"

            if ($acctRaw -eq "1") {
                # Ferme une session fantome precedente sur la meme prise/MAC
                if ($st.SessionsParCle.ContainsKey($cleDevice) -and $st.SessionsParCle[$cleDevice].Statut -eq "EN LIGNE") {
                    $prev = $st.SessionsParCle[$cleDevice]
                    if ($prev.SessionID -ne $sessId) {
                        $prev.Statut  = "Deconnecte"
                        $prev.DateFin = $parsedDate
                        if (-not $prev.CauseFin) { $prev.CauseFin = "Remplacee par nouvelle session" }
                    }
                }

                $obj = @{
                    Statut        = "EN LIGNE"
                    DateDebut     = $parsedDate
                    DateMaj       = $parsedDate
                    DateFin       = $null
                    Equipement    = $clientNm
                    IPEquipement  = $clientIp
                    Media         = $mediaLabel
                    Port          = $port
                    UtilisateurPC = $userName
                    MAC           = $mac
                    Strategie     = $strat
                    VLAN          = $vlanTxt
                    Eap           = $eap
                    DureeSec      = -1
                    Recu          = ""
                    Envoye        = ""
                    CauseFin      = ""
                    SessionID     = $sessId
                    Ordre         = $ordreCourant
                }
                $st.SessionsActives[$cleSess]  = $obj
                $st.SessionsParCle[$cleDevice] = $obj
            }
            elseif ($acctRaw -eq "3") {
                $durVal = -1
                if ($sessTime -match "^\d+$") { $durVal = [int]$sessTime }

                if ($st.SessionsActives.ContainsKey($cleSess)) {
                    $obj = $st.SessionsActives[$cleSess]
                    $obj.DateMaj = $parsedDate
                    $obj.Ordre   = $ordreCourant
                    if ($durVal -ge 0) { $obj.DureeSec = $durVal }
                    if ($inBytes)  { $obj.Recu   = Format-Bytes $inBytes }
                    if ($outBytes) { $obj.Envoye = Format-Bytes $outBytes }
                    if ($vlanTxt -and -not $obj.VLAN)      { $obj.VLAN      = $vlanTxt }
                    if ($strat   -and -not $obj.Strategie) { $obj.Strategie = $strat }
                }
                else {
                    $debutEst = if ($durVal -ge 0) { $parsedDate.AddSeconds(-$durVal) } else { $parsedDate }
                    $obj = @{
                        Statut        = "EN LIGNE"
                        DateDebut     = $debutEst
                        DateMaj       = $parsedDate
                        DateFin       = $null
                        Equipement    = $clientNm
                        IPEquipement  = $clientIp
                        Media         = $mediaLabel
                        Port          = $port
                        UtilisateurPC = $userName
                        MAC           = $mac
                        Strategie     = $strat
                        VLAN          = $vlanTxt
                        Eap           = $eap
                        DureeSec      = $durVal
                        Recu          = (Format-Bytes $inBytes)
                        Envoye        = (Format-Bytes $outBytes)
                        CauseFin      = ""
                        SessionID     = $sessId
                        Ordre         = $ordreCourant
                    }
                    $st.SessionsActives[$cleSess]  = $obj
                    $st.SessionsParCle[$cleDevice] = $obj
                }
            }
            elseif ($acctRaw -eq "2") {
                $durVal = -1
                if ($sessTime -match "^\d+$") { $durVal = [int]$sessTime }
                $causeLabel = if ($TerminateCauses.ContainsKey($termRaw)) { $TerminateCauses[$termRaw] } else { $termRaw }

                if ($st.SessionsActives.ContainsKey($cleSess)) {
                    $obj = $st.SessionsActives[$cleSess]
                    $obj.Statut   = "Deconnecte"
                    $obj.DateMaj  = $parsedDate
                    $obj.DateFin  = $parsedDate
                    $obj.CauseFin = $causeLabel
                    $obj.Ordre    = $ordreCourant
                    if ($durVal -ge 0) { $obj.DureeSec = $durVal }
                    if ($inBytes)  { $obj.Recu   = Format-Bytes $inBytes }
                    if ($outBytes) { $obj.Envoye = Format-Bytes $outBytes }
                    $st.SessionsActives.Remove($cleSess)
                }
                else {
                    $debutEst = if ($durVal -ge 0) { $parsedDate.AddSeconds(-$durVal) } else { $parsedDate }
                    $st.SessionsParCle[$cleDevice] = @{
                        Statut        = "Deconnecte"
                        DateDebut     = $debutEst
                        DateMaj       = $parsedDate
                        DateFin       = $parsedDate
                        Equipement    = $clientNm
                        IPEquipement  = $clientIp
                        Media         = $mediaLabel
                        Port          = $port
                        UtilisateurPC = $userName
                        MAC           = $mac
                        Strategie     = $strat
                        VLAN          = $vlanTxt
                        Eap           = $eap
                        DureeSec      = $durVal
                        Recu          = (Format-Bytes $inBytes)
                        Envoye        = (Format-Bytes $outBytes)
                        CauseFin      = $causeLabel
                        SessionID     = $sessId
                        Ordre         = $ordreCourant
                    }
                }
            }
        }
    }
}

function Set-DataRowValues {
    param(
        [System.Data.DataRow]$Row,
        [int]$RangTri,
        [datetime]$DateTri,
        [long]$OrdreVal,
        [string]$Statut,
        [string]$Depuis,
        [string]$Fin,
        [string]$Duree,
        [string]$Equipement,
        [string]$Media,
        [string]$Port,
        [string]$UtilisateurPC,
        [string]$Mac,
        [string]$Vlan,
        [string]$Strategie,
        [string]$Recu,
        [string]$Envoye,
        [string]$CauseFin,
        [string]$IpEquipement,
        [string]$SessionId
    )
    if ($Row.IsNull("RangTri")       -or [int]$Row["RangTri"]           -ne $RangTri)       { $Row["RangTri"]       = $RangTri }
    if ($Row.IsNull("DateTri")       -or [datetime]$Row["DateTri"]      -ne $DateTri)       { $Row["DateTri"]       = $DateTri }
    if ($Row.IsNull("Ordre")         -or [long]$Row["Ordre"]            -ne $OrdreVal)      { $Row["Ordre"]         = $OrdreVal }
    if ($Row.IsNull("Statut")        -or [string]$Row["Statut"]        -cne $Statut)        { $Row["Statut"]        = $Statut }
    if ($Row.IsNull("Depuis")        -or [string]$Row["Depuis"]        -cne $Depuis)        { $Row["Depuis"]        = $Depuis }
    if ($Row.IsNull("Fin")           -or [string]$Row["Fin"]           -cne $Fin)           { $Row["Fin"]           = $Fin }
    if ($Row.IsNull("Duree")         -or [string]$Row["Duree"]         -cne $Duree)         { $Row["Duree"]         = $Duree }
    if ($Row.IsNull("Equipement")    -or [string]$Row["Equipement"]    -cne $Equipement)    { $Row["Equipement"]    = $Equipement }
    if ($Row.IsNull("Media")         -or [string]$Row["Media"]         -cne $Media)         { $Row["Media"]         = $Media }
    if ($Row.IsNull("Port")          -or [string]$Row["Port"]          -cne $Port)          { $Row["Port"]          = $Port }
    if ($Row.IsNull("UtilisateurPC") -or [string]$Row["UtilisateurPC"] -cne $UtilisateurPC) { $Row["UtilisateurPC"] = $UtilisateurPC }
    if ($Row.IsNull("MAC")           -or [string]$Row["MAC"]           -cne $Mac)           { $Row["MAC"]           = $Mac }
    if ($Row.IsNull("VLAN")          -or [string]$Row["VLAN"]          -cne $Vlan)          { $Row["VLAN"]          = $Vlan }
    if ($Row.IsNull("Strategie")     -or [string]$Row["Strategie"]     -cne $Strategie)     { $Row["Strategie"]     = $Strategie }
    if ($Row.IsNull("Recu")          -or [string]$Row["Recu"]          -cne $Recu)          { $Row["Recu"]          = $Recu }
    if ($Row.IsNull("Envoye")        -or [string]$Row["Envoye"]        -cne $Envoye)        { $Row["Envoye"]        = $Envoye }
    if ($Row.IsNull("CauseFin")      -or [string]$Row["CauseFin"]      -cne $CauseFin)      { $Row["CauseFin"]      = $CauseFin }
    if ($Row.IsNull("IPEquipement")  -or [string]$Row["IPEquipement"]  -cne $IpEquipement)  { $Row["IPEquipement"]  = $IpEquipement }
    if ($Row.IsNull("SessionID")     -or [string]$Row["SessionID"]     -cne $SessionId)     { $Row["SessionID"]     = $SessionId }
}

function Apply-SearchFilter {
    try {
        $q = $txtFilter.Text.Trim()
        if ([string]::IsNullOrEmpty($q)) {
            $dataTable.DefaultView.RowFilter = ""
            return
        }
        $esc = Escape-RowFilterLike $q
        $cols = @("Statut", "Equipement", "Media", "Port", "UtilisateurPC", "MAC", "VLAN", "Strategie", "CauseFin", "IPEquipement", "SessionID")
        $parts = @($cols | ForEach-Object { "[$_] LIKE '%$esc%'" })
        $dataTable.DefaultView.RowFilter = ($parts -join " OR ")
    }
    catch {
        $dataTable.DefaultView.RowFilter = ""
    }
}

function Sync-DataTable {
    $st = $script:AppState
    $maintenant = Get-Date
    $afficherDeco = $chkShowDeco.Checked
    $masquerDoublons = $chkDedup.Checked
    $clesPresentes = @{}

    $nbEnLigne         = 0
    $nbSansSuivi       = 0
    $nbDeco            = 0
    $nbDoublonsMasques = 0

    # Repere les PC deja EN LIGNE et la derniere session deconnectee par PC
    $pcsEnLigne = @{}
    $meilleurDecoParPc = @{}
    if ($masquerDoublons) {
        foreach ($cleDev in $st.SessionsParCle.Keys) {
            $s = $st.SessionsParCle[$cleDev]
            if ([string]::IsNullOrWhiteSpace($s.UtilisateurPC)) { continue }
            $userKey = $s.UtilisateurPC.Trim().ToLowerInvariant()
            if ($s.Statut -eq "EN LIGNE") {
                $pcsEnLigne[$userKey] = $true
            }
            elseif ($null -ne $s.DateFin) {
                if (-not $meilleurDecoParPc.ContainsKey($userKey)) {
                    $meilleurDecoParPc[$userKey] = @{ Cle = $cleDev; DateFin = $s.DateFin; Ordre = $s.Ordre }
                }
                else {
                    $cur = $meilleurDecoParPc[$userKey]
                    if ($s.DateFin -gt $cur.DateFin -or ($s.DateFin -eq $cur.DateFin -and $s.Ordre -gt $cur.Ordre)) {
                        $meilleurDecoParPc[$userKey] = @{ Cle = $cleDev; DateFin = $s.DateFin; Ordre = $s.Ordre }
                    }
                }
            }
        }
    }

    $dataTable.BeginLoadData()
    try {
        # A. Sessions avec suivi Start/Stop
        foreach ($cleDev in $st.SessionsParCle.Keys) {
            $s = $st.SessionsParCle[$cleDev]
            $userKey = if (-not [string]::IsNullOrWhiteSpace($s.UtilisateurPC)) { $s.UtilisateurPC.Trim().ToLowerInvariant() } else { "" }

            if ($s.Statut -eq "EN LIGNE") {
                $nbEnLigne++
                $dureeAffichee = Format-Duration ($maintenant - $s.DateDebut).TotalSeconds
                $rang = 1
                $dateTri = $s.DateMaj
                $finTxt = ""
            }
            else {
                if (-not $afficherDeco) {
                    $nbDeco++
                    continue
                }
                # Masque les anciennes sessions deconnectees (Ethernet ou Wi-Fi) si le PC est deja EN LIGNE
                # ou s'il possede une session deconnectee plus recente
                if ($masquerDoublons -and $userKey) {
                    if ($pcsEnLigne.ContainsKey($userKey)) {
                        $nbDoublonsMasques++
                        continue
                    }
                    if ($meilleurDecoParPc.ContainsKey($userKey) -and $meilleurDecoParPc[$userKey].Cle -ne $cleDev) {
                        $nbDoublonsMasques++
                        continue
                    }
                }
                $nbDeco++
                $sec = if ($s.DureeSec -ge 0) { [double]$s.DureeSec } else { ($s.DateFin - $s.DateDebut).TotalSeconds }
                $dureeAffichee = Format-Duration $sec
                $rang = 3
                $dateTri = $s.DateFin
                $finTxt = $s.DateFin.ToString("dd/MM/yyyy HH:mm:ss")
            }

            $cleRow = "S|$cleDev"
            $clesPresentes[$cleRow] = $true

            if ($st.RowMap.ContainsKey($cleRow)) {
                $dr = $st.RowMap[$cleRow]
            }
            else {
                $dr = $dataTable.NewRow()
                $dr["CleUnique"] = $cleRow
                $dataTable.Rows.Add($dr)
                $st.RowMap[$cleRow] = $dr
            }

            Set-DataRowValues -Row $dr `
                -RangTri $rang -DateTri $dateTri -OrdreVal $s.Ordre `
                -Statut $s.Statut -Depuis $s.DateDebut.ToString("dd/MM/yyyy HH:mm:ss") -Fin $finTxt -Duree $dureeAffichee `
                -Equipement $s.Equipement -Media $s.Media -Port $s.Port -UtilisateurPC $s.UtilisateurPC -Mac $s.MAC `
                -Vlan $s.VLAN -Strategie $s.Strategie -Recu $s.Recu -Envoye $s.Envoye `
                -CauseFin $s.CauseFin -IpEquipement $s.IPEquipement -SessionId $s.SessionID
        }

        # B. Appareils sans suivi Start/Stop
        foreach ($cleOk in $st.DernierOkSansSuivi.Keys) {
            $ok = $st.DernierOkSansSuivi[$cleOk]
            if ($st.EquipementsAvecSuivi.ContainsKey($ok.ClientIP)) { continue }

            $okUserKey = if (-not [string]::IsNullOrWhiteSpace($ok.User)) { $ok.User.Trim().ToLowerInvariant() } else { "" }
            if ($masquerDoublons -and $okUserKey -and $pcsEnLigne.ContainsKey($okUserKey)) {
                $nbDoublonsMasques++
                continue
            }

            $nbSansSuivi++

            $cleRow = "OK|$cleOk"
            $clesPresentes[$cleRow] = $true

            if ($st.RowMap.ContainsKey($cleRow)) {
                $dr = $st.RowMap[$cleRow]
            }
            else {
                $dr = $dataTable.NewRow()
                $dr["CleUnique"] = $cleRow
                $dataTable.Rows.Add($dr)
                $st.RowMap[$cleRow] = $dr
            }

            Set-DataRowValues -Row $dr `
                -RangTri 2 -DateTri $ok.DateOK -OrdreVal $ok.Ordre `
                -Statut "Vu OK (sans Stop)" -Depuis $ok.DateOK.ToString("dd/MM/yyyy HH:mm:ss") -Fin "" -Duree "?" `
                -Equipement $ok.Equipement -Media $ok.Media -Port $ok.Port -UtilisateurPC $ok.User -Mac $ok.Mac `
                -Vlan $ok.Vlan -Strategie $ok.Strategie -Recu "" -Envoye "" `
                -CauseFin "Activer Gestion / UDP 1813 sur la borne" -IpEquipement $ok.ClientIP -SessionId ""
        }

        # C. Retire les lignes obsoletees (ex. borne passee de Vu OK a EN LIGNE, ou doublons/deconnectes masques)
        $clesASupprimer = @($st.RowMap.Keys | Where-Object { -not $clesPresentes.ContainsKey($_) })
        foreach ($k in $clesASupprimer) {
            $dr = $st.RowMap[$k]
            if ($dr.RowState -ne [System.Data.DataRowState]::Detached) {
                $dr.Delete()
            }
            $st.RowMap.Remove($k)
        }
        $dataTable.AcceptChanges()
    }
    finally {
        $dataTable.EndLoadData()
    }

    if (-not $st.ColumnsSized -and $dataTable.Rows.Count -gt 0) {
        $grid.AutoResizeColumns([System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells)
        foreach ($col in $grid.Columns) {
            if (-not $col.Visible) { continue }
            if ($col.Name -eq "RangTri") {
                if ($col.Width -lt 40) { $col.Width = 40 }
                if ($col.Width -gt 55) { $col.Width = 55 }
                continue
            }
            if ($col.Width -gt 220) { $col.Width = 220 }
            if ($col.Width -lt 58)  { $col.Width = 58 }
        }
        $st.ColumnsSized = $true
    }

    $statsText = ("En ligne : {0}   |   Vu OK (sans Stop) : {1}   |   Deconnectes : {2}" -f $nbEnLigne, $nbSansSuivi, $nbDeco)
    if ($nbDoublonsMasques -gt 0) {
        $statsText += ("   |   Doublons masques : {0}" -f $nbDoublonsMasques)
    }
    $lblStats.Text = $statsText
    $form.Text = "NPS-Sessions - $($st.FileNamesText) - $nbEnLigne en ligne"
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

        # Si nouveau fichier detecte (ex. IN2701.log) ou clic sur Actualiser : relecture propre
        if ($ForceFullReload -or $signature -ne $st.FileSignature) {
            Reset-ParserState
            $st.FileSignature = $signature
        }

        $besoinReset = $false
        $nouvellesLignes = $false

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
                Process-IasLines -Lines $res.Lines
                $nouvellesLignes = $true
            }
        }

        if ($besoinReset) {
            Reset-ParserState
            foreach ($f in $fichiers) {
                $st.FileStates[$f.FullName] = @{ Offset = [long]0; Encoding = $null }
                $res = Read-NewCompleteLines -FilePath $f.FullName -FileState $st.FileStates[$f.FullName]
                if ($res.Lines.Count -gt 0) {
                    Process-IasLines -Lines $res.Lines
                }
            }
        }

        Sync-DataTable

        $etatTxt = if ($chkPause.Checked) { "PAUSE" } else { "Auto : ${IntervalleSecondes}s" }
        $infoMaj = if ($nouvellesLignes -or $ForceFullReload) { "nouvelles donnees lues" } else { "a jour" }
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
$null = $dataTable.Columns.Add("RangTri",       [int])
$null = $dataTable.Columns.Add("UtilisateurPC", [string])
$null = $dataTable.Columns.Add("Statut",        [string])
$null = $dataTable.Columns.Add("Depuis",        [string])
$null = $dataTable.Columns.Add("Fin",           [string])
$null = $dataTable.Columns.Add("Equipement",    [string])
$null = $dataTable.Columns.Add("Media",         [string])
$null = $dataTable.Columns.Add("VLAN",          [string])
$null = $dataTable.Columns.Add("Strategie",     [string])
$null = $dataTable.Columns.Add("Recu",          [string])
$null = $dataTable.Columns.Add("Envoye",        [string])
$null = $dataTable.Columns.Add("IPEquipement",  [string])
$null = $dataTable.Columns.Add("SessionID",     [string])
$null = $dataTable.Columns.Add("Duree",         [string])
$null = $dataTable.Columns.Add("Port",          [string])
$null = $dataTable.Columns.Add("MAC",           [string])
$null = $dataTable.Columns.Add("CauseFin",      [string])
# Colonnes internes placees a la fin (non affichees)
$null = $dataTable.Columns.Add("DateTri",       [datetime])
$null = $dataTable.Columns.Add("Ordre",         [long])
$null = $dataTable.Columns.Add("CleUnique",     [string])
$dataTable.DefaultView.Sort = "RangTri ASC, DateTri DESC, Ordre DESC"

# --- Interface Windows simple (style natif sobre) ---
$form = New-Object System.Windows.Forms.Form
$form.Text = "NPS-Sessions"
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
$lblStats.Size = New-Object System.Drawing.Size(800, 18)
$lblStats.ForeColor = [System.Drawing.SystemColors]::ControlText
$lblStats.Text = "Chargement..."

$lblFilter = New-Object System.Windows.Forms.Label
$lblFilter.Location = New-Object System.Drawing.Point(10, 34)
$lblFilter.Size = New-Object System.Drawing.Size(50, 20)
$lblFilter.Text = "Filtrer :"

$txtFilter = New-Object System.Windows.Forms.TextBox
$txtFilter.Location = New-Object System.Drawing.Point(62, 31)
$txtFilter.Size = New-Object System.Drawing.Size(240, 22)

$chkShowDeco = New-Object System.Windows.Forms.CheckBox
$chkShowDeco.Location = New-Object System.Drawing.Point(316, 31)
$chkShowDeco.Size = New-Object System.Drawing.Size(168, 22)
$chkShowDeco.Text = "Afficher les deconnectes"
$chkShowDeco.Checked = $AfficherDecoDepart

$chkDedup = New-Object System.Windows.Forms.CheckBox
$chkDedup.Location = New-Object System.Drawing.Point(492, 31)
$chkDedup.Size = New-Object System.Drawing.Size(162, 22)
$chkDedup.Text = "Masquer doublons PC"
$chkDedup.Checked = $MasquerDoublonsDepart

$chkPause = New-Object System.Windows.Forms.CheckBox
$chkPause.Location = New-Object System.Drawing.Point(662, 31)
$chkPause.Size = New-Object System.Drawing.Size(74, 22)
$chkPause.Text = "Pause"
$chkPause.Checked = $false

$btnRefresh = New-Object System.Windows.Forms.Button
$btnRefresh.Location = New-Object System.Drawing.Point(744, 29)
$btnRefresh.Size = New-Object System.Drawing.Size(95, 25)
$btnRefresh.Text = "Actualiser"

$topPanel.Controls.AddRange(@($lblStats, $lblFilter, $txtFilter, $chkShowDeco, $chkDedup, $chkPause, $btnRefresh))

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

# Colonnes explicites : garantit l'ordre exact et masque DateTri / Ordre / CleUnique
$grid.AutoGenerateColumns = $false
$colonnesAffichees = @(
    @{ Prop = "RangTri";       Titre = "N°" }
    @{ Prop = "UtilisateurPC"; Titre = "Utilisateur / PC" }
    @{ Prop = "Statut";        Titre = "Statut" }
    @{ Prop = "Depuis";        Titre = "Depuis" }
    @{ Prop = "Fin";           Titre = "Fin" }
    @{ Prop = "Equipement";    Titre = "Equipement" }
    @{ Prop = "Media";         Titre = "Media" }
    @{ Prop = "VLAN";          Titre = "VLAN" }
    @{ Prop = "Strategie";     Titre = "Strategie" }
    @{ Prop = "Recu";          Titre = "Recu" }
    @{ Prop = "Envoye";        Titre = "Envoye" }
    @{ Prop = "IPEquipement";  Titre = "IP equipement" }
    @{ Prop = "SessionID";     Titre = "Session ID" }
    @{ Prop = "Duree";         Titre = "Duree" }
    @{ Prop = "Port";          Titre = "Port" }
    @{ Prop = "MAC";           Titre = "MAC" }
    @{ Prop = "CauseFin";      Titre = "Cause fin" }
)
foreach ($def in $colonnesAffichees) {
    $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $c.Name             = $def.Prop
    $c.DataPropertyName = $def.Prop
    $c.HeaderText       = $def.Titre
    $c.ReadOnly         = $true
    if ($def.Prop -eq "RangTri") {
        $c.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter
    }
    $null = $grid.Columns.Add($c)
}

$grid.DataSource = $dataTable.DefaultView

# Couleur discrete uniquement sur le texte de la colonne Statut
$colorEnLigneFg = [System.Drawing.Color]::DarkGreen
$colorVuOkFg    = [System.Drawing.Color]::FromArgb(170, 90, 0)
$colorDecoFg    = [System.Drawing.Color]::DimGray
$fontBold       = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)

$grid.Add_CellFormatting({
    param($sender, $e)
    if ($e.RowIndex -lt 0 -or $e.RowIndex -ge $grid.Rows.Count) { return }
    if (-not $grid.Columns.Contains("Statut")) { return }
    if ($grid.Columns[$e.ColumnIndex].Name -ne "Statut") { return }
    $statutObj = $grid.Rows[$e.RowIndex].Cells["Statut"].Value
    if ($null -eq $statutObj -or $statutObj -is [System.DBNull]) { return }
    $statutVal = [string]$statutObj
    if ($statutVal -eq "EN LIGNE") {
        $e.CellStyle.ForeColor = $colorEnLigneFg
        $e.CellStyle.Font = $fontBold
    }
    elseif ($statutVal -like "Vu OK*") {
        $e.CellStyle.ForeColor = $colorVuOkFg
    }
    else {
        $e.CellStyle.ForeColor = $colorDecoFg
    }
})

$form.Controls.Add($grid)
$form.Controls.Add($topPanel)
$form.Controls.Add($bottomPanel)

# --- Evenements ---
$txtFilter.Add_TextChanged({ Apply-SearchFilter })
$chkShowDeco.Add_CheckedChanged({ Sync-DataTable })
$chkDedup.Add_CheckedChanged({ Sync-DataTable })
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
