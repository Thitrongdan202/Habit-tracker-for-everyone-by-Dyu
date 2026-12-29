# Habit and Focus Tracker Downloader - by Dyu (Windows PowerShell 5.1 / 7)
# Run directly with one command:
#   irm https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/version2/download.ps1 | iex

$ErrorActionPreference = "Stop"

function U([string]$s) { return [regex]::Unescape($s) }

# Change to "main" after merging version2 into main
$DEFAULT_BRANCH = "version2"
$REPO_SLUG      = "Thitrongdan202/Habit-tracker-for-everyone-by-Dyu"
$REPO_RAW       = "https://raw.githubusercontent.com/$REPO_SLUG/$DEFAULT_BRANCH"

try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    [Console]::InputEncoding  = [System.Text.Encoding]::UTF8
    $OutputEncoding           = [System.Text.Encoding]::UTF8
} catch {}

try {
    [Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
} catch {}

function Encode-UrlPath([string]$RelPath) {
    $parts = $RelPath.TrimStart('/') -split '/'
    $enc = foreach ($p in $parts) { [System.Uri]::EscapeDataString($p) }
    return ($enc -join '/')
}

function Get-DownloadsRoot {
    if ($env:HABIT_OUT_DIR -and $env:HABIT_OUT_DIR.Trim() -ne "") {
        return $env:HABIT_OUT_DIR.Trim()
    }
    $dl = Join-Path $HOME "Downloads"
    if (-not (Test-Path $dl)) {
        $dl = [Environment]::GetFolderPath("Desktop")
    }
    return (Join-Path $dl "Habit-Tracker-Dyu")
}

function Show-WelcomeBox {
    Write-Host ""
    Write-Host (U '  \u250c\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2510') -ForegroundColor Cyan
    Write-Host (U '  \u2502  Ch\u00e0o b\u1ea1n nh\u00e9! C\u00f9ng ch\u1ecdn m\u1ed9t m\u1eabu Habit Tracker th\u1eadt xinh c\u1ee7a Dyu n\u00e0o ~ \u2502') -ForegroundColor White
    Write-Host (U '  \u2502  B\u1ea1n ch\u1ec9 c\u1ea7n g\u00f5 s\u1ed1 mu\u1ed1n ch\u1ecdn r\u1ed3i b\u1ea5m ph\u00edm Enter l\u00e0 xong nha!           \u2502') -ForegroundColor Magenta
    Write-Host (U '  \u2514\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2518') -ForegroundColor Cyan
}

function Show-Step1Menu {
    Write-Host ""
    Write-Host (U '  B\u01b0\u1edbc 1 \u2014 B\u1ea1n mu\u1ed1n xem b\u1ed9 s\u01b0u t\u1eadp n\u00e0o n\u00e8?') -ForegroundColor Yellow
    Write-Host (U '    [1] B\u1ed9 M\u1edbi - Version 2 (#121 - #130): 10 B\u00e9 \u0110\u1ed9ng V\u1eadt Pastel + \u0110\u1ed3ng H\u1ed3 Focus & Nh\u1ea1c Chill (Khuy\u00ean th\u1eed!)') -ForegroundColor Cyan
    Write-Host (U '    [2] B\u1ed9 \u0110\u1ea7y \u0110\u1ee7 - Version 1 (#01 - #120): Chiikawa, Pok\u00e9mon, M\u00e8o Shota, L\u1ec5 H\u1ed9i, Cute Core') -ForegroundColor White
    Write-Host (U '    [0] Tho\u00e1t ra ngo\u00e0i') -ForegroundColor DarkGray
    Write-Host ""
}

function Load-Manifest {
    $url = "$REPO_RAW/manifest.json"
    Write-Host ""
    Write-Host (U '  \u0110ang l\u1ea5y danh s\u00e1ch c\u00e1c b\u00e9 xinh nh\u1ea5t cho b\u1ea1n, \u0111\u1ee3i 1 x\u00edu nh\u00e9...') -ForegroundColor DarkCyan
    try {
        $resp = Invoke-WebRequest -Uri $url -UseBasicParsing
        $jsonText = ""
        if ($resp.RawContentStream -and $resp.RawContentStream.Length -gt 0) {
            $resp.RawContentStream.Position = 0
            $sr = New-Object System.IO.StreamReader($resp.RawContentStream, [System.Text.Encoding]::UTF8)
            $jsonText = $sr.ReadToEnd()
            $sr.Close()
        } else {
            $jsonText = $resp.Content
        }
        return ($jsonText | ConvertFrom-Json)
    } catch {
        Write-Host ""
        Write-Host (U '  \u00d4i, m\u00e1y ch\u01b0a k\u1ebft n\u1ed1i \u0111\u01b0\u1ee3c t\u1edbi GitHub \u0111\u1ec3 l\u1ea5y danh s\u00e1ch m\u1eabu n\u00e8.') -ForegroundColor Yellow
        Write-Host (U '  B\u1ea1n ki\u1ec3m tra l\u1ea1i Wi-Fi / m\u1ea1ng r\u1ed3i m\u1edf ch\u1ea1y l\u1ea1i gi\u00fap m\u00ecnh nha ~') -ForegroundColor Gray
        return $null
    }
}

function Download-OneFile([string]$RelPath, [string]$DestPath, [int]$Idx, [int]$Total) {
    $enc = Encode-UrlPath $RelPath
    $url = "$REPO_RAW/$enc"
    $parent = Split-Path -Parent $DestPath
    if (-not (Test-Path $parent)) {
        New-Item -ItemType Directory -Force -Path $parent | Out-Null
    }
    $leaf = Split-Path -Leaf $DestPath
    Write-Host -NoNewline ((U '  [{0}/{1}] \u0110ang t\u1ea3i {2} ... ') -f $Idx, $Total, $leaf) -ForegroundColor Cyan
    try {
        Invoke-WebRequest -Uri $url -OutFile $DestPath -UseBasicParsing
        Unblock-File -Path $DestPath -ErrorAction SilentlyContinue
        $kb = [math]::Round((Get-Item $DestPath).Length / 1024, 1)
        Write-Host ((U 'Xong r\u1ed3i n\u00e8! ({0} KB)') -f $kb) -ForegroundColor Green
        return $true
    } catch {
        Write-Host (U 'Ch\u01b0a t\u1ea3i \u0111\u01b0\u1ee3c t\u1ec7p n\u00e0y, b\u1ea1n th\u1eed l\u1ea1i sau nh\u00e9 ~') -ForegroundColor Yellow
        return $false
    }
}

function Parse-Selection([string]$InputText, [int]$MaxNum) {
    $trim = $InputText.Trim().ToUpperInvariant()
    if ($trim -eq "B" -or $trim -eq "BACK") { return @{ Action = "BACK"; Indices = @() } }
    if ($trim -eq "0" -or $trim -eq "Q" -or $trim -eq "EXIT") { return @{ Action = "QUIT"; Indices = @() } }
    if ($trim -eq "A" -or $trim -eq "ALL") { return @{ Action = "OK"; Indices = @(1..$MaxNum) } }

    $list = New-Object System.Collections.Generic.List[int]
    $tokens = $trim -split '[,\s]+' | Where-Object { $_ -ne '' }
    foreach ($tok in $tokens) {
        if ($tok -match '^(\d+)-(\d+)$') {
            $a = [int]$Matches[1]; $b = [int]$Matches[2]
            if ($a -gt $b) { $t = $a; $a = $b; $b = $t }
            for ($k = $a; $k -le $b; $k++) {
                if ($k -ge 1 -and $k -le $MaxNum -and -not $list.Contains($k)) { $list.Add($k) }
            }
        } elseif ($tok -match '^\d+$') {
            $k = [int]$tok
            if ($k -ge 1 -and $k -le $MaxNum -and -not $list.Contains($k)) { $list.Add($k) }
        }
    }
    return @{ Action = "OK"; Indices = @($list) }
}

function Invoke-HabitDownloader {
    if ($env:HABIT_PREVIEW_MENU -eq "1") {
        Show-WelcomeBox
        Show-Step1Menu
        return
    }

    $manifest = Load-Manifest
    if ($null -eq $manifest) { return }
    $dlRoot   = Get-DownloadsRoot

    while ($true) {
        Show-WelcomeBox
        Show-Step1Menu
        $vChoice = (Read-Host (U '  G\u00f5 1, 2 ho\u1eb7c 0 r\u1ed3i b\u1ea5m Enter')).Trim()

        if ($vChoice -eq "0" -or $vChoice -ieq "Q") {
            Write-Host ""
            Write-Host (U '  Ch\u00fac b\u1ea1n m\u1ed9t ng\u00e0y th\u1eadt \u00eam \u00e1i v\u00e0 gi\u1eef nh\u1ecbp th\u00f3i quen th\u1eadt vui nha! H\u1eb9n g\u1eb7p l\u1ea1i ~') -ForegroundColor Magenta
            Write-Host ""
            return
        }
        if ($vChoice -ne "1" -and $vChoice -ne "2") {
            Write-Host (U '  \u00d4i m\u00ecnh ch\u01b0a nh\u1eadn ra l\u1ef1a ch\u1ecdn n\u00e0y, b\u1ea1n g\u00f5 s\u1ed1 1, 2 ho\u1eb7c 0 gi\u00fap m\u00ecnh nha ~') -ForegroundColor Yellow
            continue
        }

        $verKey    = if ($vChoice -eq "1") { "v2" } else { "v1" }
        $verFolder = if ($vChoice -eq "1") { "Version2_Editorial" } else { "Version1_Collection" }
        $verTitle  = if ($vChoice -eq "1") { (U 'B\u1ed9 M\u1edbi - Version 2 (10 B\u00e9 \u0110\u1ed9ng V\u1eadt Pastel)') } else { (U 'B\u1ed9 \u0110\u1ea7y \u0110\u1ee7 - Version 1 (#01 - #120)') }
        $pool      = @($manifest.templates | Where-Object { $_.version -eq $verKey })

        if ($pool.Count -eq 0) {
            Write-Host (U '  Hi\u1ec7n ch\u01b0a th\u1ea5y danh s\u00e1ch m\u1eabu cho m\u1ee5c n\u00e0y, b\u1ea1n th\u1eed ch\u1ecdn l\u1ea1i nh\u00e9 ~') -ForegroundColor Yellow
            continue
        }

        $backToStep1 = $false
        while ($true) {
            Write-Host ""
            Write-Host (U '  \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500') -ForegroundColor DarkCyan
            Write-Host ((U '  B\u01b0\u1edbc 2 \u2014 B\u1ea1n hay d\u00f9ng tr\u00ean m\u00e1y n\u00e0o nh\u1ea5t? ({0})') -f $verTitle) -ForegroundColor Yellow
            Write-Host (U '    [1] Excel tr\u00ean m\u00e1y t\u00ednh - B\u1ea3n \u0110\u1ea7y \u0110\u1ee7 (C\u00f3 \u0110\u1ed3ng h\u1ed3 \u0111\u1ebfm ng\u01b0\u1ee3c, Nh\u1ea1c & Chuy\u1ec3n \u0111\u1ed9ng xinh)') -ForegroundColor Cyan
            Write-Host (U '    [2] Excel tr\u00ean m\u00e1y t\u00ednh - B\u1ea3n Nh\u1eb9 (Ch\u1ec9 tick & theo d\u00f5i, m\u1edf c\u1ef1c nhanh)') -ForegroundColor White
            Write-Host (U '    [3] Google Sheets tr\u00ean m\u00e1y t\u00ednh (D\u00f9ng online tr\u00ean tr\u00ecnh duy\u1ec7t)') -ForegroundColor White
            Write-Host (U '    [4] Google Sheets tr\u00ean \u0111i\u1ec7n tho\u1ea1i (B\u1ea3n d\u1ecdc ti\u1ec7n tay c\u1ea7m 1 tay)') -ForegroundColor White
            Write-Host (U '    [B] Quay l\u1ea1i B\u01b0\u1edbc 1') -ForegroundColor DarkGray
            Write-Host ""
            $eChoice = (Read-Host (U '  G\u00f5 s\u1ed1 t\u1eeb 1 \u0111\u1ebfn 4 (ho\u1eb7c B \u0111\u1ec3 quay l\u1ea1i) r\u1ed3i b\u1ea5m Enter')).Trim().ToUpperInvariant()

            if ($eChoice -eq "B") { $backToStep1 = $true; break }
            if ($eChoice -eq "0" -or $eChoice -eq "Q") { return }

            $edKey   = $null
            $edLabel = ""
            switch ($eChoice) {
                "1" { $edKey = "pro_macro";               $edLabel = (U 'Excel m\u00e1y t\u00ednh - B\u1ea3n \u0110\u1ea7y \u0110\u1ee7') }
                "2" { $edKey = "excel_universal_offline"; $edLabel = (U 'Excel m\u00e1y t\u00ednh - B\u1ea3n Nh\u1eb9') }
                "3" { $edKey = "google_sheets_edition";   $edLabel = (U 'Google Sheets tr\u00ean m\u00e1y t\u00ednh') }
                "4" { $edKey = "mobile_portrait_sheets";  $edLabel = (U 'Google Sheets tr\u00ean \u0111i\u1ec7n tho\u1ea1i') }
                default {
                    Write-Host (U '  \u00d4i m\u00ecnh ch\u01b0a nh\u1eadn ra l\u1ef1a ch\u1ecdn n\u00e0y, b\u1ea1n g\u00f5 s\u1ed1 t\u1eeb 1 \u0111\u1ebfn 4 gi\u00fap m\u00ecnh nha ~') -ForegroundColor Yellow
                    continue
                }
            }

            Write-Host ""
            Write-Host (U '  \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500') -ForegroundColor DarkCyan
            Write-Host ((U '  B\u01b0\u1edbc 3 \u2014 Ch\u1ecdn b\u00e9 b\u1ea1n th\u00edch nh\u1ea5t nha ({0}):') -f $edLabel) -ForegroundColor Yellow
            Write-Host ""

            $displayPool = $pool
            if ($verKey -eq "v1") {
                Write-Host (U '  Ch\u1ecdn nh\u00f3m trong Version 1 cho g\u1ecdn m\u1eaft n\u00e8:') -ForegroundColor Magenta
                Write-Host (U '    [1] Xem h\u1ebft 120 m\u1eabu (#01 - #120)') -ForegroundColor White
                Write-Host (U '    [2] Pok\u00e9mon (#111 - #120), Chiikawa (#102 - #110) & M\u00e8o Shota (#101)') -ForegroundColor Cyan
                Write-Host (U '    [3] T\u1eeb V\u1ef1ng Chiikawa (#96 - #100) & L\u1ec5 H\u1ed9i Gi\u00e1ng Sinh / N\u0103m M\u1edbi (#81 - #95)') -ForegroundColor White
                Write-Host (U '    [4] H\u1ea3i Ly Loopy & G\u1ea5u D\u00e2u Lotso (#61 - #80)') -ForegroundColor White
                Write-Host (U '    [5] Core: Capybara, Digimon, Th\u00fa C\u01b0ng & Hoa L\u00e1 (#01 - #60)') -ForegroundColor White
                Write-Host ""
                $gChoice = (Read-Host (U '  Ch\u1ecdn nh\u00f3m t\u1eeb 1 \u0111\u1ebfn 5 (nh\u1ea5n Enter lu\u00f4n \u0111\u1ec3 xem nh\u00f3m 2)')).Trim()
                if ($gChoice -eq "" -or $gChoice -eq "2") {
                    $displayPool = @($pool | Where-Object { $_.id -ge 101 -and $_.id -le 120 })
                } elseif ($gChoice -eq "3") {
                    $displayPool = @($pool | Where-Object { $_.id -ge 81 -and $_.id -le 100 })
                } elseif ($gChoice -eq "4") {
                    $displayPool = @($pool | Where-Object { $_.id -ge 61 -and $_.id -le 80 })
                } elseif ($gChoice -eq "5") {
                    $displayPool = @($pool | Where-Object { $_.id -ge 1 -and $_.id -le 60 })
                }
                Write-Host ""
            }

            for ($i = 0; $i -lt $displayPool.Count; $i++) {
                $item = $displayPool[$i]
                Write-Host ("    {0,3}. {1}" -f ($i + 1), $item.title_vi) -ForegroundColor White
            }

            $maxN = $displayPool.Count
            Write-Host ""
            Write-Host (U '  C\u00e1ch ch\u1ecdn si\u00eau d\u1ec5 n\u00e8:') -ForegroundColor Magenta
            Write-Host (U '    \u2022 G\u00f5 2 r\u1ed3i nh\u1ea5n Enter \u0111\u1ec3 t\u1ea3i 1 m\u1eabu.') -ForegroundColor Cyan
            Write-Host (U '    \u2022 G\u00f5 1,2,5 \u0111\u1ec3 t\u1ea3i c\u00f9ng l\u00fac nhi\u1ec1u m\u1eabu.') -ForegroundColor Cyan
            Write-Host ((U '    \u2022 G\u00f5 A \u0111\u1ec3 t\u1ea3i tr\u1ecdn b\u1ed9 {0} m\u1eabu lu\u00f4n.') -f $maxN) -ForegroundColor Cyan
            Write-Host (U '    \u2022 G\u00f5 B \u0111\u1ec3 quay l\u1ea1i b\u01b0\u1edbc tr\u01b0\u1edbc.') -ForegroundColor DarkGray
            Write-Host ""
            $rawSel = Read-Host (U '  B\u1ea1n ch\u1ecdn m\u1eabu n\u00e0o n\u00e8')
            $parsed = Parse-Selection $rawSel $maxN

            if ($parsed.Action -eq "BACK") { continue }
            if ($parsed.Action -eq "QUIT") { return }
            if ($parsed.Indices.Count -eq 0) {
                Write-Host ((U '  \u00d4i m\u00ecnh ch\u01b0a nh\u1eadn ra l\u1ef1a ch\u1ecdn n\u00e0y, b\u1ea1n g\u00f5 l\u1ea1i s\u1ed1 t\u1eeb 1 \u0111\u1ebfn {0} gi\u00fap m\u00ecnh nha ~') -f $maxN) -ForegroundColor Yellow
                continue
            }

            $targetDir = Join-Path $dlRoot $verFolder
            New-Item -ItemType Directory -Force -Path $targetDir | Out-Null

            $queue = New-Object System.Collections.Generic.List[object]
            foreach ($idx in $parsed.Indices) {
                $tpl = $displayPool[$idx - 1]
                $rel = $tpl.editions.$edKey
                if ($rel) {
                    $leaf = Split-Path -Leaf $rel
                    $queue.Add([pscustomobject]@{ Rel = $rel; Dest = (Join-Path $targetDir $leaf) })
                }
            }

            if ($verKey -eq "v2" -and $edKey -eq "pro_macro") {
                $queue.Add([pscustomobject]@{ Rel = "templates_v2/audio/cozy_focus_loop.wav"; Dest = (Join-Path $targetDir "cozy_focus_loop.wav") })
                $queue.Add([pscustomobject]@{ Rel = "templates_v2/audio/soft_chime.wav";      Dest = (Join-Path $targetDir "soft_chime.wav") })
            }

            if ($verKey -eq "v2" -and ($edKey -eq "google_sheets_edition" -or $edKey -eq "mobile_portrait_sheets")) {
                $queue.Add([pscustomobject]@{ Rel = "scripts/gs_v2_pomodoro_sidebar.gs"; Dest = (Join-Path $targetDir "gs_v2_pomodoro_sidebar.gs") })
            }

            Write-Host ""
            Write-Host ((U '  \u0110ang t\u1ea3i {0} t\u1ec7p v\u00e0o th\u01b0 m\u1ee5c: {1}') -f $queue.Count, $targetDir) -ForegroundColor Yellow
            $okCount = 0
            for ($q = 0; $q -lt $queue.Count; $q++) {
                if (Download-OneFile $queue[$q].Rel $queue[$q].Dest ($q + 1) $queue.Count) {
                    $okCount++
                }
            }

            $doneInner = ((U '  T\u1ea3i xong r\u1ed3i n\u00e8! Th\u00e0nh c\u00f4ng {0}/{1} t\u1ec7p cho b\u1ea1n r\u1ed3i \u0111\u00f3 ~') -f $okCount, $queue.Count).PadRight(70)
            Write-Host ""
            Write-Host (U '  \u250c\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2510') -ForegroundColor Green
            Write-Host ((U '  \u2502{0}\u2502') -f $doneInner) -ForegroundColor White
            Write-Host (U '  \u2514\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2518') -ForegroundColor Green
            Write-Host ((U '  Th\u01b0 m\u1ee5c l\u01b0u: {0}') -f $targetDir) -ForegroundColor DarkCyan
            Write-Host ""

            if ($edKey -eq "pro_macro") {
                Write-Host (U '  T\u1ea3i xong r\u1ed3i n\u00e8! Th\u01b0 m\u1ee5c v\u1eeba t\u1ef1 m\u1edf l\u00ean cho b\u1ea1n \u0111\u00f3.') -ForegroundColor Cyan
                Write-Host (U '  N\u1ebfu Excel hi\u1ec7n thanh v\u00e0ng ph\u00eda tr\u00ean, b\u1ea1n ch\u1ec9 c\u1ea7n b\u1ea5m ''''Enable Content'''' m\u1ed9t l\u1ea7n') -ForegroundColor White
                Write-Host (U '  l\u00e0 \u0111\u1ed3ng h\u1ed3 v\u00e0 nh\u1ea1c ch\u1ea1y m\u01b0\u1ee3t ngay nha.') -ForegroundColor White
            } elseif ($edKey -eq "excel_universal_offline") {
                Write-Host (U '  T\u1ea3i xong r\u1ed3i n\u00e8! Th\u01b0 m\u1ee5c v\u1eeba t\u1ef1 m\u1edf l\u00ean cho b\u1ea1n \u0111\u00f3.') -ForegroundColor Cyan
                Write-Host (U '  B\u1ea1n m\u1edf th\u1eb3ng file b\u1eb1ng Microsoft Excel l\u00e0 tick d\u00f9ng \u0111\u01b0\u1ee3c ngay, kh\u00f4ng c\u1ea7n c\u00e0i th\u00eam g\u00ec nha.') -ForegroundColor White
            } else {
                Write-Host (U '  T\u1ea3i xong r\u1ed3i n\u00e8! B\u1ea1n ch\u1ec9 c\u1ea7n k\u00e9o th\u1ea3 file v\u1eeba t\u1ea3i l\u00ean Google Drive') -ForegroundColor Cyan
                Write-Host (U '  r\u1ed3i m\u1edf b\u1eb1ng Google Trang t\u00ednh l\u00e0 d\u00f9ng \u0111\u01b0\u1ee3c lu\u00f4n nha.') -ForegroundColor White
            }
            Write-Host ""

            try {
                Invoke-Item -Path $targetDir
            } catch {}

            $again = (Read-Host (U '  B\u1ea1n c\u00f3 mu\u1ed1n ch\u1ecdn th\u00eam b\u00e9 kh\u00e1c kh\u00f4ng n\u00e8? (Nh\u1ea5n Enter \u0111\u1ec3 v\u1ec1 menu, g\u00f5 0 \u0111\u1ec3 tho\u00e1t)')).Trim()
            if ($again -eq "0" -or $again -ieq "Q") {
                Write-Host ""
                Write-Host (U '  Ch\u00fac b\u1ea1n m\u1ed9t ng\u00e0y th\u1eadt \u00eam \u00e1i v\u00e0 gi\u1eef nh\u1ecbp th\u00f3i quen th\u1eadt vui nha! ~') -ForegroundColor Magenta
                return
            }
            break
        }
        if ($backToStep1) { continue }
    }
}

Invoke-HabitDownloader
