# Habit & Focus Tracker Downloader - by Dyu (Windows PowerShell 5.1+ / 7+)
# Chạy nhanh chỉ với 1 dòng lệnh:
#   irm https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/version2/download.ps1 | iex

$ErrorActionPreference = "Stop"

# Đổi thành "main" sau khi merge nhánh version2 vào main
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
    Write-Host "  ┌────────────────────────────────────────────────────────────────────────┐" -ForegroundColor Cyan
    Write-Host "  │  Chào bạn nhé! Cùng chọn một mẫu Habit Tracker thật xinh của Dyu nào ~ │" -ForegroundColor White
    Write-Host "  │  Bạn chỉ cần gõ số muốn chọn rồi bấm phím Enter là xong nha!           │" -ForegroundColor Magenta
    Write-Host "  └────────────────────────────────────────────────────────────────────────┘" -ForegroundColor Cyan
}

function Load-Manifest {
    $url = "$REPO_RAW/manifest.json"
    Write-Host ""
    Write-Host "  Đang lấy danh sách các bé xinh nhất cho bạn, đợi 1 xíu nhé..." -ForegroundColor DarkCyan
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
        Write-Host "  Ôi, máy chưa kết nối được tới GitHub để lấy danh sách mẫu nè." -ForegroundColor Yellow
        Write-Host "  Bạn kiểm tra lại Wi-Fi / mạng rồi mở chạy lại giúp mình nha ~" -ForegroundColor Gray
        exit 1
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
    Write-Host -NoNewline ("  [{0}/{1}] Đang tải {2} ... " -f $Idx, $Total, $leaf) -ForegroundColor Cyan
    try {
        Invoke-WebRequest -Uri $url -OutFile $DestPath -UseBasicParsing
        Unblock-File -Path $DestPath -ErrorAction SilentlyContinue
        $kb = [math]::Round((Get-Item $DestPath).Length / 1024, 1)
        Write-Host ("Xong rồi nè! ({0} KB)" -f $kb) -ForegroundColor Green
        return $true
    } catch {
        Write-Host "Chưa tải được tệp này, bạn thử lại sau nhé ~" -ForegroundColor Yellow
        return $false
    }
}

function Parse-Selection([string]$InputText, [int]$MaxNum) {
    $trim = $InputText.Trim().ToUpperInvariant()
    if ($trim -eq "B" -or $trim -eq "BACK") { return @{ Action = "BACK"; Indices = @() } }
    if ($trim -eq "0" -or $trim -eq "Q" -or $trim -eq "EXIT") { return @{ Action = "QUIT"; Indices = @() } }
    if ($trim -eq "A" -or $trim -eq "ALL") { return @{ Action = "OK"; Indices = @(1..$MaxNum) } }

    $list = New-Object System.Collections.Generic.List[int]
    $tokens = $trim -split '[,\s]+' | Where-Object { $_ -ne "" }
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

if ($env:HABIT_PREVIEW_MENU -eq "1") {
    Show-WelcomeBox
    Write-Host ""
    Write-Host "  Bước 1 — Bạn muốn xem bộ sưu tập nào nè?" -ForegroundColor Yellow
    Write-Host "    [1] Bộ Mới - Version 2 (#121 - #130): 10 Bé Động Vật Pastel + Đồng Hồ Focus & Nhạc Chill (Khuyên thử!)" -ForegroundColor Cyan
    Write-Host "    [2] Bộ Đầy Đủ - Version 1 (#01 - #120): Chiikawa, Pokémon, Mèo Shota, Lễ Hội, Cute Core" -ForegroundColor White
    Write-Host "    [0] Thoát ra ngoài" -ForegroundColor DarkGray
    Write-Host ""
    exit 0
}

$manifest = Load-Manifest
$dlRoot   = Get-DownloadsRoot

while ($true) {
    Show-WelcomeBox
    Write-Host ""
    Write-Host "  Bước 1 — Bạn muốn xem bộ sưu tập nào nè?" -ForegroundColor Yellow
    Write-Host "    [1] Bộ Mới - Version 2 (#121 - #130): 10 Bé Động Vật Pastel + Đồng Hồ Focus & Nhạc Chill (Khuyên thử!)" -ForegroundColor Cyan
    Write-Host "    [2] Bộ Đầy Đủ - Version 1 (#01 - #120): Chiikawa, Pokémon, Mèo Shota, Lễ Hội, Cute Core" -ForegroundColor White
    Write-Host "    [0] Thoát ra ngoài" -ForegroundColor DarkGray
    Write-Host ""
    $vChoice = (Read-Host "  Gõ 1, 2 hoặc 0 rồi bấm Enter").Trim()

    if ($vChoice -eq "0" -or $vChoice -ieq "Q") {
        Write-Host ""
        Write-Host "  Chúc bạn một ngày thật êm ái và giữ nhịp thói quen thật vui nha! Hẹn gặp lại ~" -ForegroundColor Magenta
        Write-Host ""
        break
    }
    if ($vChoice -ne "1" -and $vChoice -ne "2") {
        Write-Host "  Ôi mình chưa nhận ra lựa chọn này, bạn gõ số 1, 2 hoặc 0 giúp mình nha ~" -ForegroundColor Yellow
        continue
    }

    $verKey    = if ($vChoice -eq "1") { "v2" } else { "v1" }
    $verFolder = if ($vChoice -eq "1") { "Version2_Editorial" } else { "Version1_Collection" }
    $verTitle  = if ($vChoice -eq "1") { "Bộ Mới - Version 2 (10 Bé Động Vật Pastel)" } else { "Bộ Đầy Đủ - Version 1 (#01 - #120)" }
    $pool      = @($manifest.templates | Where-Object { $_.version -eq $verKey })

    if ($pool.Count -eq 0) {
        Write-Host "  Hiện chưa thấy danh sách mẫu cho mục này, bạn thử chọn lại nhé ~" -ForegroundColor Yellow
        continue
    }

    $backToStep1 = $false
    while ($true) {
        Write-Host ""
        Write-Host "  ──────────────────────────────────────────────────────────────────────" -ForegroundColor DarkCyan
        Write-Host "  Bước 2 — Bạn hay dùng trên máy nào nhất? ($verTitle)" -ForegroundColor Yellow
        Write-Host "    [1] Excel trên máy tính - Bản Đầy Đủ (Có Đồng hồ đếm ngược, Nhạc & Chuyển động xinh)" -ForegroundColor Cyan
        Write-Host "    [2] Excel trên máy tính - Bản Nhẹ (Chỉ tick & theo dõi, mở cực nhanh)" -ForegroundColor White
        Write-Host "    [3] Google Sheets trên máy tính (Dùng online trên trình duyệt)" -ForegroundColor White
        Write-Host "    [4] Google Sheets trên điện thoại (Bản dọc tiện tay cầm 1 tay)" -ForegroundColor White
        Write-Host "    [B] Quay lại Bước 1" -ForegroundColor DarkGray
        Write-Host ""
        $eChoice = (Read-Host "  Gõ số từ 1 đến 4 (hoặc B để quay lại) rồi bấm Enter").Trim().ToUpperInvariant()

        if ($eChoice -eq "B") { $backToStep1 = $true; break }
        if ($eChoice -eq "0" -or $eChoice -eq "Q") { exit 0 }

        $edKey   = $null
        $edLabel = ""
        switch ($eChoice) {
            "1" { $edKey = "pro_macro";               $edLabel = "Excel máy tính - Bản Đầy Đủ" }
            "2" { $edKey = "excel_universal_offline"; $edLabel = "Excel máy tính - Bản Nhẹ" }
            "3" { $edKey = "google_sheets_edition";   $edLabel = "Google Sheets trên máy tính" }
            "4" { $edKey = "mobile_portrait_sheets";  $edLabel = "Google Sheets trên điện thoại" }
            default {
                Write-Host "  Ôi mình chưa nhận ra lựa chọn này, bạn gõ số từ 1 đến 4 giúp mình nha ~" -ForegroundColor Yellow
                continue
            }
        }

        Write-Host ""
        Write-Host "  ──────────────────────────────────────────────────────────────────────" -ForegroundColor DarkCyan
        Write-Host "  Bước 3 — Chọn bé bạn thích nhất nha ($edLabel):" -ForegroundColor Yellow
        Write-Host ""

        $displayPool = $pool
        if ($verKey -eq "v1") {
            Write-Host "  Chọn nhóm trong Version 1 cho gọn mắt nè:" -ForegroundColor Magenta
            Write-Host "    [1] Xem hết 120 mẫu (#01 - #120)" -ForegroundColor White
            Write-Host "    [2] Pokémon (#111 - #120), Chiikawa (#102 - #110) & Mèo Shota (#101)" -ForegroundColor Cyan
            Write-Host "    [3] Từ Vựng Chiikawa (#96 - #100) & Lễ Hội Giáng Sinh / Năm Mới (#81 - #95)" -ForegroundColor White
            Write-Host "    [4] Hải Ly Loopy & Gấu Dâu Lotso (#61 - #80)" -ForegroundColor White
            Write-Host "    [5] Core: Capybara, Digimon, Thú Cưng & Hoa Lá (#01 - #60)" -ForegroundColor White
            Write-Host ""
            $gChoice = (Read-Host "  Chọn nhóm từ 1 đến 5 (nhấn Enter luôn để xem nhóm 2)").Trim()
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
        Write-Host "  Cách chọn siêu dễ nè:" -ForegroundColor Magenta
        Write-Host "    • Gõ 2 rồi nhấn Enter để tải 1 mẫu." -ForegroundColor Cyan
        Write-Host "    • Gõ 1,2,5 để tải cùng lúc nhiều mẫu." -ForegroundColor Cyan
        Write-Host ("    • Gõ A để tải trọn bộ {0} mẫu luôn." -f $maxN) -ForegroundColor Cyan
        Write-Host "    • Gõ B để quay lại bước trước." -ForegroundColor DarkGray
        Write-Host ""
        $rawSel = Read-Host "  Bạn chọn mẫu nào nè"
        $parsed = Parse-Selection $rawSel $maxN

        if ($parsed.Action -eq "BACK") { continue }
        if ($parsed.Action -eq "QUIT") { exit 0 }
        if ($parsed.Indices.Count -eq 0) {
            Write-Host ("  Ôi mình chưa nhận ra lựa chọn này, bạn gõ lại số từ 1 đến {0} giúp mình nha ~" -f $maxN) -ForegroundColor Yellow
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
        Write-Host ("  Đang tải {0} tệp vào thư mục: {1}" -f $queue.Count, $targetDir) -ForegroundColor Yellow
        $okCount = 0
        for ($q = 0; $q -lt $queue.Count; $q++) {
            if (Download-OneFile $queue[$q].Rel $queue[$q].Dest ($q + 1) $queue.Count) {
                $okCount++
            }
        }

        Write-Host ""
        Write-Host "  ┌──────────────────────────────────────────────────────────────────────┐" -ForegroundColor Green
        Write-Host ("  │  Tải xong rồi nè! Thành công {0}/{1} tệp cho bạn rồi đó ~              │" -f $okCount, $queue.Count) -ForegroundColor White
        Write-Host "  └──────────────────────────────────────────────────────────────────────┘" -ForegroundColor Green
        Write-Host ("  Thư mục lưu: {0}" -f $targetDir) -ForegroundColor DarkCyan
        Write-Host ""

        if ($edKey -eq "pro_macro") {
            Write-Host "  Tải xong rồi nè! Thư mục vừa tự mở lên cho bạn đó." -ForegroundColor Cyan
            Write-Host "  Nếu Excel hiện thanh vàng phía trên, bạn chỉ cần bấm 'Enable Content' một lần" -ForegroundColor White
            Write-Host "  là đồng hồ và nhạc chạy mượt ngay nha." -ForegroundColor White
        } elseif ($edKey -eq "excel_universal_offline") {
            Write-Host "  Tải xong rồi nè! Thư mục vừa tự mở lên cho bạn đó." -ForegroundColor Cyan
            Write-Host "  Bạn mở thẳng file bằng Microsoft Excel là tick dùng được ngay, không cần cài thêm gì nha." -ForegroundColor White
        } else {
            Write-Host "  Tải xong rồi nè! Bạn chỉ cần kéo thả file vừa tải lên Google Drive" -ForegroundColor Cyan
            Write-Host "  rồi mở bằng Google Trang tính là dùng được luôn nha." -ForegroundColor White
        }
        Write-Host ""

        try {
            Invoke-Item -Path $targetDir
        } catch {}

        $again = (Read-Host "  Bạn có muốn chọn thêm bé khác không nè? (Nhấn Enter để về menu, gõ 0 để thoát)").Trim()
        if ($again -eq "0" -or $again -ieq "Q") {
            Write-Host ""
            Write-Host "  Chúc bạn một ngày thật êm ái và giữ nhịp thói quen thật vui nha! ~" -ForegroundColor Magenta
            exit 0
        }
        break
    }
    if ($backToStep1) { continue }
}
