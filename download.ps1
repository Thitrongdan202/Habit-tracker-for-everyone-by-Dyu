# Habit & Focus Tracker Downloader - by Dyu (Windows PowerShell 5.1+ / 7+)
# Chạy nhanh trong 1 dòng:
#   irm https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/v6-editorial-animals/download.ps1 | iex

$ErrorActionPreference = "Stop"

# Đổi thành "main" sau khi merge nhánh phụ vào main
$DEFAULT_BRANCH = "v6-editorial-animals"
$REPO_SLUG      = "Thitrongdan202/Habit-tracker-for-everyone-by-Dyu"
$REPO_RAW       = "https://raw.githubusercontent.com/$REPO_SLUG/$DEFAULT_BRANCH"

try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    [Console]::InputEncoding  = [System.Text.Encoding]::UTF8
    $OutputEncoding           = [System.Text.Encoding]::UTF8
} catch {}

try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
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

function Load-Manifest {
    $url = "$REPO_RAW/manifest.json"
    Write-Host ""
    Write-Host "Đang tải danh sách mẫu mới nhất..." -ForegroundColor DarkGray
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
        Write-Host "Không thể kết nối tới GitHub để tải danh sách mẫu: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "Hãy kiểm tra kết nối mạng rồi thử lại nhé." -ForegroundColor Yellow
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
        Write-Host ("Xong! ({0} KB)" -f $kb) -ForegroundColor Green
        return $true
    } catch {
        Write-Host ("Lỗi: {0}" -f $_.Exception.Message) -ForegroundColor Red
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

$manifest = Load-Manifest
$dlRoot   = Get-DownloadsRoot

while ($true) {
    Write-Host ""
    Write-Host "======================================================================" -ForegroundColor Cyan
    Write-Host "   HABIT & FOCUS TRACKER COLLECTION - BY DYU" -ForegroundColor White
    Write-Host "   Chọn mẫu dễ dàng trong 3 bước - Tự mở thư mục ngay sau khi tải" -ForegroundColor DarkGray
    Write-Host "======================================================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "BƯỚC 1 - CHỌN BỘ SƯU TẬP:" -ForegroundColor Yellow
    Write-Host "  [1] Bộ Mới - Version 2 (#121-#130): 10 Con Vật Editorial + Đồng Hồ Tập Trung & Nhạc" -ForegroundColor Green
    Write-Host "  [2] Bộ Đầy Đủ - Version 1 (#01-#120): Chiikawa, Pokémon, Mèo Shota, Lễ Hội, Core" -ForegroundColor Cyan
    Write-Host "  [0] Thoát" -ForegroundColor DarkGray
    Write-Host ""
    $vChoice = (Read-Host "Nhập lựa chọn của bạn (1, 2 hoặc 0)").Trim()

    if ($vChoice -eq "0" -or $vChoice -ieq "Q") {
        Write-Host "Hẹn gặp lại bạn nhé!" -ForegroundColor DarkGray
        break
    }
    if ($vChoice -ne "1" -and $vChoice -ne "2") {
        Write-Host "Vui lòng chỉ nhập 1, 2 hoặc 0." -ForegroundColor Red
        continue
    }

    $verKey     = if ($vChoice -eq "1") { "v2" } else { "v1" }
    $verFolder  = if ($vChoice -eq "1") { "Version2_Editorial" } else { "Version1_Collection" }
    $verTitle   = if ($vChoice -eq "1") { "Version 2 - 10 Con Vật Editorial (#121-#130)" } else { "Version 1 - Bộ Đầy Đủ (#01-#120)" }
    $pool       = @($manifest.templates | Where-Object { $_.version -eq $verKey })

    if ($pool.Count -eq 0) {
        Write-Host "Chưa tìm thấy danh sách mẫu cho phiên bản này." -ForegroundColor Red
        continue
    }

    $backToStep1 = $false
    while ($true) {
        Write-Host ""
        Write-Host "----------------------------------------------------------------------" -ForegroundColor DarkGray
        Write-Host "BƯỚC 2 - BẠN MUỐN DÙNG TRÊN ĐÂU? ($verTitle)" -ForegroundColor Yellow
        Write-Host "  [1] Excel máy tính - Có Đồng Hồ & Hiệu Ứng (Khuyên dùng)" -ForegroundColor Green
        Write-Host "  [2] Excel máy tính - Bản nhẹ cơ bản" -ForegroundColor Cyan
        Write-Host "  [3] Google Sheets trên máy tính" -ForegroundColor White
        Write-Host "  [4] Google Sheets trên điện thoại" -ForegroundColor White
        Write-Host "  [B] Quay lại Bước 1" -ForegroundColor DarkGray
        Write-Host ""
        $eChoice = (Read-Host "Nhập lựa chọn của bạn (1-4 hoặc B)").Trim().ToUpperInvariant()

        if ($eChoice -eq "B") { $backToStep1 = $true; break }
        if ($eChoice -eq "0" -or $eChoice -eq "Q") { exit 0 }

        $edKey   = $null
        $edLabel = ""
        switch ($eChoice) {
            "1" { $edKey = "pro_macro";               $edLabel = "Excel máy tính - Có Đồng Hồ & Hiệu Ứng" }
            "2" { $edKey = "excel_universal_offline"; $edLabel = "Excel máy tính - Bản nhẹ cơ bản" }
            "3" { $edKey = "google_sheets_edition";   $edLabel = "Google Sheets trên máy tính" }
            "4" { $edKey = "mobile_portrait_sheets";  $edLabel = "Google Sheets trên điện thoại" }
            default {
                Write-Host "Vui lòng nhập số từ 1 đến 4 hoặc B để quay lại." -ForegroundColor Red
                continue
            }
        }

        Write-Host ""
        Write-Host "----------------------------------------------------------------------" -ForegroundColor DarkGray
        Write-Host "BƯỚC 3 - CHỌN MẪU YÊU THÍCH ($edLabel)" -ForegroundColor Yellow
        Write-Host ""

        $displayPool = $pool
        if ($verKey -eq "v1") {
            Write-Host "  Chọn nhóm trong Version 1 để xem gọn hơn:" -ForegroundColor DarkGray
            Write-Host "    [1] Tất cả 120 mẫu (#01-#120)"
            Write-Host "    [2] Pokémon (#111-#120), Chiikawa (#102-#110) & Mèo Shota (#101)"
            Write-Host "    [3] Từ Vựng Chiikawa (#96-#100) & Lễ Hội Noel / Năm Mới (#81-#95)"
            Write-Host "    [4] Loopy & Lotso (#61-#80)"
            Write-Host "    [5] Core: Capybara, Digimon, Thú Cưng & Thiên Nhiên (#01-#60)"
            $gChoice = (Read-Host "  Chọn nhóm (1-5, nhấn Enter để xem nhóm 2)").Trim()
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
            Write-Host ("  {0,3}. {1}" -f ($i + 1), $item.title_vi) -ForegroundColor White
        }

        Write-Host ""
        Write-Host "  Nhập số để tải 1 mẫu (vd: 2), nhập nhiều mẫu (vd: 1,2,5)," -ForegroundColor Cyan
        Write-Host "  hoặc gõ A để tải hết bộ này, B để quay lại." -ForegroundColor Cyan
        $rawSel = Read-Host "Lựa chọn của bạn"
        $parsed = Parse-Selection $rawSel $displayPool.Count

        if ($parsed.Action -eq "BACK") { continue }
        if ($parsed.Action -eq "QUIT") { exit 0 }
        if ($parsed.Indices.Count -eq 0) {
            Write-Host "Chưa nhận diện được số mẫu hợp lệ, hãy thử lại nhé." -ForegroundColor Red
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
        Write-Host ("Đang tải {0} tệp vào thư mục: {1}" -f $queue.Count, $targetDir) -ForegroundColor Yellow
        $okCount = 0
        for ($q = 0; $q -lt $queue.Count; $q++) {
            if (Download-OneFile $queue[$q].Rel $queue[$q].Dest ($q + 1) $queue.Count) {
                $okCount++
            }
        }

        Write-Host ""
        Write-Host "======================================================================" -ForegroundColor Green
        Write-Host ("  HOÀN TẤT! Đã tải thành công {0}/{1} tệp." -f $okCount, $queue.Count) -ForegroundColor Green
        Write-Host ("  Thư mục lưu: {0}" -f $targetDir) -ForegroundColor White
        Write-Host "======================================================================" -ForegroundColor Green
        if ($edKey -eq "pro_macro") {
            Write-Host "  Cách mở dùng ngay: Mở tệp bằng Microsoft Excel -> nhấn 'Enable Content' (nếu hỏi)" -ForegroundColor Cyan
            Write-Host "  để bật Đồng Hồ Tập Trung, Nhạc nền và tự lưu nhiều tháng/năm." -ForegroundColor Cyan
        } elseif ($edKey -eq "excel_universal_offline") {
            Write-Host "  Cách mở dùng ngay: Mở thẳng tệp bằng Microsoft Excel và tick trực tiếp, không cần cài thêm." -ForegroundColor Cyan
        } else {
            Write-Host "  Cách mở dùng ngay: Tải tệp lên Google Drive -> Mở bằng Google Trang tính" -ForegroundColor Cyan
            Write-Host "  -> chọn Tệp > Lưu dưới dạng Google Trang tính để dùng mượt trên mọi thiết bị." -ForegroundColor Cyan
        }
        Write-Host ""

        try {
            Invoke-Item -Path $targetDir
        } catch {}

        $again = (Read-Host "Bạn có muốn tải thêm mẫu khác không? (Enter để quay lại menu, 0 để thoát)").Trim()
        if ($again -eq "0" -or $again -ieq "Q") { exit 0 }
        break
    }
    if ($backToStep1) { continue }
}
