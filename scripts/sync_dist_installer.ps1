param(
    # Thư mục nhận file cài đặt. Mặc định là dist_installer trong thư mục gốc
    # của dự án (ví dụ D:\ppt-motion-bank\dist_installer khi chạy tại máy thầy).
    [string]$Destination = "",
    # Phiên bản muốn tải. Mặc định lấy từ backend/version.py.
    [string]$Version = ""
)

$ErrorActionPreference = "Stop"

$RootDir = Split-Path -Parent $PSScriptRoot
if (-not $Destination) {
    $Destination = Join-Path $RootDir "dist_installer"
}
New-Item -ItemType Directory -Force -Path $Destination | Out-Null

if (-not $Version) {
    $VersionPy = Get-Content (Join-Path $RootDir "backend\version.py") -Raw
    if ($VersionPy -match 'APP_VERSION\s*=\s*"([^"]+)"') {
        $Version = $Matches[1]
    } else {
        throw "Khong doc duoc APP_VERSION trong backend/version.py"
    }
}

# Tải thẳng từ địa chỉ Release, không gọi GitHub API, để tránh giới hạn
# số lượt gọi API của địa chỉ IP dùng chung.
$Repo = "sinhtungahw1402-blip/ppt-motion-bank"
$BaseUrl = "https://github.com/$Repo/releases/download/v$Version"
$SetupName = "PPTMotionBank_Setup_$Version.exe"
$Headers = @{ "User-Agent" = "PPTMotionBank-Sync" }

$TempDir = Join-Path ([System.IO.Path]::GetTempPath()) "PPTMotionBank_Sync"
New-Item -ItemType Directory -Force -Path $TempDir | Out-Null

Write-Host "Dang tai PPT Motion Bank v$Version tu GitHub Release..." -ForegroundColor Cyan

$ManifestTemp = Join-Path $TempDir "latest.json"
Invoke-WebRequest -Uri "$BaseUrl/latest.json" -Headers $Headers -OutFile $ManifestTemp
$Manifest = Get-Content $ManifestTemp -Raw -Encoding UTF8 | ConvertFrom-Json
if ($Manifest.version -ne $Version) {
    throw "latest.json ghi phien ban $($Manifest.version), khong khop $Version"
}

$SetupTemp = Join-Path $TempDir $SetupName
Invoke-WebRequest -Uri "$BaseUrl/$SetupName" -Headers $Headers -OutFile $SetupTemp

if ($Manifest.sha256) {
    $Actual = (Get-FileHash -Path $SetupTemp -Algorithm SHA256).Hash.ToLower()
    if ($Actual -ne ([string]$Manifest.sha256).ToLower()) {
        Remove-Item $SetupTemp -Force
        throw "Ma SHA-256 cua $SetupName khong khop. Da huy, khong ghi de file cu."
    }
    Write-Host "OK SHA-256: $SetupName" -ForegroundColor Green
}

Move-Item -Path $SetupTemp -Destination (Join-Path $Destination $SetupName) -Force
Move-Item -Path $ManifestTemp -Destination (Join-Path $Destination "latest.json") -Force

Write-Host "HOAN TAT! File cai dat v$Version da nam trong $Destination" -ForegroundColor Green
