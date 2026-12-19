param(
    # Thư mục nhận file cài đặt. Mặc định là dist_installer trong thư mục gốc
    # của dự án (ví dụ D:\ppt-motion-bank\dist_installer khi chạy tại máy thầy).
    [string]$Destination = ""
)

$ErrorActionPreference = "Stop"

$RootDir = Split-Path -Parent $PSScriptRoot
if (-not $Destination) {
    $Destination = Join-Path $RootDir "dist_installer"
}
New-Item -ItemType Directory -Force -Path $Destination | Out-Null

$Repo = "sinhtungahw1402-blip/ppt-motion-bank"
$Headers = @{
    "User-Agent" = "PPTMotionBank-Sync"
    "Accept"     = "application/vnd.github+json"
}

Write-Host "Dang kiem tra ban phat hanh moi nhat tren GitHub..." -ForegroundColor Cyan
$Release = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo/releases/latest" -Headers $Headers
$Version = ([string]$Release.tag_name).TrimStart("v", "V")
Write-Host "Ban moi nhat: v$Version" -ForegroundColor Yellow

$SetupName = "PPTMotionBank_Setup_$Version.exe"
$SetupAsset = $Release.assets | Where-Object { $_.name -eq $SetupName } | Select-Object -First 1
if (-not $SetupAsset) {
    throw "Release v$Version khong co file $SetupName"
}
$ManifestAsset = $Release.assets | Where-Object { $_.name -eq "latest.json" } | Select-Object -First 1

$TempDir = Join-Path ([System.IO.Path]::GetTempPath()) "PPTMotionBank_Sync"
New-Item -ItemType Directory -Force -Path $TempDir | Out-Null

function Download-Asset {
    param($Asset, [string]$TargetPath)
    $TempPath = Join-Path $TempDir $Asset.name
    Invoke-WebRequest -Uri $Asset.browser_download_url -Headers $Headers -OutFile $TempPath
    if ($Asset.digest -and $Asset.digest -like "sha256:*") {
        $Expected = $Asset.digest.Substring(7).ToLower()
        $Actual = (Get-FileHash -Path $TempPath -Algorithm SHA256).Hash.ToLower()
        if ($Actual -ne $Expected) {
            Remove-Item $TempPath -Force
            throw "Ma SHA-256 cua $($Asset.name) khong khop. Da huy, khong ghi de file cu."
        }
        Write-Host "OK SHA-256: $($Asset.name)" -ForegroundColor Green
    }
    Move-Item -Path $TempPath -Destination $TargetPath -Force
    Write-Host "Da luu: $TargetPath" -ForegroundColor Green
}

Download-Asset -Asset $SetupAsset -TargetPath (Join-Path $Destination $SetupName)
if ($ManifestAsset) {
    Download-Asset -Asset $ManifestAsset -TargetPath (Join-Path $Destination "latest.json")
}

Write-Host "HOAN TAT! File cai dat v$Version da nam trong $Destination" -ForegroundColor Green
