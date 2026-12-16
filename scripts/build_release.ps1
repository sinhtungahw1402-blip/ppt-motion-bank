$ErrorActionPreference = "Stop"

$RootDir = Split-Path -Parent $PSScriptRoot
Set-Location $RootDir

$VersionPy = Get-Content "$RootDir\backend\version.py" -Raw
if ($VersionPy -match 'APP_VERSION\s*=\s*"([^"]+)"') {
    $AppVersion = $Matches[1]
} else {
    $AppVersion = "1.0.1"
}
Write-Host "Phien ban dong goi: v$AppVersion" -ForegroundColor Yellow

Write-Host "=== [1/5] Build Frontend (React + Vite) ===" -ForegroundColor Cyan
Push-Location "$RootDir\frontend"
npm run build
if ($LASTEXITCODE -ne 0) { throw "Frontend build failed!" }
Pop-Location

Write-Host "=== [2/5] Dong goi PyInstaller -> release\MotionBank\MotionBank.exe ===" -ForegroundColor Cyan
$PyInstaller = Join-Path $RootDir ".venv\Scripts\pyinstaller.exe"
if (-not (Test-Path $PyInstaller)) {
    throw "Khong tim thay pyinstaller.exe trong .venv\Scripts\. Hay cai dat dependencies truoc."
}

& $PyInstaller `
    --noconfirm `
    --clean `
    --distpath "$RootDir\release" `
    --workpath "$RootDir\build" `
    "$RootDir\build_app.spec"

if ($LASTEXITCODE -ne 0) { throw "PyInstaller build failed!" }

$ExePath = Join-Path $RootDir "release\MotionBank\MotionBank.exe"
if (-not (Test-Path $ExePath)) {
    throw "Khong tim thay tep dau ra $ExePath"
}
Write-Host "OK: Da tao $ExePath" -ForegroundColor Green

Write-Host "=== [3/5] Kiem tra Add-in PowerPoint (MotionBank.ppam) ===" -ForegroundColor Cyan
$PpamPath = Join-Path $RootDir "installer\ppt_ribbon\MotionBank.ppam"
$HasPpam = Test-Path $PpamPath
if (-not $HasPpam) {
    Write-Warning "Chua co tep installer\ppt_ribbon\MotionBank.ppam."
    Write-Warning "Hay lam theo installer\ppt_ribbon\BUILD_PPAM_GUIDE.md (hoac chay build_ppam.py sau khi bat Trust VBA) de nhung nut Ribbon vao PowerPoint."
} else {
    Write-Host "OK: Tim thay $PpamPath" -ForegroundColor Green
}

Write-Host "=== [4/5] Dong goi 1 file cai dat duy nhat (PPTMotionBank_Setup_$AppVersion.exe) ===" -ForegroundColor Cyan
$DistInstallerDir = Join-Path $RootDir "dist_installer"
New-Item -ItemType Directory -Force -Path $DistInstallerDir | Out-Null

$IsccCandidates = @(
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "${env:ProgramFiles}\Inno Setup 6\ISCC.exe",
    (Get-Command ISCC.exe -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source -ErrorAction SilentlyContinue)
) | Where-Object { $_ -and (Test-Path $_) }
$IsccExe = $IsccCandidates | Select-Object -First 1

if ($IsccExe -and $HasPpam) {
    Write-Host "Bien dich bo cai bang Inno Setup 6..." -ForegroundColor Cyan
    & $IsccExe "$RootDir\installer\setup.iss"
    if ($LASTEXITCODE -ne 0) { throw "Inno Setup build failed!" }
} else {
    Write-Host "Dong goi bo cai 1 file tu chua (Standalone Setup Wizard .exe)..." -ForegroundColor Cyan
    $PayloadDir = Join-Path $RootDir "installer\payload"
    New-Item -ItemType Directory -Force -Path $PayloadDir | Out-Null

    $ZipPath = Join-Path $PayloadDir "MotionBank.zip"
    if (Test-Path $ZipPath) { Remove-Item $ZipPath -Force }
    Compress-Archive -Path "$RootDir\release\MotionBank\*" -DestinationPath $ZipPath -CompressionLevel Optimal

    $PayloadPpam = Join-Path $PayloadDir "MotionBank.ppam"
    if ($HasPpam) {
        Copy-Item $PpamPath $PayloadPpam -Force
    } elseif (Test-Path $PayloadPpam) {
        Remove-Item $PayloadPpam -Force
    }

    & $PyInstaller `
        --noconfirm `
        --clean `
        --distpath "$DistInstallerDir" `
        --workpath "$RootDir\build\installer" `
        "$RootDir\installer\setup_installer.spec"

    if ($LASTEXITCODE -ne 0) { throw "Standalone Setup Wizard build failed!" }
}

$SetupExe = Join-Path $DistInstallerDir "PPTMotionBank_Setup_$AppVersion.exe"
if (-not (Test-Path $SetupExe)) {
    throw "Khong tim thay file cai dat dau ra: $SetupExe"
}

Write-Host "=== [5/5] Tao tep manifest cap nhat Online (dist_installer\latest.json) ===" -ForegroundColor Cyan
$Sha256 = (Get-FileHash -Path $SetupExe -Algorithm SHA256).Hash.ToLower()
$LatestJsonPath = Join-Path $DistInstallerDir "latest.json"
$ManifestObj = [ordered]@{
    version      = $AppVersion
    published_at = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    changelog    = "- Ngan hang 15 hieu ung Animation & Morph chuyen nghiep`n- Tu dong phoi hop tao Slide mau co the nhap noi dung`n- Phan tich Video mau -> Tong hop chum hieu ung`n- Reverse-Capture hoc hieu ung tu Slide & Cap nhat Online 1 cham"
    download_url = "https://github.com/sinhtungahw1402-blip/ppt-motion-bank/releases/download/v$AppVersion/PPTMotionBank_Setup_$AppVersion.exe"
    sha256       = $Sha256
    file_size_mb = [math]::Round((Get-Item $SetupExe).Length / 1MB, 2)
}
$ManifestObj | ConvertTo-Json -Depth 4 | Set-Content -Path $LatestJsonPath -Encoding UTF8

Write-Host "HOAN TAT! File cai dat: $SetupExe ($($ManifestObj.file_size_mb) MB)" -ForegroundColor Green
Write-Host "Manifest cap nhat: $LatestJsonPath (SHA-256: $Sha256)" -ForegroundColor Green
