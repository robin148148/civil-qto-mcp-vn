@echo off
chcp 65001 >nul
title Cai dat nhanh CIVIL-QTO-MCP-VN (Chuan Xay dung Viet Nam)

echo ====================================================================
echo   CAI DAT NHANH CIVIL-QTO-MCP-VN (CHUAN XAY DUNG VIET NAM)
echo   VN-2000 ^| TCVN ^| TT11/12/13/2021/TT-BXD ^| Phu luc 03a ND 99/2021
echo ====================================================================
echo.

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ErrorActionPreference = 'Stop';" ^
  "$scriptDir = '%~dp0'.TrimEnd('\');" ^
  "$installRoot = Join-Path $env:LOCALAPPDATA 'civil-qto-mcp-vn';" ^
  "$zipUrl = 'https://github.com/robin148148/civil-qto-mcp-vn/archive/refs/heads/main.zip';" ^
  "Write-Host '[1/4] Kiem tra cong cu Python / uv...' -ForegroundColor Cyan;" ^
  "$uvCmd = Get-Command uv -ErrorAction SilentlyContinue;" ^
  "if (-not $uvCmd) {" ^
  "  $uvLocal = Join-Path $env:USERPROFILE '.local\bin\uv.exe';" ^
  "  if (Test-Path $uvLocal) { $env:PATH = (Split-Path $uvLocal) + ';' + $env:PATH; $uvCmd = Get-Command uv -ErrorAction SilentlyContinue }" ^
  "}" ^
  "if (-not $uvCmd) {" ^
  "  $pyCmd = Get-Command python -ErrorAction SilentlyContinue;" ^
  "  if (-not $pyCmd) {" ^
  "    Write-Host '  -> Chua thay Python/uv. Dang tu dong cai dat uv (khong can quyen Admin)...' -ForegroundColor Yellow;" ^
  "    Invoke-RestMethod https://astral.sh/uv/install.ps1 | Invoke-Expression;" ^
  "    $env:PATH = (Join-Path $env:USERPROFILE '.local\bin') + ';' + (Join-Path $env:USERPROFILE '.cargo\bin') + ';' + $env:PATH;" ^
  "    $uvCmd = Get-Command uv -ErrorAction SilentlyContinue;" ^
  "  }" ^
  "}" ^
  "$localProj = Join-Path $scriptDir 'pyproject.toml';" ^
  "$srcDir = $null;" ^
  "if (Test-Path $localProj) {" ^
  "  Write-Host ('[2/4] Phat hien ma nguon tai cho: ' + $scriptDir) -ForegroundColor Cyan;" ^
  "  $srcDir = $scriptDir;" ^
  "} else {" ^
  "  Write-Host '[2/4] Dang tai ban Viet hoa moi nhat tu GitHub...' -ForegroundColor Cyan;" ^
  "  New-Item -ItemType Directory -Force -Path $installRoot | Out-Null;" ^
  "  $zipPath = Join-Path $installRoot 'repo.zip';" ^
  "  $extractDir = Join-Path $installRoot 'src';" ^
  "  if (Test-Path $extractDir) { Remove-Item -Recurse -Force $extractDir }" ^
  "  Invoke-WebRequest -Uri $zipUrl -OutFile $zipPath -UseBasicParsing;" ^
  "  Expand-Archive -Path $zipPath -DestinationPath $extractDir -Force;" ^
  "  Remove-Item -Force $zipPath;" ^
  "  $srcDir = (Get-ChildItem -Directory $extractDir | Select-Object -First 1).FullName;" ^
  "}" ^
  "$venvDir = Join-Path $srcDir '.venv';" ^
  "$venvPy = Join-Path $venvDir 'Scripts\python.exe';" ^
  "Write-Host '[3/4] Dang khoi tao moi truong ao va cai dat cac thu vien CAD/Excel...' -ForegroundColor Cyan;" ^
  "if ($uvCmd) {" ^
  "  if (-not (Test-Path $venvPy)) { & uv venv $venvDir --python 3.12 }" ^
  "  & uv pip install --python $venvPy $srcDir;" ^
  "} else {" ^
  "  if (-not (Test-Path $venvPy)) { & python -m venv $venvDir }" ^
  "  & $venvPy -m pip install --upgrade pip;" ^
  "  & $venvPy -m pip install $srcDir;" ^
  "}" ^
  "if (-not (Test-Path $venvPy)) { throw 'Khong khoi tao duoc moi truong Python .venv' }" ^
  "Write-Host '[4/4] Dang tu dong cau hinh MCP (Antigravity / Claude / Cursor) va kiem tra loi...' -ForegroundColor Cyan;" ^
  "& $venvPy -m civil_qto_mcp.server --install --no-pause;" ^
  "if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }"

if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [LOI] Qua trinh cai dat gap su co. Vui long kiem tra ket noi mang hoac chup man hinh loi.
    pause
    exit /b 1
)

echo.
echo [THANH CONG] Da cai dat xong! Hay khoi dong lai Antigravity / Claude Desktop / Cursor.
pause
