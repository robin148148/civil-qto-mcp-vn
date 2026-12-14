# Script đóng gói file thực thi độc lập dist\civil-qto-mcp-vn.exe (PyInstaller)
$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $repoRoot

$py = Join-Path $repoRoot ".venv\Scripts\python.exe"
if (-not (Test-Path $py)) {
    throw "Không tìm thấy .venv\Scripts\python.exe. Hãy cài môi trường ảo trước."
}

Write-Host "[1/3] Kiểm tra và cài đặt PyInstaller trong .venv..." -ForegroundColor Cyan
$hasPyInstaller = & $py -c "import importlib.util; print('YES' if importlib.util.find_spec('PyInstaller') else 'NO')"
if ($hasPyInstaller.Trim() -ne "YES") {
    $prevPref = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    & $py -m pip install pyinstaller
    $pipRc = $LASTEXITCODE
    $ErrorActionPreference = $prevPref
    if ($pipRc -ne 0) { exit $pipRc }
}

Write-Host "[2/3] Đang đóng gói file độc lập dist\civil-qto-mcp-vn.exe..." -ForegroundColor Cyan
$prevPref = $ErrorActionPreference
$ErrorActionPreference = "Continue"
& $py -m PyInstaller `
    --noconfirm `
    --clean `
    --onefile `
    --console `
    --name "civil-qto-mcp-vn" `
    --paths "src" `
    --collect-binaries "shapely" `
    --collect-data "shapely" `
    --collect-data "ezdxf" `
    --collect-data "mcp" `
    --collect-submodules "mcp.server" `
    --collect-submodules "mcp.shared" `
    --collect-submodules "mcp_types" `
    --collect-submodules "pydantic" `
    --collect-submodules "openpyxl" `
    --exclude-module "mcp.cli" `
    --hidden-import "civil_qto_mcp.server" `
    --hidden-import "civil_qto_mcp.installer" `
    --hidden-import "civil_qto_mcp.resources_and_prompts" `
    --hidden-import "anyio._backends._asyncio" `
    "packaging\entrypoint.py"
$pyiRc = $LASTEXITCODE
$ErrorActionPreference = $prevPref
if ($pyiRc -ne 0) { exit $pyiRc }

$exePath = Join-Path $repoRoot "dist\civil-qto-mcp-vn.exe"
if (-not (Test-Path $exePath)) {
    throw "Không tìm thấy file đầu ra: $exePath"
}

$sizeMb = [Math]::Round((Get-Item $exePath).Length / 1MB, 2)
Write-Host "[3/3] Kiểm tra tự vận hành (.exe --self-test & --version)..." -ForegroundColor Cyan
& $exePath --version
& $exePath --self-test
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "`nĐÓNG GÓI THÀNH CÔNG: $exePath ($sizeMb MB)" -ForegroundColor Green
