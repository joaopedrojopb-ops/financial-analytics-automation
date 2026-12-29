# Build PyInstaller do Executavel Demo (Portfólio / GitHub)
# Uso: powershell -ExecutionPolicy Bypass -File .\scripts\build_demo_exe.ps1
$ErrorActionPreference = "Stop"

$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$entry    = Join-Path $repoRoot "src\jarvis_app.py"
$srcDir   = Join-Path $repoRoot "src"
$assets   = Join-Path $repoRoot "assets"
$mockData = Join-Path $repoRoot "mock_data"
$ico      = Join-Path $assets "jarvis_unip.ico"
$outDir   = Join-Path $repoRoot "release"
$tmpWork  = Join-Path $env:TEMP "jarvis_demo_pyinstaller"

if (Test-Path $tmpWork) { Remove-Item -Recurse -Force $tmpWork }
New-Item -ItemType Directory -Force -Path $tmpWork, $outDir | Out-Null

python -m PyInstaller `
    --noconfirm `
    --clean `
    --onefile `
    --noconsole `
    --name "JARVIS_UNIP_DEMO" `
    --icon "$ico" `
    --paths "$srcDir" `
    --add-data "$assets;assets" `
    --add-data "$mockData;mock_data" `
    --hidden-import "jarvis_hud" `
    --hidden-import "jarvis_modulos_futuro" `
    --hidden-import "protheus_restituicoes_modulo" `
    --hidden-import "PIL._tkinter_finder" `
    --hidden-import "winsound" `
    --distpath "$outDir" `
    --workpath "$tmpWork\build" `
    --specpath "$tmpWork\spec" `
    "$entry"

Remove-Item -Recurse -Force $tmpWork -ErrorAction SilentlyContinue
Get-Item (Join-Path $outDir "JARVIS_UNIP_DEMO.exe") | Select-Object FullName, @{N="MB";E={[math]::Round($_.Length/1MB,2)}}
