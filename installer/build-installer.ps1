<#
  Publica NovaOffice (self-contained, ReadyToRun) y compila el instalador con Inno Setup.
  Uso (desde la carpeta del repositorio):   .\installer\build-installer.ps1
  Requisitos: .NET 8 SDK e Inno Setup 6.3+ (https://jrsoftware.org/isdl.php).
#>
param(
    [string]$Configuration = "Release",
    [string]$Runtime = "win-x64"
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$publish = Join-Path $PSScriptRoot "publish"

Write-Host "1/3 Ejecutando pruebas..." -ForegroundColor Cyan
dotnet test (Join-Path $root "NovaOffice.sln") -c $Configuration --nologo
if ($LASTEXITCODE -ne 0) { throw "Las pruebas fallaron; no se genera el instalador." }

Write-Host "2/3 Publicando la aplicación..." -ForegroundColor Cyan
if (Test-Path $publish) { Remove-Item $publish -Recurse -Force }
dotnet publish (Join-Path $root "src\NovaOffice.App\NovaOffice.App.csproj") `
    -c $Configuration -r $Runtime --self-contained true `
    -p:PublishReadyToRun=true -p:DebugType=none -o $publish --nologo
if ($LASTEXITCODE -ne 0) { throw "Falló dotnet publish." }

Write-Host "3/3 Compilando el instalador..." -ForegroundColor Cyan
$iscc = @(
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "$env:ProgramFiles\Inno Setup 6\ISCC.exe",
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) { throw "No se encontró ISCC.exe. Instala Inno Setup 6.3 o superior." }

& $iscc (Join-Path $PSScriptRoot "NovaOffice.iss")
if ($LASTEXITCODE -ne 0) { throw "Falló la compilación del instalador." }
Write-Host "Listo: $(Join-Path $PSScriptRoot 'output')" -ForegroundColor Green
