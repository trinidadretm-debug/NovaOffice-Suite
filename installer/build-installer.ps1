<#
  Publica NovaOffice (self-contained, ReadyToRun) y compila el instalador con Inno Setup.
  Uso (desde la carpeta del repositorio):   .\installer\build-installer.ps1
  Requisitos: .NET 10 SDK e Inno Setup 6.3+ (https://jrsoftware.org/isdl.php).

  Firma (opcional): con un certificado de firma de código instalado en Windows, su huella firma la aplicación,
  el instalador y el desinstalador:   .\installer\build-installer.ps1 -CertificateThumbprint <huella>
#>
param(
    [string]$Configuration = "Release",
    [string]$Runtime = "win-x64",
    [string]$CertificateThumbprint = "",
    [string]$TimestampUrl = "http://timestamp.digicert.com"
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$publish = Join-Path $PSScriptRoot "publish"
$version = ([xml](Get-Content (Join-Path $root "Directory.Build.props") -Raw)).Project.PropertyGroup.Version

$signtool = $null
if ($CertificateThumbprint) {
    # Se comprueba antes de empezar: un instalador a medio firmar no sirve.
    if ($CertificateThumbprint -notmatch '^[0-9A-Fa-f]{40}$') { throw "La huella del certificado debe tener 40 caracteres hexadecimales." }
    $signtool = Get-ChildItem "${env:ProgramFiles(x86)}\Windows Kits\10\bin\*\x64\signtool.exe" -ErrorAction SilentlyContinue | Sort-Object FullName | Select-Object -Last 1 -ExpandProperty FullName
    if (-not $signtool) { throw "No se encontró signtool.exe. Instala el SDK de Windows 10/11." }
}

Write-Host "1/3 Ejecutando pruebas..." -ForegroundColor Cyan
dotnet test (Join-Path $root "NovaOffice.sln") -c $Configuration --nologo
if ($LASTEXITCODE -ne 0) { throw "Las pruebas fallaron; no se genera el instalador." }

Write-Host "2/3 Publicando la aplicación..." -ForegroundColor Cyan
if (Test-Path $publish) { Remove-Item $publish -Recurse -Force }
dotnet publish (Join-Path $root "src\NovaOffice.App\NovaOffice.App.csproj") `
    -c $Configuration -r $Runtime --self-contained true `
    -p:PublishReadyToRun=true -p:DebugType=none -o $publish --nologo
if ($LASTEXITCODE -ne 0) { throw "Falló dotnet publish." }
if ($signtool) {
    $own = Get-ChildItem $publish -Filter "NovaOffice*" -File | Where-Object { $_.Extension -in ".exe", ".dll" } | Select-Object -ExpandProperty FullName
    & $signtool sign /sha1 $CertificateThumbprint /fd SHA256 /tr $TimestampUrl /td SHA256 $own
    if ($LASTEXITCODE -ne 0) { throw "Falló la firma de la aplicación." }
}

Write-Host "3/3 Compilando el instalador..." -ForegroundColor Cyan
$iscc = @(
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "$env:ProgramFiles\Inno Setup 6\ISCC.exe",
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) { throw "No se encontró ISCC.exe. Instala Inno Setup 6.3 o superior." }

$isccArgs = @("/DAppVersion=$version")
# $q y $f los sustituye Inno Setup por comillas y por el archivo que firma.
if ($signtool) { $isccArgs += "/DFirmar"; $isccArgs += "/Sfirma=`$q$signtool`$q sign /sha1 $CertificateThumbprint /fd SHA256 /tr $TimestampUrl /td SHA256 `$f" }
& $iscc @isccArgs (Join-Path $PSScriptRoot "NovaOffice.iss")
if ($LASTEXITCODE -ne 0) { throw "Falló la compilación del instalador." }
Write-Host "Listo: $(Join-Path $PSScriptRoot 'output')" -ForegroundColor Green
