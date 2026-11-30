# Construye SystemInfo.exe, el MSI por equipo y, si hay certificado, los firma.
# Uso:
#   powershell -ExecutionPolicy Bypass -File installer\build.ps1
#   powershell -ExecutionPolicy Bypass -File installer\build.ps1 -RequireSignature

param(
    [switch]$RequireSignature
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

$localSigning = Join-Path $PSScriptRoot "signing.local.ps1"
if (Test-Path $localSigning) {
    . $localSigning
}

function New-AppIcon {
    param(
        [string]$PngPath,
        [string]$IcoPath
    )
    python (Join-Path $PSScriptRoot "make_icon.py") $PngPath $IcoPath
    if ($LASTEXITCODE -ne 0) {
        throw "No se pudo crear el icono."
    }
}

function Get-SignTool {
    $roots = @(
        "${env:ProgramFiles(x86)}\Windows Kits\10\bin",
        "$env:ProgramFiles\Windows Kits\10\bin"
    )
    $matches = foreach ($folder in $roots) {
        if (Test-Path $folder) {
            Get-ChildItem $folder -Recurse -Filter signtool.exe -ErrorAction SilentlyContinue |
                Where-Object { $_.FullName -match '\\x64\\signtool.exe$' }
        }
    }
    return $matches | Sort-Object FullName -Descending | Select-Object -First 1 -ExpandProperty FullName
}

function Test-SigningConfig {
    return [bool]($env:SIGN_THUMBPRINT -or $env:SIGN_PFX)
}

function Sign-Artifact {
    param([Parameter(Mandatory = $true)][string]$Path)
    $tool = Get-SignTool
    if (-not $tool) {
        throw "No se encontró signtool.exe. Instale el Windows SDK."
    }
    $timestamp = if ($env:SIGN_TIMESTAMP_URL) { $env:SIGN_TIMESTAMP_URL } else { "http://timestamp.digicert.com" }
    $arguments = @("sign", "/fd", "SHA256", "/td", "SHA256", "/tr", $timestamp)
    if ($env:SIGN_THUMBPRINT) {
        $arguments += @("/sha1", $env:SIGN_THUMBPRINT.Trim())
    } elseif ($env:SIGN_PFX) {
        if (-not (Test-Path $env:SIGN_PFX)) {
            throw "No existe el certificado $($env:SIGN_PFX)"
        }
        $arguments += @("/f", $env:SIGN_PFX)
        if ($env:SIGN_PFX_PASSWORD) {
            $arguments += @("/p", $env:SIGN_PFX_PASSWORD)
        }
    } else {
        throw "Defina SIGN_PFX o SIGN_THUMBPRINT."
    }
    $arguments += $Path
    & $tool @arguments
    if ($LASTEXITCODE -ne 0) {
        throw "signtool no pudo firmar $Path (código $LASTEXITCODE)."
    }
}

if (-not (Test-Path "systeminfo.png")) {
    throw "Falta systeminfo.png en la raíz del proyecto."
}

Write-Host "Creando SysInf.ico"
New-AppIcon -PngPath (Join-Path $root "systeminfo.png") -IcoPath (Join-Path $root "SysInf.ico")

Write-Host "Compilando SystemInfo.exe"
python -m PyInstaller --noconfirm --clean "SystemInfo.spec"
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller falló con código $LASTEXITCODE."
}

$exe = Join-Path $root "dist\SystemInfo.exe"
if (-not (Test-Path $exe)) {
    throw "PyInstaller no dejó dist\SystemInfo.exe."
}

$version = python -c "import InfoSystem_backend as backend; print(backend.APP_VERSION)"
if ($LASTEXITCODE -ne 0 -or -not $version) {
    throw "No se pudo leer APP_VERSION."
}
$msiVersion = if (($version.Split(".").Count) -ge 3) { $version } else { "$version.0" }

$canSign = Test-SigningConfig
if ($RequireSignature -and -not $canSign) {
    throw "Se pidió firma, pero no hay SIGN_PFX ni SIGN_THUMBPRINT. Copie installer\signing.local.ps1.example a installer\signing.local.ps1."
}
if ($canSign) {
    Write-Host "Firmando el ejecutable"
    Sign-Artifact -Path $exe
} else {
    Write-Warning "El ejecutable queda sin firma. SmartScreen y muchas directivas lo bloquearán hasta que firme con un certificado de código."
}

# WiX 5 conserva la licencia abierta. WiX 7 exige aceptar una cuota de mantenimiento.
$wix = Join-Path $PSScriptRoot ".tools\wix.exe"
if (-not (Test-Path $wix)) {
    Write-Host "Instalando WiX local"
    dotnet tool install wix --version 5.0.2 --tool-path (Join-Path $PSScriptRoot ".tools")
    if ($LASTEXITCODE -ne 0) {
        throw "No se pudo instalar WiX."
    }
}

$msi = Join-Path $root "dist\SystemInfo.msi"
Write-Host "Creando $msi"
& $wix build (Join-Path $PSScriptRoot "Package.wxs") `
    -d "ProductVersion=$msiVersion" `
    -d "ExePath=$exe" `
    -d "IconPath=$(Join-Path $root 'SysInf.ico')" `
    -o $msi `
    -arch x64
if ($LASTEXITCODE -ne 0) {
    throw "WiX no pudo crear el MSI (código $LASTEXITCODE)."
}

if ($canSign) {
    Write-Host "Firmando el MSI"
    Sign-Artifact -Path $msi
}

Write-Host ""
Write-Host "MSI listo: $msi"
Write-Host "Instalación silenciosa para Intune o GPO:"
Write-Host "  msiexec /i SystemInfo.msi /qn /norestart"
if (-not $canSign) {
    Write-Host ""
    Write-Host "Para firmar, cree installer\signing.local.ps1 a partir del ejemplo y vuelva a ejecutar este script."
    if ($RequireSignature) {
        exit 2
    }
}
