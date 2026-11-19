[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$DashboardFolder,

    [Parameter(Mandatory = $false)]
    [string]$PythonExecutable
)

$ErrorActionPreference = "Stop"

# =============================================================================
# CONFIGURATION
# =============================================================================

$ShortcutName = "Alpha FI Dashboard.lnk"
$ShortcutDescription = "Alpha Fixed Income Dashboard"

$SupportedExtensions = @(
    ".png",
    ".jpg",
    ".jpeg",
    ".webp"
)

# =============================================================================
# RESOLUTION DES CHEMINS
# =============================================================================

if ([string]::IsNullOrWhiteSpace($DashboardFolder)) {
    throw "DashboardFolder parameter is required."
}

if (-not (Test-Path -LiteralPath $DashboardFolder -PathType Container)) {
    throw "Dashboard folder not found: $DashboardFolder"
}

$DashboardFolder = (
    Resolve-Path -LiteralPath $DashboardFolder
).Path

$LogoFolder = Join-Path `
    -Path $DashboardFolder `
    -ChildPath "logo"

$VbsFile = Join-Path `
    -Path $DashboardFolder `
    -ChildPath "Launch_Dashboard.vbs"

$DesktopFolder = [Environment]::GetFolderPath(
    [Environment+SpecialFolder]::Desktop
)

if ([string]::IsNullOrWhiteSpace($DesktopFolder)) {
    throw "Unable to resolve the Windows Desktop folder."
}

$ShortcutPath = Join-Path `
    -Path $DesktopFolder `
    -ChildPath $ShortcutName

$LocalIconFolder = Join-Path `
    -Path $env:LOCALAPPDATA `
    -ChildPath "AlphaFIDashboard"

# =============================================================================
# FONCTIONS UTILITAIRES
# =============================================================================

function Test-RequiredPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$Description,

        [switch]$Directory
    )

    if ($Directory) {
        $exists = Test-Path `
            -LiteralPath $Path `
            -PathType Container
    }
    else {
        $exists = Test-Path `
            -LiteralPath $Path `
            -PathType Leaf
    }

    if (-not $exists) {
        throw "$Description not found: $Path"
    }
}

function Resolve-PythonExecutable {
    param(
        [string]$RequestedExecutable
    )

    if (-not [string]::IsNullOrWhiteSpace($RequestedExecutable)) {
        if (-not (Test-Path `
            -LiteralPath $RequestedExecutable `
            -PathType Leaf
        )) {
            throw "Python executable not found: $RequestedExecutable"
        }

        return (
            Resolve-Path `
                -LiteralPath $RequestedExecutable
        ).Path
    }

    $pythonCommand = Get-Command `
        python.exe `
        -ErrorAction SilentlyContinue

    if ($null -eq $pythonCommand) {
        throw "Python was not found. Install Python or pass -PythonExecutable."
    }

    return $pythonCommand.Source
}

function New-IconFromImage {
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.FileInfo]$SourceImage,

        [Parameter(Mandatory = $true)]
        [string]$IconPath,

        [Parameter(Mandatory = $true)]
        [string]$PythonPath
    )

    $iconVersion = (
        [DateTimeOffset]::Now.ToUnixTimeMilliseconds()
    )

    $temporaryPythonFile = Join-Path `
        -Path $env:TEMP `
        -ChildPath "create_alpha_fi_icon_$iconVersion.py"

    $pythonScript = @'
from pathlib import Path
import sys

from PIL import Image


source_path = Path(sys.argv[1])
icon_path = Path(sys.argv[2])

with Image.open(source_path) as original:
    original = original.convert("RGBA")

    # Supprime les marges transparentes éventuelles.
    bounding_box = original.getbbox()

    if bounding_box:
        original = original.crop(bounding_box)

    width, height = original.size
    canvas_size = max(width, height)

    square_image = Image.new(
        "RGBA",
        (canvas_size, canvas_size),
        (0, 0, 0, 0),
    )

    position = (
        (canvas_size - width) // 2,
        (canvas_size - height) // 2,
    )

    square_image.alpha_composite(
        original,
        position,
    )

    master_icon = square_image.resize(
        (256, 256),
        Image.Resampling.LANCZOS,
    )

    master_icon.save(
        icon_path,
        format="ICO",
        bitmap_format="bmp",
        sizes=[
            (16, 16),
            (20, 20),
            (24, 24),
            (32, 32),
            (40, 40),
            (48, 48),
            (64, 64),
            (96, 96),
            (128, 128),
            (256, 256),
        ],
    )

print(f"Icon created: {icon_path}")
'@

    try {
        Set-Content `
            -LiteralPath $temporaryPythonFile `
            -Value $pythonScript `
            -Encoding UTF8

        & $PythonPath `
            $temporaryPythonFile `
            $SourceImage.FullName `
            $IconPath

        if ($LASTEXITCODE -ne 0) {
            throw "The icon generation failed."
        }
    }
    finally {
        if (Test-Path -LiteralPath $temporaryPythonFile) {
            Remove-Item `
                -LiteralPath $temporaryPythonFile `
                -Force `
                -ErrorAction SilentlyContinue
        }
    }
}

# =============================================================================
# VALIDATION
# =============================================================================

Write-Host ""
Write-Host "============================================" -ForegroundColor Cyan
Write-Host " Creation du raccourci Alpha FI Dashboard" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

Test-RequiredPath `
    -Path $DashboardFolder `
    -Description "Dashboard folder" `
    -Directory

Test-RequiredPath `
    -Path $LogoFolder `
    -Description "Logo folder" `
    -Directory

Test-RequiredPath `
    -Path $VbsFile `
    -Description "Launch_Dashboard.vbs"

$PythonExecutable = Resolve-PythonExecutable `
    -RequestedExecutable $PythonExecutable

Write-Host "Dashboard folder :" -ForegroundColor Green
Write-Host $DashboardFolder

Write-Host "Python executable :" -ForegroundColor Green
Write-Host $PythonExecutable

# =============================================================================
# VALIDATION DE PILLOW
# =============================================================================

Write-Host ""
Write-Host "Checking Python and Pillow..." -ForegroundColor Cyan

& $PythonExecutable `
    -c `
    "from PIL import Image; print('Pillow OK')" `
    2>&1

if ($LASTEXITCODE -ne 0) {
    throw "Pillow is not installed for the selected Python interpreter: $PythonExecutable"
}

# =============================================================================
# RECHERCHE DU LOGO
# =============================================================================

Write-Host ""
Write-Host "Searching for the dashboard logo..." -ForegroundColor Cyan

$imageFiles = @(
    Get-ChildItem `
        -LiteralPath $LogoFolder `
        -File `
        -ErrorAction Stop |
    Where-Object {
        $SupportedExtensions -contains (
            $_.Extension.ToLowerInvariant()
        )
    }
)

if ($imageFiles.Count -eq 0) {
    throw "No supported logo image was found in: $LogoFolder"
}

$sourceImage = $imageFiles |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1

Write-Host "Logo selected :" -ForegroundColor Green
Write-Host $sourceImage.FullName

# =============================================================================
# CREATION DE L'ICONE ICO
# =============================================================================

Write-Host ""
Write-Host "Creating the Windows icon..." -ForegroundColor Cyan

New-Item `
    -ItemType Directory `
    -Path $LocalIconFolder `
    -Force |
    Out-Null

$iconVersion = (
    [DateTimeOffset]::Now.ToUnixTimeMilliseconds()
)

$iconFile = Join-Path `
    -Path $LocalIconFolder `
    -ChildPath "alpha_fi_dashboard_$iconVersion.ico"

New-IconFromImage `
    -SourceImage $sourceImage `
    -IconPath $iconFile `
    -PythonPath $PythonExecutable

Test-RequiredPath `
    -Path $iconFile `
    -Description "Generated icon"

Write-Host "Icon created :" -ForegroundColor Green
Write-Host $iconFile

# =============================================================================
# CREATION DU RACCOURCI WINDOWS
# =============================================================================

Write-Host ""
Write-Host "Creating the desktop shortcut..." -ForegroundColor Cyan

$WshShell = New-Object -ComObject WScript.Shell

if (Test-Path `
    -LiteralPath $ShortcutPath `
    -PathType Leaf
) {
    Remove-Item `
        -LiteralPath $ShortcutPath `
        -Force
}

$Shortcut = $WshShell.CreateShortcut(
    $ShortcutPath
)

$Shortcut.TargetPath = Join-Path `
    -Path $env:WINDIR `
    -ChildPath "System32\wscript.exe"

$Shortcut.Arguments = "`"$VbsFile`""
$Shortcut.WorkingDirectory = $DashboardFolder
$Shortcut.Description = $ShortcutDescription
$Shortcut.IconLocation = "$iconFile,0"
$Shortcut.WindowStyle = 7

$Shortcut.Save()

# =============================================================================
# VERIFICATION DU RACCOURCI
# =============================================================================

if (-not (
    Test-Path `
        -LiteralPath $ShortcutPath `
        -PathType Leaf
    )
) {
    throw "The shortcut was not created: $ShortcutPath"
}

# =============================================================================
# RAFRAICHISSEMENT DU CACHE D'ICONES WINDOWS
# =============================================================================

try {
    Start-Sleep -Milliseconds 500

    Start-Process `
        -FilePath "ie4uinit.exe" `
        -ArgumentList "-show" `
        -WindowStyle Hidden `
        -Wait `
        -ErrorAction SilentlyContinue
}
catch {
    Write-Warning "The Windows icon cache could not be refreshed."
}

# =============================================================================
# SUCCES
# =============================================================================

Write-Host ""
Write-Host "============================================" -ForegroundColor Green
Write-Host " Raccourci cree avec succes !" -ForegroundColor Green
Write-Host "============================================" -ForegroundColor Green
Write-Host ""
Write-Host "Raccourci :" -ForegroundColor Cyan
Write-Host $ShortcutPath
Write-Host ""
Write-Host "Dashboard :" -ForegroundColor Cyan
Write-Host $DashboardFolder
Write-Host ""
Write-Host "Vous pouvez maintenant faire clic droit sur le raccourci"
Write-Host "puis choisir : Pin to taskbar"
Write-Host ""

# Le .bat utilise -NonInteractive.
# Il ne faut donc surtout pas utiliser Read-Host ici.
exit 0
