<#
.SYNOPSIS
    Build the Windows 11 desktop app for pdf-to-word (GUI + CLI, PyInstaller onedir).

.DESCRIPTION
    Creates a build virtual environment, installs the package with PyInstaller,
    optionally copies portable Tesseract/Poppler into packaging\vendor, builds
    dist\PDF to Word\, runs the bundled doctor as a smoke test, and optionally
    signs every binary, zips the folder and compiles an Inno Setup installer.

.PARAMETER WdacSafe
    Leave PyMuPDF, pdf2docx, OpenCV and NumPy out of the build. Use for PCs whose
    Application Control policy blocks PyMuPDF. Digital PDFs use pdfplumber.

.PARAMETER VendorDir
    Folder containing tesseract\ (tesseract.exe, DLLs, tessdata\eng.traineddata)
    and poppler\bin\ (pdftoppm.exe, pdfinfo.exe, DLLs). Copied into the build.

.PARAMETER Python
    Python launcher command used to create the build venv (default: "py -3.12").

.PARAMETER SignThumbprint
    SHA-1 thumbprint of a code-signing certificate in your store. When given, every
    .exe/.dll/.pyd in the output that is not already validly signed gets signed.

.PARAMETER Installer
    Also compile packaging\installer.iss with Inno Setup 6 (ISCC.exe).

.EXAMPLE
    .\packaging\build_win11.ps1 -WdacSafe -VendorDir C:\build\ocr-bin -Installer
#>
[CmdletBinding()]
param(
    [switch]$WdacSafe,
    [string]$VendorDir = "",
    [string]$Python = "py -3.12",
    [string]$SignThumbprint = "",
    [string]$TimestampUrl = "http://timestamp.digicert.com",
    [switch]$Installer,
    [switch]$Clean
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$Packaging = $PSScriptRoot
$Root = Split-Path -Parent $Packaging
$Venv = Join-Path $Root ".venv-build"
$Dist = Join-Path $Root "dist"
$Work = Join-Path $Root "build\pyinstaller"
$AppName = "PDF to Word"
$AppDir = Join-Path $Dist $AppName

function Step($msg) { Write-Host "`n==> $msg" -ForegroundColor Cyan }
function Invoke-Checked {
    param([string]$Exe, [string[]]$Arguments)
    & $Exe @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$Exe $($Arguments -join ' ') failed with exit code $LASTEXITCODE" }
}

Push-Location $Root
try {
    if ($Clean) {
        Step "Cleaning previous build output"
        foreach ($p in @($Work, $AppDir, $Venv)) { if (Test-Path $p) { Remove-Item -Recurse -Force $p } }
    }

    Step "Build environment"
    $py = Join-Path $Venv "Scripts\python.exe"
    if (-not (Test-Path $py)) {
        $parts = $Python.Split(" ", [StringSplitOptions]::RemoveEmptyEntries)
        $launcher = $parts[0]
        $launcherArgs = @()
        if ($parts.Length -gt 1) { $launcherArgs = $parts[1..($parts.Length - 1)] }
        if (-not (Get-Command $launcher -ErrorAction SilentlyContinue)) {
            throw "Python launcher '$launcher' not found. Install Python 3.12 from python.org or pass -Python 'python'."
        }
        Invoke-Checked $launcher ($launcherArgs + @("-m", "venv", $Venv))
    }
    Invoke-Checked $py @("-m", "pip", "install", "--upgrade", "pip")
    Invoke-Checked $py @("-m", "pip", "install", ".[build]")
    Invoke-Checked $py @("-c", "import tkinter")  # python.org installers include Tk; embeddable ones do not

    $Version = (& $py -c "import pdf_to_word; print(pdf_to_word.__version__)").Trim()
    Write-Host "pdf-to-word $Version"

    if ($VendorDir) {
        Step "Copying OCR binaries from $VendorDir"
        $target = Join-Path $Packaging "vendor"
        if (Test-Path $target) { Remove-Item -Recurse -Force $target }
        New-Item -ItemType Directory -Path $target | Out-Null
        foreach ($sub in @("tesseract", "poppler")) {
            $src = Join-Path $VendorDir $sub
            if (Test-Path $src) { Copy-Item -Recurse -Force $src (Join-Path $target $sub) }
        }
        foreach ($f in @("tesseract\tesseract.exe", "tesseract\tessdata\eng.traineddata", "poppler\bin\pdftoppm.exe", "poppler\bin\pdfinfo.exe")) {
            if (-not (Test-Path (Join-Path $target $f))) { Write-Warning "vendor\$f is missing; OCR will need a system install" }
        }
    }

    Step ("PyInstaller (WDAC-safe: {0})" -f [bool]$WdacSafe)
    $env:PDF2W_WDAC_SAFE = if ($WdacSafe) { "1" } else { "0" }
    $env:PDF2W_APP_NAME = $AppName
    Invoke-Checked $py @("-m", "PyInstaller", (Join-Path $Packaging "pdf-to-word-win11.spec"),
        "--noconfirm", "--distpath", $Dist, "--workpath", $Work)

    Step "Smoke test: bundled doctor"
    $cli = Join-Path $AppDir "pdf-to-word.exe"
    & $cli doctor
    if ($LASTEXITCODE -ge 2) { throw "doctor reports that no conversion mode works (exit $LASTEXITCODE)" }

    if ($SignThumbprint) {
        Step "Signing binaries"
        $signtool = Get-ChildItem "${env:ProgramFiles(x86)}\Windows Kits\10\bin\*\x64\signtool.exe" -ErrorAction SilentlyContinue |
            Sort-Object FullName -Descending | Select-Object -First 1
        if (-not $signtool) { throw "signtool.exe not found; install the Windows 10/11 SDK" }
        $files = Get-ChildItem $AppDir -Recurse -Include *.exe, *.dll, *.pyd
        $toSign = $files | Where-Object { (Get-AuthenticodeSignature $_.FullName).Status -ne "Valid" }
        Write-Host ("{0} of {1} binaries need signing" -f @($toSign).Count, @($files).Count)
        foreach ($chunk in ($toSign | ForEach-Object -Begin { $i = 0 } -Process { [pscustomobject]@{ G = [math]::Floor($i++ / 50); F = $_.FullName } } | Group-Object G)) {
            Invoke-Checked $signtool.FullName (@("sign", "/sha1", $SignThumbprint, "/fd", "SHA256", "/tr", $TimestampUrl, "/td", "SHA256") + @($chunk.Group.F))
        }
    }

    Step "Zipping"
    $suffix = if ($WdacSafe) { "-wdac-safe" } else { "" }
    $zip = Join-Path $Dist ("PDF-to-Word-{0}-win64{1}.zip" -f $Version, $suffix)
    if (Test-Path $zip) { Remove-Item -Force $zip }
    Compress-Archive -Path $AppDir -DestinationPath $zip
    Write-Host "Portable build: $zip"

    if ($Installer) {
        Step "Inno Setup installer"
        $iscc = @(
            (Get-Command iscc.exe -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source),
            "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
            "$env:ProgramFiles\Inno Setup 6\ISCC.exe"
        ) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
        if (-not $iscc) { throw "Inno Setup 6 not found (winget install JRSoftware.InnoSetup)" }
        $isccArgs = @("/DAppVersion=$Version", "/DSourceDir=$AppDir", "/DOutputDir=$Dist")
        if ($SignThumbprint) {
            $st = $signtool.FullName
            $isccArgs += "/DSignToolName=pdf2wsign"
            $isccArgs += "/Spdf2wsign=`"$st`" sign /sha1 $SignThumbprint /fd SHA256 /tr $TimestampUrl /td SHA256 `$f"
        }
        $isccArgs += (Join-Path $Packaging "installer.iss")
        Invoke-Checked $iscc $isccArgs
    }

    Step "Done"
    Write-Host "App folder: $AppDir"
}
finally {
    Remove-Item Env:PDF2W_WDAC_SAFE -ErrorAction SilentlyContinue
    Remove-Item Env:PDF2W_APP_NAME -ErrorAction SilentlyContinue
    Pop-Location
}
