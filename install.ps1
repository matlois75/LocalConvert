# LocalConvert installer for Windows 10 and 11.
#
# To install or update, paste this line into PowerShell:
#   irm https://raw.githubusercontent.com/matlois75/LocalConvert/main/install.ps1 | iex
#
# What it does, for the current user only:
#   1. Installs Python 3.13, LibreOffice and FFmpeg with winget, if they're missing
#   2. Installs the Python libraries LocalConvert uses
#   3. Puts the app in %LOCALAPPDATA%\Programs\LocalConvert
#   4. Adds LocalConvert icons to the desktop and Start menu, then opens it
#
# Run from a downloaded copy of the repo, it uses the files next to it instead
# of downloading them:  powershell -ExecutionPolicy Bypass -File install.ps1

function Install-LocalConvert {
    param(
        [string]$AppDir = (Join-Path $env:LOCALAPPDATA 'Programs\LocalConvert'),
        [switch]$NoShortcuts,
        [switch]$NoLaunch
    )

    $repo = 'https://raw.githubusercontent.com/matlois75/LocalConvert/main'
    $here = $PSScriptRoot  # empty when the script is piped into iex
    $ProgressPreference = 'SilentlyContinue'  # downloads are much faster without the progress bar
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

    function Step($text) { Write-Host "`n$text" -ForegroundColor Cyan }

    function Find-Python {
        # Versions the libraries are known to support, newest tested first.
        foreach ($v in '313', '314', '312', '311', '310') {
            foreach ($p in "$env:LOCALAPPDATA\Programs\Python\Python$v\python.exe", "$env:ProgramFiles\Python$v\python.exe") {
                if (Test-Path $p) {
                    & $p -c "import tkinter" 2>$null
                    if ($LASTEXITCODE -eq 0) { return $p }
                }
            }
        }
    }

    function Test-LibreOffice {
        if (Get-Command soffice -ErrorAction SilentlyContinue) { return $true }
        foreach ($d in $env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:LOCALAPPDATA) {
            if ($d -and (Test-Path "$d\LibreOffice\program\soffice.exe")) { return $true }
        }
        return $false
    }

    function Test-FFmpeg {
        if (Get-Command ffmpeg -ErrorAction SilentlyContinue) { return $true }
        $spots = "$env:LOCALAPPDATA\Microsoft\WinGet\Links\ffmpeg.exe", "$env:ProgramFiles\ffmpeg\bin\ffmpeg.exe", 'C:\ffmpeg\bin\ffmpeg.exe'
        foreach ($p in $spots) { if (Test-Path $p) { return $true } }
        $packages = "$env:LOCALAPPDATA\Microsoft\WinGet\Packages"
        return [bool](Get-ChildItem $packages -Filter ffmpeg.exe -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1)
    }

    function Install-Package($id, $name, $extra = @()) {
        if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
            Start-Process 'ms-windows-store://pdp/?productid=9NBLGGH4NNS1'
            throw "Installing $name needs Windows' App Installer. The Microsoft Store just opened on it: click Get or Update."
        }
        Write-Host "  Installing $name. This can take a few minutes..."
        winget install --exact --id $id --silent --accept-source-agreements --accept-package-agreements @extra
    }

    try {
        Step '[1/4] Python'
        $py = Find-Python
        if ($py) {
            Write-Host '  Already installed.'
        } else {
            Install-Package 'Python.Python.3.13' 'Python' @('--scope', 'user')
            $py = Find-Python
            if (-not $py) { throw "Python didn't install." }
        }

        Step '[2/4] LibreOffice and FFmpeg'
        if (Test-LibreOffice) {
            Write-Host '  LibreOffice is already installed.'
        } else {
            Write-Host '  If Windows asks "Do you want to allow this app to make changes?", click Yes.' -ForegroundColor Yellow
            Install-Package 'TheDocumentFoundation.LibreOffice' 'LibreOffice'
            if (-not (Test-LibreOffice)) { throw "LibreOffice didn't install." }
        }
        if (Test-FFmpeg) {
            Write-Host '  FFmpeg is already installed.'
        } else {
            Install-Package 'Gyan.FFmpeg' 'FFmpeg'
            if (-not (Test-FFmpeg)) { throw "FFmpeg didn't install." }
        }

        Step '[3/4] Python libraries'
        & $py -m pip install --quiet --disable-pip-version-check --no-warn-script-location `
            pillow pillow-heif pymupdf pdf2docx tkinterdnd2
        if ($LASTEXITCODE -ne 0) { throw "The Python libraries didn't install (see the messages above)." }
        Write-Host '  Done.'

        Step '[4/4] LocalConvert'
        New-Item -ItemType Directory -Force -Path $AppDir -ErrorAction Stop | Out-Null
        foreach ($f in 'localconvert.pyw', 'localconvert.ico') {
            $dest = Join-Path $AppDir $f
            if ($here -and (Test-Path (Join-Path $here $f))) {
                Copy-Item (Join-Path $here $f) $dest -Force -ErrorAction Stop
            } else {
                Invoke-WebRequest "$repo/$f" -OutFile "$dest.part" -UseBasicParsing -ErrorAction Stop
                Move-Item "$dest.part" $dest -Force -ErrorAction Stop
            }
        }
        $app = Join-Path $AppDir 'localconvert.pyw'
        if (-not $NoShortcuts) {
            & $py $app --shortcuts | Out-Null
            if ($LASTEXITCODE -ne 0) { throw "Couldn't add the desktop and Start menu icons." }
        }
        Write-Host "  Installed in $AppDir"

        if (-not $NoLaunch) {
            $pyw = Join-Path (Split-Path $py) 'pythonw.exe'
            Start-Process -FilePath $pyw -ArgumentList "`"$app`"" -WorkingDirectory $AppDir
        }
        Write-Host "`nDone! LocalConvert is open, and has an icon on your desktop and in the Start menu." -ForegroundColor Green
        Write-Host 'To pin it to the taskbar, right-click its icon in the taskbar and click "Pin to taskbar".'
        Write-Host 'You can close this window.'
    } catch {
        Write-Host "`nSetup stopped: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host 'Once that is sorted out, run the same line again. It skips whatever is already installed.'
    }
}

Install-LocalConvert @args
