param(
    [string]$Version = "",
    [switch]$Clean,
    [switch]$SkipTests,
    [switch]$InstallDependencies
)

$ErrorActionPreference = "Stop"

function Resolve-RepoRoot {
    $scriptDir = Split-Path -Parent $PSCommandPath
    return (Resolve-Path (Join-Path $scriptDir "..")).Path
}

function Get-ProjectVersion {
    param([string]$PyprojectPath)
    $content = Get-Content -LiteralPath $PyprojectPath
    foreach ($line in $content) {
        if ($line -match '^\s*version\s*=\s*"([^"]+)"') {
            return $Matches[1]
        }
    }
    throw "Could not find [project] version in $PyprojectPath."
}

function Find-InnoCompiler {
    $candidates = @(
        (Join-Path ${env:ProgramFiles(x86)} "Inno Setup 6\ISCC.exe"),
        (Join-Path $env:ProgramFiles "Inno Setup 6\ISCC.exe")
    )
    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path -LiteralPath $candidate)) {
            return $candidate
        }
    }
    throw "Inno Setup 6 compiler not found. Install Inno Setup 6, then rerun this script."
}

function Write-BuildProgress {
    param(
        [int]$Percent,
        [string]$Message
    )
    $boundedPercent = [Math]::Max(0, [Math]::Min(100, $Percent))
    $line = "[DSS BUILD {0,3}%] {1}" -f $boundedPercent, $Message
    try {
        $host.UI.RawUI.WindowTitle = "DSS Tools Local Installer Build - $boundedPercent% - $Message"
    } catch {
    }
    Write-Progress -Activity "DSS Tools Local Installer Build" -Status $Message -PercentComplete $boundedPercent
    Write-Host ""
    Write-Host $line -ForegroundColor Cyan
    Write-Host ("=" * $line.Length) -ForegroundColor DarkCyan
}

function Test-PythonModule {
    param([string]$ModuleName)
    python -c "import $ModuleName" *> $null
    return $LASTEXITCODE -eq 0
}

function Install-BuildDependencies {
    Write-BuildProgress 5 "Installing or updating build dependencies in the active Python environment."
    python -m pip install --upgrade pip
    python -m pip install "pyinstaller>=6.6" "openpyxl>=3.1,<4" "pywin32>=306" "PySide6_Essentials>=6.8,<7" "pillow>=10,<12"
}

function Invoke-ProjectPyInstaller {
    param([object[]]$Arguments)
    python -m PyInstaller @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "PyInstaller failed with exit code $LASTEXITCODE."
    }
}

function Invoke-QtSmokeTest {
    param([string]$ExecutablePath)
    $smokeRoot = Join-Path (Split-Path -Parent (Split-Path -Parent $ExecutablePath)) "smoke-appdata"
    if (Test-Path -LiteralPath $smokeRoot) {
        Remove-Item -LiteralPath $smokeRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
    New-Item -ItemType Directory -Path $smokeRoot -Force | Out-Null
    $startInfo = [System.Diagnostics.ProcessStartInfo]::new()
    $startInfo.FileName = $ExecutablePath
    $startInfo.Arguments = "--qt-smoke-test"
    $startInfo.UseShellExecute = $false
    $startInfo.CreateNoWindow = $true
    $startInfo.Environment["DSS_TOOLS_APPDATA_ROOT"] = $smokeRoot
    $process = [System.Diagnostics.Process]::Start($startInfo)
    if (-not $process.WaitForExit(30000)) {
        try {
            Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue
        } catch {
        }
        throw "Packaged DSS Tools Qt smoke test timed out after 30 seconds."
    }
    if ($process.ExitCode -ne 0) {
        $fallbackLog = Join-Path $env:LOCALAPPDATA "DSSTools\fallback_telemetry.log"
        $hint = if (Test-Path -LiteralPath $fallbackLog) { " See fallback telemetry: $fallbackLog" } else { "" }
        throw "Packaged DSS Tools failed the Qt smoke test (exit $($process.ExitCode)).$hint"
    }
}

$root = Resolve-RepoRoot
Set-Location $root
$localBuildRoot = Join-Path $root ".local-updater"
$workRoot = Join-Path $localBuildRoot "work"
$runRoot = Join-Path $workRoot (Get-Date -Format "yyyyMMdd-HHmmss")
$buildPath = Join-Path $runRoot "build"
$distPath = Join-Path $runRoot "dist"
$specPath = Join-Path $runRoot "specs"
$installerBuildPath = Join-Path $runRoot "installer"
$installerPath = Join-Path $localBuildRoot "installer"
$versionFile = Join-Path $localBuildRoot "dss_app_version.txt"
$iconPath = Join-Path $root "dss_tools.ico"

if (-not $Version.Trim()) {
    $Version = Get-ProjectVersion (Join-Path $root "pyproject.toml")
}
$Version = $Version.Trim().TrimStart("v")
if ($Version -notmatch '^\d+\.\d+\.\d+(\.\d+)?$') {
    throw "Version must be numeric for Inno Setup, such as 0.1.56. Got '$Version'."
}

Write-Host "Building DSS Tools installer version $Version from $root"
Write-Host "Local build output: $localBuildRoot"
Write-Host ""
Write-BuildProgress 0 "Starting local installer build."

if ($InstallDependencies) {
    Install-BuildDependencies
} else {
    Write-BuildProgress 5 "Checking build dependencies in the active Python environment."
    $missingModules = @()
    foreach ($moduleName in @("PyInstaller", "openpyxl", "win32com", "PySide6", "PIL")) {
        if (-not (Test-PythonModule $moduleName)) {
            $missingModules += $moduleName
        }
    }
    if ($missingModules.Count -gt 0) {
        Write-Host "Missing Python build module(s): $($missingModules -join ', ')"
        Install-BuildDependencies
    } else {
        Write-Host "All required Python build modules are available."
    }
}

if ($Clean) {
    Write-BuildProgress 10 "Cleaning previous local build output."
    foreach ($path in @($workRoot)) {
        if (Test-Path -LiteralPath $path) {
            try {
                Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction Stop
            } catch {
                Write-Host "Could not fully remove previous build output; continuing with a fresh work folder."
                Write-Host "  $path"
                Write-Host "  $($_.Exception.Message)"
            }
        }
    }
} else {
    Write-BuildProgress 10 "Clean step skipped; preserving reusable build cache."
}

Write-BuildProgress 15 "Preparing dedicated local updater folders."
New-Item -ItemType Directory -Path $buildPath, $distPath, $specPath, $installerBuildPath, $installerPath -Force | Out-Null

Set-Content -LiteralPath $versionFile -Value $Version -NoNewline -Encoding ASCII

Write-BuildProgress 20 "Generating application icon assets."
python tools/ensure_dss_tools_ico.py --force --strict
if (-not (Test-Path -LiteralPath $iconPath)) {
    throw "$iconPath was not produced."
}

if (-not $SkipTests) {
    Write-BuildProgress 30 "Running unit tests before packaging."
    python -m unittest test_dss_tools test_dss_tools_updater -q
} else {
    Write-BuildProgress 30 "Unit tests skipped by request."
}

Write-BuildProgress 45 "Building updater executable."
$updaterArgs = @(
    "--noconsole", "--onefile", "--name", "DSSToolsUpdater",
    "--noconfirm",
    "--specpath", $specPath,
    "--workpath", $buildPath,
    "--distpath", $distPath,
    "--uac-admin", "--collect-all", "tkinter",
    "--icon", $iconPath, "--add-data", "$iconPath;."
)
Invoke-ProjectPyInstaller ($updaterArgs + @((Join-Path $root "dss_tools_updater.py")))
$updaterExe = Join-Path $distPath "DSSToolsUpdater.exe"
if (-not (Test-Path -LiteralPath $updaterExe)) {
    throw "DSSToolsUpdater.exe was not produced."
}

Write-BuildProgress 65 "Building main DSS Tools executable."
$mainArgs = @(
    "--noconsole", "--onedir", "--name", "DSSTools",
    "--noconfirm",
    "--specpath", $specPath,
    "--workpath", $buildPath,
    "--distpath", $distPath,
    "--collect-all", "pywin32",
    "--hidden-import", "dss_qt_app",
    "--hidden-import", "PySide6.QtCore",
    "--hidden-import", "PySide6.QtGui",
    "--hidden-import", "PySide6.QtWidgets",
    "--hidden-import", "dss_tools_updater",
    "--add-data", "$versionFile;.",
    "--icon", $iconPath,
    "--add-data", "$iconPath;."
)
Invoke-ProjectPyInstaller ($mainArgs + @((Join-Path $root "dss_hours_tracker.py")))
$mainExe = Join-Path $distPath "DSSTools\DSSTools.exe"
if (-not (Test-Path -LiteralPath $mainExe)) {
    throw "DSSTools.exe was not produced under $distPath\DSSTools."
}

Write-BuildProgress 78 "Verifying packaged Qt UI startup path."
Invoke-QtSmokeTest $mainExe

Write-BuildProgress 85 "Compiling installer package."
$iscc = Find-InnoCompiler
& $iscc /DMyAppVersion=$Version "/DBuildDistDir=`"$distPath`"" "/O$installerBuildPath" (Join-Path $root "installer\DSSTools.iss")
if ($LASTEXITCODE -ne 0) {
    throw "Inno Setup failed with exit code $LASTEXITCODE. If DSSToolsSetup.exe is open or being scanned, close it and rerun the build."
}

$setupExe = Join-Path $installerBuildPath "DSSToolsSetup.exe"
if (-not (Test-Path -LiteralPath $setupExe)) {
    throw "DSSToolsSetup.exe was not produced."
}

Write-BuildProgress 95 "Writing checksum and removing superseded installer artifacts."
$sha = (Get-FileHash -Algorithm SHA256 -LiteralPath $setupExe).Hash.ToLowerInvariant()
$checksumPath = Join-Path $installerBuildPath "checksums.txt"
Set-Content -LiteralPath $checksumPath -Value "$sha  *DSSToolsSetup.exe" -Encoding ASCII

Get-ChildItem -LiteralPath $installerPath -File |
    Where-Object { $_.Name -match '\.(exe|msi|msix|msixbundle)$' -or $_.Name -eq "checksums.txt" } |
    Remove-Item -Force -ErrorAction Stop
Copy-Item -LiteralPath $setupExe -Destination (Join-Path $installerPath "DSSToolsSetup.exe") -Force
Copy-Item -LiteralPath $checksumPath -Destination (Join-Path $installerPath "checksums.txt") -Force

try {
    Remove-Item -LiteralPath $runRoot -Recurse -Force -ErrorAction Stop
} catch {
    Write-Host "Could not remove temporary build work folder; it can be deleted later:"
    Write-Host "  $runRoot"
    Write-Host "  $($_.Exception.Message)"
}

Write-BuildProgress 100 "Build complete."
Write-Host ""
Write-Host "Local installer ready:"
Write-Host "  $(Join-Path $installerPath "DSSToolsSetup.exe")"
Write-Host "Checksum:"
Write-Host "  $(Join-Path $installerPath "checksums.txt")"
