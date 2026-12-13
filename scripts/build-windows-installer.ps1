param(
    [string]$PortableFolder = "",
    [string]$InnoCompiler = "",
    [string]$PreviousInstall = "",
    [string]$Python = "python",
    [switch]$SkipPortableProbe
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $RepoRoot

if (-not $IsWindows -and $env:OS -ne "Windows_NT") {
    throw "WIN-3 installer must be built on Windows."
}

if (-not $PortableFolder) {
    $PortableFolder = Join-Path $RepoRoot "dist\ProgressStudio"
}
$PortableFolder = (Resolve-Path -LiteralPath $PortableFolder).Path
$Exe = Join-Path $PortableFolder "ProgressStudio.exe"
if (-not (Test-Path -LiteralPath $Exe -PathType Leaf)) {
    throw "Known-good portable executable not found: $Exe"
}

$InstallerOut = Join-Path $RepoRoot "dist\installer"
$PayloadPrefix = $PortableFolder.TrimEnd('\') + '\'
if (($InstallerOut + '\').StartsWith($PayloadPrefix, [StringComparison]::OrdinalIgnoreCase)) {
    throw "Installer output cannot be placed inside its source payload."
}

Write-Host "== Progress Studio WIN-3 installer build =="
Write-Host "Portable payload: $PortableFolder"

if (-not $SkipPortableProbe) {
    Write-Host "Re-validating portable payload before installer packaging..."
    & "$RepoRoot\scripts\validate-windows-portable.ps1" -PortableFolder $PortableFolder
    if (-not $?) {
        throw "WIN-2 portable validation failed."
    }
}

if (-not $InnoCompiler) {
    $Candidates = @(
        "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
        "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
        "$env:ProgramFiles\Inno Setup 6\ISCC.exe"
    )
    $InnoCompiler = $Candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) } | Select-Object -First 1
}
if (-not $InnoCompiler -or -not (Test-Path -LiteralPath $InnoCompiler -PathType Leaf)) {
    throw "Inno Setup 6 compiler (ISCC.exe) was not found. Install Inno Setup 6, then rerun or pass -InnoCompiler."
}

New-Item -ItemType Directory -Path $InstallerOut -Force | Out-Null
$CompileDir = Join-Path $InstallerOut ([guid]::NewGuid().ToString())
New-Item -ItemType Directory -Path $CompileDir | Out-Null
try {
    Write-Host "Compiling installer..."
    $ExtraDefines = @()
    if ($PreviousInstall) {
        $Cleanup = Join-Path $CompileDir "old-files.iss"
        & $Python "$RepoRoot\packaging\windows\upgrade_files.py" $PreviousInstall $PortableFolder $Cleanup
        if ($LASTEXITCODE -ne 0) { throw "Could not inventory prior payload." }
        $ExtraDefines += "/DVerifiedOldFiles=$Cleanup"
    }
    $Info = (Get-Item -LiteralPath $Exe).VersionInfo
    $Definition = Select-String -LiteralPath "$RepoRoot/packaging/windows/ProgressStudio.iss" -Pattern '^#define MyAppVersion "([0-9]+\.[0-9]+\.[0-9]+)"$'
    if (@($Definition).Count -ne 1) { throw "Expected one installer version definition." }
    $Expected = $Definition.Matches[0].Groups[1].Value
    if ($Info.FileVersion -ne $Expected -or $Info.ProductVersion -ne $Expected) {
        throw "Portable executable version mismatch."
    }
    & $InnoCompiler @ExtraDefines "/DPortablePayload=$PortableFolder" "/O$CompileDir" "$RepoRoot\packaging\windows\ProgressStudio.iss"
    if ($LASTEXITCODE -ne 0) { throw "Inno Setup failed with exit code $LASTEXITCODE." }

    $Outputs = @(Get-ChildItem -LiteralPath $CompileDir -File -Filter "ProgressStudio-Setup-*.exe")
    if ($Outputs.Count -ne 1 -or $Outputs[0].Length -eq 0) {
        throw "Expected one non-empty installer in $CompileDir."
    }
    $SetupInfo = $Outputs[0].VersionInfo
    $FileNumber = '{0}.{1}.{2}.{3}' -f $SetupInfo.FileMajorPart, $SetupInfo.FileMinorPart, $SetupInfo.FileBuildPart, $SetupInfo.FilePrivatePart
    $ProductNumber = '{0}.{1}.{2}.{3}' -f $SetupInfo.ProductMajorPart, $SetupInfo.ProductMinorPart, $SetupInfo.ProductBuildPart, $SetupInfo.ProductPrivatePart
    if ($Outputs[0].Name -ne "ProgressStudio-Setup-$Expected.exe" -or
        ([string]$SetupInfo.ProductVersion).TrimEnd(' ') -ne $Expected -or
        ([string]$SetupInfo.FileVersion).TrimEnd(' ') -ne $Expected -or
        $FileNumber -ne "$Expected.0" -or $ProductNumber -ne "$Expected.0") {
        throw "Unexpected setup identity: $($Outputs[0].Name), FileVersion=[$($SetupInfo.FileVersion)] ($FileNumber), ProductVersion=[$($SetupInfo.ProductVersion)] ($ProductNumber); expected $Expected."
    }
    $InstallerPath = Join-Path $InstallerOut $Outputs[0].Name
    Move-Item -LiteralPath $Outputs[0].FullName -Destination $InstallerPath -Force
    $Installer = Get-Item -LiteralPath $InstallerPath
}
finally {
    Remove-Item -LiteralPath $CompileDir -Recurse -Force
}

$Hash = (Get-FileHash $Installer.FullName -Algorithm SHA256).Hash
Write-Host ""
Write-Host "WIN-3 BUILD PASS"
Write-Host "Installer: $($Installer.FullName)"
Write-Host "SHA256:   $Hash"
Write-Host ""
Write-Host "Next: install/uninstall using packaging\windows\WIN3_CHECKLIST.md."
