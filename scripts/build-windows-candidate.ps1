param(
    [Parameter(Mandatory)][ValidateSet("Portable", "Installer")][string]$Stage,
    [Parameter(Mandatory)][string]$Evidence,
    [Parameter(Mandatory)][string]$SourceManifest,
    [string]$Python = "python",
    [string]$PreviousSetup,
    [string]$PreviousInstall,
    [string]$InnoCompiler = "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe"
)

$ErrorActionPreference = "Stop"
if ($env:OS -ne "Windows_NT") { throw "Use a Windows x64 builder." }
Set-Location (Split-Path -Parent $PSScriptRoot)
$Evidence = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Evidence)
if (($Evidence.TrimEnd('\') + '\').StartsWith($PWD.Path.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) {
    throw "Use an evidence directory outside the source tree."
}
$Lock = Join-Path $PWD "packaging\windows\requirements-cp312-win64.lock"
$Payload = Join-Path $PWD "dist\ProgressStudio"
$Wheelhouse = Join-Path $Evidence "wheels"
$Inventory = Join-Path $Evidence "portable.csv"
$QaEnv = Join-Path $Evidence "qa"
$Qa = Join-Path $QaEnv "Scripts\python.exe"

function Get-Inventory([string]$Folder) {
    Get-ChildItem -LiteralPath $Folder -Recurse -File -Force | Sort-Object FullName | ForEach-Object {
        [pscustomobject]@{
            Path = $_.FullName.Substring($Folder.TrimEnd('\').Length + 1)
            Bytes = $_.Length
            SHA256 = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
        }
    }
}

if ($Stage -eq "Portable") {
    if (Test-Path -LiteralPath $Evidence) { throw "Choose a fresh evidence directory for this build." }
    New-Item -ItemType Directory -Path $Evidence | Out-Null
}
elseif (-not (Test-Path -LiteralPath $Inventory)) { throw "Missing portable-stage inventory." }

Start-Transcript -Path (Join-Path $Evidence "$Stage-$([guid]::NewGuid()).txt")
try {
    $ManifestPath = (Resolve-Path -LiteralPath $SourceManifest).Path
    Get-FileHash -LiteralPath $ManifestPath | Out-Host
    foreach ($Line in (Get-Content -LiteralPath $ManifestPath -Encoding UTF8)) {
        if ($Line -notmatch '^([a-f0-9]{64})  (.+)$') { throw "Invalid source manifest line." }
        $Digest = $Matches[1]
        $Name = $Matches[2]
        if ((Get-FileHash -LiteralPath (Join-Path $PWD $Name)).Hash -ne $Digest) {
            throw "Reviewed source changed: $Name"
        }
    }
    if ($Stage -eq "Portable") {
        Copy-Item -LiteralPath $ManifestPath -Destination (Join-Path $Evidence "source.sha256")
        Get-CimInstance Win32_OperatingSystem | Select-Object -Property @('Caption','Version','BuildNumber','OSArchitecture') | Out-Host
        & $Python -c "import platform,sys,sysconfig,tkinter as t; print(sys.executable, sys.version, platform.platform(), t.Tcl().call('info','patchlevel')); sys.exit(0 if sys.version_info[:2]==(3,12) and sysconfig.get_platform()=='win-amd64' else 1)"
        if ($LASTEXITCODE) { throw "Use CPython 3.12 x64 with Tcl/Tk." }
        & $Python -m venv $QaEnv
        if ($LASTEXITCODE) { throw "Cannot create QA environment." }
        & $Qa -m pip download '--only-binary=:all:' --require-hashes -r $Lock --dest $Wheelhouse
        if ($LASTEXITCODE) { throw "Wheel hash or resolution failure." }
        Get-Inventory $Wheelhouse | Export-Csv (Join-Path $Evidence "wheels.csv") -NoTypeInformation
        & $Qa -m pip install --no-index --find-links $Wheelhouse --require-hashes -r $Lock
        if ($LASTEXITCODE) { throw "QA dependencies failed." }
        & $Qa -m pip install --no-index --no-build-isolation --no-deps -e ".[dev,build]"
        if ($LASTEXITCODE) { throw "Local package install failed." }
        & $Qa -m pip check
        if ($LASTEXITCODE) { throw "Dependency closure failed." }
        & $Qa scripts/check-preproduction.py
        if ($LASTEXITCODE) { throw "Full regression / release gate failed." }
        & .\scripts\build-windows-portable.ps1 -Python $Python -Wheelhouse $Wheelhouse -KeepBuildVenv
        if (-not $? -or $LASTEXITCODE) { throw "WIN-1 failed." }
        & .\.build-venv\Scripts\python.exe -m pip freeze --all | Out-File (Join-Path $Evidence "build-dependencies.txt")
        if ($LASTEXITCODE) { throw "Cannot record actual build environment." }
        & .\scripts\validate-windows-portable.ps1 -PortableFolder $Payload -WorkRoot $Evidence
        if (-not $?) { throw "WIN-2 failed." }
        Get-Inventory $Payload | Export-Csv $Inventory -NoTypeInformation
        Write-Host "Complete native WIN-2 clean-profile checks before Installer stage."
    }
    else {
        if ((Get-FileHash -LiteralPath $ManifestPath).Hash -ne (Get-FileHash (Join-Path $Evidence "source.sha256")).Hash) {
            throw "Source identity differs from Portable stage."
        }
        $OldHash = "48BDABFD1664AEEA00A3A776E1D99E0980E5D33C357F2F670A41BADCF4A55802"
        if ((Get-FileHash -LiteralPath $PreviousSetup).Hash -ne $OldHash) { throw "Wrong 2.3.1 recovery installer." }
        if (-not (Test-Path -LiteralPath (Join-Path $PreviousInstall "_internal") -PathType Container)) {
            throw "Supply a pristine install made with the verified 2.3.1 setup."
        }
        Get-Inventory $PreviousInstall | Export-Csv (Join-Path $Evidence "previous-install.csv") -NoTypeInformation
        if (Compare-Object (Import-Csv $Inventory) @(Get-Inventory $Payload) -Property @('Path','SHA256')) {
            throw "Payload changed since WIN-2. Restart Portable stage."
        }
        (Get-Item -LiteralPath $InnoCompiler).VersionInfo | Format-List | Out-Host
        Get-FileHash -LiteralPath $InnoCompiler,$PreviousSetup | Out-Host
        & .\scripts\build-windows-installer.ps1 -PortableFolder $Payload -PreviousInstall $PreviousInstall -Python $Qa -InnoCompiler $InnoCompiler
        if (-not $? -or $LASTEXITCODE) { throw "WIN-3 failed." }
        $Setup = Get-Item "dist\installer\ProgressStudio-Setup-2.4.0.exe"
        $Exe = Get-Item (Join-Path $Payload "ProgressStudio.exe")
        Get-FileHash -LiteralPath $Exe.FullName,$Setup.FullName | Export-Csv (Join-Path $Evidence "artifacts.csv") -NoTypeInformation
        foreach ($File in $Exe,$Setup) {
            $File | Select-Object -Property @('FullName','Length') | Out-Host
            $File.VersionInfo | Format-List | Out-Host
            Get-AuthenticodeSignature -LiteralPath $File.FullName | Select-Object -Property @('Status','StatusMessage') | Out-Host
        }
        Copy-Item -LiteralPath $Setup.FullName -Destination $Evidence
    }
}
finally { Stop-Transcript }
