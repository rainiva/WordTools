# Packaging rebuild and admission. Receipts bind current project inputs and candidate bytes;
# callers must recheck both receipts immediately before invoking the compiler.
function Get-WordToolsBuildInputFingerprint {
    param([Parameter(Mandatory = $true)][string]$RepoRoot)

    # Include resources/project configuration as well as C#; generated output must not
    # participate, otherwise Rebuild would invalidate its own source receipt.
    $paths = @(Get-ChildItem -LiteralPath (Join-Path $RepoRoot 'WordTools') -Recurse -File -Force |
        Where-Object { $_.FullName -notmatch '[\\/](bin|obj)[\\/]' })
    $paths += @(Get-ChildItem -LiteralPath $RepoRoot -File -Force |
        Where-Object { $_.Name -match '^(Directory\.Build\.(props|targets)|Directory\.Packages\.props|NuGet\.Config|global\.json|version\.json|Setup\.iss)$' })
    $entries = @($paths | Sort-Object FullName | ForEach-Object {
        if ($_.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Build input reparse points are unsupported.' }
        '{0}:{1}' -f $_.FullName.Substring($RepoRoot.TrimEnd('\','/').Length), (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
    })
    return $entries -join "`n"
}

function Find-WordToolsMSBuild {
    $command = Get-Command MSBuild.exe -ErrorAction SilentlyContinue
    if ($command) { return $command.Source }
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
    if (Test-Path -LiteralPath $vswhere) {
        $matches = @(& $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild/**/Bin/MSBuild.exe')
        if ($LASTEXITCODE -ne 0) { throw 'MSBuild discovery failed: vswhere returned a nonzero exit code.' }
        foreach ($path in $matches) { if (Test-Path -LiteralPath $path -PathType Leaf) { return $path } }
    }
    throw 'MSBuild.exe was not found. Install Visual Studio Build Tools with .NET Framework 4.8 build support.'
}

function Invoke-WordToolsReleaseRebuild {
    param([Parameter(Mandatory = $true)][string]$RepoRoot)

    $msbuild = Find-WordToolsMSBuild
    $before = Get-WordToolsBuildInputFingerprint -RepoRoot $RepoRoot
    # Force compilation even when the old DLL has the same version. Explicitly prevent
    # COM registration and signing; packaging must never inherit those MSBuild switches.
    & $msbuild (Join-Path $RepoRoot 'WordTools/WordTools.csproj') /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /p:RegisterForComInterop=false /p:SignAssembly=false /p:SignManifests=false /nr:false | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'Current production Release rebuild failed; packaging is blocked.' }
    $after = Get-WordToolsBuildInputFingerprint -RepoRoot $RepoRoot
    if ($before -cne $after) { throw 'Build inputs changed during Release rebuild; packaging is blocked.' }
    return $after
}

function Test-WordToolsPackageCandidate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$RepoRoot,
        [Parameter(Mandatory = $true)][string]$DllPath,
        [string]$ExpectedHash
    )

    if (-not (Test-Path -LiteralPath $DllPath -PathType Leaf)) { throw 'Package candidate DLL is missing; build the current Release assembly first.' }
    $utf8 = [System.Text.Encoding]::UTF8
    $meta = [IO.File]::ReadAllText((Join-Path $RepoRoot 'version.json'), $utf8) | ConvertFrom-Json
    $version = [string]$meta.version
    if ($version -notmatch '^\d+\.\d+\.\d+$') { throw 'Package version must be semver x.x.x.' }
    $assemblyVersion = "$version.0"
    $assemblyInfo = [IO.File]::ReadAllText((Join-Path $RepoRoot 'WordTools/Properties/AssemblyInfo.cs'), $utf8)
    $project = [IO.File]::ReadAllText((Join-Path $RepoRoot 'WordTools/WordTools.csproj'), $utf8)
    $setup = [IO.File]::ReadAllText((Join-Path $RepoRoot 'Setup.iss'), $utf8)
    foreach ($attribute in @('AssemblyVersion', 'AssemblyFileVersion')) {
        if ($assemblyInfo -notmatch ('\[assembly:\s*' + $attribute + '\("' + [regex]::Escape($assemblyVersion) + '"\)\]')) { throw "Package projection mismatch: $attribute" }
    }
    if ($project -notmatch ('<ApplicationVersion>' + [regex]::Escape($assemblyVersion) + '</ApplicationVersion>')) { throw 'Package projection mismatch: ApplicationVersion' }
    if ($setup -notmatch ('#define MyAppVersion "' + [regex]::Escape($version) + '"')) { throw 'Package projection mismatch: MyAppVersion' }

    $hash = (Get-FileHash -LiteralPath $DllPath -Algorithm SHA256).Hash
    if ($ExpectedHash -and $hash -ne $ExpectedHash) { throw 'Package candidate hash changed since admission.' }
    $bytes = [IO.File]::ReadAllBytes($DllPath)
    if ($bytes.Length -lt 64 -or $bytes[0] -ne 0x4d -or $bytes[1] -ne 0x5a) { throw 'Package candidate DLL has no valid DOS header.' }
    $offset = [BitConverter]::ToInt32($bytes, 0x3c)
    if ($offset -lt 64 -or $offset -gt ($bytes.Length - 24) -or [BitConverter]::ToUInt32($bytes, $offset) -ne 0x4550) { throw 'Package candidate DLL has no valid PE header.' }
    if ([BitConverter]::ToUInt16($bytes, $offset + 4) -ne 0x8664) { throw 'Package candidate DLL must target x64.' }
    $identity = [Reflection.AssemblyName]::GetAssemblyName($DllPath)
    $fileVersion = [Diagnostics.FileVersionInfo]::GetVersionInfo($DllPath).FileVersion
    if ($identity.Name -ne 'WordTools' -or [string]$identity.Version -ne $assemblyVersion -or $fileVersion -ne $assemblyVersion) { throw 'Package candidate DLL version or identity disagrees with version.json.' }
    if ((Get-FileHash -LiteralPath $DllPath -Algorithm SHA256).Hash -ne $hash) { throw 'Package candidate changed during admission.' }
    return [pscustomobject]@{ Version=$version; AssemblyVersion=$assemblyVersion; Architecture='x64'; Sha256=$hash; DllPath=[IO.Path]::GetFullPath($DllPath) }
}
