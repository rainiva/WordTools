# Read-only installed-host facts and executable inspection.

function Get-RegistryStringValue {
    param(
        [Parameter(Mandatory = $true)]
        [Microsoft.Win32.RegistryHive]$Hive,

        [Parameter(Mandatory = $true)]
        [Microsoft.Win32.RegistryView]$View,

        [Parameter(Mandatory = $true)]
        [string]$SubKey,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$ValueName
    )

    try {
        $baseKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey($Hive, $View)
        $key = $baseKey.OpenSubKey($SubKey)
        if ($null -eq $key) {
            return $null
        }

        $value = $key.GetValue($ValueName, $null)
        if ($value -is [string] -and -not [string]::IsNullOrWhiteSpace($value)) {
            return $value
        }

        return $null
    }
    catch {
        return $null
    }
}

function Add-HostCandidate {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$Candidates,

        [Parameter(Mandatory = $true)]
        [string]$HostName,

        [Parameter(Mandatory = $true)]
        [string]$ProbeSource,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$ExecutablePath
    )

    if ([string]::IsNullOrWhiteSpace($ExecutablePath)) {
        return
    }

    $normalizedPath = $ExecutablePath.Trim('"')
    if (-not (Test-Path -LiteralPath $normalizedPath)) {
        return
    }

    foreach ($existing in $Candidates) {
        if ($existing.ExecutablePath -ieq $normalizedPath) {
            return
        }
    }

    $Candidates.Add([pscustomobject]@{
            HostName       = $HostName
            ExecutablePath = $normalizedPath
            ProbeSource    = $ProbeSource
        })
}

function Get-InstalledWordCandidates {
    $candidates = [System.Collections.Generic.List[object]]::new()
    $appPathSubKey = "SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE"

    foreach ($view in @([Microsoft.Win32.RegistryView]::Registry32, [Microsoft.Win32.RegistryView]::Registry64)) {
        $path = Get-RegistryStringValue -Hive LocalMachine -View $view -SubKey $appPathSubKey -ValueName ""
        Add-HostCandidate -Candidates $candidates -HostName "Word" -ProbeSource "AppPaths:$view" -ExecutablePath $path

        $path = Get-RegistryStringValue -Hive CurrentUser -View $view -SubKey $appPathSubKey -ValueName ""
        Add-HostCandidate -Candidates $candidates -HostName "Word" -ProbeSource "AppPathsUser:$view" -ExecutablePath $path
    }

    return $candidates
}


function Get-ExecutableBitness {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ExecutablePath
    )

    $stream = $null
    $reader = $null

    try {
        $stream = [System.IO.File]::Open($ExecutablePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $reader = New-Object System.IO.BinaryReader($stream)

        $stream.Seek(0x3C, [System.IO.SeekOrigin]::Begin) | Out-Null
        $peHeaderOffset = $reader.ReadInt32()

        $stream.Seek($peHeaderOffset + 4, [System.IO.SeekOrigin]::Begin) | Out-Null
        $machine = $reader.ReadUInt16()

        switch ($machine) {
            0x014c { return "x86" }
            0x8664 { return "x64" }
            0x01c4 { return "arm" }
            0xAA64 { return "arm64" }
            default { return "unknown" }
        }
    }
    catch {
        return "unknown"
    }
    finally {
        if ($reader -ne $null) {
            $reader.Dispose()
        }

        if ($stream -ne $null) {
            $stream.Dispose()
        }
    }
}

function Get-ExecutableVersionLine {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ExecutablePath
    )

    try {
        $versionInfo = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($ExecutablePath)
        $versionValue = if (-not [string]::IsNullOrWhiteSpace($versionInfo.FileVersion)) {
            $versionInfo.FileVersion
        }
        elseif (-not [string]::IsNullOrWhiteSpace($versionInfo.ProductVersion)) {
            $versionInfo.ProductVersion
        }
        else {
            $null
        }

        if (-not [string]::IsNullOrWhiteSpace($versionValue)) {
            return $versionValue
        }
    }
    catch {
    }

    return "unknown"
}
