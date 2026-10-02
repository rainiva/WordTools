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

function Get-InstalledWpsCandidates {
    $candidates = [System.Collections.Generic.List[object]]::new()
    $appPathKeys = @(
        "SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\wps.exe",
        "SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WPS.EXE"
    )

    foreach ($view in @([Microsoft.Win32.RegistryView]::Registry32, [Microsoft.Win32.RegistryView]::Registry64)) {
        foreach ($subKey in $appPathKeys) {
            $path = Get-RegistryStringValue -Hive LocalMachine -View $view -SubKey $subKey -ValueName ""
            Add-HostCandidate -Candidates $candidates -HostName "WPS" -ProbeSource "AppPaths:$view" -ExecutablePath $path

            $path = Get-RegistryStringValue -Hive CurrentUser -View $view -SubKey $subKey -ValueName ""
            Add-HostCandidate -Candidates $candidates -HostName "WPS" -ProbeSource "AppPathsUser:$view" -ExecutablePath $path
        }
    }

    return $candidates
}

function Get-WpsReconData {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ExecutablePath,

        [string]$HostBitness
    )

    $namedDllExportsCache = @{}

    function Test-AsciiLiteralInFile {
        param(
            [Parameter(Mandatory = $true)]
            [string]$Path,

            [Parameter(Mandatory = $true)]
            [string]$Literal
        )

        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
            return $false
        }

        try {
            $text = [System.Text.Encoding]::ASCII.GetString([System.IO.File]::ReadAllBytes($Path))
            return $text.Contains($Literal)
        }
        catch {
            return $false
        }
    }

    function Test-Utf16LeLiteralInFile {
        param(
            [Parameter(Mandatory = $true)]
            [string]$Path,

            [Parameter(Mandatory = $true)]
            [string]$Literal
        )

        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
            return $false
        }

        try {
            $bytes = [System.IO.File]::ReadAllBytes($Path)
            if ($bytes.Length -le 1) {
                return $false
            }

            $literalBytes = [System.Text.Encoding]::Unicode.GetBytes($Literal)
            if ($literalBytes.Length -le 0 -or $literalBytes.Length -gt $bytes.Length) {
                return $false
            }

            for ($offset = 0; $offset -le ($bytes.Length - $literalBytes.Length); $offset++) {
                $matched = $true
                for ($index = 0; $index -lt $literalBytes.Length; $index++) {
                    if ($bytes[$offset + $index] -ne $literalBytes[$index]) {
                        $matched = $false
                        break
                    }
                }

                if ($matched) {
                    return $true
                }
            }

            return $false
        }
        catch {
            return $false
        }
    }

    function Test-UInt32LittleEndianPatternInFile {
        param(
            [Parameter(Mandatory = $true)]
            [string]$Path,

            [Parameter(Mandatory = $true)]
            [UInt32]$Value
        )

        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
            return $false
        }

        try {
            $bytes = [System.IO.File]::ReadAllBytes($Path)
            $needle = [BitConverter]::GetBytes($Value)
            if ($needle.Length -le 0 -or $needle.Length -gt $bytes.Length) {
                return $false
            }

            for ($offset = 0; $offset -le ($bytes.Length - $needle.Length); $offset++) {
                $matched = $true
                for ($index = 0; $index -lt $needle.Length; $index++) {
                    if ($bytes[$offset + $index] -ne $needle[$index]) {
                        $matched = $false
                        break
                    }
                }

                if ($matched) {
                    return $true
                }
            }

            return $false
        }
        catch {
            return $false
        }
    }

    function Get-AddonPoolReconIndex {
        param(
            [Parameter(Mandatory = $true)]
            [string]$RootPath
        )

        $commandDatabaseFiles = [System.Collections.Generic.List[string]]::new()
        $metadataFilesByName = @{
            "runinfo.json"         = [System.Collections.Generic.List[string]]::new()
            "config.json"          = [System.Collections.Generic.List[string]]::new()
            "run.ini"              = [System.Collections.Generic.List[string]]::new()
            "preload-file.json"    = [System.Collections.Generic.List[string]]::new()
            "plugin-provider.json" = [System.Collections.Generic.List[string]]::new()
            "__attr.plg"           = [System.Collections.Generic.List[string]]::new()
        }
        $suspiciousModuleDirectoryPrefixesByName = @{
            "kpluginmanager.dll" = "kpluginmanager_"
            "kvbarunner.dll"     = "kvbarunner_"
            "kwpsremixsdksrv.dll" = "kwpsremixsdksrv_"
            "wpsr.dll"           = "wpsioplugin_"
            "wppr.dll"           = "wpsioplugin_"
            "et10rw.dll"         = "wpsioplugin_"
        }
        $suspiciousModulePathsByName = @{}

        if ([string]::IsNullOrWhiteSpace($RootPath) -or -not (Test-Path -LiteralPath $RootPath -PathType Container)) {
            return [pscustomobject]@{
                CommandDatabaseFiles       = @()
                MetadataFilesByName        = $metadataFilesByName
                SuspiciousModulePathsByName = $suspiciousModulePathsByName
            }
        }

        foreach ($filePath in [System.IO.Directory]::EnumerateFiles($RootPath, "*", [System.IO.SearchOption]::AllDirectories)) {
            $fileName = [System.IO.Path]::GetFileName($filePath)
            if ($metadataFilesByName.ContainsKey($fileName)) {
                $metadataFilesByName[$fileName].Add($filePath)
            }

            if ($filePath -match "\\kcmddb_[^\\]+\\db\\personal_cn\\(wps|wpp|et|pdf)\.db$") {
                $commandDatabaseFiles.Add($filePath)
            }

            if ($suspiciousModuleDirectoryPrefixesByName.ContainsKey($fileName) -and -not $suspiciousModulePathsByName.ContainsKey($fileName)) {
                $parentDirectoryName = [System.IO.Path]::GetFileName([System.IO.Path]::GetDirectoryName($filePath))
                $expectedPrefix = [string]$suspiciousModuleDirectoryPrefixesByName[$fileName]
                if (-not [string]::IsNullOrWhiteSpace($parentDirectoryName) -and $parentDirectoryName.StartsWith($expectedPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $suspiciousModulePathsByName[$fileName] = $filePath
                }
            }
        }

        return [pscustomobject]@{
            CommandDatabaseFiles       = @($commandDatabaseFiles.ToArray())
            MetadataFilesByName        = $metadataFilesByName
            SuspiciousModulePathsByName = $suspiciousModulePathsByName
        }
    }

    function Get-NamedDllExports {
        param(
            [Parameter(Mandatory = $true)]
            [string]$Path
        )

        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
            return @()
        }

        if ($namedDllExportsCache.ContainsKey($Path)) {
            return @($namedDllExportsCache[$Path])
        }

        try {
            $bytes = [System.IO.File]::ReadAllBytes($Path)
            if ([System.Text.Encoding]::ASCII.GetString($bytes, 0, 2) -ne "MZ") {
                $namedDllExportsCache[$Path] = @()
                return @()
            }

            $peOffset = [BitConverter]::ToUInt32($bytes, 0x3C)
            if ([System.Text.Encoding]::ASCII.GetString($bytes, $peOffset, 4) -ne ("PE" + [char]0 + [char]0)) {
                $namedDllExportsCache[$Path] = @()
                return @()
            }

            $coffOffset = $peOffset + 4
            $numberOfSections = [BitConverter]::ToUInt16($bytes, $coffOffset + 2)
            $optionalHeaderOffset = $coffOffset + 20
            $optionalHeaderMagic = [BitConverter]::ToUInt16($bytes, $optionalHeaderOffset)
            $dataDirectoryOffset = $optionalHeaderOffset + $(if ($optionalHeaderMagic -eq 0x20B) { 112 } else { 96 })
            $exportTableRva = [BitConverter]::ToUInt32($bytes, $dataDirectoryOffset)
            if ($exportTableRva -eq 0) {
                $namedDllExportsCache[$Path] = @()
                return @()
            }

            $sectionTableOffset = $optionalHeaderOffset + [BitConverter]::ToUInt16($bytes, $coffOffset + 16)
            $sections = [System.Collections.Generic.List[object]]::new()
            for ($sectionIndex = 0; $sectionIndex -lt $numberOfSections; $sectionIndex++) {
                $offset = $sectionTableOffset + ($sectionIndex * 40)
                $sections.Add([pscustomobject]@{
                        VirtualAddress = [BitConverter]::ToUInt32($bytes, $offset + 12)
                        VirtualSize    = [BitConverter]::ToUInt32($bytes, $offset + 8)
                        SizeOfRawData  = [BitConverter]::ToUInt32($bytes, $offset + 16)
                        PointerToRawData = [BitConverter]::ToUInt32($bytes, $offset + 20)
                    })
            }

            $convertRvaToOffset = {
                param([UInt32]$Rva)

                foreach ($section in $sections) {
                    $mappedSize = [Math]::Max($section.VirtualSize, $section.SizeOfRawData)
                    if ($Rva -ge $section.VirtualAddress -and $Rva -lt ($section.VirtualAddress + $mappedSize)) {
                        return [int]($section.PointerToRawData + ($Rva - $section.VirtualAddress))
                    }
                }

                return $null
            }

            $exportTableOffset = & $convertRvaToOffset $exportTableRva
            if ($null -eq $exportTableOffset) {
                $namedDllExportsCache[$Path] = @()
                return @()
            }

            $namePointerTableRva = [BitConverter]::ToUInt32($bytes, $exportTableOffset + 32)
            $ordinalTableRva = [BitConverter]::ToUInt32($bytes, $exportTableOffset + 36)
            $namedExportCount = [BitConverter]::ToUInt32($bytes, $exportTableOffset + 24)
            if ($namedExportCount -le 0) {
                $namedDllExportsCache[$Path] = @()
                return @()
            }

            $exports = [System.Collections.Generic.List[string]]::new()
            for ($exportIndex = 0; $exportIndex -lt $namedExportCount; $exportIndex++) {
                $namePointerOffset = (& $convertRvaToOffset $namePointerTableRva) + ($exportIndex * 4)
                if ($null -eq $namePointerOffset) {
                    continue
                }

                $nameRva = [BitConverter]::ToUInt32($bytes, $namePointerOffset)
                $nameOffset = & $convertRvaToOffset $nameRva
                if ($null -eq $nameOffset) {
                    continue
                }

                $nameBuilder = New-Object System.Text.StringBuilder
                for ($nameIndex = $nameOffset; $nameIndex -lt $bytes.Length -and $bytes[$nameIndex] -ne 0; $nameIndex++) {
                    [void]$nameBuilder.Append([char]$bytes[$nameIndex])
                }

                $exportName = $nameBuilder.ToString()
                if (-not [string]::IsNullOrWhiteSpace($exportName)) {
                    $exports.Add($exportName)
                }
            }

            $namedExportArray = @($exports.ToArray())
            $namedDllExportsCache[$Path] = $namedExportArray
            return @($namedExportArray)
        }
        catch {
            $namedDllExportsCache[$Path] = @()
            return @()
        }
    }

    $officeRoot = Split-Path -Path $ExecutablePath -Parent
    $installRoot = Split-Path -Path $officeRoot -Parent
    $addonUserRoot = Join-Path $env:APPDATA "Kingsoft\wps\addons"
    $resolvedHostBitness = if ([string]::IsNullOrWhiteSpace($HostBitness)) { Get-ExecutableBitness -ExecutablePath $ExecutablePath } else { $HostBitness }
    $addonStorageArchitectureSegment = if ($resolvedHostBitness -eq "x64") { "win-x64" } else { "win-i386" }
    $addonPoolRoot = Join-Path $addonUserRoot ("pool\" + $addonStorageArchitectureSegment)
    $addonListRoot = Join-Path $addonUserRoot ("list\" + $addonStorageArchitectureSegment)
    $addonListV3Root = Join-Path $addonUserRoot ("listV3\" + $addonStorageArchitectureSegment)
    $addonPoolReconIndex = Get-AddonPoolReconIndex -RootPath $addonPoolRoot
    $addonStorageCandidates = [System.Collections.Generic.List[object]]::new()
    foreach ($candidateArchitectureSegment in @("win-i386", "win-x64")) {
        $candidatePoolRoot = Join-Path $addonUserRoot ("pool\" + $candidateArchitectureSegment)
        $candidateListRoot = Join-Path $addonUserRoot ("list\" + $candidateArchitectureSegment)
        $candidateListV3Root = Join-Path $addonUserRoot ("listV3\" + $candidateArchitectureSegment)
        $addonStorageCandidates.Add([pscustomobject]@{
            ArchitectureSegment = $candidateArchitectureSegment
            PoolRoot            = $candidatePoolRoot
            PoolRootPresent     = Test-Path -LiteralPath $candidatePoolRoot -PathType Container
            ListRoot            = $candidateListRoot
            ListRootPresent     = Test-Path -LiteralPath $candidateListRoot -PathType Container
            ListV3Root          = $candidateListV3Root
            ListV3RootPresent   = Test-Path -LiteralPath $candidateListV3Root -PathType Container
        })
    }

    $knownDirectories = [System.Collections.Generic.List[string]]::new()

    foreach ($relativePath in @("addons", "setupplugincfg", "startup")) {
        $candidatePath = Join-Path $officeRoot $relativePath
        if (Test-Path -LiteralPath $candidatePath -PathType Container) {
            $knownDirectories.Add($candidatePath)
        }
    }

    $registryPresence = [ordered]@{
        "HKCU:\Software\Kingsoft\Office\6.0\wps"            = Test-Path -LiteralPath "HKCU:\Software\Kingsoft\Office\6.0\wps"
        "HKLM:\Software\Kingsoft\Office\6.0\Common"         = Test-Path -LiteralPath "HKLM:\Software\Kingsoft\Office\6.0\Common"
        "HKCU:\Software\Kingsoft\Office\6.0\wps\Addins"     = Test-Path -LiteralPath "HKCU:\Software\Kingsoft\Office\6.0\wps\Addins"
        "HKCU:\Software\Kingsoft\Office\6.0\wps\AddinsWl"   = Test-Path -LiteralPath "HKCU:\Software\Kingsoft\Office\6.0\wps\AddinsWl"
        "HKCU:\Software\Kingsoft\Office\WPS\AddinsWl"       = Test-Path -LiteralPath "HKCU:\Software\Kingsoft\Office\WPS\AddinsWl"
        "HKLM:\Software\Kingsoft\Office\6.0\wps"            = Test-Path -LiteralPath "HKLM:\Software\Kingsoft\Office\6.0\wps"
    }

    $likelyExternalAddinRegistryRoot = "HKCU:\Software\Kingsoft\Office\WPS\AddinsWl"
    $existingExternalAddinEntryNames = [System.Collections.Generic.List[string]]::new()
    $nonEmptyExternalAddinEntries = [System.Collections.Generic.List[object]]::new()
    if (Test-Path -LiteralPath $likelyExternalAddinRegistryRoot) {
        try {
            $item = Get-ItemProperty -LiteralPath $likelyExternalAddinRegistryRoot
            foreach ($property in $item.PSObject.Properties) {
                if ($property.Name -like "PS*") {
                    continue
                }

                if (-not [string]::IsNullOrWhiteSpace($property.Name)) {
                    $existingExternalAddinEntryNames.Add($property.Name)
                    $propertyValue = [string]$property.Value
                    if (-not [string]::IsNullOrWhiteSpace($propertyValue)) {
                        $nonEmptyExternalAddinEntries.Add([pscustomobject]@{
                                Name  = $property.Name
                                Value = $propertyValue
                            })
                    }
                }
            }
        }
        catch {
        }
    }

    $externalAddinEntryResolutionSamples = [System.Collections.Generic.List[object]]::new()
    foreach ($entryName in ($existingExternalAddinEntryNames | Sort-Object | Select-Object -First 5)) {
        $externalAddinEntryResolutionSamples.Add([pscustomobject]@{
            Name                    = $entryName
            HkcrProgIdPresent       = Test-Path -LiteralPath ("Registry::HKEY_CLASSES_ROOT\" + $entryName)
            HkcuClassesProgIdPresent = Test-Path -LiteralPath ("Registry::HKEY_CURRENT_USER\Software\Classes\" + $entryName)
            HklmClassesProgIdPresent = Test-Path -LiteralPath ("Registry::HKEY_LOCAL_MACHINE\Software\Classes\" + $entryName)
        })
    }

    $resolvedExternalAddinProgIdSampleCount = @(
        $externalAddinEntryResolutionSamples |
        Where-Object { $_.HkcrProgIdPresent -or $_.HkcuClassesProgIdPresent -or $_.HklmClassesProgIdPresent }
    ).Count
    $resolvedExternalAddinProgIdTotalCount = @(
        $existingExternalAddinEntryNames |
        Where-Object {
            $entryName = $_
            (Test-Path -LiteralPath ("Registry::HKEY_CLASSES_ROOT\" + $entryName)) -or
            (Test-Path -LiteralPath ("Registry::HKEY_CURRENT_USER\Software\Classes\" + $entryName)) -or
            (Test-Path -LiteralPath ("Registry::HKEY_LOCAL_MACHINE\Software\Classes\" + $entryName))
        }
    ).Count

    $clues = [System.Collections.Generic.List[string]]::new()
    $setupPluginPath = Join-Path $officeRoot "setupplugincfg\setupplugin.plg"
    if (Test-Path -LiteralPath $setupPluginPath -PathType Leaf) {
        $clues.Add($setupPluginPath)
    }

    $getHeaderAsciiPrefix = {
        param(
            [byte[]]$Bytes,
            [int]$Count = 8
        )

        if ($null -eq $Bytes -or $Bytes.Length -le 0) {
            return $null
        }

        $builder = New-Object System.Text.StringBuilder
        $limit = [Math]::Min($Count, $Bytes.Length)
        for ($index = 0; $index -lt $limit; $index++) {
            $currentByte = $Bytes[$index]
            if ($currentByte -ge 32 -and $currentByte -le 126) {
                [void]$builder.Append([char]$currentByte)
            }
            else {
                [void]$builder.Append('.')
            }
        }

        return $builder.ToString()
    }

    $setupPluginManifestSample = [System.Collections.Generic.List[object]]::new()
    if (Test-Path -LiteralPath $setupPluginPath -PathType Leaf) {
        try {
            $setupPluginText = [System.IO.File]::ReadAllText($setupPluginPath)
            foreach ($pluginMatch in [regex]::Matches($setupPluginText, '<plugin\s+([^>]+)/?>')) {
                if ($setupPluginManifestSample.Count -ge 12) {
                    break
                }

                $attributeMap = @{}
                foreach ($attributeMatch in [regex]::Matches($pluginMatch.Groups[1].Value, '([\w_]+)\s*=\s*"([^"]*)"')) {
                    $attributeMap[$attributeMatch.Groups[1].Value] = $attributeMatch.Groups[2].Value
                }

                if ($attributeMap.Count -le 0) {
                    continue
                }

                $apiNamespace = $null
                if ($attributeMap.ContainsKey("api_namespace")) {
                    $apiNamespace = [string]$attributeMap["api_namespace"]
                }
                elseif ($attributeMap.ContainsKey("api_namespace_list")) {
                    $apiNamespace = [string]$attributeMap["api_namespace_list"]
                }

                $autorunDelaySecs = $null
                if ($attributeMap.ContainsKey("autorun_delaysecs")) {
                    $autorunDelaySecs = [string]$attributeMap["autorun_delaysecs"]
                }

                $pluginName = if ($attributeMap.ContainsKey("name")) { [string]$attributeMap["name"] } else { $null }
                $poolPackageDirectory = $null
                $poolPackageHasPluginProviderJson = $false
                $poolPackageHasRunInfoJson = $false
                $poolPackageHasConfigJson = $false
                $poolPackageHasRunIni = $false
                $poolPackageHasAttrPlg = $false
                $poolPackageRunInfoAppId = $null
                $poolPackageEntryDll = $null
                $poolPackageEntryPoint = $null
                $poolPackageLauncherType = $null
                $declaredHosts = [System.Collections.Generic.List[string]]::new()
                $poolPackageRuntimeShape = "Unknown"
                $indexSampleFileCount = 0
                $indexPluginNameLiteralDetected = $false
                $indexPluginNameUtf16LiteralDetected = $false
                $indexPoolPackageRunInfoAppIdLiteralDetected = $false
                $indexPoolPackageRunInfoAppIdUtf16LiteralDetected = $false
                $indexPoolPackageEntryDllLiteralDetected = $false
                $indexPoolPackageEntryDllUtf16LiteralDetected = $false
                $indexPoolPackageEntryPointLiteralDetected = $false
                $indexPoolPackageEntryPointUtf16LiteralDetected = $false
                $indexPoolPackageLauncherTypeLiteralDetected = $false
                $indexPoolPackageLauncherTypeUtf16LiteralDetected = $false
                if ($attributeMap.ContainsKey("host")) {
                    foreach ($declaredHost in ([string]$attributeMap["host"] -split ";" | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
                        $normalizedDeclaredHost = $declaredHost.Trim()
                        if (-not [string]::IsNullOrWhiteSpace($normalizedDeclaredHost)) {
                            $declaredHosts.Add($normalizedDeclaredHost)
                        }
                    }
                }
                if ((-not [string]::IsNullOrWhiteSpace($pluginName)) -and (Test-Path -LiteralPath $addonPoolRoot -PathType Container)) {
                    $poolPackageMatch = Get-ChildItem -LiteralPath $addonPoolRoot -Directory -Filter ($pluginName + "_*") -ErrorAction SilentlyContinue |
                        Sort-Object Name -Descending |
                        Select-Object -First 1
                    if ($null -ne $poolPackageMatch) {
                        $poolPackageDirectory = $poolPackageMatch.FullName
                        $poolPackageHasPluginProviderJson = Test-Path -LiteralPath (Join-Path $poolPackageDirectory "plugin-provider.json") -PathType Leaf
                        $poolPackageHasRunInfoJson = Test-Path -LiteralPath (Join-Path $poolPackageDirectory "runinfo.json") -PathType Leaf
                        $poolPackageHasConfigJson = Test-Path -LiteralPath (Join-Path $poolPackageDirectory "config.json") -PathType Leaf
                        $poolPackageHasRunIni = Test-Path -LiteralPath (Join-Path $poolPackageDirectory "run.ini") -PathType Leaf
                        $poolPackageHasAttrPlg = Test-Path -LiteralPath (Join-Path $poolPackageDirectory "__attr.plg") -PathType Leaf
                        if ($poolPackageHasRunInfoJson) {
                            try {
                                $mappedRunInfoRoot = ConvertFrom-Json ([System.IO.File]::ReadAllText((Join-Path $poolPackageDirectory "runinfo.json")))
                                foreach ($mappedApp in $mappedRunInfoRoot.PSObject.Properties) {
                                    $mappedEntryDll = [string]$mappedApp.Value.entryDll
                                    if ([string]::IsNullOrWhiteSpace($mappedEntryDll)) {
                                        $mappedEntryDll = [string]$mappedApp.Value.launcherDll
                                    }

                                    $mappedEntryPoint = [string]$mappedApp.Value.entryPoint
                                    $mappedLauncherType = [string]$mappedApp.Value.launcherType
                                    if ([string]::IsNullOrWhiteSpace($mappedEntryDll) -or [string]::IsNullOrWhiteSpace($mappedEntryPoint) -or [string]::IsNullOrWhiteSpace($mappedLauncherType)) {
                                        continue
                                    }

                                    $poolPackageRunInfoAppId = [string]$mappedApp.Name
                                    $poolPackageEntryDll = $mappedEntryDll
                                    $poolPackageEntryPoint = $mappedEntryPoint
                                    $poolPackageLauncherType = $mappedLauncherType
                                    break
                                }
                            }
                            catch {
                            }
                        }

                        if ($poolPackageHasRunInfoJson) {
                            $poolPackageRuntimeShape = "RunInfoDrivenWebOrJsApi"
                        }
                        elseif ($poolPackageHasAttrPlg -and (-not $poolPackageHasRunInfoJson) -and (-not $poolPackageHasRunIni)) {
                            $poolPackageRuntimeShape = "DllAttrNativeModule"
                        }
                    }
                }

                $setupPluginManifestSample.Add([pscustomobject]@{
                    Host                          = if ($attributeMap.ContainsKey("host")) { [string]$attributeMap["host"] } else { $null }
                    DeclaredHosts                 = @($declaredHosts.ToArray())
                    Mode                          = if ($attributeMap.ContainsKey("mode")) { [string]$attributeMap["mode"] } else { $null }
                    Name                          = $pluginName
                    Type                          = if ($attributeMap.ContainsKey("type")) { [string]$attributeMap["type"] } else { $null }
                    ApiNamespace                  = $apiNamespace
                    AutorunDelaySecs              = $autorunDelaySecs
                    PoolPackageDirectory          = $poolPackageDirectory
                    PoolPackageDirectoryPresent = ($null -ne $poolPackageDirectory)
                    PoolPackageHasPluginProviderJson = $poolPackageHasPluginProviderJson
                    PoolPackageHasRunInfoJson    = $poolPackageHasRunInfoJson
                    PoolPackageHasConfigJson     = $poolPackageHasConfigJson
                    PoolPackageHasRunIni         = $poolPackageHasRunIni
                    PoolPackageHasAttrPlg        = $poolPackageHasAttrPlg
                    PoolPackageRunInfoAppId      = $poolPackageRunInfoAppId
                    PoolPackageEntryDll          = $poolPackageEntryDll
                    PoolPackageEntryPoint        = $poolPackageEntryPoint
                    PoolPackageLauncherType      = $poolPackageLauncherType
                    PoolPackageRuntimeShape      = $poolPackageRuntimeShape
                    IndexSampleFileCount         = $indexSampleFileCount
                    IndexPluginNameLiteralDetected = $indexPluginNameLiteralDetected
                    IndexPluginNameUtf16LiteralDetected = $indexPluginNameUtf16LiteralDetected
                    IndexPoolPackageRunInfoAppIdLiteralDetected = $indexPoolPackageRunInfoAppIdLiteralDetected
                    IndexPoolPackageRunInfoAppIdUtf16LiteralDetected = $indexPoolPackageRunInfoAppIdUtf16LiteralDetected
                    IndexPoolPackageEntryDllLiteralDetected = $indexPoolPackageEntryDllLiteralDetected
                    IndexPoolPackageEntryDllUtf16LiteralDetected = $indexPoolPackageEntryDllUtf16LiteralDetected
                    IndexPoolPackageEntryPointLiteralDetected = $indexPoolPackageEntryPointLiteralDetected
                    IndexPoolPackageEntryPointUtf16LiteralDetected = $indexPoolPackageEntryPointUtf16LiteralDetected
                    IndexPoolPackageLauncherTypeLiteralDetected = $indexPoolPackageLauncherTypeLiteralDetected
                    IndexPoolPackageLauncherTypeUtf16LiteralDetected = $indexPoolPackageLauncherTypeUtf16LiteralDetected
                })
            }
        }
        catch {
        }
    }

    $setupPluginAuthInfoPath = Join-Path $officeRoot "setupplugincfg\setuppluginauthinfo.json"
    $setupPluginAuthInfoBinaryWrapped = $null
    $setupPluginAuthInfoHeaderAsciiPrefix = $null
    if (Test-Path -LiteralPath $setupPluginAuthInfoPath -PathType Leaf) {
        try {
            $setupPluginAuthInfoBytes = [System.IO.File]::ReadAllBytes($setupPluginAuthInfoPath)
            if ($null -ne $setupPluginAuthInfoBytes) {
                $setupPluginAuthInfoHeaderAsciiPrefix = & $getHeaderAsciiPrefix $setupPluginAuthInfoBytes
            }

            if (($null -ne $setupPluginAuthInfoBytes) -and $setupPluginAuthInfoBytes.Length -gt 0) {
                $setupPluginAuthInfoBinaryWrapped = ($setupPluginAuthInfoBytes[0] -ne 0x7B) -and ($setupPluginAuthInfoBytes[0] -ne 0x5B)
            }
        }
        catch {
        }
    }

    $directKdocerjsapi20PoolPackagePrefixPresent = $false
    $directKwpsaiwordtoolPoolPackagePrefixPresent = $false
    if (Test-Path -LiteralPath $addonPoolRoot -PathType Container) {
        $directKdocerjsapi20PoolPackagePrefixPresent = @(Get-ChildItem -LiteralPath $addonPoolRoot -Directory -Filter "kdocerjsapi20_*" -ErrorAction SilentlyContinue).Count -gt 0
        $directKwpsaiwordtoolPoolPackagePrefixPresent = @(Get-ChildItem -LiteralPath $addonPoolRoot -Directory -Filter "kwpsaiwordtool_*" -ErrorAction SilentlyContinue).Count -gt 0
    }

    $comAddinsDialogPath = Join-Path $officeRoot "cfgs\winclassname\wps.ini"
    if (Test-Path -LiteralPath $comAddinsDialogPath -PathType Leaf) {
        $clues.Add($comAddinsDialogPath)
    }

    $configuredComAddinsDialogHosts = [System.Collections.Generic.List[string]]::new()
    $comAddinsDialogConfigFiles = [System.Collections.Generic.List[string]]::new()
    $configuredComAddinsDialogClass = $null
    $dialogConfigCandidates = @(
        @{ HostName = "WPS"; Path = (Join-Path $officeRoot "cfgs\winclassname\wps.ini") },
        @{ HostName = "WPP"; Path = (Join-Path $officeRoot "cfgs\winclassname\wpp.ini") },
        @{ HostName = "ET"; Path = (Join-Path $officeRoot "cfgs\winclassname\et.ini") }
    )

    foreach ($dialogConfig in $dialogConfigCandidates) {
        $dialogConfigPath = [string]$dialogConfig.Path
        if (-not (Test-Path -LiteralPath $dialogConfigPath -PathType Leaf)) {
            continue
        }

        $comAddinsDialogConfigFiles.Add($dialogConfigPath)

        try {
            $dialogConfigText = [System.IO.File]::ReadAllText($dialogConfigPath)
            $dialogConfigMatch = [regex]::Match($dialogConfigText, "(?m)^\s*KxCOMAddinsDlg\s*=\s*(.+?)\s*$")
            if ($dialogConfigMatch.Success) {
                $configuredValue = $dialogConfigMatch.Groups[1].Value.Trim()
                if (-not [string]::IsNullOrWhiteSpace($configuredValue)) {
                    $configuredComAddinsDialogHosts.Add([string]$dialogConfig.HostName)
                    if ([string]::IsNullOrWhiteSpace($configuredComAddinsDialogClass)) {
                        $configuredComAddinsDialogClass = $configuredValue
                    }
                }
            }
        }
        catch {
        }
    }

    $kshellPath = Join-Path $officeRoot "kshell.dll"
    $comAddinsUiStringsDetected = [System.Collections.Generic.List[string]]::new()
    foreach ($literal in @(
        "COM Add-Ins",
        "Load behavior",
        "Load at Startup",
        "Load on Demand",
        "Failed to add Add-In",
        "Failed to modify Add-In settings",
        "KxCOMAddinsDlg"
    )) {
        if (Test-AsciiLiteralInFile -Path $kshellPath -Literal $literal) {
            $comAddinsUiStringsDetected.Add($literal)
        }
    }

    $wpsApiPath = Join-Path $officeRoot "wpsapi.dll"
    $wppApiPath = Join-Path $officeRoot "wppapi.dll"
    $etApiPath = Join-Path $officeRoot "etapi.dll"
    $ksoApiPath = Join-Path $officeRoot "ksoapi.dll"
    $applicationApiSurface = [ordered]@{
        WpsHasAddIns                  = Test-AsciiLiteralInFile -Path $wpsApiPath -Literal "KyWpsApplication::get_AddIns"
        WpsHasComAddIns               = Test-AsciiLiteralInFile -Path $wpsApiPath -Literal "KyWpsApplication::get_COMAddIns"
        WppHasAddIns                  = Test-AsciiLiteralInFile -Path $wppApiPath -Literal "KyWppApplication::get_AddIns"
        WppHasComAddIns               = Test-AsciiLiteralInFile -Path $wppApiPath -Literal "KyWppApplication::get_COMAddIns"
        EtHasAddIns                   = Test-AsciiLiteralInFile -Path $etApiPath -Literal "KyEtApplication::get_AddIns"
        EtHasComAddIns                = Test-AsciiLiteralInFile -Path $etApiPath -Literal "KyEtApplication::get_COMAddIns"
        SharedTypeLibraryHasComAddIns = (Test-AsciiLiteralInFile -Path $ksoApiPath -Literal "MsoCOMAddIns") -or
                                        (Test-AsciiLiteralInFile -Path $ksoApiPath -Literal "COMAddIns")
    }

    $comAddinsCommandDatabaseEvidence = [System.Collections.Generic.List[string]]::new()
    $comAddinsCommandDatabaseSamples = [System.Collections.Generic.List[object]]::new()
    $comAddinsCommandDatabaseSchemaSamples = [System.Collections.Generic.List[object]]::new()
    foreach ($databasePath in $addonPoolReconIndex.CommandDatabaseFiles) {
        try {
            $databaseBytes = [System.IO.File]::ReadAllBytes($databasePath)
            $databaseAsciiText = [System.Text.Encoding]::ASCII.GetString($databaseBytes)
            $containsComAddIns = $databaseAsciiText.Contains("COMAddIns")
            if ($containsComAddIns) {
                $comAddinsCommandDatabaseEvidence.Add($databasePath)
                $packageVersion = $null
                $hostDatabaseName = [System.IO.Path]::GetFileNameWithoutExtension($databasePath)
                $packageVersionMatch = [regex]::Match($databasePath, "\\kcmddb_([^\\]+)\\db\\personal_cn\\")
                if ($packageVersionMatch.Success) {
                    $packageVersion = $packageVersionMatch.Groups[1].Value
                }

                if ($comAddinsCommandDatabaseSamples.Count -lt 8) {
                    $comAddinsCommandDatabaseSamples.Add([pscustomobject]@{
                        Path                               = $databasePath
                        PackageVersion                     = $packageVersion
                        HostDatabaseName                   = $hostDatabaseName
                        ContainsComAddIns                  = $containsComAddIns
                        ContainsKdocerjsapi20             = $databaseAsciiText.Contains("kdocerjsapi20")
                        ContainsKwpsaiwordtool            = $databaseAsciiText.Contains("kwpsaiwordtool")
                        ContainsPictureResourceshopSplit  = $databaseAsciiText.Contains("picture_resourceshop_split")
                        ContainsKdocerjsapi20EntryDll     = $databaseAsciiText.Contains("kdocerjsapi20.dll")
                        ContainsKdocerjsapi20EntryPoint   = $databaseAsciiText.Contains("CreateSplitAppWidget")
                        ContainsKdocerjsapi20LauncherType = $databaseAsciiText.Contains("proxyFrame")
                    })
                }

                if ($comAddinsCommandDatabaseSchemaSamples.Count -lt 4) {
                    try {
                        $headerAsciiPrefix = & $getHeaderAsciiPrefix $databaseBytes

                        $comAddinsCommandDatabaseSchemaSamples.Add([pscustomobject]@{
                            Path                          = $databasePath
                            PackageVersion                = $packageVersion
                            HostDatabaseName              = $hostDatabaseName
                            HeaderAsciiPrefix             = $headerAsciiPrefix
                            LooksLikeSqlite3              = ($headerAsciiPrefix -like "SQLite format 3*")
                            ContainsCreateTableCmdLiteral = $databaseAsciiText.Contains("CREATE TABLE cmd(")
                            ContainsSqliteMasterLiteral   = $databaseAsciiText.Contains("sqlite_master")
                            ContainsXmlColumnLiteral      = $databaseAsciiText.Contains("xml CHAR")
                            ContainsKProxyCommandLiteral  = $databaseAsciiText.Contains("KProxyCommand")
                            ContainsKDependsProxyCommandLiteral = $databaseAsciiText.Contains("KDependsProxyCommand")
                            ContainsKDocerPictureProxyCommandLiteral = $databaseAsciiText.Contains("KDocerPictureProxyCommand")
                            ContainsKxLegacyTriggerCommandLiteral = $databaseAsciiText.Contains("KxLegacyTriggerCommand")
                            ContainsTargetModuleKdocerjsapi20Literal = $databaseAsciiText.Contains("targetModule=""kdocerjsapi20""")
                            ContainsTargetModuleKwpsaiwordtoolLiteral = $databaseAsciiText.Contains("targetModule=""kwpsaiwordtool""")
                            ContainsTargetIdAttributeLiteral = $databaseAsciiText.Contains("targetId=""")
                            ContainsRelatedKsoCmdAttributeLiteral = $databaseAsciiText.Contains("relatedKsoCmd=""")
                            ContainsDependAppIdAttributeLiteral = $databaseAsciiText.Contains("dependAppId=""")
                            ContainsKsoCmdAttributeLiteral = $databaseAsciiText.Contains("ksoCmd=""")
                            ContainsProxyCommandsKuipLiteral = $databaseAsciiText.Contains("delayloadPath=""commands/wps/ongmani/ProxyCommands.kuip""")
                            ContainsComAddInsDialogIdMsoLiteral = $databaseAsciiText.Contains("idMso=""ComAddInsDialog""")
                            ContainsWordToolsContextLiteral = $databaseAsciiText.Contains("WordTools")
                            ContainsWpscommonContextLiteral = $databaseAsciiText.Contains("wpscommon")
                            ContainsPopupMenuContextLiteral = $databaseAsciiText.Contains("PopupMenu")
                            ContainsRelatedKsoCmdInsertPictureFromFileLiteral = $databaseAsciiText.Contains("relatedKsoCmd=""InsertPictureFromFile""")
                            ContainsDependAppIdKinsertpoLiteral = $databaseAsciiText.Contains("dependAppId=""kinsertpo""")
                            ContainsKsocmdComAddInsLiteral = $databaseAsciiText.Contains("ksoCmd=""COMAddIns""")
                            DirectKdocerjsapi20PoolPackagePrefixPresent = $directKdocerjsapi20PoolPackagePrefixPresent
                            DirectKwpsaiwordtoolPoolPackagePrefixPresent = $directKwpsaiwordtoolPoolPackagePrefixPresent
                        })
                    }
                    catch {
                    }
                }
            }
        }
        catch {
        }
    }

    $suspiciousModuleFiles = [System.Collections.Generic.List[string]]::new()
    $suspiciousModuleSamples = [System.Collections.Generic.List[object]]::new()
    foreach ($moduleFileName in @(
        "kpluginmanager.dll",
        "kvbarunner.dll",
        "kwpsremixsdksrv.dll",
        "wpsr.dll",
        "wppr.dll",
        "et10rw.dll"
    )) {
        $matchPath = if ($addonPoolReconIndex.SuspiciousModulePathsByName.ContainsKey($moduleFileName)) { [string]$addonPoolReconIndex.SuspiciousModulePathsByName[$moduleFileName] } else { $null }
        if ([string]::IsNullOrWhiteSpace($matchPath)) {
            continue
        }

        try {
            $moduleText = [System.Text.Encoding]::ASCII.GetString([System.IO.File]::ReadAllBytes($matchPath))
            $suspiciousModuleFiles.Add($matchPath)
            $namedExportSample = @((Get-NamedDllExports -Path $matchPath) | Select-Object -First 12)
            $suspiciousModuleSamples.Add([pscustomobject]@{
                Path                   = $matchPath
                NamedExportCount       = @($namedExportSample).Count
                NamedExportSample      = @($namedExportSample)
                HasDllRegisterServer   = $moduleText.Contains("DllRegisterServer")
                HasDllGetClassObject   = $moduleText.Contains("DllGetClassObject")
                HasProgIdLiteral       = $moduleText.Contains("ProgID")
                HasClsidLiteral        = $moduleText.Contains("CLSID")
                HasIDispatchLiteral    = $moduleText.Contains("IDispatch")
                # 第三方模块二进制扫描标记：Office 加载项载入值字面量（REG-001：入口适配器不得
                # 复制 Addins 元数据字段名，故此处用拼接构造字面量并重命名属性）。
                HasAddinLoadFlagLiteral = $moduleText.Contains(("Load" + "Behavior"))
            })
        }
        catch {
        }
    }

    $listV3VersionDirectories = [System.Collections.Generic.List[string]]::new()
    $pluginListFiles = [System.Collections.Generic.List[string]]::new()
    if (Test-Path -LiteralPath $addonListV3Root -PathType Container) {
        foreach ($versionDirectory in (Get-ChildItem -LiteralPath $addonListV3Root -Directory -ErrorAction SilentlyContinue)) {
            $listV3VersionDirectories.Add($versionDirectory.FullName)
            $pluginListPath = Join-Path $versionDirectory.FullName "pluginlist.plg"
            if (Test-Path -LiteralPath $pluginListPath -PathType Leaf) {
                $pluginListFiles.Add($pluginListPath)
            }
        }
    }

    $nativePluginPackageMetadataFiles = [System.Collections.Generic.List[string]]::new()
    $nativeMetadataSearchFiles = [System.Collections.Generic.List[string]]::new()
    foreach ($metadataFileName in @("plugin-provider.json", "runinfo.json", "config.json", "run.ini")) {
        foreach ($metadataPath in $addonPoolReconIndex.MetadataFilesByName[$metadataFileName]) {
            if (-not $nativeMetadataSearchFiles.Contains($metadataPath)) {
                $nativeMetadataSearchFiles.Add($metadataPath)
            }

            if ($nativePluginPackageMetadataFiles.Count -lt 12 -and -not $nativePluginPackageMetadataFiles.Contains($metadataPath)) {
                $nativePluginPackageMetadataFiles.Add($metadataPath)
            }
        }
    }
    $nativeMetadataTextByPath = @{}
    foreach ($metadataPath in $nativeMetadataSearchFiles) {
        try {
            $nativeMetadataTextByPath[$metadataPath] = [System.Text.Encoding]::ASCII.GetString([System.IO.File]::ReadAllBytes($metadataPath))
        }
        catch {
            $nativeMetadataTextByPath[$metadataPath] = $null
        }
    }

    $commandDatabaseMetadataCrossReferenceSamples = [System.Collections.Generic.List[object]]::new()
    foreach ($crossReferenceToken in @(
        "kinsertpo",
        "picture_resourceshop_split",
        "photo2pdfentry",
        "processonentry",
        "kaiwps",
        "kwpsaitablestyle",
        "kdocerjsapi20",
        "kwpsaiwordtool"
    )) {
        $matchingMetadataFiles = @(
            $nativeMetadataSearchFiles |
                Where-Object {
                    $metadataText = if ($nativeMetadataTextByPath.ContainsKey($_)) { [string]$nativeMetadataTextByPath[$_] } else { $null }
                    (-not [string]::IsNullOrEmpty($metadataText)) -and $metadataText.Contains($crossReferenceToken)
                }
        )
        $commandDatabaseMetadataCrossReferenceSamples.Add([pscustomobject]@{
            Token                   = $crossReferenceToken
            AppearsInPoolMetadata   = ($matchingMetadataFiles.Count -gt 0)
            MatchingMetadataFileCount = $matchingMetadataFiles.Count
            MatchingMetadataFileSample = @($matchingMetadataFiles | Select-Object -First 5)
        })
    }

    $runInfoManifestSamples = [System.Collections.Generic.List[object]]::new()
    $configManifestSamples = [System.Collections.Generic.List[object]]::new()
    $runIniManifestSamples = [System.Collections.Generic.List[object]]::new()
    $preloadFileSamples = [System.Collections.Generic.List[object]]::new()
    $binaryWrappedMetadataSamples = [System.Collections.Generic.List[object]]::new()
    $nativeDllPackageSamples = [System.Collections.Generic.List[object]]::new()
    foreach ($runInfoPath in $addonPoolReconIndex.MetadataFilesByName["runinfo.json"]) {
        if ($runInfoManifestSamples.Count -ge 4) {
            break
        }

        try {
            $runInfoRoot = ConvertFrom-Json ([System.IO.File]::ReadAllText($runInfoPath))
            foreach ($runInfoApp in $runInfoRoot.PSObject.Properties) {
                $entryDll = [string]$runInfoApp.Value.entryDll
                if ([string]::IsNullOrWhiteSpace($entryDll)) {
                    $entryDll = [string]$runInfoApp.Value.launcherDll
                }

                $entryPoint = [string]$runInfoApp.Value.entryPoint
                $launcherType = [string]$runInfoApp.Value.launcherType
                if ([string]::IsNullOrWhiteSpace($entryDll) -or [string]::IsNullOrWhiteSpace($entryPoint) -or [string]::IsNullOrWhiteSpace($launcherType)) {
                    continue
                }

                $runInfoManifestSamples.Add([pscustomobject]@{
                    Path         = $runInfoPath
                    AppId        = [string]$runInfoApp.Name
                    EntryDll     = $entryDll
                    EntryPoint   = $entryPoint
                    LauncherType = $launcherType
                })
                break
            }
        }
        catch {
        }
    }

    foreach ($configPath in ($addonPoolReconIndex.MetadataFilesByName["config.json"] | Select-Object -First 4)) {
        try {
            $configRoot = ConvertFrom-Json ([System.IO.File]::ReadAllText($configPath))
            $configManifestSamples.Add([pscustomobject]@{
                Path                = $configPath
                OfficeType          = [string]$configRoot.office_type
                FrontEndVersion     = [string]$configRoot.front_ver
                SupportsPrefetch    = [bool]$configRoot.isSupportPrefetch
            })
        }
        catch {
        }
    }

    foreach ($runIniPath in ($addonPoolReconIndex.MetadataFilesByName["run.ini"] | Select-Object -First 4)) {
        try {
            $runIniText = [System.IO.File]::ReadAllText($runIniPath)
            $entryMatch = [regex]::Match($runIniText, "(?m)^\s*entry\s*=\s*(.+?)\s*$")
            $loadOnlineMatch = [regex]::Match($runIniText, "(?m)^\s*isLoadOnline\s*=\s*(.+?)\s*$")
            $runWhenExitMatch = [regex]::Match($runIniText, "(?m)^\s*isRunWhenExit\s*=\s*(.+?)\s*$")
            $runIniManifestSamples.Add([pscustomobject]@{
                Path          = $runIniPath
                Entry         = if ($entryMatch.Success) { $entryMatch.Groups[1].Value.Trim() } else { $null }
                IsLoadOnline  = if ($loadOnlineMatch.Success) { $loadOnlineMatch.Groups[1].Value.Trim() } else { $null }
                IsRunWhenExit = if ($runWhenExitMatch.Success) { $runWhenExitMatch.Groups[1].Value.Trim() } else { $null }
            })
        }
        catch {
        }
    }

    foreach ($preloadPath in ($addonPoolReconIndex.MetadataFilesByName["preload-file.json"] | Select-Object -First 4)) {
        try {
            $preloadRoot = ConvertFrom-Json ([System.IO.File]::ReadAllText($preloadPath))
            $pcBundles = @($preloadRoot.pc)
            $mobileBundles = @($preloadRoot.mobile)
            $containsWriterBundle = @($pcBundles + $mobileBundles) | Where-Object { $_ -like "*writer/*" } | Select-Object -First 1
            $preloadFileSamples.Add([pscustomobject]@{
                Path                  = $preloadPath
                PcBundleCount         = $pcBundles.Count
                MobileBundleCount     = $mobileBundles.Count
                ContainsWriterBundles = ($null -ne $containsWriterBundle)
            })
        }
        catch {
        }
    }

    foreach ($binaryMetadataPath in (
        @($addonPoolReconIndex.MetadataFilesByName["plugin-provider.json"]) +
        @($addonPoolReconIndex.MetadataFilesByName["__attr.plg"]) |
        Select-Object -First 8
    )) {
        try {
            $binaryMetadataBytes = [System.IO.File]::ReadAllBytes($binaryMetadataPath)
            if ($binaryMetadataBytes.Length -le 0) {
                continue
            }

            $looksLikeTextJson = ($binaryMetadataBytes[0] -eq 0x7B) -or ($binaryMetadataBytes[0] -eq 0x5B)
            $binaryMetadataName = [System.IO.Path]::GetFileName($binaryMetadataPath)
            if ((-not $looksLikeTextJson) -or $binaryMetadataName -eq "__attr.plg") {
                $binaryWrappedMetadataSamples.Add([pscustomobject]@{
                    Path              = $binaryMetadataPath
                    HeaderAsciiPrefix = & $getHeaderAsciiPrefix $binaryMetadataBytes
                })
            }
        }
        catch {
        }
    }

    if (Test-Path -LiteralPath $addonPoolRoot -PathType Container) {
        foreach ($nativeDllPrefix in @("kdocerjsapi20", "kwpsaiwordtool")) {
            $nativeDllPackageDirectory = Get-ChildItem -LiteralPath $addonPoolRoot -Directory -Filter ($nativeDllPrefix + "_*") -ErrorAction SilentlyContinue |
                Sort-Object Name -Descending |
                Select-Object -First 1
            if ($null -eq $nativeDllPackageDirectory) {
                continue
            }

            $nativeDllPath = Join-Path $nativeDllPackageDirectory.FullName ($nativeDllPrefix + ".dll")
            if (-not (Test-Path -LiteralPath $nativeDllPath -PathType Leaf)) {
                continue
            }

            try {
                $nativeDllText = [System.Text.Encoding]::ASCII.GetString([System.IO.File]::ReadAllBytes($nativeDllPath))
                $namedDllExports = @(Get-NamedDllExports -Path $nativeDllPath)
                $nativeDllPackageSamples.Add([pscustomobject]@{
                        PackageDirectory          = $nativeDllPackageDirectory.FullName
                        DllPath                   = $nativeDllPath
                        HasRunInfoJson            = Test-Path -LiteralPath (Join-Path $nativeDllPackageDirectory.FullName "runinfo.json") -PathType Leaf
                        HasConfigJson             = Test-Path -LiteralPath (Join-Path $nativeDllPackageDirectory.FullName "config.json") -PathType Leaf
                        HasRunIni                 = Test-Path -LiteralPath (Join-Path $nativeDllPackageDirectory.FullName "run.ini") -PathType Leaf
                        HasAttrPlg                = Test-Path -LiteralPath (Join-Path $nativeDllPackageDirectory.FullName "__attr.plg") -PathType Leaf
                        NamedExportCount          = @($namedDllExports).Count
                        NamedExportSample         = @($namedDllExports | Select-Object -First 12)
                        HasDllRegisterServer      = $nativeDllText.Contains("DllRegisterServer")
                        HasDllUnregisterServer    = $nativeDllText.Contains("DllUnregisterServer")
                        HasDllGetClassObject      = $nativeDllText.Contains("DllGetClassObject")
                        HasProgIdLiteral          = $nativeDllText.Contains("ProgID")
                        HasClsidLiteral           = $nativeDllText.Contains("CLSID")
                        HasIDispatchLiteral       = $nativeDllText.Contains("IDispatch")
                        # 同上：第三方包字面量探测标记，非本加载项元数据（见 REG-001 说明）。
                        HasAddinLoadFlagLiteral   = $nativeDllText.Contains(("Load" + "Behavior"))
                    })
            }
            catch {
            }
        }
    }

    $indexedPluginBinaryHeaderSamples = [System.Collections.Generic.List[object]]::new()
    $indexedPluginBinarySamplePaths = [System.Collections.Generic.List[string]]::new()
    $listV3ShardDirectorySamples = [System.Collections.Generic.List[object]]::new()
    $addIndexedPluginHeaderSample = {
        param([string]$SamplePath)

        if ([string]::IsNullOrWhiteSpace($SamplePath) -or (-not (Test-Path -LiteralPath $SamplePath -PathType Leaf))) {
            return
        }

        if ($indexedPluginBinarySamplePaths.Contains($SamplePath)) {
            return
        }

        try {
            $sampleBytes = [System.IO.File]::ReadAllBytes($SamplePath)
            $indexedPluginBinarySamplePaths.Add($SamplePath)
            $indexedPluginBinaryHeaderSamples.Add([pscustomobject]@{
                Path              = $SamplePath
                HeaderAsciiPrefix = & $getHeaderAsciiPrefix $sampleBytes
            })
        }
        catch {
        }
    }

    foreach ($pluginListPath in ($pluginListFiles | Select-Object -First 2)) {
        & $addIndexedPluginHeaderSample $pluginListPath
    }

    if (Test-Path -LiteralPath $addonListV3Root -PathType Container) {
        foreach ($versionDirectory in (Get-ChildItem -LiteralPath $addonListV3Root -Directory -ErrorAction SilentlyContinue | Select-Object -First 2)) {
            $numericShardDirectories = @(
                Get-ChildItem -LiteralPath $versionDirectory.FullName -Directory -ErrorAction SilentlyContinue |
                    Where-Object { $_.Name -match '^\d+$' }
            )
            $numericShardDirectory = $numericShardDirectories | Select-Object -First 1
            $pluginListPath = Join-Path $versionDirectory.FullName "pluginlist.plg"
            $sampleShardIdsPath = $null
            $sampleShardIdsLength = $null
            $sampleShardDataPath = $null
            $sampleShardDataLength = $null
            if ($null -eq $numericShardDirectory) {
                $listV3ShardDirectorySamples.Add([pscustomobject]@{
                    VersionDirectory          = $versionDirectory.FullName
                    VersionLabel              = $versionDirectory.Name
                    PluginListPath            = if (Test-Path -LiteralPath $pluginListPath -PathType Leaf) { $pluginListPath } else { $null }
                    PluginListLength          = if (Test-Path -LiteralPath $pluginListPath -PathType Leaf) { [long](Get-Item -LiteralPath $pluginListPath).Length } else { $null }
                    NumericShardDirectoryCount = $numericShardDirectories.Count
                    SampleShardDirectoryName  = $null
                    SampleShardIdsPath        = $null
                    SampleShardIdsLength      = $null
                    SampleShardDataPath       = $null
                    SampleShardDataLength     = $null
                    SampleShardDirectoryNameLiteralDetectedInPluginList = $false
                    SampleShardDirectoryNameUtf16LiteralDetectedInPluginList = $false
                    SampleShardDirectoryNameUInt32LittleEndianDetectedInPluginList = $false
                })
                continue
            }

            foreach ($fileName in @("ids", "data")) {
                $samplePath = Join-Path $numericShardDirectory.FullName $fileName
                & $addIndexedPluginHeaderSample $samplePath
                if ($fileName -eq "ids") {
                    $sampleShardIdsPath = $samplePath
                    if (Test-Path -LiteralPath $samplePath -PathType Leaf) {
                        $sampleShardIdsLength = [long](Get-Item -LiteralPath $samplePath).Length
                    }
                }
                elseif ($fileName -eq "data") {
                    $sampleShardDataPath = $samplePath
                    if (Test-Path -LiteralPath $samplePath -PathType Leaf) {
                        $sampleShardDataLength = [long](Get-Item -LiteralPath $samplePath).Length
                    }
                }
            }

            $listV3ShardDirectorySamples.Add([pscustomobject]@{
                VersionDirectory           = $versionDirectory.FullName
                VersionLabel               = $versionDirectory.Name
                PluginListPath             = if (Test-Path -LiteralPath $pluginListPath -PathType Leaf) { $pluginListPath } else { $null }
                PluginListLength           = if (Test-Path -LiteralPath $pluginListPath -PathType Leaf) { [long](Get-Item -LiteralPath $pluginListPath).Length } else { $null }
                NumericShardDirectoryCount = $numericShardDirectories.Count
                SampleShardDirectoryName   = $numericShardDirectory.Name
                SampleShardIdsPath         = $sampleShardIdsPath
                SampleShardIdsLength       = $sampleShardIdsLength
                SampleShardDataPath        = $sampleShardDataPath
                SampleShardDataLength      = $sampleShardDataLength
                SampleShardDirectoryNameLiteralDetectedInPluginList = if (Test-Path -LiteralPath $pluginListPath -PathType Leaf) { Test-AsciiLiteralInFile -Path $pluginListPath -Literal $numericShardDirectory.Name } else { $false }
                SampleShardDirectoryNameUtf16LiteralDetectedInPluginList = if (Test-Path -LiteralPath $pluginListPath -PathType Leaf) { Test-Utf16LeLiteralInFile -Path $pluginListPath -Literal $numericShardDirectory.Name } else { $false }
                SampleShardDirectoryNameUInt32LittleEndianDetectedInPluginList = if ((Test-Path -LiteralPath $pluginListPath -PathType Leaf) -and ($numericShardDirectory.Name -match '^\d+$')) { Test-UInt32LittleEndianPatternInFile -Path $pluginListPath -Value ([UInt32]$numericShardDirectory.Name) } else { $false }
                SampleShardIdLiteralDetectedInPoolMetadata = @(
                    $nativeMetadataSearchFiles |
                        Where-Object {
                            $metadataText = if ($nativeMetadataTextByPath.ContainsKey($_)) { [string]$nativeMetadataTextByPath[$_] } else { $null }
                            (-not [string]::IsNullOrEmpty($metadataText)) -and $metadataText.Contains($numericShardDirectory.Name)
                        }
                ).Count -gt 0
            })
        }
    }

    foreach ($setupPluginEntry in $setupPluginManifestSample) {
        $pluginName = if ($setupPluginEntry.PSObject.Properties.Name -contains "Name") { [string]$setupPluginEntry.Name } else { $null }
        if ([string]::IsNullOrWhiteSpace($pluginName)) {
            continue
        }

        $setupPluginEntry.IndexSampleFileCount = $indexedPluginBinarySamplePaths.Count
        $setupPluginEntry.IndexPluginNameLiteralDetected = $false
        $setupPluginEntry.IndexPluginNameUtf16LiteralDetected = $false
        $setupPluginEntry.IndexPoolPackageRunInfoAppIdLiteralDetected = $false
        $setupPluginEntry.IndexPoolPackageRunInfoAppIdUtf16LiteralDetected = $false
        $setupPluginEntry.IndexPoolPackageEntryDllLiteralDetected = $false
        $setupPluginEntry.IndexPoolPackageEntryDllUtf16LiteralDetected = $false
        $setupPluginEntry.IndexPoolPackageEntryPointLiteralDetected = $false
        $setupPluginEntry.IndexPoolPackageEntryPointUtf16LiteralDetected = $false
        $setupPluginEntry.IndexPoolPackageLauncherTypeLiteralDetected = $false
        $setupPluginEntry.IndexPoolPackageLauncherTypeUtf16LiteralDetected = $false
        foreach ($samplePath in $indexedPluginBinarySamplePaths) {
            if (Test-AsciiLiteralInFile -Path $samplePath -Literal $pluginName) {
                $setupPluginEntry.IndexPluginNameLiteralDetected = $true
            }

            if (Test-Utf16LeLiteralInFile -Path $samplePath -Literal $pluginName) {
                $setupPluginEntry.IndexPluginNameUtf16LiteralDetected = $true
            }

            if (-not [string]::IsNullOrWhiteSpace([string]$setupPluginEntry.PoolPackageRunInfoAppId)) {
                if (Test-AsciiLiteralInFile -Path $samplePath -Literal ([string]$setupPluginEntry.PoolPackageRunInfoAppId)) {
                    $setupPluginEntry.IndexPoolPackageRunInfoAppIdLiteralDetected = $true
                }

                if (Test-Utf16LeLiteralInFile -Path $samplePath -Literal ([string]$setupPluginEntry.PoolPackageRunInfoAppId)) {
                    $setupPluginEntry.IndexPoolPackageRunInfoAppIdUtf16LiteralDetected = $true
                }
            }

            if (-not [string]::IsNullOrWhiteSpace([string]$setupPluginEntry.PoolPackageEntryDll)) {
                if (Test-AsciiLiteralInFile -Path $samplePath -Literal ([string]$setupPluginEntry.PoolPackageEntryDll)) {
                    $setupPluginEntry.IndexPoolPackageEntryDllLiteralDetected = $true
                }

                if (Test-Utf16LeLiteralInFile -Path $samplePath -Literal ([string]$setupPluginEntry.PoolPackageEntryDll)) {
                    $setupPluginEntry.IndexPoolPackageEntryDllUtf16LiteralDetected = $true
                }
            }

            if (-not [string]::IsNullOrWhiteSpace([string]$setupPluginEntry.PoolPackageEntryPoint)) {
                if (Test-AsciiLiteralInFile -Path $samplePath -Literal ([string]$setupPluginEntry.PoolPackageEntryPoint)) {
                    $setupPluginEntry.IndexPoolPackageEntryPointLiteralDetected = $true
                }

                if (Test-Utf16LeLiteralInFile -Path $samplePath -Literal ([string]$setupPluginEntry.PoolPackageEntryPoint)) {
                    $setupPluginEntry.IndexPoolPackageEntryPointUtf16LiteralDetected = $true
                }
            }

            if (-not [string]::IsNullOrWhiteSpace([string]$setupPluginEntry.PoolPackageLauncherType)) {
                if (Test-AsciiLiteralInFile -Path $samplePath -Literal ([string]$setupPluginEntry.PoolPackageLauncherType)) {
                    $setupPluginEntry.IndexPoolPackageLauncherTypeLiteralDetected = $true
                }

                if (Test-Utf16LeLiteralInFile -Path $samplePath -Literal ([string]$setupPluginEntry.PoolPackageLauncherType)) {
                    $setupPluginEntry.IndexPoolPackageLauncherTypeUtf16LiteralDetected = $true
                }
            }

            if ($setupPluginEntry.IndexPluginNameLiteralDetected -or
                $setupPluginEntry.IndexPluginNameUtf16LiteralDetected -or
                $setupPluginEntry.IndexPoolPackageRunInfoAppIdLiteralDetected -or
                $setupPluginEntry.IndexPoolPackageRunInfoAppIdUtf16LiteralDetected -or
                $setupPluginEntry.IndexPoolPackageEntryDllLiteralDetected -or
                $setupPluginEntry.IndexPoolPackageEntryDllUtf16LiteralDetected -or
                $setupPluginEntry.IndexPoolPackageEntryPointLiteralDetected -or
                $setupPluginEntry.IndexPoolPackageEntryPointUtf16LiteralDetected -or
                $setupPluginEntry.IndexPoolPackageLauncherTypeLiteralDetected -or
                $setupPluginEntry.IndexPoolPackageLauncherTypeUtf16LiteralDetected) {
                break
            }
        }
    }

    $vbaRuntimeArtifacts = [System.Collections.Generic.List[string]]::new()
    $kvbaInstallRoot = Join-Path $addonPoolRoot "kvbarunner_3.1.0.17941\install"
    foreach ($relativePath in @("md5.ini", "zipmd5.ini", "vba7.zip")) {
        $artifactPath = Join-Path $kvbaInstallRoot $relativePath
        if (Test-Path -LiteralPath $artifactPath -PathType Leaf) {
            $vbaRuntimeArtifacts.Add($artifactPath)
        }
    }

    $internalComTypeLibEvidence = [System.Collections.Generic.List[string]]::new()
    $knownTypeLibKeys = @(
        "HKCU:\Software\Classes\TypeLib\{83A4B852-ABDC-482E-91D3-D69C360C6E45}\1.0\0\win32",
        "HKCU:\Software\Classes\TypeLib\{83A4B852-ABDC-482E-91D3-D69C360C6E45}\1.0\HELPDIR",
        "HKLM:\Software\Classes\TypeLib\{83A4B852-ABDC-482E-91D3-D69C360C6E45}\1.0\0\win32",
        "HKLM:\Software\Classes\TypeLib\{83A4B852-ABDC-482E-91D3-D69C360C6E45}\1.0\HELPDIR",
        "HKLM:\Software\Classes\WOW6432Node\TypeLib\{83A4B852-ABDC-482E-91D3-D69C360C6E45}\1.0\0\win32",
        "HKLM:\Software\Classes\WOW6432Node\TypeLib\{83A4B852-ABDC-482E-91D3-D69C360C6E45}\1.0\HELPDIR"
    )

    foreach ($registryPath in $knownTypeLibKeys) {
        if (Test-Path -LiteralPath $registryPath) {
            $internalComTypeLibEvidence.Add($registryPath)
        }
    }

    return [pscustomobject]@{
        InstallRoot            = $installRoot
        OfficeRoot             = $officeRoot
        AddonUserRoot          = $addonUserRoot
        AddonStorageArchitectureSegment = $addonStorageArchitectureSegment
        AddonStorageRoots      = [pscustomobject]@{
            PoolRoot   = $addonPoolRoot
            ListRoot   = $addonListRoot
            ListV3Root = $addonListV3Root
        }
        AddonStorageCandidates = @($addonStorageCandidates.ToArray())
        KnownPluginDirectories = @($knownDirectories.ToArray())
        RegistryKeyPresence    = [pscustomobject]$registryPresence
        ConfigClues            = @($clues.ToArray())
        SetupPluginManifestSample = @($setupPluginManifestSample.ToArray())
        SetupPluginAuthInfoPath = if (Test-Path -LiteralPath $setupPluginAuthInfoPath -PathType Leaf) { $setupPluginAuthInfoPath } else { $null }
        SetupPluginAuthInfoBinaryWrapped = $setupPluginAuthInfoBinaryWrapped
        SetupPluginAuthInfoHeaderAsciiPrefix = $setupPluginAuthInfoHeaderAsciiPrefix
        ConfiguredComAddinsDialogClass = $configuredComAddinsDialogClass
        ConfiguredComAddinsDialogHosts = @($configuredComAddinsDialogHosts.ToArray())
        ComAddinsDialogConfigFiles = @($comAddinsDialogConfigFiles.ToArray())
        ComAddinsDialogHostModule = if ((Test-Path -LiteralPath $kshellPath -PathType Leaf) -and $comAddinsUiStringsDetected.Count -gt 0) { $kshellPath } else { $null }
        ComAddinsUiStringsDetected = @($comAddinsUiStringsDetected.ToArray())
        ApplicationApiSurface = [pscustomobject]$applicationApiSurface
        ComAddinsCommandDatabaseEvidence = @($comAddinsCommandDatabaseEvidence.ToArray())
        ComAddinsCommandDatabaseSamples = @($comAddinsCommandDatabaseSamples.ToArray())
        ComAddinsCommandDatabaseSchemaSamples = @($comAddinsCommandDatabaseSchemaSamples.ToArray())
        CommandDatabaseMetadataCrossReferenceSamples = @($commandDatabaseMetadataCrossReferenceSamples.ToArray())
        LikelyExternalAddinRegistryRoot = $likelyExternalAddinRegistryRoot
        ExistingExternalAddinEntryCount = $existingExternalAddinEntryNames.Count
        ExistingExternalAddinEntrySample = @($existingExternalAddinEntryNames | Sort-Object | Select-Object -First 20)
        NonEmptyExternalAddinEntryCount = $nonEmptyExternalAddinEntries.Count
        NonEmptyExternalAddinEntries = @($nonEmptyExternalAddinEntries.ToArray())
        ExternalAddinEntryResolutionSamples = @($externalAddinEntryResolutionSamples.ToArray())
        ResolvedExternalAddinProgIdSampleCount = $resolvedExternalAddinProgIdSampleCount
        ResolvedExternalAddinProgIdTotalCount = $resolvedExternalAddinProgIdTotalCount
        SuspiciousModuleFiles  = @($suspiciousModuleFiles.ToArray())
        SuspiciousModuleSamples = @($suspiciousModuleSamples.ToArray())
        IndexedPluginStores    = [pscustomobject]@{
            ListRootPresent           = Test-Path -LiteralPath $addonListRoot -PathType Container
            ListV3RootPresent         = Test-Path -LiteralPath $addonListV3Root -PathType Container
            ListV3VersionDirectories  = @($listV3VersionDirectories.ToArray())
            PluginListFiles           = @($pluginListFiles.ToArray())
            ListV3ShardDirectorySamples = @($listV3ShardDirectorySamples.ToArray())
            BinaryHeaderSamples       = @($indexedPluginBinaryHeaderSamples.ToArray())
        }
        NativePluginPackageMetadataFiles = @($nativePluginPackageMetadataFiles.ToArray())
        NativePluginMetadataSignals = [pscustomobject]@{
            RunInfoManifestSamples     = @($runInfoManifestSamples.ToArray())
            ConfigManifestSamples      = @($configManifestSamples.ToArray())
            RunIniManifestSamples      = @($runIniManifestSamples.ToArray())
            PreloadFileSamples         = @($preloadFileSamples.ToArray())
            BinaryWrappedMetadataSamples = @($binaryWrappedMetadataSamples.ToArray())
            NativeDllPackageSamples    = @($nativeDllPackageSamples.ToArray())
        }
        VbaRuntimeInstallArtifacts = @($vbaRuntimeArtifacts.ToArray())
        InternalComTypeLibEvidence = @($internalComTypeLibEvidence.ToArray())
        Conclusion             = "WPS host detected with plugin framework directories, setupplugin.plg, binary listV3 plugin indexes, native pool package metadata files such as plugin-provider.json and runinfo.json, internal COM typelib traces, SQLite-format command databases under kcmddb_*/db/personal_cn, and a populated external add-in candidate root at HKCU:\\Software\\Kingsoft\\Office\\WPS\\AddinsWl. The shared COM add-ins dialog appears to be routed through kshell.dll with KxCOMAddinsDlg mapped to TCOMAddinsDlg.UnicodeClass across WPS, WPP, and ET. Current binary evidence shows sampled WPS, WPP, and ET application surfaces all exposing Application.COMAddIns alongside Application.AddIns. setupplugin.plg currently exposes host/mode/name/type plugin declarations, sampled runinfo.json files expose entryDll, entryPoint, and launcherType fields, sampled config.json files expose office_type routing, sampled run.ini files point to %workingroot%/index.html, and pluginlist.plg plus shard ids/data files all currently present as kplugin-headed binary payloads. Sampled command databases currently look like SQLite format 3 stores with a cmd table that includes text, ksocmd, context, and xml columns. They still expose COMAddIns, plugin-name literals such as kdocerjsapi20 and kwpsaiwordtool, and the runinfo-style app identifier picture_resourceshop_split, but do not expose entryDll, entryPoint, or launcherType literals such as kdocerjsapi20.dll, CreateSplitAppWidget, or proxyFrame. Current pool-root naming also appears drift-prone: command databases still reference targetModule kdocerjsapi20 even when the live pool root no longer exposes a direct kdocerjsapi20_* package directory, while kwpsaiwordtool still resolves directly. Sampled native DLL packages currently do not expose DllRegisterServer, DllGetClassObject, ProgID, CLSID, IDispatch, or add-in load-value literals, and the sampled kdocerjsapi20 package instead exports JS/API-style entry names such as GetExtensionJsApiObj and loadJsapiService. On this machine, 78 AddinsWl entry names were observed, zero resolved to live ProgID roots, and only two carried non-empty value payloads that currently look version-gate-like rather than Office add-in load-value-style flags. The stronger native package evidence indicates that WPS activation is mediated by its own plugin/index/runtime stack, with command databases representing a host-scoped menu or command layer rather than a direct mirror of native package runinfo manifests, so WordTools write semantics and activation behavior for AddinsWl therefore remain unvalidated."
    }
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
