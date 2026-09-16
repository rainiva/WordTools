# Compares wordtools-benchmark.csv rows against a locked perf baseline.
# Exit 0 = within thresholds; exit 1 = regression or missing data.

[CmdletBinding(DefaultParameterSetName = 'Compare')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Compare')]
    [string]$BaselineCsv,

    [Parameter(Mandatory = $true, ParameterSetName = 'Compare')]
    [string]$CurrentCsv,

    [Parameter(ParameterSetName = 'Compare')]
    [ValidateSet('PERF-01', 'PERF-02', 'PERF-03', 'PERF-NCOL-2', 'PERF-NCOL-4', 'PERF-CONT-MERGED-NEW-ROW', 'All')]
    [string]$ScenarioId = 'All',

    [Parameter(ParameterSetName = 'Compare')]
    [double]$MaxTotalSecondsRatio = 1.05,

    [Parameter(ParameterSetName = 'Compare')]
    [double]$MaxInsertImagesMsRatio = 1.05,

    [Parameter(ParameterSetName = 'Compare')]
    [double]$MaxAddPictureMsRatio = 1.05,

    [Parameter(ParameterSetName = 'Compare')]
    [double]$MaxClearNumberingMsRatio = 1.05,

    [Parameter(ParameterSetName = 'Compare')]
    [double]$MaxCellAvailabilityMsRatio = 1.08,

    [Parameter(ParameterSetName = 'Compare')]
    [double]$MaxProgressUiMsRatio = 1.10,

    # 当前侧必须携带 owned-row 计数列（旧格式日志缺列 → 显式 schema mismatch，绝不静默当 0），
    # 并逐行校验 add_picture_count == success_count。
    [Parameter(ParameterSetName = 'Compare')]
    [switch]$RequireOwnedRowColumns,

    # PERF-CONT-MERGED-NEW-ROW 的实际新增行数 / 实际 Split 恢复行数（来自夹具观测，不是猜测）。
    [Parameter(ParameterSetName = 'Compare')]
    [int]$ExpectedInsertedOwnedRows = -1,

    [Parameter(ParameterSetName = 'Compare')]
    [int]$ExpectedNormalizedOwnedRows = -1,

    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')]
    [switch]$SelfTest
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $scriptDir 'lib\BenchmarkCsv.ps1')

function Get-MetricRatioLimit {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MetricName
    )

    switch ($MetricName) {
        'total_seconds' { return $MaxTotalSecondsRatio }
        'insert_images_ms' { return $MaxInsertImagesMsRatio }
        'add_picture_ms' { return $MaxAddPictureMsRatio }
        'clear_numbering_ms' { return $MaxClearNumberingMsRatio }
        'cell_availability_ms' { return $MaxCellAvailabilityMsRatio }
        'progress_ui_ms' { return $MaxProgressUiMsRatio }
        default { return $null }
    }
}

function Compare-BenchmarkRowPair {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Label,
        [Parameter(Mandatory = $true)]
        [hashtable]$BaselineRow,
        [Parameter(Mandatory = $true)]
        [hashtable]$CurrentRow
    )

    $failures = New-Object System.Collections.Generic.List[string]
    $reports = New-Object System.Collections.Generic.List[string]

    foreach ($metric in @('total_seconds', 'insert_images_ms', 'add_picture_ms', 'clear_numbering_ms', 'cell_availability_ms', 'progress_ui_ms')) {
        $baseValue = Get-NumericOrNull -Value ([string]$BaselineRow[$metric])
        $currentValue = Get-NumericOrNull -Value ([string]$CurrentRow[$metric])
        $ratioLimit = Get-MetricRatioLimit -MetricName $metric

        if ($null -eq $baseValue -or $null -eq $currentValue) {
            if ($null -ne $baseValue -or $null -ne $currentValue) {
                $failures.Add("$Label $metric missing (baseline=$baseValue current=$currentValue)") | Out-Null
            }
            continue
        }

        if ($baseValue -le 0) {
            $reports.Add("$Label $metric baseline=$baseValue current=$currentValue (skip ratio, baseline non-positive)") | Out-Null
            continue
        }

        $ratio = $currentValue / $baseValue
        $reports.Add(('{0} {1}: baseline={2} current={3} ratio={4:F3} limit={5:F3}' -f $Label, $metric, $baseValue, $currentValue, $ratio, $ratioLimit)) | Out-Null
        if ($ratio -gt $ratioLimit) {
            $failures.Add("$Label $metric ratio $([math]::Round($ratio, 3)) > limit $ratioLimit") | Out-Null
        }
    }

    foreach ($countMetric in $script:BenchmarkExactCountMetrics) {
        $baseCount = Get-IntOrNull -Value ([string]$BaselineRow[$countMetric])
        $currentCount = Get-IntOrNull -Value ([string]$CurrentRow[$countMetric])

        if ($null -eq $baseCount -and $null -eq $currentCount) {
            continue
        }

        # 基线从未上报该指标时（旧格式日志没有此列）无法对比，如实记录但不判失败；
        # 反向（基线有、当前无）是当前侧丢失指标，必须判失败。
        if ($null -eq $baseCount) {
            $reports.Add(('{0} {1}: baseline=<not reported> current={2} (not comparable)' -f $Label, $countMetric, $currentCount)) | Out-Null
            continue
        }

        $reports.Add(('{0} {1}: baseline={2} current={3}' -f $Label, $countMetric, $baseCount, $currentCount)) | Out-Null
        if ($baseCount -ne $currentCount) {
            $failures.Add("$Label $countMetric changed ($baseCount -> $currentCount)") | Out-Null
        }
    }

    return [PSCustomObject]@{
        Label = $Label
        Reports = $reports.ToArray()
        Failures = $failures.ToArray()
        Passed = ($failures.Count -eq 0)
    }
}

function Invoke-BenchmarkCompare {
    param(
        [Parameter(Mandatory = $true)]
        [string]$BaselinePath,
        [Parameter(Mandatory = $true)]
        [string]$CurrentPath,
        [string]$ScenarioFilter = 'All'
    )

    $baseline = Read-BenchmarkCsvFile -Path $BaselinePath
    $current = Read-BenchmarkCsvFile -Path $CurrentPath

    if ($baseline.Rows.Length -eq 0) {
        throw "Baseline CSV has no data rows: $BaselinePath"
    }

    $scenarioRows = @($baseline.Rows)
    if ($ScenarioFilter -ne 'All') {
        $scenarioRows = @($baseline.Rows | Where-Object {
            if ($_.ContainsKey('scenario_id') -and [string]$_.scenario_id -eq $ScenarioFilter) {
                return $true
            }

            $map = $script:BenchmarkScenarioMap[$ScenarioFilter]
            if ($null -eq $map) { return $false }
            return ([string]$_.run_mode -eq $map.RunMode -and (Get-IntOrNull $_.total_files) -eq $map.TotalFiles)
        })
    }

    if ($scenarioRows.Length -eq 0) {
        throw "No baseline rows matched scenario '$ScenarioFilter'."
    }

    $allResults = New-Object System.Collections.Generic.List[object]
    foreach ($baselineRow in $scenarioRows) {
        $label = if ($baselineRow.ContainsKey('scenario_id') -and -not [string]::IsNullOrWhiteSpace([string]$baselineRow.scenario_id)) {
            [string]$baselineRow.scenario_id
        }
        else {
            '{0} (total_files={1})' -f [string]$baselineRow.run_mode, [string]$baselineRow.total_files
        }

        $totalFiles = Get-IntOrNull -Value ([string]$baselineRow.total_files)
        if ($null -eq $totalFiles) { $totalFiles = 0 }

        $currentRow = Get-LatestBenchmarkRow -Rows $current.Rows -RunMode ([string]$baselineRow.run_mode) -TotalFiles $totalFiles -ScenarioId $label
        if ($null -eq $currentRow) {
            $allResults.Add([PSCustomObject]@{
                Label = $label
                Reports = @()
                Failures = @("No matching current row for run_mode=$($baselineRow.run_mode) total_files=$totalFiles")
                Passed = $false
            }) | Out-Null
            continue
        }

        $allResults.Add((Compare-BenchmarkRowPair -Label $label -BaselineRow $baselineRow -CurrentRow $currentRow)) | Out-Null
    }

    return $allResults.ToArray()
}

function Test-OwnedRowGates {
    param(
        [Parameter(Mandatory = $true)]
        [array]$Rows,
        [Parameter(Mandatory = $true)]
        [string]$ScenarioFilter,
        [Parameter(Mandatory = $true)]
        [int]$ExpectedInserted,
        [Parameter(Mandatory = $true)]
        [int]$ExpectedNormalized
    )

    $failures = New-Object System.Collections.Generic.List[string]
    $reports = New-Object System.Collections.Generic.List[string]

    $scenarioIds = @('PERF-NCOL-2', 'PERF-NCOL-4', 'PERF-CONT-MERGED-NEW-ROW')
    if ($ScenarioFilter -ne 'All') {
        $scenarioIds = @($ScenarioFilter)
    }

    foreach ($sid in $scenarioIds) {
        # 不要用 @() 包装：Select-BenchmarkRows 内部已用 ",$filtered" 保证返回数组本身，
        # 再包一层会把每个元素变成数组，使 $row['列名'] 被当成数组索引并报 Int32 转换错误。
        $matched = Select-BenchmarkRows -Rows $Rows -RunMode $null -ScenarioId $sid
        if ($matched.Length -eq 0) {
            # 注意：不能写成 "$sid:"，PowerShell 会把 $sid: 解析成作用域/驱动器限定符并报解析错误。
            $failures.Add(('{0}: no Completed current rows matched by explicit scenario_id' -f $sid)) | Out-Null
            continue
        }

        foreach ($row in $matched) {
            $addPicture = Get-IntOrNull -Value ([string]$row['add_picture_count'])
            $success = Get-IntOrNull -Value ([string]$row['success_count'])
            if ($null -eq $addPicture -or $null -eq $success) {
                $failures.Add("$sid row missing add_picture_count/success_count (add_picture=$addPicture success=$success)") | Out-Null
                continue
            }

            $reports.Add("$sid add_picture_count=$addPicture success_count=$success") | Out-Null
            if ($addPicture -ne $success) {
                $failures.Add("$sid add_picture_count ($addPicture) != success_count ($success)") | Out-Null
            }
        }

        if ($sid -eq 'PERF-CONT-MERGED-NEW-ROW') {
            if ($ExpectedInserted -lt 0 -or $ExpectedNormalized -lt 0) {
                throw "PERF-CONT-MERGED-NEW-ROW gate requires -ExpectedInsertedOwnedRows and -ExpectedNormalizedOwnedRows (fixture-observed values)."
            }

            foreach ($row in $matched) {
                $inserted = Get-IntOrNull -Value ([string]$row['inserted_owned_row_count'])
                $normalized = Get-IntOrNull -Value ([string]$row['normalized_owned_row_count'])
                $reports.Add("$sid inserted_owned_row_count=$inserted normalized_owned_row_count=$normalized (expected $ExpectedInserted/$ExpectedNormalized)") | Out-Null
                if ($inserted -ne $ExpectedInserted) {
                    $failures.Add("$sid inserted_owned_row_count ($inserted) != actual new rows ($ExpectedInserted)") | Out-Null
                }
                if ($normalized -ne $ExpectedNormalized) {
                    $failures.Add("$sid normalized_owned_row_count ($normalized) != actual Split-recovered rows ($ExpectedNormalized)") | Out-Null
                }
            }
        }
    }

    return [PSCustomObject]@{
        Reports = $reports.ToArray()
        Failures = $failures.ToArray()
        Passed = ($failures.Count -eq 0)
    }
}

function Invoke-CompareBenchmarkSelfTest {
    $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('wordtools-benchmark-selftest-' + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null

    try {
        $baselinePath = Join-Path $tempRoot 'baseline.csv'
        $passPath = Join-Path $tempRoot 'current-pass.csv'
        $failPath = Join-Path $tempRoot 'current-fail.csv'

        $baseRow = @{
            scenario_id = 'PERF-01'
            run_mode = 'SelectedFiles'
            status = 'Completed'
            total_files = '4'
            cancelled = 'False'
            total_seconds = '10.000'
            insert_images_ms = '8000'
            add_picture_ms = '6000'
            clear_numbering_ms = '100'
            cell_availability_ms = '500'
            progress_ui_ms = '200'
            cell_availability_count = '12'
            add_picture_count = '4'
        }

        $passRow = @{} + $baseRow
        $passRow.total_seconds = '10.200'
        $passRow.insert_images_ms = '8200'
        $passRow.add_picture_ms = '6100'

        $failRow = @{} + $baseRow
        $failRow.total_seconds = '11.000'
        $failRow.add_picture_count = '5'

        Write-BenchmarkCsvFile -Path $baselinePath -Rows @($baseRow) -IncludeScenarioId
        Write-BenchmarkCsvFile -Path $passPath -Rows @($passRow)
        Write-BenchmarkCsvFile -Path $failPath -Rows @($failRow)

        # 旧格式日志（缺 owned-row 计数列）必须显式报 schema mismatch，绝不静默当 0。
        # 这里手工写一份「历史格式」CSV，因为 Write-BenchmarkCsvFile 总是写当前完整表头。
        $legacyPath = Join-Path $tempRoot 'legacy-missing-owned-row-columns.csv'
        Set-Content -LiteralPath $legacyPath -Encoding UTF8 -Value @(
            'scenario_id,timestamp_utc,run_mode,status,total_files,cancelled,add_picture_count,success_count',
            'PERF-01,2026-01-01T00:00:00Z,SelectedFiles,Completed,4,False,4,4'
        )
        $legacyCsv = Read-BenchmarkCsvFile -Path $legacyPath
        $schemaMismatchSeen = $false
        try {
            Assert-BenchmarkCsvSchema -Csv $legacyCsv -RequiredColumns @('inserted_owned_row_count', 'normalized_owned_row_count')
        }
        catch {
            if ($_.Exception.Message -notmatch 'schema mismatch') { throw }
            $schemaMismatchSeen = $true
        }
        if (-not $schemaMismatchSeen) {
            throw 'SelfTest expected an explicit schema mismatch for logs missing inserted_owned_row_count / normalized_owned_row_count.'
        }

        # owned-row 门禁自测：add_picture_count 必须等于 success_count，
        # 且接续新增行场景的两个计数必须等于夹具观测值。
        $gateRows = @(
            @{
                scenario_id               = 'PERF-CONT-MERGED-NEW-ROW'
                run_mode                  = 'SelectedFiles'
                status                    = 'Completed'
                cancelled                 = 'False'
                add_picture_count         = '5'
                success_count             = '5'
                inserted_owned_row_count  = '3'
                normalized_owned_row_count = '3'
            }
        )
        $gatePass = Test-OwnedRowGates -Rows $gateRows -ScenarioFilter 'PERF-CONT-MERGED-NEW-ROW' -ExpectedInserted 3 -ExpectedNormalized 3
        if (-not $gatePass.Passed) {
            throw ('SelfTest owned-row gate pass case failed: ' + ($gatePass.Failures -join '; '))
        }

        $gateBadRow = @{} + $gateRows[0]
        $gateBadRow['normalized_owned_row_count'] = '1'
        $gateBad = Test-OwnedRowGates -Rows @($gateBadRow) -ScenarioFilter 'PERF-CONT-MERGED-NEW-ROW' -ExpectedInserted 3 -ExpectedNormalized 3
        if ($gateBad.Passed) {
            throw 'SelfTest owned-row gate unexpectedly passed with a wrong normalized_owned_row_count.'
        }

        $passResults = Invoke-BenchmarkCompare -BaselinePath $baselinePath -CurrentPath $passPath -ScenarioFilter 'PERF-01'
        if (-not $passResults[0].Passed) {
            throw ('SelfTest pass case failed: ' + ($passResults[0].Failures -join '; '))
        }

        $failResults = Invoke-BenchmarkCompare -BaselinePath $baselinePath -CurrentPath $failPath -ScenarioFilter 'PERF-01'
        if ($failResults[0].Passed) {
            throw 'SelfTest fail case unexpectedly passed.'
        }

        Write-Host 'compare-benchmark.ps1 self-test passed.'
        return 0
    }
    finally {
        if (Test-Path -LiteralPath $tempRoot) {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

if ($SelfTest) {
    exit (Invoke-CompareBenchmarkSelfTest)
}

if (-not (Test-Path -LiteralPath $BaselineCsv)) {
    Write-Error "Baseline CSV not found: $BaselineCsv"
    exit 2
}

if (-not (Test-Path -LiteralPath $CurrentCsv)) {
    Write-Error "Current CSV not found: $CurrentCsv"
    exit 2
}

# 注意：局部变量不能叫 $currentCsv —— PowerShell 变量名不区分大小写，会与 [string]$CurrentCsv
# 参数冲突并被强制转成字符串，从而丢掉 Read-BenchmarkCsvFile 返回对象的 Header/Rows。
$currentData = Read-BenchmarkCsvFile -Path $CurrentCsv
if ($RequireOwnedRowColumns) {
    # 当前侧必须携带 owned-row 计数列；旧格式日志缺列要显式报 schema mismatch，不能静默当 0。
    Assert-BenchmarkCsvSchema -Csv $currentData -RequiredColumns @('inserted_owned_row_count', 'normalized_owned_row_count')
}

$results = @(Invoke-BenchmarkCompare -BaselinePath $BaselineCsv -CurrentPath $CurrentCsv -ScenarioFilter $ScenarioId)
$failed = @($results | Where-Object { -not $_.Passed })

$ownedRowGate = $null
if ($RequireOwnedRowColumns) {
    $ownedRowGate = Test-OwnedRowGates -Rows $currentData.Rows -ScenarioFilter $ScenarioId `
        -ExpectedInserted $ExpectedInsertedOwnedRows -ExpectedNormalized $ExpectedNormalizedOwnedRows
}

foreach ($result in $results) {
    Write-Host "== $($result.Label) =="
    foreach ($line in $result.Reports) {
        Write-Host "  OK  $line"
    }
    foreach ($line in $result.Failures) {
        Write-Host "  FAIL  $line"
    }
}

if ($null -ne $ownedRowGate) {
    Write-Host "== owned-row gates =="
    foreach ($line in $ownedRowGate.Reports) {
        Write-Host "  OK  $line"
    }
    foreach ($line in $ownedRowGate.Failures) {
        Write-Host "  FAIL  $line"
    }
}

if ($failed.Length -gt 0) {
    Write-Host ""
    Write-Host "Benchmark compare FAILED ($($failed.Length) scenario(s))."
    exit 1
}

if ($null -ne $ownedRowGate -and -not $ownedRowGate.Passed) {
    Write-Host ""
    Write-Host "Benchmark compare FAILED (owned-row gates)."
    exit 1
}

Write-Host ""
Write-Host "Benchmark compare PASSED ($($results.Length) scenario(s))."
exit 0
