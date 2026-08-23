[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Path,

    [Parameter(Mandatory = $true)]
    [int]$ChildExitCode
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Write-ReceiptFailure {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Code,

        [Parameter(Mandatory = $true)]
        [string]$Message,

        [long]$Tests = 0,
        [long]$Skipped = 0,
        [long]$Failures = 0,
        [long]$Errors = 0
    )

    [ordered]@{
        pass = $false
        error = $Code
        message = $Message
        child_exit_code = $ChildExitCode
        tests = $Tests
        skipped = $Skipped
        failures = $Failures
        errors = $Errors
    } | ConvertTo-Json -Depth 20 -Compress
    exit 1
}

function Get-RequiredCountAttribute {
    param(
        [Parameter(Mandatory = $true)]
        [System.Xml.XmlElement]$Suite,

        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    $attribute = $Suite.Attributes[$Name]
    if ($null -eq $attribute) {
        throw "JUnit suite is missing '$Name' attribute."
    }

    $parsed = 0L
    if (-not [long]::TryParse($attribute.Value, [ref]$parsed) -or $parsed -lt 0) {
        throw "JUnit suite attribute '$Name' is not a non-negative integer."
    }

    return $parsed
}

try {
    if (-not (Test-Path -LiteralPath $Path)) {
        Write-ReceiptFailure -Code "missing_xml" -Message "JUnit receipt not found: $Path"
    }

    $raw = [System.IO.File]::ReadAllText((Resolve-Path -LiteralPath $Path).Path)
    if ([string]::IsNullOrWhiteSpace($raw)) {
        Write-ReceiptFailure -Code "empty_xml" -Message "JUnit receipt is empty."
    }

    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $false
    try {
        $document.LoadXml($raw)
    }
    catch {
        Write-ReceiptFailure -Code "invalid_xml" -Message $_.Exception.Message
    }

    $suites = @($document.SelectNodes("/*[local-name()='testsuites']/*[local-name()='testsuite'] | /*[local-name()='testsuite']"))
    if ($suites.Count -eq 0) {
        Write-ReceiptFailure -Code "missing_testsuite" -Message "JUnit receipt contains no testsuite elements."
    }

    [long]$tests = 0
    [long]$skipped = 0
    [long]$failures = 0
    [long]$errors = 0
    foreach ($suite in $suites) {
        $tests += Get-RequiredCountAttribute -Suite $suite -Name "tests"
        $skipped += Get-RequiredCountAttribute -Suite $suite -Name "skipped"
        $failures += Get-RequiredCountAttribute -Suite $suite -Name "failures"
        $errors += Get-RequiredCountAttribute -Suite $suite -Name "errors"
    }

    if ($ChildExitCode -ne 0) {
        Write-ReceiptFailure -Code "child_process_failed" -Message "pytest exited with code $ChildExitCode." `
            -Tests $tests -Skipped $skipped -Failures $failures -Errors $errors
    }
    if ($tests -eq 0) {
        Write-ReceiptFailure -Code "zero_tests" -Message "JUnit receipt reports zero tests." `
            -Tests $tests -Skipped $skipped -Failures $failures -Errors $errors
    }
    if ($skipped -gt 0) {
        Write-ReceiptFailure -Code "skipped_tests" -Message "JUnit receipt reports skipped tests." `
            -Tests $tests -Skipped $skipped -Failures $failures -Errors $errors
    }
    if ($failures -gt 0) {
        Write-ReceiptFailure -Code "test_failures" -Message "JUnit receipt reports failed tests." `
            -Tests $tests -Skipped $skipped -Failures $failures -Errors $errors
    }
    if ($errors -gt 0) {
        Write-ReceiptFailure -Code "test_errors" -Message "JUnit receipt reports test errors." `
            -Tests $tests -Skipped $skipped -Failures $failures -Errors $errors
    }

    [ordered]@{
        pass = $true
        child_exit_code = $ChildExitCode
        tests = $tests
        skipped = $skipped
        failures = $failures
        errors = $errors
        suite_count = $suites.Count
    } | ConvertTo-Json -Depth 20 -Compress
    exit 0
}
catch {
    Write-ReceiptFailure -Code "invalid_junit_receipt" -Message $_.Exception.Message
}
