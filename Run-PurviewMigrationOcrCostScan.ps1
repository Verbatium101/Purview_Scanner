<#
Purview Migration OCR Cost Scanner v1.2.1 launcher

V1.2.1 uses Source_Locations.csv with a required UNC_Path header by default. It
runs both source enumeration and Office/image inspection in supervised child
processes so blocked SMB operations can be timed out, retried, and isolated
without freezing the entire scan.
#>
[CmdletBinding()]
param(
    [Alias("GatekeepersPath")]
    [string]$SourceLocationsPath = ".\Source_Locations.csv",
    [string]$SourceSheet = "",
    [string]$OutputPath = "",
    [string]$LogDir = ".\Logs",
    [string]$PdfWorkbook = "",
    [int]$MaxProcessors = 16,
    [int]$MaxEnumerators = 12,
    [int]$QueueSize = 20000,
    [double]$LogSampleSeconds = 30,
    [double]$ResourceSampleSeconds = 30,
    [double]$StallWarningSeconds = 300,
    [double]$EnumerationTimeoutSeconds = 900,
    [int]$MaxEnumerationRetries = 1,
    [double]$EnumerationRetryDelaySeconds = 300,
    [int]$EnumerationCircuitBreakerTimeouts = 0,
    [double]$EnumerationCircuitBreakerWindowSeconds = 120,
    [double]$EnumerationCircuitBreakerCooldownSeconds = 300,
    [double]$FileTimeoutSeconds = 900,
    [int]$MaxFileRetries = 1,
    [double]$RetryDelaySeconds = 300,
    [int]$CircuitBreakerTimeouts = 0,
    [double]$CircuitBreakerWindowSeconds = 120,
    [double]$CircuitBreakerCooldownSeconds = 300,
    [int]$MaxProcessorRestarts = 500,
    [double]$OcrTransactionCost = 0.001,
    [int]$IncludedMonthlyCapacity = 0,
    [int]$MigrationMonths = 1,
    [switch]$IncludeDocumentNames,
    [switch]$VerboseLogging
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Write-Status([string]$Message) {
    Write-Host "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $Message"
}

function Get-PythonCommand {
    foreach ($Command in @("py", "python")) {
        $Found = Get-Command $Command -ErrorAction SilentlyContinue
        if ($null -ne $Found) {
            if ($Command -eq "py") { return "py -3" }
            return "python"
        }
    }
    return $null
}

function Install-PythonUnattended {
    Write-Status "Python was not found. Attempting unattended installation using winget."
    $Winget = Get-Command winget -ErrorAction SilentlyContinue
    if ($null -eq $Winget) {
        throw "Python is not installed and winget is not available."
    }
    winget install --id Python.Python.3.13 --exact --silent --accept-package-agreements --accept-source-agreements
    $env:Path = [System.Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path", "User")
}

$Python = Get-PythonCommand
if ([string]::IsNullOrWhiteSpace($Python)) {
    Install-PythonUnattended
    $Python = Get-PythonCommand
}
if ([string]::IsNullOrWhiteSpace($Python)) {
    throw "Python is still not available in PATH."
}

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$Scanner = Join-Path $Root "Purview_Migration_OCR_Cost_Scanner_v1_2_1.py"
$Requirements = Join-Path $Root "requirements.txt"

Write-Status "Using Python command: $Python"
Invoke-Expression "$Python -m pip install --upgrade pip"
Invoke-Expression "$Python -m pip install --upgrade -r `"$Requirements`""

$Arguments = @(
    "`"$Scanner`"",
    "--source-locations", "`"$SourceLocationsPath`"",
    "--log-dir", "`"$LogDir`"",
    "--max-processors", $MaxProcessors,
    "--max-enumerators", $MaxEnumerators,
    "--queue-size", $QueueSize,
    "--log-sample-seconds", $LogSampleSeconds,
    "--resource-sample-seconds", $ResourceSampleSeconds,
    "--stall-warning-seconds", $StallWarningSeconds,
    "--enumeration-timeout-seconds", $EnumerationTimeoutSeconds,
    "--max-enumeration-retries", $MaxEnumerationRetries,
    "--enumeration-retry-delay-seconds", $EnumerationRetryDelaySeconds,
    "--enumeration-circuit-breaker-timeouts", $EnumerationCircuitBreakerTimeouts,
    "--enumeration-circuit-breaker-window-seconds", $EnumerationCircuitBreakerWindowSeconds,
    "--enumeration-circuit-breaker-cooldown-seconds", $EnumerationCircuitBreakerCooldownSeconds,
    "--file-timeout-seconds", $FileTimeoutSeconds,
    "--max-file-retries", $MaxFileRetries,
    "--retry-delay-seconds", $RetryDelaySeconds,
    "--circuit-breaker-timeouts", $CircuitBreakerTimeouts,
    "--circuit-breaker-window-seconds", $CircuitBreakerWindowSeconds,
    "--circuit-breaker-cooldown-seconds", $CircuitBreakerCooldownSeconds,
    "--max-processor-restarts", $MaxProcessorRestarts,
    "--ocr-transaction-cost", $OcrTransactionCost,
    "--included-monthly-capacity", $IncludedMonthlyCapacity,
    "--migration-months", $MigrationMonths
)

if (-not [string]::IsNullOrWhiteSpace($SourceSheet)) {
    $Arguments += @("--sheet", "`"$SourceSheet`"")
}
if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
    $Arguments += @("--output", "`"$OutputPath`"")
}
if (-not [string]::IsNullOrWhiteSpace($PdfWorkbook)) {
    $Arguments += @("--pdf-workbook", "`"$PdfWorkbook`"")
}
if ($IncludeDocumentNames) {
    $Arguments += "--include-document-names"
}
if ($VerboseLogging) {
    $Arguments += "--verbose"
}

$CommandLine = "$Python " + ($Arguments -join " ")
Write-Status "Launching scanner."
Write-Status $CommandLine
Invoke-Expression $CommandLine
if ($LASTEXITCODE -ne 0) {
    throw "Scanner exited with code $LASTEXITCODE"
}
Write-Status "Scanner completed successfully."
