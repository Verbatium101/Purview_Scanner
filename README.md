# Purview Migration OCR Cost Scanner v1.2.1

## Purpose

This is the non-PDF companion to the **Purview PDF Readiness Scanner v3.3.2**. It inventories SharePoint-bound Office and image files and estimates OCR transaction exposure for standalone images, multipage TIFF files, embedded images in supported Office packages, and separately labeled OOXML variants. It can optionally import the completed PDF scanner workbook for a combined migration estimate.

The scanner opens source files read-only. It does not save, rename, move, delete, repair, or update source files.

## V1.2.1 enumeration hardening

V1.2 isolated file inspection in supervised child processes, but directory enumeration still used ordinary Python threads. A thread blocked in a Windows SMB directory call cannot be safely interrupted. V1.2.1 extends the same process supervision to source enumeration.

Potentially blocking enumeration operations now occur inside a killable child process:

- Source existence/access check.
- `os.scandir()` directory listing.
- Entry type checks.
- File metadata/stat calls.

The child process updates a heartbeat while directory entries are flowing. The parent terminates the child only when the heartbeat has stopped for the configured timeout, so a very large but actively returning directory does not appear hung.

### Default enumeration recovery policy

| Setting | Default |
|---|---:|
| Enumeration heartbeat timeout | 900 seconds / 15 minutes |
| Source enumeration retries | 1 |
| Retry delay | 300 seconds / 5 minutes |
| Circuit trip threshold | Half the configured enumerators |
| Circuit observation window | 120 seconds |
| Circuit cooldown | 300 seconds / 5 minutes |

When an enumeration process times out:

1. The process is terminated, including the blocked SMB call.
2. The source and last directory identifier are recorded.
3. The source is retried after the configured delay.
4. Files already discovered during the earlier attempt are de-duplicated and are not counted or processed twice.
5. If several enumerators time out close together, the enumeration circuit breaker pauses new source attempts before retrying.
6. If the source still cannot complete after its retries, the source is marked `EnumerationTimedOut`; other source locations continue.

A retry currently restarts traversal of that source from its root. Previously discovered paths are skipped, so totals remain correct, but a timeout late in a very large source can add repeat traversal time. The Source Coverage and Source Errors worksheets make an incomplete source explicit rather than silently treating it as complete.

## Source input

The preferred source file is `Source_Locations.csv` with one required header:

```csv
UNC_Path
\\server\share\department-one
\\server\share\department-two
```

All normalized source locations can be placed in this one CSV. Excel `.xlsx` and `.xlsm` inputs remain supported; when no sheet is specified, the scanner prefers a worksheet named `Sources`.

## Recommended command

```powershell
.\Run-PurviewMigrationOcrCostScan_v1_2_1.ps1 `
  -SourceLocationsPath "D:\PDF_Scanner\Source_Locations.csv" `
  -PdfWorkbook "D:\PDF_Scanner\Purview_PDF_Readiness_v332_Final.xlsx" `
  -OutputPath "D:\PDF_Scanner\Purview_Migration_OCR_Cost_v121.xlsx" `
  -LogDir "D:\PDF_Scanner\Logs" `
  -MaxEnumerators 12 `
  -MaxProcessors 16 `
  -QueueSize 20000 `
  -StallWarningSeconds 300 `
  -EnumerationTimeoutSeconds 900 `
  -MaxEnumerationRetries 1 `
  -EnumerationRetryDelaySeconds 300 `
  -EnumerationCircuitBreakerTimeouts 0 `
  -EnumerationCircuitBreakerWindowSeconds 120 `
  -EnumerationCircuitBreakerCooldownSeconds 300 `
  -FileTimeoutSeconds 900 `
  -MaxFileRetries 1 `
  -RetryDelaySeconds 300 `
  -CircuitBreakerTimeouts 0 `
  -CircuitBreakerWindowSeconds 120 `
  -CircuitBreakerCooldownSeconds 300 `
  -MaxProcessorRestarts 500 `
  -OcrTransactionCost 0.001
```

A circuit threshold of zero automatically selects half of the configured worker count.

Keep the output workbook, logs, Resource Metrics CSV, and SQLite database on the server's local disk rather than an SMB share.

## Enumeration telemetry

The log, Pipeline Metrics worksheet, Resource Metrics CSV, Runtime Statistics, and Source Coverage now expose:

- Enumerator processes alive.
- Enumeration attempts and retries.
- Enumeration timeouts.
- Enumeration process/communication failures.
- Enumeration circuit-breaker trips and current state.
- Oldest enumeration heartbeat age.
- Source identifier and hashed directory identifier associated with the oldest heartbeat.
- Per-source start/completion times, files, bytes, candidate count, errors, and final status.

Actual directory names do not need to be placed in periodic telemetry; identifiers are hashes. The Source Errors worksheet retains the actual affected path when document names are allowed in the workbook policy.

## Interpreting statuses

- `Completed`: the source completed without enumeration errors.
- `CompletedWithErrors`: traversal completed, but one or more directory/stat errors or a recovered timeout occurred.
- `SourceNotFound`: the root did not exist or was inaccessible.
- `EnumerationTimedOut`: retries were exhausted after a blocked SMB enumeration operation.
- `EnumerationFailed`: an unrecovered process or supervisor failure occurred.

A recovered timeout remains visible even when the retry completes. This is intentional so the file-server incident is auditable.

## V1.2 processing protections retained

V1.2.1 retains all V1.2 file-processing protections:

- Hard per-file child-process timeout.
- Deferred file retries.
- Processing circuit breaker and cooldown.
- Worker replacement.
- Correct preservation of the original exception instead of `UnboundLocalError`.
- Non-zero cost estimates for eligible files that remain unreadable or time out.

## Validation completed

- Python syntax compilation passed.
- CLI argument validation and help output passed.
- Normal nested-directory enumeration completed with exact file and candidate reconciliation.
- A deliberately frozen enumerator process was terminated at the heartbeat timeout.
- The source was retried after cooldown and completed.
- Enumeration timeout, retry, and circuit-breaker metrics were recorded.
- Partial enumeration followed by retry did not double-count files or candidates.
- File processing and workbook generation completed after enumeration recovery.
- Source files remained read-only.
- ZIP integrity was validated.

PowerShell was unavailable in the build environment, so the launcher was statically inspected rather than executed.
