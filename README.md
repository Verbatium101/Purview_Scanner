# Purview Migration OCR Cost Scanner v1.2

## Purpose

This is the non-PDF companion to the **Purview PDF Readiness Scanner v3.3.2**. It inventories SharePoint-bound Office and image files and estimates OCR transaction exposure for:

- Standalone image files.
- Multipage TIF/TIFF files.
- Embedded images in DOCX, PPTX, and XLSX.
- Separately labeled exposure in macro-enabled and template OOXML variants.
- Optional combined reporting from a completed PDF scanner workbook.

The scanner opens source files read-only. It does not save, rename, move, delete, repair, or update source files.

## V1.2 changes

V1.2 is a reliability release based on the July 2026 enterprise pilot.

### Exception-preservation fix

V1.1 could replace a real file-access or inspection exception with:

```text
UnboundLocalError: cannot access local variable 'exc'
```

Python clears an exception variable after its `except` block. V1.2 stores the exception text inside the block and retains the actual category and message, such as `AccessDenied`, `MissingFile`, `FileSystemError`, or `UnexpectedProcessingFailure`.

### SMB-stall containment

The pilot showed all 16 processor threads blocked in SMB/file I/O for about 15 hours. A Python thread blocked inside a Windows SMB call cannot be safely cancelled. V1.2 therefore replaces processing threads with **supervised child processes**:

1. Each child process handles one file at a time.
2. The parent records the assigned file identifier, source identifier, extension, and start time.
3. If a file exceeds `FileTimeoutSeconds`, the parent terminates that process.
4. The file is deferred and retried up to `MaxFileRetries`.
5. A replacement process continues with other work.
6. If several processes time out together, the SMB circuit breaker pauses all processing, recycles the process pool, waits for a cooldown, and resumes.
7. A file that still cannot complete is retained as `SMBReadTimeout` and receives an estimated transaction count where the format permits it.

The default policy is:

| Setting | Default |
|---|---:|
| File timeout | 900 seconds / 15 minutes |
| File retries | 1 |
| Retry delay | 300 seconds / 5 minutes |
| Circuit trip threshold | Half the configured processors, minimum 2 |
| Circuit observation window | 120 seconds |
| Circuit cooldown | 300 seconds / 5 minutes |
| Maximum processor replacements | 500 |

With the defaults, a persistent SMB event is bounded to roughly 35 minutes for an individual file rather than allowing a worker to remain blocked overnight.

### Correct stall detection

V1.1 warned only when reported queue depth was greater than zero. Queue depth was stale during the pilot, so the warning did not fire even though thousands of candidates were outstanding.

V1.2 uses:

```text
OutstandingCandidates = CandidateFilesDiscovered - CandidateFilesProcessed
```

Warnings and metrics now include:

- Outstanding candidates.
- Deferred retries.
- Processes alive and in flight.
- Seconds since the last completed candidate.
- Oldest in-flight age.
- Oldest in-flight file identifier, source identifier, and extension.
- Processing timeouts and retries.
- Circuit-breaker state and trip count.

Document names are not required for these diagnostics.

## Source locations input

The preferred input is:

```text
Source_Locations.csv
```

with one required header:

```csv
UNC_Path
\\server\share\department-one
\\server\share\department-two
```

A CSV file does not contain worksheets. Put all 110+ source locations in the one CSV table under `UNC_Path`.

For compatibility, `.xlsx` and `.xlsm` source files are also supported. When no worksheet is specified, the scanner prefers a worksheet named `Sources` and otherwise uses the first worksheet.

Duplicate UNC paths and blank rows are skipped. A warning is logged for duplicate paths.

## Recommended command

```powershell
.\Run-PurviewMigrationOcrCostScan_v1_2.ps1 `
  -SourceLocationsPath "D:\PDF_Scanner\Source_Locations.csv" `
  -PdfWorkbook "D:\PDF_Scanner\Purview_PDF_Readiness_v332_Final.xlsx" `
  -OutputPath "D:\PDF_Scanner\Purview_Migration_OCR_Cost_v12.xlsx" `
  -LogDir "D:\PDF_Scanner\Logs" `
  -MaxEnumerators 12 `
  -MaxProcessors 16 `
  -QueueSize 20000 `
  -StallWarningSeconds 300 `
  -FileTimeoutSeconds 900 `
  -MaxFileRetries 1 `
  -RetryDelaySeconds 300 `
  -CircuitBreakerTimeouts 0 `
  -CircuitBreakerWindowSeconds 120 `
  -CircuitBreakerCooldownSeconds 300 `
  -MaxProcessorRestarts 500 `
  -OcrTransactionCost 0.001
```

`-CircuitBreakerTimeouts 0` automatically uses half of `MaxProcessors`, with a minimum of two.

Keep `LogDir`, the output workbook, and the SQLite database on a local server disk rather than an SMB share.

## How timed-out files affect cost

- DOCX, PPTX, XLSX, and inspected OOXML variants use the existing comparable-document cohort estimate.
- Non-TIFF supported standalone images receive one estimated transaction by documented extension.
- TIF/TIFF files use the readable-TIFF page cohort estimate.
- The original timeout or processor exception remains visible in the detail and Exceptions worksheets.
- The scanner never silently treats an unscanned eligible file as zero cost.

## Source coverage

The new **Source Coverage** worksheet contains one row for every loaded source:

- Source ID and UNC path.
- Enumeration status.
- Start and completion time.
- Files and candidates discovered.
- Total source size.
- Enumeration error count.

For a full run, confirm that the row count matches the normalized CSV and that every source is `Completed` or has an explained error status.

## Workbook worksheets

- **Migration Cost Summary**
- **Imported PDF Exposure**, when supplied
- **Team Cost Summary**
- **Folder Cost Summary**
- **File Type Inventory**
- **Office Document Detail**
- **Image File Detail**
- **Duplicate Image Summary**
- **Exceptions**
- **Source Coverage**
- **Source Errors**
- **Pipeline Metrics**
- **Resource Metrics**
- **Runtime Statistics**

## Operational interpretation

A circuit-breaker trip does not automatically prove that a document is corrupt. It indicates that several isolated processors exceeded the SMB/read deadline close together. Check file-server, DFS, storage, antivirus, network, and Windows event logs for the same period.

A small number of isolated timeouts usually indicates unusually slow or problematic files. A cluster of timeouts across several workers usually indicates a share, network, storage, or SMB-client incident.

Do not set `FileTimeoutSeconds` aggressively low for the full scan. Fifteen minutes is intentionally generous and should distinguish abnormal SMB blocking from large but valid Office packages. After the full run, the `OldestInFlightSeconds` distribution can be used to tune the timeout.

## Remaining boundary

V1.2 isolates **file inspection** from SMB hangs. Directory enumeration still uses standard Windows/Python directory traversal. The Source Coverage and Source Errors worksheets make enumeration gaps visible, but a directory-listing call blocked indefinitely by the operating system is not forcibly terminated in this release.

## Dependencies

- pandas
- openpyxl
- psutil
- Pillow

Python's built-in `sqlite3` and `multiprocessing` modules are used; no separate SQLite installation or database server is required.

## Validation completed

- Python syntax compilation.
- Normal mixed Office/image processing.
- `Source_Locations.csv` loading with `UNC_Path`.
- Excel `Sources` worksheet compatibility.
- Real `MissingFile` exception retained without `UnboundLocalError`.
- Deliberately blocked file terminated at the hard timeout.
- Timed-out process replaced while remaining files completed.
- Deferred retry succeeded after the simulated SMB condition cleared.
- Two simultaneous timeouts opened the circuit breaker, recycled the process pool, and completed all files after cooldown.
- Timed-out standalone images receive a non-zero estimated transaction.
- Candidate discovered and processed totals reconcile.
- Source files remain read-only.

PowerShell was not installed in the build environment, so the launcher was statically validated rather than executed.
