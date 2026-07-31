# Purview Migration OCR Cost Scanner v1.1

## Purpose

This is a standalone companion to the **Purview PDF Readiness Scanner v3.3.2**. It uses the same `Gatekeepers.xlsx` source list and estimates Microsoft Purview / SharePoint optical character recognition (OCR) transaction exposure for non-PDF migration content:

- Standalone image files supported by SharePoint and OneDrive OCR.
- Multipage TIF/TIFF files.
- Embedded images in DOCX, PPTX, and XLSX files.
- Potential embedded-image exposure in macro-enabled and template OOXML variants.
- Inventory counts for legacy Office files, PDFs, and all other file types.

The PDF scanner remains unchanged. This separation reduces regression risk and lets the two scanners run independently or be combined at the reporting layer.


## V1.1 worker-reliability correction

V1.0 could lose all processor capacity if an exception occurred after normal file inspection, most notably while updating the SQLite embedded-image de-duplication store. The exception was outside the per-file exception boundary, so a processor thread terminated. Repeated occurrences could eventually terminate every processor while the enumerators continued filling the queue. Python thread tracebacks were written to the console stream rather than the scanner log, making the run look frozen.

V1.1 changes that behavior:

- Unexpected processor-stage failures are captured per file and written to the scanner log with a traceback.
- A failed file is recorded as `ProcessorUnhandledFailure`; the processor continues with the next queued file.
- Unexpectedly exited processor threads are automatically replaced, up to `MaxProcessorRestarts`.
- SQLite writes use a 30-second busy timeout, explicit transactions, rollback, and retry.
- A persistent de-duplication database failure disables only the corpus-wide de-duplication scenario. Per-document and gross transaction counts continue.
- A partial hash database is never presented as a valid corpus-deduplicated lower bound. The report substitutes the document-deduplicated planning count and explains why.
- The log and Resource Metrics CSV now record processors alive, in-flight work, worker failures, restarts, de-duplication failures, and seconds since the last completed candidate.
- A warning is emitted when queued work has made no completion progress for the configured stall interval.

New launcher parameters:

```powershell
-StallWarningSeconds 300 `
-MaxProcessorRestarts 100
```

The scanner still opens source files read-only and does not modify source creation or modified timestamps.

## Microsoft billing basis used

The v1.1 model is based on Microsoft Learn documentation reviewed in July 2026:

- SharePoint and OneDrive OCR supports standalone image formats and embedded images in DOCX, PPTX, and XLSX.
- Images must be less than 50 MB and between 50 x 50 and 16,000 x 16,000 pixels.
- OCR is priced at **USD $0.001 per transaction** by default.
- The current pricing table bills JPEG, JPG, PNG, and BMP by page/image and PDF, TIF, and TIFF by page.
- Microsoft documents de-duplication for Office embedded images, but it does not publish enough scope detail to guarantee an exact pre-migration de-duplicated bill.
- Standalone images in SharePoint and OneDrive do not receive the documented caching behavior used for some embedded content.
- Processing can occur again when files or images are changed.

Official references:

- https://learn.microsoft.com/en-us/microsoft-365/documentprocessing/ocr-overview
- https://learn.microsoft.com/en-us/purview/ocr-learn-about
- https://learn.microsoft.com/en-us/microsoft-365/documentprocessing/syntex-pay-as-you-go-services
- https://learn.microsoft.com/en-us/microsoft-365/documentprocessing/promo-syntex

Microsoft currently documents 2,500 OCR pages of included monthly capacity through December 2026 for eligible tenants with pay-as-you-go configured. Because that capacity may be consumed by other tenant activity and is time-limited, the scanner defaults to **zero assumed included capacity**. It can be supplied explicitly when appropriate.

## Transaction scenarios

The workbook reports three main non-PDF scenarios.

### Corpus-deduplicated lower bound

- Each eligible standalone image is counted once.
- Each eligible TIFF page is counted once.
- Repeated Office image bytes are counted once across the entire scanned corpus.

This is useful as a lower bound. It is not presented as a guaranteed Microsoft billing result because Microsoft does not document the full scope and duration of SharePoint Office-image de-duplication.

### Document-deduplicated planning estimate

- Each eligible standalone image is counted once.
- Each eligible TIFF page is counted once.
- Repeated Office image bytes are counted once within each Office document.

This is the recommended planning scenario. It recognizes Office image de-duplication without assuming that a repeated logo is always de-duplicated across unrelated documents and libraries.

### Gross conservative estimate

- Each eligible standalone image and TIFF page is counted.
- Every eligible, assumed eligible, or unverified Office media object is counted without de-duplication credit.

This is the upper planning scenario, not a prediction that Microsoft will necessarily bill every occurrence.

## File treatment

### Documented Office formats

The documented baseline includes:

- `.docx`
- `.pptx`
- `.xlsx`

The scanner opens the OOXML package read-only and inspects media objects under:

- `word/media/`
- `ppt/media/`
- `xl/media/`

It hashes embedded image bytes to identify repeated images without extracting or modifying the source document.

### Unverified OOXML variants

The scanner also inspects formats such as `.docm`, `.xlsm`, `.pptm`, `.dotx`, `.potx`, and related OOXML variants. Microsoft’s SharePoint OCR documentation specifically names DOCX, PPTX, and XLSX, so variant results are reported separately and are not silently included in the documented baseline.

### Legacy Office formats

Legacy binary files such as `.doc`, `.xls`, and `.ppt` are inventoried, but no embedded-image OCR transactions are assigned. Their binary structures do not provide a safe, dependency-free, enterprise-scale image count, and Microsoft’s SharePoint embedded-image OCR list does not explicitly include them.

These files can still have natively extractable Office text for classification. The exclusion applies only to this OCR transaction estimate.

### Standalone images

The scanner recognizes Microsoft’s documented SharePoint and OneDrive image extensions. For locally readable formats it validates file size and dimensions.

- Common raster image: one transaction.
- TIF/TIFF: one transaction per measured frame/page.
- Supported RAW or HEIC/HEIF file that the local decoder cannot inspect: one transaction with medium confidence, based on the documented extension.
- Image outside the documented size or dimension limits: zero estimated transactions and a visible ineligibility status.

### Unreadable TIFF files

When TIFF page count cannot be read, the scanner estimates pages using the arithmetic average of comparable readable TIFF files and uses the maximum observed page count in that cohort for the conservative scenario.

### Office inspection errors

When a DOCX, PPTX, or XLSX package cannot be opened, the scanner retains the exception and estimates embedded-image exposure using comparable successfully inspected Office files. The cohort order is:

1. Same source, extension, and size band.
2. Same extension and size band across sources.
3. Same Office extension.
4. Same Office support category.

If no comparison population exists, the exception remains unestimated rather than receiving an invented count.

## Combining PDF results

Use `-PdfWorkbook` to import a completed v3.3.2 PDF scanner workbook. The companion scanner reads:

- `Purview OCR Exposure`
- `Team OCR Exposure`, when available

The output then includes combined migration planning and conservative scenarios.

The PDF workbook is read only. It is not modified.

## Included monthly capacity

The launcher supports:

- `-IncludedMonthlyCapacity`
- `-MigrationMonths`

For example, during the currently documented promotional period:

```powershell
-IncludedMonthlyCapacity 2500 `
-MigrationMonths 3
```

Capacity-adjusted rows are shown separately. They assume all supplied capacity remains available for this migration, so they should not replace the gross transaction scenarios in budget approvals.

## Recommended command

```powershell
.\Run-PurviewMigrationOcrCostScan_v1_1.ps1 `
  -GatekeepersPath "D:\PDF_Scanner\Gatekeepers.xlsx" `
  -PdfWorkbook "D:\PDF_Scanner\Purview_PDF_Readiness_v332_Final.xlsx" `
  -OutputPath "D:\PDF_Scanner\Purview_Migration_OCR_Cost_v11.xlsx" `
  -LogDir "D:\PDF_Scanner\Logs" `
  -MaxEnumerators 12 `
  -MaxProcessors 16 `
  -QueueSize 20000 `
  -StallWarningSeconds 300 `
  -MaxProcessorRestarts 100 `
  -OcrTransactionCost 0.001 `
  -IncludedMonthlyCapacity 0
```

Add `-IncludeDocumentNames` when path-level audit detail is required. Without it, detailed worksheets retain stable file identifiers but omit document names and paths.

## Workbook worksheets

- **Migration Cost Summary** — lower-bound, planning, conservative, PDF-imported, combined, and optional capacity-adjusted scenarios.
- **Imported PDF Exposure** — original PDF exposure rows when a PDF workbook is supplied.
- **Team Cost Summary** — non-PDF and imported PDF estimates by team.
- **Folder Cost Summary** — source path and gatekeeper rollups.
- **File Type Inventory** — count and size of every enumerated extension, including files outside OCR scope.
- **Office Document Detail** — embedded-image counts, eligibility, de-duplication, confidence, and estimates.
- **Image File Detail** — standalone image and TIFF measurements.
- **Duplicate Image Summary** — repeated embedded image hashes and document counts.
- **Exceptions** — access, package, decoder, and page-count issues.
- **Source Errors** — source enumeration failures.
- **Pipeline Metrics** — timed queue and worker measurements.
- **Resource Metrics** — CPU, memory, queue, processors alive/in-flight, worker failures, restarts, de-duplication failures, and time since last progress.
- **Runtime Statistics** — run configuration and totals.

## Runtime files

The log directory also receives:

- A timestamped scanner log.
- A timestamped resource metrics CSV.
- A SQLite embedded-image hash database retained for audit and corpus de-duplication evidence.

The SQLite database contains hashes and counts only. It does not contain source image bytes.

## Dependencies

- pandas
- openpyxl
- psutil
- Pillow

HEIC/HEIF and some RAW files may not be locally decoded on every Windows/Python installation. They are still inventoried and estimated by documented extension when size is within the service limit.

## Validation completed

The release was tested with:

- DOCX, PPTX, and XLSX files containing embedded images.
- Repeated images within and across Office documents.
- A macro-enabled OOXML variant.
- Standalone PNG and JPEG files.
- A three-page TIFF.
- An unreadable TIFF requiring a cohort estimate.
- A locally undecodable RAW-format extension.
- An invalid DOCX package requiring an Office-image estimate.
- Legacy Office, PDF, and unrelated file inventory.
- Import of a v3.3.2 PDF scanner workbook.
- Included-capacity calculations.
- Python syntax compilation.
- Normal mixed Office/image processing.
- Simulated persistent SQLite de-duplication failure while processing continued.
- Simulated processor-stage `SystemExit` failures captured per file without worker loss.

PowerShell was not available in the build environment, so the launcher was validated statically rather than executed.
