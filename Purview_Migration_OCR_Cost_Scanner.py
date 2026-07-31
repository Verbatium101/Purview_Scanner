#!/usr/bin/env python3
"""
Purview Migration OCR Cost Scanner v1.2.1

Companion scanner for the Purview PDF Readiness Scanner. It inventories files that
will be migrated to SharePoint and estimates OCR pay-as-you-go transactions for:

* Supported standalone image files.
* TIF/TIFF files, counted by image frame/page when readable.
* Embedded images in documented SharePoint Office formats: DOCX, PPTX, XLSX.
* Embedded images in OOXML variants (DOCM, XLSM, PPTM, templates, etc.) as a
  separate, unverified exposure that is not silently included in the baseline.

The scanner can optionally import a Purview PDF Readiness Scanner workbook and
produce combined PDF + Office + image migration cost scenarios.

Important modeling choices:
* Standalone SharePoint/OneDrive images are not deduplicated in the estimate.
* Office images are reported as gross occurrences, unique bytes per document,
  and unique bytes across the scanned corpus because Microsoft documents image
  de-duplication but does not publish enough scope detail to promise a precise
  pre-migration bill.
* The default OCR transaction price is USD $0.001 per transaction and is
  configurable.
* Original files are opened read-only and are never modified.
"""
from __future__ import annotations

import argparse
import collections
import csv
import datetime as dt
import getpass
import hashlib
import io
import logging
import math
import heapq
import multiprocessing as mp
import os
import platform
import queue
import socket
import sqlite3
import subprocess
import sys
import threading
import time
import traceback
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

REQ = {
    "pandas": "pandas",
    "openpyxl": "openpyxl",
    "psutil": "psutil",
    "PIL": "Pillow",
}


def ensure_dependencies() -> None:
    import importlib

    missing: List[str] = []
    for module, package in REQ.items():
        try:
            importlib.import_module(module)
        except ImportError:
            missing.append(package)
    for package in missing:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--upgrade", package])


ensure_dependencies()

import pandas as pd
import psutil
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, UnidentifiedImageError

try:
    import pillow_heif

    pillow_heif.register_heif_opener()
except Exception:
    pass

VERSION = "1.2.1"
DEFAULT_OCR_TRANSACTION_COST = 0.001
MAX_IMAGE_BYTES = 50 * 1024 * 1024  # Microsoft says images must be less than 50 MB.
MIN_IMAGE_DIMENSION = 50
MAX_IMAGE_DIMENSION = 16000

# Officially documented for SharePoint and OneDrive OCR as of the v1.0 release.
SUPPORTED_STANDALONE_IMAGE_EXTENSIONS = {
    ".bmp", ".png", ".jpeg", ".jpg", ".jfif", ".arw", ".cr2", ".crw",
    ".erf", ".gif", ".mef", ".mrw", ".nef", ".nrw", ".orf", ".pef",
    ".raw", ".rw2", ".rw1", ".sr2", ".tif", ".tiff", ".heic", ".heif",
    ".ari", ".bay", ".cap", ".cr3", ".dcs", ".dcr", ".drf", ".eip",
    ".fff", ".iiq", ".k25", ".kdc", ".mos", ".ptx", ".pxn", ".raf",
    ".rwl", ".srf", ".srw", ".x3f", ".dng",
}

DOCUMENTED_OFFICE_EXTENSIONS = {".docx", ".pptx", ".xlsx"}
OOXML_VARIANT_EXTENSIONS = {
    ".docm", ".dotx", ".dotm",
    ".pptm", ".potx", ".potm", ".ppsx", ".ppsm",
    ".xlsm", ".xltx", ".xltm", ".xlsb",
}
LEGACY_OFFICE_EXTENSIONS = {
    ".doc", ".dot", ".ppt", ".pot", ".pps", ".xls", ".xlt",
}
PDF_EXTENSIONS = {".pdf"}

OOXML_MEDIA_PREFIXES = {
    ".docx": ("word/media/",),
    ".docm": ("word/media/",),
    ".dotx": ("word/media/",),
    ".dotm": ("word/media/",),
    ".pptx": ("ppt/media/",),
    ".pptm": ("ppt/media/",),
    ".potx": ("ppt/media/",),
    ".potm": ("ppt/media/",),
    ".ppsx": ("ppt/media/",),
    ".ppsm": ("ppt/media/",),
    ".xlsx": ("xl/media/",),
    ".xlsm": ("xl/media/",),
    ".xltx": ("xl/media/",),
    ".xltm": ("xl/media/",),
    ".xlsb": ("xl/media/",),
}


@dataclass
class Source:
    source_id: str
    unc_path: str
    gatekeeper_1: str = ""
    gatekeeper_1_name: str = ""
    gatekeeper_2: str = ""
    gatekeeper_2_name: str = ""
    team_1: str = ""
    team_2: str = ""


@dataclass
class Candidate:
    source: Source
    file_path: str
    relative_path: str
    extension: str
    category: str
    file_size_bytes: int = 0
    modified_time: str = ""


@dataclass
class FileResult:
    source_id: str
    unc_path: str
    file_identifier: str
    file_path: str
    file_name: str
    relative_path: str
    extension: str
    file_category: str
    support_status: str
    file_size_bytes: int
    file_size_mb: float
    modified_time: str
    processing_status: str
    transaction_confidence: str
    measured_pages_or_images: int
    gross_candidate_transactions: int
    planning_transactions: int
    known_eligible_items: int
    assumed_eligible_items: int
    unknown_graphics_items: int
    known_ineligible_items: int
    embedded_media_parts: int
    unique_embedded_images_in_document: int
    duplicate_embedded_occurrences_in_document: int
    width_pixels: Optional[int]
    height_pixels: Optional[int]
    image_frames: Optional[int]
    dimension_status: str
    exception_category: str
    raw_exception: str
    processing_seconds: float
    notes: str


@dataclass
class ExceptionRecord:
    source_id: str
    unc_path: str
    file_identifier: str
    file_path: str
    file_name: str
    extension: str
    exception_category: str
    exception_type: str
    raw_exception: str


class Counters:
    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.total_files = 0
        self.total_bytes = 0
        self.candidates_discovered = 0
        self.candidates_processed = 0
        self.sources_completed = 0
        self.sources_active = 0
        self.queue_current = 0
        self.queue_peak = 0
        self.queue_capacity = 0
        self.processing_inflight = 0
        self.extension_counts: collections.Counter[str] = collections.Counter()
        self.extension_bytes: collections.Counter[str] = collections.Counter()
        self.category_counts: collections.Counter[str] = collections.Counter()
        self.first_candidate_time: Optional[float] = None
        self.first_processed_time: Optional[float] = None
        self.last_processed_time: Optional[float] = None
        self.overlapping_source_duplicates = 0
        self.processor_threads_alive = 0
        self.processor_unhandled_item_failures = 0
        self.processor_thread_failures = 0
        self.processor_restarts = 0
        self.dedup_write_failures = 0
        self.processing_timeouts = 0
        self.processing_retries = 0
        self.circuit_breaker_trips = 0
        self.deferred_retries = 0
        self.outstanding_candidates = 0
        self.oldest_inflight_seconds = 0.0
        self.oldest_inflight_file_identifier = ""
        self.oldest_inflight_source_id = ""
        self.oldest_inflight_extension = ""
        self.enumerator_processes_alive = 0
        self.enumeration_timeouts = 0
        self.enumeration_retries = 0
        self.enumeration_process_failures = 0
        self.enumeration_circuit_breaker_trips = 0
        self.oldest_enumeration_seconds = 0.0
        self.oldest_enumeration_source_id = ""
        self.oldest_enumeration_path_identifier = ""
        self.last_enumerated_time: Optional[float] = None

    def record_file(self, extension: str, size: int, category: str, is_candidate: bool) -> None:
        with self.lock:
            self.total_files += 1
            self.total_bytes += max(int(size), 0)
            self.extension_counts[extension or "[no extension]"] += 1
            self.extension_bytes[extension or "[no extension]"] += max(int(size), 0)
            self.category_counts[category] += 1
            self.last_enumerated_time = time.perf_counter()
            if is_candidate:
                self.candidates_discovered += 1
                if self.first_candidate_time is None:
                    self.first_candidate_time = time.perf_counter()

    def record_processed(self) -> None:
        with self.lock:
            now = time.perf_counter()
            self.candidates_processed += 1
            self.last_processed_time = now
            if self.first_processed_time is None:
                self.first_processed_time = now

    def processor_started(self, restarted: bool = False) -> None:
        with self.lock:
            self.processor_threads_alive += 1
            if restarted:
                self.processor_restarts += 1

    def processor_stopped(self, failed: bool = False) -> None:
        with self.lock:
            self.processor_threads_alive = max(0, self.processor_threads_alive - 1)
            if failed:
                self.processor_thread_failures += 1

    def record_processor_item_failure(self) -> None:
        with self.lock:
            self.processor_unhandled_item_failures += 1

    def record_dedup_write_failure(self) -> None:
        with self.lock:
            self.dedup_write_failures += 1

    def record_processing_timeout(self) -> None:
        with self.lock:
            self.processing_timeouts += 1

    def record_processing_retry(self) -> None:
        with self.lock:
            self.processing_retries += 1

    def record_circuit_breaker_trip(self) -> None:
        with self.lock:
            self.circuit_breaker_trips += 1

    def record_enumeration_timeout(self) -> None:
        with self.lock:
            self.enumeration_timeouts += 1

    def record_enumeration_retry(self) -> None:
        with self.lock:
            self.enumeration_retries += 1

    def record_enumeration_process_failure(self) -> None:
        with self.lock:
            self.enumeration_process_failures += 1

    def record_enumeration_circuit_breaker_trip(self) -> None:
        with self.lock:
            self.enumeration_circuit_breaker_trips += 1

    def set_enumerator_runtime(
        self,
        alive: int,
        oldest_seconds: float = 0.0,
        oldest_source_id: str = "",
        oldest_path_identifier: str = "",
    ) -> None:
        with self.lock:
            self.enumerator_processes_alive = max(int(alive), 0)
            self.oldest_enumeration_seconds = max(float(oldest_seconds), 0.0)
            self.oldest_enumeration_source_id = oldest_source_id
            self.oldest_enumeration_path_identifier = oldest_path_identifier

    def set_processor_runtime(
        self,
        alive: int,
        inflight: int,
        queue_depth: int,
        queue_capacity: int,
        deferred_retries: int,
        outstanding: int,
        oldest_seconds: float = 0.0,
        oldest_identifier: str = "",
        oldest_source_id: str = "",
        oldest_extension: str = "",
    ) -> None:
        with self.lock:
            self.processor_threads_alive = max(int(alive), 0)
            self.processing_inflight = max(int(inflight), 0)
            self.queue_current = max(int(queue_depth), 0)
            self.queue_capacity = max(int(queue_capacity), 0)
            self.queue_peak = max(self.queue_peak, self.queue_current)
            self.deferred_retries = max(int(deferred_retries), 0)
            self.outstanding_candidates = max(int(outstanding), 0)
            self.oldest_inflight_seconds = max(float(oldest_seconds), 0.0)
            self.oldest_inflight_file_identifier = oldest_identifier
            self.oldest_inflight_source_id = oldest_source_id
            self.oldest_inflight_extension = oldest_extension

    def set_queue(self, depth: int, capacity: int, inflight: int) -> None:
        with self.lock:
            self.queue_current = max(int(depth), 0)
            self.queue_capacity = max(int(capacity), 0)
            self.processing_inflight = max(int(inflight), 0)
            self.queue_peak = max(self.queue_peak, self.queue_current)

    def snapshot(self) -> Dict[str, Any]:
        with self.lock:
            return {
                "total_files": self.total_files,
                "total_bytes": self.total_bytes,
                "candidates_discovered": self.candidates_discovered,
                "candidates_processed": self.candidates_processed,
                "sources_completed": self.sources_completed,
                "sources_active": self.sources_active,
                "queue_current": self.queue_current,
                "queue_peak": self.queue_peak,
                "queue_capacity": self.queue_capacity,
                "processing_inflight": self.processing_inflight,
                "extension_counts": dict(self.extension_counts),
                "extension_bytes": dict(self.extension_bytes),
                "category_counts": dict(self.category_counts),
                "first_candidate_time": self.first_candidate_time,
                "first_processed_time": self.first_processed_time,
                "last_processed_time": self.last_processed_time,
                "overlapping_source_duplicates": self.overlapping_source_duplicates,
                "processor_threads_alive": self.processor_threads_alive,
                "processor_unhandled_item_failures": self.processor_unhandled_item_failures,
                "processor_thread_failures": self.processor_thread_failures,
                "processor_restarts": self.processor_restarts,
                "dedup_write_failures": self.dedup_write_failures,
                "processing_timeouts": self.processing_timeouts,
                "processing_retries": self.processing_retries,
                "circuit_breaker_trips": self.circuit_breaker_trips,
                "deferred_retries": self.deferred_retries,
                "outstanding_candidates": self.outstanding_candidates,
                "oldest_inflight_seconds": self.oldest_inflight_seconds,
                "oldest_inflight_file_identifier": self.oldest_inflight_file_identifier,
                "oldest_inflight_source_id": self.oldest_inflight_source_id,
                "oldest_inflight_extension": self.oldest_inflight_extension,
                "enumerator_processes_alive": self.enumerator_processes_alive,
                "enumeration_timeouts": self.enumeration_timeouts,
                "enumeration_retries": self.enumeration_retries,
                "enumeration_process_failures": self.enumeration_process_failures,
                "enumeration_circuit_breaker_trips": self.enumeration_circuit_breaker_trips,
                "oldest_enumeration_seconds": self.oldest_enumeration_seconds,
                "oldest_enumeration_source_id": self.oldest_enumeration_source_id,
                "oldest_enumeration_path_identifier": self.oldest_enumeration_path_identifier,
                "last_enumerated_time": self.last_enumerated_time,
            }


class DedupStore:
    """Disk-backed aggregate of embedded image hashes for corpus-level scenarios."""

    def __init__(self, path: Path) -> None:
        self.path = path
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.lock = threading.Lock()
        self.conn = sqlite3.connect(str(path), check_same_thread=False, timeout=30.0)
        self.conn.execute("PRAGMA busy_timeout=30000")
        self.conn.execute("PRAGMA journal_mode=WAL")
        self.conn.execute("PRAGMA synchronous=NORMAL")
        self.healthy = True
        self.write_failures = 0
        self.last_error = ""
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS embedded_images (
                image_hash TEXT PRIMARY KEY,
                byte_size INTEGER NOT NULL,
                extension TEXT NOT NULL,
                eligibility TEXT NOT NULL,
                occurrence_count INTEGER NOT NULL,
                document_count INTEGER NOT NULL,
                documented_occurrences INTEGER NOT NULL,
                documented_documents INTEGER NOT NULL,
                variant_occurrences INTEGER NOT NULL,
                variant_documents INTEGER NOT NULL,
                first_source_id TEXT,
                first_file_identifier TEXT
            )
            """
        )
        self.conn.commit()

    def add_document(
        self,
        items: Sequence[Tuple[str, int, str, str]],
        documented: bool,
        source_id: str,
        file_identifier: str,
    ) -> Tuple[bool, str]:
        """Persist document image hashes without allowing SQLite failures to kill workers.

        Returns (success, error_message). After a persistent SQLite failure the store is
        marked incomplete and future writes are skipped. Per-document transaction counts
        remain valid; only the corpus-deduplicated lower-bound scenario is unavailable.
        """
        if not items:
            return True, ""
        grouped: Dict[str, Dict[str, Any]] = {}
        for image_hash, byte_size, extension, eligibility in items:
            row = grouped.setdefault(
                image_hash,
                {
                    "byte_size": int(byte_size),
                    "extension": extension,
                    "eligibility": eligibility,
                    "occurrence_count": 0,
                },
            )
            row["occurrence_count"] += 1
            rank = {"KnownEligible": 3, "AssumedEligible": 2, "UnknownGraphic": 1, "KnownIneligible": 0}
            if rank.get(eligibility, 0) > rank.get(row["eligibility"], 0):
                row["eligibility"] = eligibility
        with self.lock:
            if not self.healthy:
                return False, self.last_error or "Embedded-image deduplication store is disabled after a prior failure"
            for attempt in range(3):
                try:
                    cur = self.conn.cursor()
                    cur.execute("BEGIN IMMEDIATE")
                    for image_hash, data in grouped.items():
                        occurrences = int(data["occurrence_count"])
                        doc_occ = occurrences if documented else 0
                        doc_docs = 1 if documented else 0
                        var_occ = occurrences if not documented else 0
                        var_docs = 1 if not documented else 0
                        cur.execute(
                            """
                            INSERT INTO embedded_images (
                                image_hash, byte_size, extension, eligibility,
                                occurrence_count, document_count,
                                documented_occurrences, documented_documents,
                                variant_occurrences, variant_documents,
                                first_source_id, first_file_identifier
                            ) VALUES (?, ?, ?, ?, ?, 1, ?, ?, ?, ?, ?, ?)
                            ON CONFLICT(image_hash) DO UPDATE SET
                                occurrence_count = occurrence_count + excluded.occurrence_count,
                                document_count = document_count + 1,
                                documented_occurrences = documented_occurrences + excluded.documented_occurrences,
                                documented_documents = documented_documents + excluded.documented_documents,
                                variant_occurrences = variant_occurrences + excluded.variant_occurrences,
                                variant_documents = variant_documents + excluded.variant_documents,
                                eligibility = CASE
                                    WHEN embedded_images.eligibility = 'KnownEligible' THEN embedded_images.eligibility
                                    WHEN excluded.eligibility = 'KnownEligible' THEN excluded.eligibility
                                    WHEN embedded_images.eligibility = 'AssumedEligible' THEN embedded_images.eligibility
                                    WHEN excluded.eligibility = 'AssumedEligible' THEN excluded.eligibility
                                    WHEN embedded_images.eligibility = 'UnknownGraphic' THEN embedded_images.eligibility
                                    WHEN excluded.eligibility = 'UnknownGraphic' THEN excluded.eligibility
                                    ELSE embedded_images.eligibility
                                END
                            """,
                            (
                                image_hash,
                                int(data["byte_size"]),
                                str(data["extension"]),
                                str(data["eligibility"]),
                                occurrences,
                                doc_occ,
                                doc_docs,
                                var_occ,
                                var_docs,
                                source_id,
                                file_identifier,
                            ),
                        )
                    self.conn.commit()
                    return True, ""
                except sqlite3.Error as exc:
                    try:
                        self.conn.rollback()
                    except Exception:
                        pass
                    error = f"{type(exc).__name__}: {exc}"
                    if attempt < 2:
                        time.sleep(0.25 * (2 ** attempt))
                        continue
                    self.healthy = False
                    self.write_failures += 1
                    self.last_error = error
                    return False, error
                except Exception as exc:
                    try:
                        self.conn.rollback()
                    except Exception:
                        pass
                    error = f"{type(exc).__name__}: {exc}"
                    self.healthy = False
                    self.write_failures += 1
                    self.last_error = error
                    return False, error
        return False, "Unknown embedded-image deduplication failure"

    def unique_count(self, documented: bool, include_unknown: bool = False) -> int:
        column = "documented_documents" if documented else "variant_documents"
        eligibilities = ("KnownEligible", "AssumedEligible", "UnknownGraphic") if include_unknown else ("KnownEligible", "AssumedEligible")
        placeholders = ",".join("?" for _ in eligibilities)
        with self.lock:
            row = self.conn.execute(
                f"SELECT COUNT(*) FROM embedded_images WHERE {column} > 0 AND eligibility IN ({placeholders})",
                eligibilities,
            ).fetchone()
        return int(row[0] if row else 0)

    def status(self) -> Dict[str, Any]:
        with self.lock:
            return {
                "healthy": bool(self.healthy),
                "write_failures": int(self.write_failures),
                "last_error": self.last_error,
                "path": str(self.path),
            }

    def duplicate_summary(self, limit: int = 100000) -> pd.DataFrame:
        with self.lock:
            rows = self.conn.execute(
                """
                SELECT image_hash AS ImageHash,
                       byte_size AS ImageBytes,
                       extension AS Extension,
                       eligibility AS Eligibility,
                       occurrence_count AS OccurrenceCount,
                       document_count AS DocumentCount,
                       documented_occurrences AS DocumentedOccurrences,
                       documented_documents AS DocumentedDocuments,
                       variant_occurrences AS VariantOccurrences,
                       variant_documents AS VariantDocuments,
                       first_source_id AS FirstSourceId,
                       first_file_identifier AS FirstFileIdentifier
                FROM embedded_images
                WHERE occurrence_count > 1 OR document_count > 1
                ORDER BY document_count DESC, occurrence_count DESC
                LIMIT ?
                """,
                (int(limit),),
            ).fetchall()
        columns = [
            "ImageHash", "ImageBytes", "Extension", "Eligibility", "OccurrenceCount",
            "DocumentCount", "DocumentedOccurrences", "DocumentedDocuments",
            "VariantOccurrences", "VariantDocuments", "FirstSourceId", "FirstFileIdentifier",
        ]
        return pd.DataFrame(rows, columns=columns)

    def close(self) -> None:
        with self.lock:
            self.conn.commit()
            self.conn.close()


class ResourceMonitor:
    def __init__(self, path: Path, interval: float, counters: Counters, workers: int, enumerators: int) -> None:
        self.path = path
        self.interval = max(float(interval), 1.0)
        self.counters = counters
        self.workers = workers
        self.enumerators = enumerators
        self.stop_event = threading.Event()
        self.thread: Optional[threading.Thread] = None
        self.rows: List[Tuple[float, float, float, float]] = []

    def start(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        header = [
            "Timestamp", "CPUPercent", "MemoryPercent", "MemoryUsedGB", "MemoryAvailableGB",
            "EnumeratorsConfigured", "EnumeratorProcessesAlive", "EnumerationTimeouts", "EnumerationRetries",
            "EnumerationProcessFailures", "EnumerationCircuitBreakerTrips", "OldestEnumerationHeartbeatAgeSeconds",
            "OldestEnumerationSourceId", "OldestEnumerationPathIdentifier",
            "ProcessorsConfigured", "ProcessorsAlive", "QueueDepth", "QueueCapacity", "QueueUtilizationPct",
            "QueueDepthPeak", "DeferredRetries", "OutstandingCandidates", "ProcessorsInFlight",
            "ProcessorUnhandledItemFailures", "ProcessorProcessFailures", "ProcessorRestarts",
            "ProcessingTimeouts", "ProcessingRetries", "CircuitBreakerTrips", "DedupWriteFailures",
            "SecondsSinceLastProcessed", "OldestInFlightSeconds", "OldestInFlightFileIdentifier",
            "OldestInFlightSourceId", "OldestInFlightExtension", "SourcesActive", "SourcesCompleted",
            "FilesEnumerated", "CandidateFilesDiscovered", "CandidateFilesProcessed",
        ]
        with open(self.path, "w", newline="", encoding="utf-8") as handle:
            csv.writer(handle).writerow(header)
        psutil.cpu_percent(interval=None)
        self.thread = threading.Thread(target=self._run, daemon=True, name="ResourceMonitor")
        self.thread.start()

    def _run(self) -> None:
        while not self.stop_event.is_set():
            self.sample()
            self.stop_event.wait(self.interval)

    def sample(self) -> None:
        try:
            cpu = float(psutil.cpu_percent(interval=None))
            mem = psutil.virtual_memory()
            used = round((mem.total - mem.available) / 1024 / 1024 / 1024, 3)
            available = round(mem.available / 1024 / 1024 / 1024, 3)
            snap = self.counters.snapshot()
            capacity = int(snap["queue_capacity"] or 0)
            depth = int(snap["queue_current"] or 0)
            utilization = round(depth / capacity * 100, 2) if capacity else 0
            last_processed = snap.get("last_processed_time")
            seconds_since_last = round(time.perf_counter() - last_processed, 1) if last_processed else ""
            row = [
                dt.datetime.now().isoformat(timespec="seconds"), cpu, mem.percent, used, available,
                self.enumerators, snap["enumerator_processes_alive"], snap["enumeration_timeouts"],
                snap["enumeration_retries"], snap["enumeration_process_failures"],
                snap["enumeration_circuit_breaker_trips"], round(float(snap["oldest_enumeration_seconds"]), 1),
                snap["oldest_enumeration_source_id"], snap["oldest_enumeration_path_identifier"],
                self.workers, snap["processor_threads_alive"], depth, capacity, utilization, snap["queue_peak"],
                snap["deferred_retries"], snap["outstanding_candidates"], snap["processing_inflight"],
                snap["processor_unhandled_item_failures"], snap["processor_thread_failures"], snap["processor_restarts"],
                snap["processing_timeouts"], snap["processing_retries"], snap["circuit_breaker_trips"], snap["dedup_write_failures"],
                seconds_since_last, round(float(snap["oldest_inflight_seconds"]), 1),
                snap["oldest_inflight_file_identifier"], snap["oldest_inflight_source_id"], snap["oldest_inflight_extension"],
                snap["sources_active"], snap["sources_completed"], snap["total_files"],
                snap["candidates_discovered"], snap["candidates_processed"],
            ]
            self.rows.append((cpu, float(mem.percent), used, available))
            with open(self.path, "a", newline="", encoding="utf-8") as handle:
                csv.writer(handle).writerow(row)
        except Exception as exc:
            logging.debug("Resource sample failed: %s", exc)

    def stop(self) -> None:
        self.stop_event.set()
        if self.thread:
            self.thread.join(timeout=max(self.interval + 5, 10))

    def summary(self) -> Dict[str, Any]:
        if not self.rows:
            return {"ResourceSampleCount": 0, "ResourceMetricsCsv": str(self.path)}
        cpus = [r[0] for r in self.rows]
        memory_percent = [r[1] for r in self.rows]
        memory_used = [r[2] for r in self.rows]
        memory_available = [r[3] for r in self.rows]
        return {
            "ResourceSampleCount": len(self.rows),
            "AvgCPUPercent": round(sum(cpus) / len(cpus), 2),
            "PeakCPUPercent": round(max(cpus), 2),
            "AvgMemoryPercent": round(sum(memory_percent) / len(memory_percent), 2),
            "PeakMemoryPercent": round(max(memory_percent), 2),
            "AvgMemoryUsedGB": round(sum(memory_used) / len(memory_used), 3),
            "PeakMemoryUsedGB": round(max(memory_used), 3),
            "MinMemoryAvailableGB": round(min(memory_available), 3),
            "ResourceMetricsCsv": str(self.path),
        }


def setup_logging(log_dir: Path, verbose: bool) -> Path:
    log_dir.mkdir(parents=True, exist_ok=True)
    path = log_dir / f"PurviewMigrationOCRCost_v121_{dt.datetime.now():%Y%m%d_%H%M%S}.log"
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s | %(levelname)s | %(threadName)s | %(message)s",
        handlers=[logging.FileHandler(path, encoding="utf-8"), logging.StreamHandler(sys.stdout)],
    )
    logging.getLogger("PIL").setLevel(logging.WARNING)
    logging.info("Purview Migration OCR Cost Scanner v%s starting as %s on %s", VERSION, getpass.getuser(), socket.gethostname())
    return path


def normalize(value: Any) -> str:
    return "" if pd.isna(value) else str(value).strip()


def find_column(columns: Iterable[str], required_terms: Sequence[str], fallback_terms: Sequence[str]) -> Optional[str]:
    normalized = {str(column).strip(): str(column).strip().lower() for column in columns}
    for original, lowered in normalized.items():
        if all(term.lower() in lowered for term in required_terms):
            return original
    for original, lowered in normalized.items():
        if any(term.lower() in lowered for term in fallback_terms):
            return original
    return None


def load_sources(path: Path, sheet: Optional[str] = None) -> List[Source]:
    """Load normalized source locations.

    Preferred V1.2 input is Source_Locations.csv with an UNC_Path header. CSV files
    do not contain worksheets. Excel input remains supported; when no sheet is
    supplied, a worksheet named Sources is preferred and the first sheet is used
    as a compatibility fallback.
    """
    if not path.exists():
        raise FileNotFoundError(f"Source locations file does not exist: {path}")

    suffix = path.suffix.lower()
    if suffix == ".csv":
        if sheet:
            logging.warning("--sheet is ignored for CSV source files because CSV has no worksheets")
        frame = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    elif suffix in {".xlsx", ".xlsm"}:
        excel = pd.ExcelFile(path, engine="openpyxl")
        selected_sheet = sheet or ("Sources" if "Sources" in excel.sheet_names else excel.sheet_names[0])
        frame = pd.read_excel(excel, sheet_name=selected_sheet, dtype=str, keep_default_na=False)
        logging.info("Loaded source locations from worksheet %s", selected_sheet)
    else:
        raise ValueError("Source locations must be a .csv, .xlsx, or .xlsm file")

    frame.columns = [str(column).strip() for column in frame.columns]
    exact_unc = next((column for column in frame.columns if column.lower() == "unc_path"), None)
    folder = exact_unc or find_column(frame.columns, ["unc", "path"], ["unc_path", "folder", "path", "unc"])
    team_1 = find_column(frame.columns, ["team", "1"], ["team 1", "team1"])
    team_2 = find_column(frame.columns, ["team", "2"], ["team 2", "team2"])
    gatekeeper_1 = find_column(frame.columns, ["gate", "keeper", "1"], ["primary", "gatekeeper 1"])
    gatekeeper_2 = find_column(frame.columns, ["gate", "keeper", "2"], ["secondary", "gatekeeper 2"])
    if not folder:
        raise ValueError("Could not find the required UNC_Path column in the source locations file")
    columns = list(frame.columns)

    def adjacent_name(column: Optional[str]) -> Optional[str]:
        if column and column in columns and columns.index(column) + 1 < len(columns):
            candidate = columns[columns.index(column) + 1]
            if candidate not in {folder, team_1, team_2, gatekeeper_1, gatekeeper_2}:
                return candidate
        return None

    gatekeeper_1_name = adjacent_name(gatekeeper_1)
    gatekeeper_2_name = adjacent_name(gatekeeper_2)
    sources: List[Source] = []
    seen: set[str] = set()
    for row_number, row in frame.iterrows():
        unc_path = normalize(row.get(folder))
        if not unc_path:
            continue
        if unc_path.startswith("\\\\"):
            normalized_path = unc_path.rstrip("\\/") + "\\"
        else:
            logging.warning("Source row %s is not a UNC path and will still be attempted: %s", row_number + 2, unc_path)
            normalized_path = os.path.normpath(unc_path)
        source_id = hashlib.sha256(normalized_path.lower().encode("utf-8", errors="replace")).hexdigest()[:16]
        if source_id in seen:
            logging.warning("Duplicate source path skipped: %s", normalized_path)
            continue
        seen.add(source_id)
        sources.append(
            Source(
                source_id=source_id,
                unc_path=normalized_path,
                gatekeeper_1=normalize(row.get(gatekeeper_1)) if gatekeeper_1 else "",
                gatekeeper_1_name=normalize(row.get(gatekeeper_1_name)) if gatekeeper_1_name else "",
                gatekeeper_2=normalize(row.get(gatekeeper_2)) if gatekeeper_2 else "",
                gatekeeper_2_name=normalize(row.get(gatekeeper_2_name)) if gatekeeper_2_name else "",
                team_1=normalize(row.get(team_1)) if team_1 else "",
                team_2=normalize(row.get(team_2)) if team_2 else "",
            )
        )
    if not sources:
        raise ValueError("No usable source locations were found")
    return sources


def classify_extension(extension: str) -> str:
    if extension in DOCUMENTED_OFFICE_EXTENSIONS:
        return "DocumentedOffice"
    if extension in OOXML_VARIANT_EXTENSIONS:
        return "OOXMLVariant"
    if extension in LEGACY_OFFICE_EXTENSIONS:
        return "LegacyOffice"
    if extension in SUPPORTED_STANDALONE_IMAGE_EXTENSIONS:
        return "StandaloneImage"
    if extension in PDF_EXTENSIONS:
        return "PDFDelegated"
    return "Other"


def file_identifier(path: str) -> str:
    return hashlib.sha256(os.path.normcase(os.path.abspath(path)).encode("utf-8", errors="replace")).hexdigest()[:24]


def safe_stat(path: str) -> os.stat_result:
    return os.stat(path, follow_symlinks=False)


def modified_iso(stat_result: os.stat_result) -> str:
    return dt.datetime.fromtimestamp(stat_result.st_mtime).isoformat(timespec="seconds")


def enumerator_process_main(source: Source, connection: Any, heartbeat: Any, batch_size: int = 250) -> None:
    """Enumerate one source in a killable child process.

    Every potentially blocking SMB operation (existence check, directory listing,
    entry type check, and stat) occurs in this process. The parent can terminate
    the process when its heartbeat stops advancing. Directory traversal is
    explicit instead of using os.walk so the heartbeat advances while a very
    large directory is yielding entries.
    """
    batch: List[Tuple[str, str, str, int, str, bool, str]] = []
    last_beat = 0.0
    last_progress_message = 0.0

    def beat(force: bool = False) -> None:
        nonlocal last_beat
        now = time.time()
        if force or now - last_beat >= 1.0:
            try:
                with heartbeat.get_lock():
                    heartbeat.value = now
            except Exception:
                heartbeat.value = now
            last_beat = now

    def send(message: Tuple[Any, ...]) -> None:
        beat(force=True)
        connection.send(message)
        beat(force=True)

    def flush() -> None:
        nonlocal batch
        if batch:
            send(("batch", batch))
            batch = []

    def report_error(path: str, error: BaseException) -> None:
        send(("error", path or "", type(error).__name__, str(error)))

    try:
        beat(force=True)
        try:
            os.stat(source.unc_path, follow_symlinks=False)
        except FileNotFoundError as exc:
            send(("source_not_found", str(exc)))
            return
        except PermissionError as exc:
            send(("source_access_denied", type(exc).__name__, str(exc)))
            return
        except OSError as exc:
            send(("source_access_error", type(exc).__name__, str(exc)))
            return

        pending_directories: List[str] = [source.unc_path]
        while pending_directories:
            directory = pending_directories.pop()
            beat(force=True)
            now = time.time()
            if now - last_progress_message >= 5.0:
                send(("progress", directory))
                last_progress_message = now
            try:
                with os.scandir(directory) as entries:
                    for entry in entries:
                        beat()
                        now = time.time()
                        if now - last_progress_message >= 5.0:
                            send(("progress", directory))
                            last_progress_message = now
                        try:
                            if entry.is_dir(follow_symlinks=False):
                                pending_directories.append(entry.path)
                                continue
                            if not entry.is_file(follow_symlinks=False):
                                continue
                        except OSError as exc:
                            report_error(entry.path, exc)
                            continue

                        path = entry.path
                        name = entry.name
                        extension = Path(name).suffix.lower()
                        category = classify_extension(extension)
                        modified = ""
                        try:
                            stat_result = entry.stat(follow_symlinks=False)
                            size = int(stat_result.st_size)
                            modified = modified_iso(stat_result)
                        except OSError as exc:
                            size = 0
                            report_error(path, exc)
                        is_candidate = category in {"DocumentedOffice", "OOXMLVariant", "StandaloneImage"}
                        try:
                            relative = os.path.relpath(path, source.unc_path)
                        except Exception:
                            relative = name
                        batch.append((path, extension, category, size, modified, is_candidate, relative))
                        if len(batch) >= max(int(batch_size), 1):
                            flush()
            except OSError as exc:
                report_error(directory, exc)
                continue

        flush()
        send(("complete",))
    except BaseException as exc:
        try:
            flush()
            send(("fatal", type(exc).__name__, str(exc), traceback.format_exc()))
        except Exception:
            pass
    finally:
        try:
            connection.close()
        except Exception:
            pass


def inspect_image_bytes(data: bytes, extension: str) -> Tuple[str, Optional[int], Optional[int], Optional[int], str]:
    """Return eligibility, width, height, frames, and notes for one image payload."""
    if len(data) >= MAX_IMAGE_BYTES:
        return "KnownIneligible", None, None, None, "Image payload is 50 MB or larger"
    try:
        with Image.open(io.BytesIO(data)) as image:
            width, height = image.size
            frames = int(getattr(image, "n_frames", 1) or 1)
            valid = MIN_IMAGE_DIMENSION <= width <= MAX_IMAGE_DIMENSION and MIN_IMAGE_DIMENSION <= height <= MAX_IMAGE_DIMENSION
            if valid:
                return "KnownEligible", int(width), int(height), frames, "Dimensions verified"
            return "KnownIneligible", int(width), int(height), frames, "Dimensions outside the documented OCR range"
    except Exception as exc:
        if extension in SUPPORTED_STANDALONE_IMAGE_EXTENSIONS:
            return "AssumedEligible", None, None, None, f"Supported extension; local decoder could not verify dimensions: {type(exc).__name__}"
        return "UnknownGraphic", None, None, None, f"Embedded graphic format is not explicitly documented: {type(exc).__name__}"


def inspect_standalone_image(candidate: Candidate, stat_result: os.stat_result, started: float) -> Tuple[FileResult, List[Tuple[str, int, str, str]]]:
    path = candidate.file_path
    extension = candidate.extension
    identifier = file_identifier(path)
    size = int(stat_result.st_size)
    common = dict(
        source_id=candidate.source.source_id,
        unc_path=candidate.source.unc_path,
        file_identifier=identifier,
        file_path=path,
        file_name=os.path.basename(path),
        relative_path=candidate.relative_path,
        extension=extension,
        file_category="StandaloneImage",
        support_status="DocumentedSupported",
        file_size_bytes=size,
        file_size_mb=round(size / 1024 / 1024, 4),
        modified_time=modified_iso(stat_result),
        embedded_media_parts=0,
        unique_embedded_images_in_document=0,
        duplicate_embedded_occurrences_in_document=0,
    )
    if size >= MAX_IMAGE_BYTES:
        return FileResult(
            **common,
            processing_status="KnownIneligible",
            transaction_confidence="High",
            measured_pages_or_images=0,
            gross_candidate_transactions=0,
            planning_transactions=0,
            known_eligible_items=0,
            assumed_eligible_items=0,
            unknown_graphics_items=0,
            known_ineligible_items=1,
            width_pixels=None,
            height_pixels=None,
            image_frames=None,
            dimension_status="FileTooLarge",
            exception_category="",
            raw_exception="",
            processing_seconds=round(time.perf_counter() - started, 4),
            notes="File is 50 MB or larger and outside the documented OCR image limit",
        ), []

    try:
        with Image.open(path) as image:
            width, height = image.size
            frames = int(getattr(image, "n_frames", 1) or 1)
            dimensions_valid = MIN_IMAGE_DIMENSION <= width <= MAX_IMAGE_DIMENSION and MIN_IMAGE_DIMENSION <= height <= MAX_IMAGE_DIMENSION
            if not dimensions_valid:
                transactions = 0
                status = "KnownIneligible"
                confidence = "High"
                eligible = 0
                ineligible = frames if extension in {".tif", ".tiff"} else 1
                notes = "Image dimensions are outside the documented OCR range"
                dimension_status = "OutsideRange"
            else:
                transactions = frames if extension in {".tif", ".tiff"} else 1
                status = "Measured"
                confidence = "High"
                eligible = transactions
                ineligible = 0
                notes = "TIFF frames/pages measured" if extension in {".tif", ".tiff"} else "Standalone image counts as one transaction"
                dimension_status = "VerifiedEligible"
            return FileResult(
                **common,
                processing_status=status,
                transaction_confidence=confidence,
                measured_pages_or_images=int(transactions),
                gross_candidate_transactions=int(transactions),
                planning_transactions=int(transactions),
                known_eligible_items=int(eligible),
                assumed_eligible_items=0,
                unknown_graphics_items=0,
                known_ineligible_items=int(ineligible),
                width_pixels=int(width),
                height_pixels=int(height),
                image_frames=int(frames),
                dimension_status=dimension_status,
                exception_category="",
                raw_exception="",
                processing_seconds=round(time.perf_counter() - started, 4),
                notes=notes,
            ), []
    except Exception as exc:
        # Microsoft documents many RAW formats that Pillow may not decode. Count one
        # transaction by extension unless this is TIFF, where page count is material.
        if extension not in {".tif", ".tiff"}:
            return FileResult(
                **common,
                processing_status="AssumedEligibleByExtension",
                transaction_confidence="Medium",
                measured_pages_or_images=1,
                gross_candidate_transactions=1,
                planning_transactions=1,
                known_eligible_items=0,
                assumed_eligible_items=1,
                unknown_graphics_items=0,
                known_ineligible_items=0,
                width_pixels=None,
                height_pixels=None,
                image_frames=None,
                dimension_status="NotLocallyVerified",
                exception_category="LocalDecoderUnavailable",
                raw_exception=f"{type(exc).__name__}: {exc}",
                processing_seconds=round(time.perf_counter() - started, 4),
                notes="Supported SharePoint image extension; estimated as one transaction because local dimensions could not be verified",
            ), []
        return FileResult(
            **common,
            processing_status="NeedsTIFFPageEstimate",
            transaction_confidence="Low",
            measured_pages_or_images=0,
            gross_candidate_transactions=0,
            planning_transactions=0,
            known_eligible_items=0,
            assumed_eligible_items=0,
            unknown_graphics_items=0,
            known_ineligible_items=0,
            width_pixels=None,
            height_pixels=None,
            image_frames=None,
            dimension_status="NotLocallyVerified",
            exception_category="TIFFPageCountUnavailable",
            raw_exception=f"{type(exc).__name__}: {exc}",
            processing_seconds=round(time.perf_counter() - started, 4),
            notes="TIFF is supported, but its page count requires cohort estimation",
        ), []


def inspect_office(candidate: Candidate, stat_result: os.stat_result, started: float) -> Tuple[FileResult, List[Tuple[str, int, str, str]]]:
    path = candidate.file_path
    extension = candidate.extension
    identifier = file_identifier(path)
    size = int(stat_result.st_size)
    documented = extension in DOCUMENTED_OFFICE_EXTENSIONS
    support_status = "DocumentedSupported" if documented else "UnverifiedOOXMLVariant"
    media_prefixes = OOXML_MEDIA_PREFIXES.get(extension, ())
    hash_items: List[Tuple[str, int, str, str]] = []
    widths: List[int] = []
    heights: List[int] = []
    known_eligible = 0
    assumed_eligible = 0
    unknown_graphics = 0
    known_ineligible = 0
    media_count = 0
    notes: List[str] = []
    try:
        with zipfile.ZipFile(path, "r") as archive:
            media_names = [
                name for name in archive.namelist()
                if not name.endswith("/") and any(name.lower().startswith(prefix) for prefix in media_prefixes)
            ]
            media_count = len(media_names)
            for name in media_names:
                data = archive.read(name)
                media_extension = Path(name).suffix.lower()
                image_hash = hashlib.sha256(data).hexdigest()
                eligibility, width, height, _frames, item_note = inspect_image_bytes(data, media_extension)
                hash_items.append((image_hash, len(data), media_extension, eligibility))
                if width is not None:
                    widths.append(width)
                if height is not None:
                    heights.append(height)
                if eligibility == "KnownEligible":
                    known_eligible += 1
                elif eligibility == "AssumedEligible":
                    assumed_eligible += 1
                elif eligibility == "UnknownGraphic":
                    unknown_graphics += 1
                else:
                    known_ineligible += 1
                if eligibility in {"UnknownGraphic", "KnownIneligible"} and len(notes) < 10:
                    notes.append(f"{name}: {item_note}")
        unique_planning_hashes = {
            image_hash for image_hash, _size, _ext, eligibility in hash_items
            if eligibility in {"KnownEligible", "AssumedEligible"}
        }
        eligible_occurrences = known_eligible + assumed_eligible
        gross_upper = eligible_occurrences + unknown_graphics
        duplicate_occurrences = max(eligible_occurrences - len(unique_planning_hashes), 0)
        processing_status = "Measured"
        confidence = "High" if unknown_graphics == 0 else "Medium"
        if not documented:
            confidence = "Low"
        if media_count == 0:
            confidence = "High" if documented else "Low"
        return FileResult(
            source_id=candidate.source.source_id,
            unc_path=candidate.source.unc_path,
            file_identifier=identifier,
            file_path=path,
            file_name=os.path.basename(path),
            relative_path=candidate.relative_path,
            extension=extension,
            file_category="DocumentedOffice" if documented else "OOXMLVariant",
            support_status=support_status,
            file_size_bytes=size,
            file_size_mb=round(size / 1024 / 1024, 4),
            modified_time=modified_iso(stat_result),
            processing_status=processing_status,
            transaction_confidence=confidence,
            measured_pages_or_images=media_count,
            gross_candidate_transactions=gross_upper,
            planning_transactions=len(unique_planning_hashes),
            known_eligible_items=known_eligible,
            assumed_eligible_items=assumed_eligible,
            unknown_graphics_items=unknown_graphics,
            known_ineligible_items=known_ineligible,
            embedded_media_parts=media_count,
            unique_embedded_images_in_document=len(unique_planning_hashes),
            duplicate_embedded_occurrences_in_document=duplicate_occurrences,
            width_pixels=max(widths) if widths else None,
            height_pixels=max(heights) if heights else None,
            image_frames=None,
            dimension_status="PerEmbeddedImage",
            exception_category="",
            raw_exception="",
            processing_seconds=round(time.perf_counter() - started, 4),
            notes="; ".join(notes) if notes else ("No embedded media found" if media_count == 0 else "Embedded images inspected from OOXML media parts"),
        ), hash_items
    except zipfile.BadZipFile as exc:
        return FileResult(
            source_id=candidate.source.source_id,
            unc_path=candidate.source.unc_path,
            file_identifier=identifier,
            file_path=path,
            file_name=os.path.basename(path),
            relative_path=candidate.relative_path,
            extension=extension,
            file_category="DocumentedOffice" if documented else "OOXMLVariant",
            support_status=support_status,
            file_size_bytes=size,
            file_size_mb=round(size / 1024 / 1024, 4),
            modified_time=modified_iso(stat_result),
            processing_status="Exception",
            transaction_confidence="None",
            measured_pages_or_images=0,
            gross_candidate_transactions=0,
            planning_transactions=0,
            known_eligible_items=0,
            assumed_eligible_items=0,
            unknown_graphics_items=0,
            known_ineligible_items=0,
            embedded_media_parts=0,
            unique_embedded_images_in_document=0,
            duplicate_embedded_occurrences_in_document=0,
            width_pixels=None,
            height_pixels=None,
            image_frames=None,
            dimension_status="Unavailable",
            exception_category="InvalidOfficePackage",
            raw_exception=f"{type(exc).__name__}: {exc}",
            processing_seconds=round(time.perf_counter() - started, 4),
            notes="File extension indicates OOXML, but the file is not a readable ZIP package",
        ), []
    except PermissionError as exc:
        category = "AccessDenied"
        error_text = f"{type(exc).__name__}: {exc}"
    except FileNotFoundError as exc:
        category = "MissingFile"
        error_text = f"{type(exc).__name__}: {exc}"
    except Exception as exc:
        category = "OfficeInspectionFailure"
        error_text = f"{type(exc).__name__}: {exc}"
    return FileResult(
        source_id=candidate.source.source_id,
        unc_path=candidate.source.unc_path,
        file_identifier=identifier,
        file_path=path,
        file_name=os.path.basename(path),
        relative_path=candidate.relative_path,
        extension=extension,
        file_category="DocumentedOffice" if documented else "OOXMLVariant",
        support_status=support_status,
        file_size_bytes=size,
        file_size_mb=round(size / 1024 / 1024, 4),
        modified_time=modified_iso(stat_result),
        processing_status="Exception",
        transaction_confidence="None",
        measured_pages_or_images=0,
        gross_candidate_transactions=0,
        planning_transactions=0,
        known_eligible_items=0,
        assumed_eligible_items=0,
        unknown_graphics_items=0,
        known_ineligible_items=0,
        embedded_media_parts=0,
        unique_embedded_images_in_document=0,
        duplicate_embedded_occurrences_in_document=0,
        width_pixels=None,
        height_pixels=None,
        image_frames=None,
        dimension_status="Unavailable",
        exception_category=category,
        raw_exception=error_text,
        processing_seconds=round(time.perf_counter() - started, 4),
        notes="Office package could not be inspected",
    ), []


def process_candidate(candidate: Candidate) -> Tuple[FileResult, List[Tuple[str, int, str, str]]]:
    started = time.perf_counter()
    category = "UnexpectedProcessingFailure"
    error_text = "Unknown processing failure"
    try:
        stat_result = safe_stat(candidate.file_path)
        if candidate.category == "StandaloneImage":
            return inspect_standalone_image(candidate, stat_result, started)
        return inspect_office(candidate, stat_result, started)
    except PermissionError as caught:
        category = "AccessDenied"
        error_text = f"{type(caught).__name__}: {caught}"
    except FileNotFoundError as caught:
        category = "MissingFile"
        error_text = f"{type(caught).__name__}: {caught}"
    except OSError as caught:
        category = "FileSystemError"
        error_text = f"{type(caught).__name__}: {caught}"
    except Exception as caught:
        category = "UnexpectedProcessingFailure"
        error_text = f"{type(caught).__name__}: {caught}"
    identifier = file_identifier(candidate.file_path)
    return FileResult(
        source_id=candidate.source.source_id,
        unc_path=candidate.source.unc_path,
        file_identifier=identifier,
        file_path=candidate.file_path,
        file_name=os.path.basename(candidate.file_path),
        relative_path=candidate.relative_path,
        extension=candidate.extension,
        file_category=candidate.category,
        support_status="Unknown",
        file_size_bytes=int(candidate.file_size_bytes or 0),
        file_size_mb=round(int(candidate.file_size_bytes or 0) / 1024 / 1024, 4),
        modified_time=candidate.modified_time,
        processing_status="Exception",
        transaction_confidence="None",
        measured_pages_or_images=0,
        gross_candidate_transactions=0,
        planning_transactions=0,
        known_eligible_items=0,
        assumed_eligible_items=0,
        unknown_graphics_items=0,
        known_ineligible_items=0,
        embedded_media_parts=0,
        unique_embedded_images_in_document=0,
        duplicate_embedded_occurrences_in_document=0,
        width_pixels=None,
        height_pixels=None,
        image_frames=None,
        dimension_status="Unavailable",
        exception_category=category,
        raw_exception=error_text,
        processing_seconds=round(time.perf_counter() - started, 4),
        notes="Candidate file could not be accessed or inspected",
    ), []


def processor_process_main(worker_number: int, connection: Any) -> None:
    """Long-lived isolated processor. The parent can terminate this process if SMB I/O hangs."""
    try:
        while True:
            message = connection.recv()
            if not message or message[0] == "stop":
                return
            _, task_id, attempt, candidate = message
            try:
                result, hash_items = process_candidate(candidate)
                connection.send(("result", task_id, attempt, result, hash_items))
            except BaseException as caught:
                connection.send(
                    (
                        "error",
                        task_id,
                        attempt,
                        type(caught).__name__,
                        str(caught),
                        traceback.format_exc(),
                    )
                )
    except (EOFError, BrokenPipeError, OSError):
        return
    finally:
        try:
            connection.close()
        except Exception:
            pass


def scan_sources(
    sources: Sequence[Source],
    args: argparse.Namespace,
    counters: Counters,
    dedup_store: DedupStore,
) -> Tuple[List[FileResult], List[ExceptionRecord], List[Dict[str, Any]], pd.DataFrame, pd.DataFrame, float]:
    """Enumerate and inspect files in supervised child processes.

    V1.2.1 isolates both directory traversal and file inspection from the parent
    process. A blocked SMB enumeration or file read can be terminated, retried,
    and recorded without freezing the entire scan.
    """
    candidate_queue: queue.Queue[Candidate] = queue.Queue(maxsize=args.queue_size)
    source_queue: queue.Queue[Source] = queue.Queue()
    for source in sources:
        source_queue.put(source)

    results: List[FileResult] = []
    exceptions: List[ExceptionRecord] = []
    source_errors: List[Dict[str, Any]] = []
    results_lock = threading.Lock()
    seen_paths: set[str] = set()
    seen_lock = threading.Lock()
    stop_event = threading.Event()
    pipeline_rows: List[Dict[str, Any]] = []
    pipeline_start = time.perf_counter()
    source_stats_lock = threading.Lock()
    source_stats: Dict[str, Dict[str, Any]] = {
        source.source_id: {
            "SourceId": source.source_id,
            "UNCPath": source.unc_path,
            "EnumerationStatus": "Pending",
            "EnumerationStarted": "",
            "EnumerationCompleted": "",
            "EnumerationAttempts": 0,
            "EnumerationTimeouts": 0,
            "EnumerationRetries": 0,
            "EnumerationProcessFailures": 0,
            "EnumerationErrors": 0,
            "LastEnumerationError": "",
            "FilesEnumerated": 0,
            "BytesEnumerated": 0,
            "CandidatesDiscovered": 0,
        }
        for source in sources
    }
    ctx = mp.get_context("spawn")
    enum_runtime_lock = threading.Lock()
    enum_runtime: Dict[str, Dict[str, Any]] = {}
    enum_circuit_lock = threading.Lock()
    enum_timeout_events: collections.deque[float] = collections.deque()
    enum_circuit_open_until = [0.0]

    def canonical(path: str) -> str:
        return os.path.normcase(os.path.abspath(path))

    def record_enumeration_error(
        source: Source,
        path: str,
        exception_type: str,
        raw_exception: str,
    ) -> None:
        with results_lock:
            source_errors.append(
                {
                    "SourceId": source.source_id,
                    "UNCPath": source.unc_path,
                    "Path": path or "",
                    "ExceptionType": exception_type,
                    "RawException": raw_exception,
                }
            )
        with source_stats_lock:
            stats = source_stats[source.source_id]
            stats["EnumerationErrors"] += 1
            stats["LastEnumerationError"] = f"{exception_type}: {raw_exception}"

    def note_enumeration_timeout() -> None:
        now = time.time()
        counters.record_enumeration_timeout()
        with enum_circuit_lock:
            while enum_timeout_events and now - enum_timeout_events[0] > args.enumeration_circuit_breaker_window_seconds:
                enum_timeout_events.popleft()
            enum_timeout_events.append(now)
            threshold = args.enumeration_circuit_breaker_timeouts or max(1, math.ceil(args.max_enumerators / 2))
            if len(enum_timeout_events) >= threshold and enum_circuit_open_until[0] <= now:
                enum_circuit_open_until[0] = now + args.enumeration_circuit_breaker_cooldown_seconds
                counters.record_enumeration_circuit_breaker_trip()
                logging.warning(
                    "Enumeration circuit breaker opened for %.1f seconds after %s timeouts within %.1f seconds",
                    args.enumeration_circuit_breaker_cooldown_seconds,
                    len(enum_timeout_events),
                    args.enumeration_circuit_breaker_window_seconds,
                )

    def wait_for_enumeration_circuit() -> None:
        while True:
            with enum_circuit_lock:
                remaining = enum_circuit_open_until[0] - time.time()
            if remaining <= 0:
                return
            stop_event.wait(min(remaining, 1.0))

    def consume_enumeration_batch(source: Source, batch: Sequence[Tuple[str, str, str, int, str, bool, str]], attempt: int) -> None:
        for path, extension, category, size, modified, is_candidate, relative in batch:
            normalized = canonical(path)
            with seen_lock:
                if normalized in seen_paths:
                    if attempt == 0:
                        with counters.lock:
                            counters.overlapping_source_duplicates += 1
                    continue
                seen_paths.add(normalized)
            counters.record_file(extension, size, category, is_candidate)
            with source_stats_lock:
                stats = source_stats[source.source_id]
                stats["FilesEnumerated"] += 1
                stats["BytesEnumerated"] += max(int(size), 0)
                if is_candidate:
                    stats["CandidatesDiscovered"] += 1
            if not is_candidate:
                continue
            candidate_queue.put(
                Candidate(
                    source=source,
                    file_path=path,
                    relative_path=relative,
                    extension=extension,
                    category=category,
                    file_size_bytes=int(size),
                    modified_time=modified,
                )
            )

    def enumerate_worker() -> None:
        while True:
            try:
                source = source_queue.get_nowait()
            except queue.Empty:
                return

            with counters.lock:
                counters.sources_active += 1
            source_found = True
            source_access_denied = False
            completed = False
            final_status = "EnumerationFailed"
            attempt = 0
            try:
                with source_stats_lock:
                    source_stats[source.source_id]["EnumerationStatus"] = "Enumerating"
                    source_stats[source.source_id]["EnumerationStarted"] = dt.datetime.now().isoformat(timespec="seconds")

                while attempt <= args.max_enumeration_retries and not completed:
                    wait_for_enumeration_circuit()
                    with source_stats_lock:
                        source_stats[source.source_id]["EnumerationAttempts"] += 1
                    parent_conn, child_conn = ctx.Pipe(duplex=False)
                    heartbeat = ctx.Value("d", time.time())
                    process = ctx.Process(
                        target=enumerator_process_main,
                        args=(source, child_conn, heartbeat, args.enumeration_batch_size),
                        name=f"EnumProc-{source.source_id[:8]}-A{attempt + 1}",
                    )
                    logging.info(
                        "Enumerating %s (attempt %s/%s)",
                        source.unc_path,
                        attempt + 1,
                        args.max_enumeration_retries + 1,
                    )
                    process.start()
                    child_conn.close()
                    current_path = source.unc_path
                    with enum_runtime_lock:
                        enum_runtime[source.source_id] = {
                            "process": process,
                            "heartbeat": heartbeat,
                            "started": time.time(),
                            "path": current_path,
                        }

                    attempt_completed = False
                    retryable_failure = False
                    failure_type = ""
                    failure_message = ""
                    fatal_traceback = ""
                    exit_grace_started: Optional[float] = None

                    try:
                        while True:
                            if parent_conn.poll(1.0):
                                message = parent_conn.recv()
                                kind = message[0]
                                if kind == "batch":
                                    consume_enumeration_batch(source, message[1], attempt)
                                elif kind == "progress":
                                    current_path = message[1] or source.unc_path
                                    with enum_runtime_lock:
                                        if source.source_id in enum_runtime:
                                            enum_runtime[source.source_id]["path"] = current_path
                                elif kind == "error":
                                    record_enumeration_error(source, message[1], message[2], message[3])
                                elif kind == "source_not_found":
                                    source_found = False
                                    failure_type = "SourceNotFound"
                                    failure_message = message[1]
                                    break
                                elif kind == "source_access_denied":
                                    source_access_denied = True
                                    failure_type = "SourceAccessDenied"
                                    failure_message = f"{message[1]}: {message[2]}"
                                    break
                                elif kind == "source_access_error":
                                    failure_type = message[1]
                                    failure_message = message[2]
                                    retryable_failure = True
                                    break
                                elif kind == "fatal":
                                    failure_type = message[1]
                                    failure_message = message[2]
                                    fatal_traceback = message[3]
                                    retryable_failure = True
                                    break
                                elif kind == "complete":
                                    attempt_completed = True
                                    completed = True
                                    final_status = "Completed"
                                    break

                            heartbeat_age = max(time.time() - float(heartbeat.value), 0.0)
                            if heartbeat_age >= args.enumeration_timeout_seconds:
                                failure_type = "EnumerationTimeout"
                                failure_message = (
                                    f"No enumeration heartbeat for {heartbeat_age:.1f} seconds; "
                                    f"last_path_id={file_identifier(current_path)}"
                                )
                                retryable_failure = True
                                note_enumeration_timeout()
                                with source_stats_lock:
                                    source_stats[source.source_id]["EnumerationTimeouts"] += 1
                                logging.error(
                                    "Enumeration timeout source_id=%s path_id=%s heartbeat_age_s=%.1f; terminating process",
                                    source.source_id,
                                    file_identifier(current_path),
                                    heartbeat_age,
                                )
                                break

                            if not process.is_alive():
                                if exit_grace_started is None:
                                    exit_grace_started = time.time()
                                elif time.time() - exit_grace_started >= 2.0:
                                    if not attempt_completed:
                                        failure_type = "EnumerationProcessExited"
                                        failure_message = f"Enumerator process exited with code {process.exitcode}"
                                        retryable_failure = True
                                        counters.record_enumeration_process_failure()
                                        with source_stats_lock:
                                            source_stats[source.source_id]["EnumerationProcessFailures"] += 1
                                    break
                            else:
                                exit_grace_started = None
                    except (EOFError, BrokenPipeError, OSError) as exc:
                        failure_type = "EnumerationProcessCommunicationFailure"
                        failure_message = f"{type(exc).__name__}: {exc}"
                        retryable_failure = True
                        counters.record_enumeration_process_failure()
                        with source_stats_lock:
                            source_stats[source.source_id]["EnumerationProcessFailures"] += 1
                    finally:
                        with enum_runtime_lock:
                            enum_runtime.pop(source.source_id, None)
                        try:
                            parent_conn.close()
                        except Exception:
                            pass
                        if process.is_alive():
                            process.terminate()
                        process.join(timeout=10)
                        if process.is_alive():
                            try:
                                process.kill()
                            except Exception:
                                pass
                            process.join(timeout=5)
                        try:
                            process.close()
                        except Exception:
                            pass

                    if completed:
                        break

                    if failure_type:
                        record_enumeration_error(
                            source,
                            current_path,
                            failure_type,
                            failure_message + (f" | {fatal_traceback}" if fatal_traceback else ""),
                        )

                    if source_found and retryable_failure and attempt < args.max_enumeration_retries:
                        attempt += 1
                        counters.record_enumeration_retry()
                        with source_stats_lock:
                            source_stats[source.source_id]["EnumerationRetries"] += 1
                            source_stats[source.source_id]["EnumerationStatus"] = "RetryPending"
                        logging.warning(
                            "Retrying enumeration source_id=%s after %.1f seconds because of %s",
                            source.source_id,
                            args.enumeration_retry_delay_seconds,
                            failure_type or "enumeration failure",
                        )
                        stop_event.wait(args.enumeration_retry_delay_seconds)
                        with source_stats_lock:
                            source_stats[source.source_id]["EnumerationStatus"] = "Enumerating"
                        continue
                    break

                with source_stats_lock:
                    stats = source_stats[source.source_id]
                    if completed:
                        final_status = "CompletedWithErrors" if stats["EnumerationErrors"] else "Completed"
                    elif not source_found:
                        final_status = "SourceNotFound"
                    elif source_access_denied:
                        final_status = "SourceAccessDenied"
                    elif stats["EnumerationTimeouts"]:
                        final_status = "EnumerationTimedOut"
                    else:
                        final_status = "EnumerationFailed"
                    stats["EnumerationStatus"] = final_status
            except BaseException as exc:
                counters.record_enumeration_process_failure()
                record_enumeration_error(
                    source,
                    source.unc_path,
                    "EnumeratorSupervisorFailure",
                    f"{type(exc).__name__}: {exc} | {traceback.format_exc()}",
                )
                logging.exception("Enumerator supervisor failed for source_id=%s", source.source_id)
                with source_stats_lock:
                    source_stats[source.source_id]["EnumerationStatus"] = "EnumerationFailed"
            finally:
                with counters.lock:
                    counters.sources_active = max(counters.sources_active - 1, 0)
                    counters.sources_completed += 1
                with source_stats_lock:
                    source_stats[source.source_id]["EnumerationCompleted"] = dt.datetime.now().isoformat(timespec="seconds")
                source_queue.task_done()

    def make_failure_result(
        candidate: Candidate,
        category: str,
        raw_exception: str,
        processing_seconds: float,
        notes: str,
    ) -> FileResult:
        return FileResult(
            source_id=candidate.source.source_id,
            unc_path=candidate.source.unc_path,
            file_identifier=file_identifier(candidate.file_path),
            file_path=candidate.file_path,
            file_name=os.path.basename(candidate.file_path),
            relative_path=candidate.relative_path,
            extension=candidate.extension,
            file_category=candidate.category,
            support_status="Unknown",
            file_size_bytes=int(candidate.file_size_bytes or 0),
            file_size_mb=round(int(candidate.file_size_bytes or 0) / 1024 / 1024, 4),
            modified_time=candidate.modified_time,
            processing_status="Exception",
            transaction_confidence="None",
            measured_pages_or_images=0,
            gross_candidate_transactions=0,
            planning_transactions=0,
            known_eligible_items=0,
            assumed_eligible_items=0,
            unknown_graphics_items=0,
            known_ineligible_items=0,
            embedded_media_parts=0,
            unique_embedded_images_in_document=0,
            duplicate_embedded_occurrences_in_document=0,
            width_pixels=None,
            height_pixels=None,
            image_frames=None,
            dimension_status="Unavailable",
            exception_category=category,
            raw_exception=raw_exception,
            processing_seconds=round(processing_seconds, 4),
            notes=notes,
        )

    def append_result(result: FileResult) -> None:
        with results_lock:
            results.append(result)
            if result.processing_status == "Exception" or result.exception_category:
                exceptions.append(
                    ExceptionRecord(
                        source_id=result.source_id,
                        unc_path=result.unc_path,
                        file_identifier=result.file_identifier,
                        file_path=result.file_path,
                        file_name=result.file_name,
                        extension=result.extension,
                        exception_category=result.exception_category,
                        exception_type=result.exception_category or "ProcessingException",
                        raw_exception=result.raw_exception,
                    )
                )

    def persist_result(result: FileResult, hash_items: Sequence[Tuple[str, int, str, str]]) -> None:
        if hash_items:
            dedup_ok, dedup_error = dedup_store.add_document(
                hash_items,
                documented=result.file_category == "DocumentedOffice",
                source_id=result.source_id,
                file_identifier=result.file_identifier,
            )
            if not dedup_ok:
                store_failures = int(dedup_store.status().get("write_failures", 0))
                recorded_failures = int(counters.snapshot().get("dedup_write_failures", 0))
                if store_failures > recorded_failures:
                    counters.record_dedup_write_failure()
                result.notes = f"{result.notes}; corpus deduplication write unavailable: {dedup_error}".strip("; ")
                with results_lock:
                    exceptions.append(
                        ExceptionRecord(
                            source_id=result.source_id,
                            unc_path=result.unc_path,
                            file_identifier=result.file_identifier,
                            file_path=result.file_path,
                            file_name=result.file_name,
                            extension=result.extension,
                            exception_category="DedupStoreWriteFailure",
                            exception_type="DedupStoreWriteFailure",
                            raw_exception=dedup_error,
                        )
                    )
                logging.error(
                    "Embedded-image deduplication write failed for file_id=%s; continuing with per-document counts: %s",
                    result.file_identifier,
                    dedup_error,
                )
        append_result(result)
        counters.record_processed()

    enumerators = [
        threading.Thread(target=enumerate_worker, name=f"Enum-{i+1}", daemon=True)
        for i in range(min(args.max_enumerators, max(len(sources), 1)))
    ]
    for thread in enumerators:
        thread.start()

    workers: Dict[int, Dict[str, Any]] = {}
    worker_sequence = 0
    restart_count = 0
    retry_heap: List[Tuple[float, int, Candidate, int, str]] = []
    retry_sequence = 0
    task_sequence = 0
    timeout_events: collections.deque[float] = collections.deque()
    circuit_open_until = 0.0

    def start_worker(restarted: bool = False) -> bool:
        nonlocal worker_sequence, restart_count
        if restarted:
            if restart_count >= args.max_processor_restarts:
                return False
            restart_count += 1
            with counters.lock:
                counters.processor_restarts += 1
        worker_sequence += 1
        parent_conn, child_conn = ctx.Pipe(duplex=True)
        process = ctx.Process(
            target=processor_process_main,
            args=(worker_sequence, child_conn),
            name=f"Proc-{worker_sequence}",
            daemon=True,
        )
        process.start()
        child_conn.close()
        workers[worker_sequence] = {
            "process": process,
            "connection": parent_conn,
            "task": None,
        }
        return True

    def close_worker(worker_id: int, terminate: bool) -> Optional[Dict[str, Any]]:
        slot = workers.pop(worker_id, None)
        if not slot:
            return None
        process = slot["process"]
        connection = slot["connection"]
        try:
            if terminate and process.is_alive():
                process.terminate()
            process.join(timeout=5)
            if process.is_alive():
                process.kill()
                process.join(timeout=5)
        except Exception:
            pass
        try:
            connection.close()
        except Exception:
            pass
        return slot

    def defer_candidate(candidate: Candidate, attempt: int, ready_time: float, reason: str) -> None:
        nonlocal retry_sequence
        retry_sequence += 1
        heapq.heappush(retry_heap, (ready_time, retry_sequence, candidate, attempt, reason))

    def handle_attempt_failure(
        candidate: Candidate,
        attempt: int,
        category: str,
        message: str,
        elapsed: float,
        retryable: bool,
    ) -> None:
        if retryable and attempt <= args.max_file_retries:
            counters.record_processing_retry()
            defer_candidate(candidate, attempt + 1, time.perf_counter() + args.retry_delay_seconds, category)
            logging.warning(
                "%s for file_id=%s source_id=%s extension=%s after %.1f seconds; deferred retry %s/%s",
                category,
                file_identifier(candidate.file_path),
                candidate.source.source_id,
                candidate.extension,
                elapsed,
                attempt,
                args.max_file_retries,
            )
            return
        result = make_failure_result(
            candidate,
            category,
            message,
            elapsed,
            "File inspection did not complete within the bounded SMB/read policy; cost estimation will use the exception cohort",
        )
        append_result(result)
        counters.record_processed()

    for _ in range(args.max_processors):
        start_worker(restarted=False)

    last_log = 0.0
    last_stall_warning = 0.0

    while True:
        now = time.perf_counter()

        # Receive completed work before considering timeouts, avoiding a race with a result already waiting in the pipe.
        for worker_id in list(workers):
            slot = workers.get(worker_id)
            if not slot:
                continue
            connection = slot["connection"]
            try:
                while connection.poll():
                    message = connection.recv()
                    task = slot.get("task")
                    if not task:
                        logging.error("Worker %s returned a result without an assigned task", worker_id)
                        continue
                    kind = message[0]
                    task_id = message[1]
                    if task_id != task["task_id"]:
                        logging.error("Worker %s returned mismatched task %s (expected %s)", worker_id, task_id, task["task_id"])
                        continue
                    slot["task"] = None
                    if kind == "result":
                        _kind, _task_id, _attempt, result, hash_items = message
                        try:
                            persist_result(result, hash_items)
                        except BaseException as caught:
                            counters.record_processor_item_failure()
                            logging.exception(
                                "Parent result-persistence stage failed for file_id=%s; recording an exception and continuing",
                                file_identifier(task["candidate"].file_path),
                            )
                            append_result(
                                make_failure_result(
                                    task["candidate"],
                                    "ResultPersistenceFailure",
                                    f"{type(caught).__name__}: {caught}",
                                    now - task["started"],
                                    "The file was inspected, but its result could not be persisted; the exception cohort will estimate cost",
                                )
                            )
                            counters.record_processed()
                    else:
                        _kind, _task_id, _attempt, error_type, error_text, error_traceback = message
                        counters.record_processor_item_failure()
                        logging.error(
                            "Processor %s failed file_id=%s: %s: %s\n%s",
                            worker_id,
                            file_identifier(task["candidate"].file_path),
                            error_type,
                            error_text,
                            error_traceback,
                        )
                        handle_attempt_failure(
                            task["candidate"],
                            task["attempt"],
                            "ProcessorUnhandledFailure",
                            f"{error_type}: {error_text}",
                            now - task["started"],
                            retryable=True,
                        )
            except (EOFError, BrokenPipeError, OSError):
                pass

        # Detect dead workers and recover their assigned candidates.
        for worker_id in list(workers):
            slot = workers.get(worker_id)
            if slot and not slot["process"].is_alive():
                task = slot.get("task")
                close_worker(worker_id, terminate=False)
                with counters.lock:
                    counters.processor_thread_failures += 1
                if task:
                    handle_attempt_failure(
                        task["candidate"],
                        task["attempt"],
                        "ProcessorProcessExit",
                        f"Processor process exited with code {slot['process'].exitcode}",
                        now - task["started"],
                        retryable=True,
                    )
                if circuit_open_until <= now:
                    start_worker(restarted=True)

        # Terminate individual processes that are blocked beyond the hard file timeout.
        timed_out_ids: List[int] = []
        for worker_id, slot in list(workers.items()):
            task = slot.get("task")
            if task and now - task["started"] >= args.file_timeout_seconds:
                timed_out_ids.append(worker_id)
        for worker_id in timed_out_ids:
            slot = workers.get(worker_id)
            if not slot:
                continue
            task = slot["task"]
            elapsed = now - task["started"]
            close_worker(worker_id, terminate=True)
            counters.record_processing_timeout()
            timeout_events.append(now)
            handle_attempt_failure(
                task["candidate"],
                task["attempt"],
                "SMBReadTimeout",
                f"File inspection exceeded the configured {args.file_timeout_seconds:.0f}-second timeout",
                elapsed,
                retryable=True,
            )
            if circuit_open_until <= now:
                start_worker(restarted=True)

        while timeout_events and now - timeout_events[0] > args.circuit_breaker_window_seconds:
            timeout_events.popleft()
        trip_threshold = args.circuit_breaker_timeouts or max(2, math.ceil(args.max_processors / 2))
        if len(timeout_events) >= trip_threshold and circuit_open_until <= now:
            circuit_open_until = now + args.circuit_breaker_cooldown_seconds
            counters.record_circuit_breaker_trip()
            logging.error(
                "SMB circuit breaker opened after %s processor timeouts within %.0f seconds. Pausing all processing for %.0f seconds and recycling workers.",
                len(timeout_events),
                args.circuit_breaker_window_seconds,
                args.circuit_breaker_cooldown_seconds,
            )
            for worker_id in list(workers):
                slot = workers.get(worker_id)
                if not slot:
                    continue
                task = slot.get("task")
                close_worker(worker_id, terminate=True)
                if task:
                    defer_candidate(task["candidate"], task["attempt"], circuit_open_until, "CircuitBreakerRecycle")
            timeout_events.clear()

        if circuit_open_until and now >= circuit_open_until and not workers:
            logging.warning("SMB circuit breaker cooldown ended; restarting %s processor processes", args.max_processors)
            circuit_open_until = 0.0
            for _ in range(args.max_processors):
                if not start_worker(restarted=True):
                    break

        # Dispatch ready retries first, then newly enumerated candidates.
        if circuit_open_until <= now:
            for worker_id, slot in list(workers.items()):
                if slot.get("task") is not None or not slot["process"].is_alive():
                    continue
                candidate: Optional[Candidate] = None
                attempt = 1
                reason = "Initial"
                if retry_heap and retry_heap[0][0] <= now:
                    _ready, _seq, candidate, attempt, reason = heapq.heappop(retry_heap)
                else:
                    try:
                        candidate = candidate_queue.get_nowait()
                    except queue.Empty:
                        candidate = None
                if candidate is None:
                    continue
                task_sequence += 1
                slot["task"] = {
                    "task_id": task_sequence,
                    "candidate": candidate,
                    "attempt": attempt,
                    "started": now,
                    "reason": reason,
                }
                try:
                    slot["connection"].send(("task", task_sequence, attempt, candidate))
                except (BrokenPipeError, EOFError, OSError) as caught:
                    slot["task"] = None
                    close_worker(worker_id, terminate=True)
                    handle_attempt_failure(
                        candidate,
                        attempt,
                        "ProcessorDispatchFailure",
                        f"{type(caught).__name__}: {caught}",
                        0.0,
                        retryable=True,
                    )
                    start_worker(restarted=True)

        alive_enumerators = any(thread.is_alive() for thread in enumerators)
        with enum_runtime_lock:
            enum_slots = list(enum_runtime.items())
        enum_alive = sum(1 for _source_id, slot in enum_slots if slot["process"].is_alive())
        enum_oldest_source = ""
        enum_oldest_path_id = ""
        enum_oldest_seconds = 0.0
        for source_id, slot in enum_slots:
            heartbeat_age = max(time.time() - float(slot["heartbeat"].value), 0.0)
            if heartbeat_age >= enum_oldest_seconds:
                enum_oldest_seconds = heartbeat_age
                enum_oldest_source = source_id
                enum_oldest_path_id = file_identifier(slot.get("path") or source_id)
        counters.set_enumerator_runtime(
            alive=enum_alive,
            oldest_seconds=enum_oldest_seconds,
            oldest_source_id=enum_oldest_source,
            oldest_path_identifier=enum_oldest_path_id,
        )
        snap = counters.snapshot()
        outstanding = max(int(snap["candidates_discovered"]) - int(snap["candidates_processed"]), 0)
        inflight_slots = [slot for slot in workers.values() if slot.get("task")]
        oldest_task = max(inflight_slots, key=lambda slot: now - slot["task"]["started"], default=None)
        oldest_seconds = now - oldest_task["task"]["started"] if oldest_task else 0.0
        oldest_candidate = oldest_task["task"]["candidate"] if oldest_task else None
        queue_depth = candidate_queue.qsize()
        counters.set_processor_runtime(
            alive=sum(1 for slot in workers.values() if slot["process"].is_alive()),
            inflight=len(inflight_slots),
            queue_depth=queue_depth,
            queue_capacity=candidate_queue.maxsize,
            deferred_retries=len(retry_heap),
            outstanding=outstanding,
            oldest_seconds=oldest_seconds,
            oldest_identifier=file_identifier(oldest_candidate.file_path) if oldest_candidate else "",
            oldest_source_id=oldest_candidate.source.source_id if oldest_candidate else "",
            oldest_extension=oldest_candidate.extension if oldest_candidate else "",
        )
        snap = counters.snapshot()

        if now - last_log >= args.log_sample_seconds:
            snap = counters.snapshot()
            elapsed = now - pipeline_start
            last_processed = snap.get("last_processed_time")
            seconds_since_last = round(now - last_processed, 1) if last_processed else round(elapsed, 1)
            row = {
                "Timestamp": dt.datetime.now().isoformat(timespec="seconds"),
                "SecondsSinceStart": round(elapsed, 2),
                "QueueDepth": queue_depth,
                "QueueCapacity": candidate_queue.maxsize,
                "QueueUtilizationPct": round(queue_depth / candidate_queue.maxsize * 100, 2) if candidate_queue.maxsize else 0,
                "QueueDepthPeak": snap["queue_peak"],
                "DeferredRetries": len(retry_heap),
                "OutstandingCandidates": outstanding,
                "EnumeratorsConfigured": len(enumerators),
                "EnumeratorProcessesAlive": snap["enumerator_processes_alive"],
                "EnumeratorsActive": snap["sources_active"],
                "EnumerationTimeouts": snap["enumeration_timeouts"],
                "EnumerationRetries": snap["enumeration_retries"],
                "EnumerationProcessFailures": snap["enumeration_process_failures"],
                "EnumerationCircuitBreakerTrips": snap["enumeration_circuit_breaker_trips"],
                "OldestEnumerationHeartbeatAgeSeconds": round(float(snap["oldest_enumeration_seconds"]), 1),
                "OldestEnumerationSourceId": snap["oldest_enumeration_source_id"],
                "OldestEnumerationPathIdentifier": snap["oldest_enumeration_path_identifier"],
                "EnumerationCircuitBreakerOpen": bool(enum_circuit_open_until[0] > time.time()),
                "ProcessorsConfigured": args.max_processors,
                "ProcessorsAlive": snap["processor_threads_alive"],
                "ProcessorsInFlight": snap["processing_inflight"],
                "ProcessorUnhandledItemFailures": snap["processor_unhandled_item_failures"],
                "ProcessorProcessFailures": snap["processor_thread_failures"],
                "ProcessorRestarts": snap["processor_restarts"],
                "ProcessingTimeouts": snap["processing_timeouts"],
                "ProcessingRetries": snap["processing_retries"],
                "CircuitBreakerTrips": snap["circuit_breaker_trips"],
                "DedupWriteFailures": snap["dedup_write_failures"],
                "SecondsSinceLastProcessed": seconds_since_last,
                "OldestInFlightSeconds": round(oldest_seconds, 1),
                "OldestInFlightFileIdentifier": snap["oldest_inflight_file_identifier"],
                "OldestInFlightSourceId": snap["oldest_inflight_source_id"],
                "OldestInFlightExtension": snap["oldest_inflight_extension"],
                "CircuitBreakerOpen": bool(circuit_open_until > now),
                "CircuitBreakerSecondsRemaining": round(max(circuit_open_until - now, 0), 1),
                "SourcesCompleted": snap["sources_completed"],
                "SourcesTotal": len(sources),
                "FilesEnumerated": snap["total_files"],
                "CandidateFilesDiscovered": snap["candidates_discovered"],
                "CandidateFilesProcessed": snap["candidates_processed"],
            }
            pipeline_rows.append(row)
            logging.info(
                "Pipeline sample queue=%s/%s deferred=%s outstanding=%s enumerators_active=%s enum_processes_alive=%s enum_oldest_heartbeat_s=%.1f enum_timeouts=%s enum_retries=%s processors_alive=%s processors_inflight=%s oldest_inflight_s=%.1f sources=%s/%s files=%s candidates=%s processed=%s timeouts=%s retries=%s circuit_trips=%s last_progress_s=%s",
                queue_depth,
                candidate_queue.maxsize,
                len(retry_heap),
                outstanding,
                snap["sources_active"],
                snap["enumerator_processes_alive"],
                snap["oldest_enumeration_seconds"],
                snap["enumeration_timeouts"],
                snap["enumeration_retries"],
                snap["processor_threads_alive"],
                snap["processing_inflight"],
                oldest_seconds,
                snap["sources_completed"],
                len(sources),
                snap["total_files"],
                snap["candidates_discovered"],
                snap["candidates_processed"],
                snap["processing_timeouts"],
                snap["processing_retries"],
                snap["circuit_breaker_trips"],
                seconds_since_last,
            )
            last_log = now

        last_processed = snap.get("last_processed_time")
        stalled_for = now - last_processed if last_processed else now - pipeline_start
        if outstanding > 0 and stalled_for >= args.stall_warning_seconds and now - last_stall_warning >= args.stall_warning_seconds:
            logging.warning(
                "No candidate has completed for %.1f seconds with %s outstanding; queue=%s deferred=%s processors_alive=%s processors_inflight=%s oldest_file_id=%s oldest_source_id=%s oldest_extension=%s oldest_inflight_s=%.1f circuit_open=%s",
                stalled_for,
                outstanding,
                queue_depth,
                len(retry_heap),
                snap["processor_threads_alive"],
                snap["processing_inflight"],
                snap["oldest_inflight_file_identifier"],
                snap["oldest_inflight_source_id"],
                snap["oldest_inflight_extension"],
                oldest_seconds,
                circuit_open_until > now,
            )
            last_stall_warning = now

        if not alive_enumerators and outstanding == 0:
            break
        if outstanding > 0 and not workers and circuit_open_until <= now:
            if restart_count >= args.max_processor_restarts:
                raise RuntimeError("No processor processes remain and the configured restart limit has been reached")
            for _ in range(args.max_processors):
                if not start_worker(restarted=True):
                    break
        time.sleep(0.1)

    for thread in enumerators:
        thread.join()
    for worker_id, slot in list(workers.items()):
        try:
            if slot["process"].is_alive():
                slot["connection"].send(("stop",))
        except Exception:
            pass
    for worker_id in list(workers):
        close_worker(worker_id, terminate=False)
    counters.set_processor_runtime(
        alive=0, inflight=0, queue_depth=0, queue_capacity=candidate_queue.maxsize,
        deferred_retries=0, outstanding=0,
    )
    counters.set_enumerator_runtime(alive=0)

    snap = counters.snapshot()
    pipeline_rows.append(
        {
            "Timestamp": dt.datetime.now().isoformat(timespec="seconds"),
            "SecondsSinceStart": round(time.perf_counter() - pipeline_start, 2),
            "QueueDepth": 0,
            "QueueCapacity": candidate_queue.maxsize,
            "QueueUtilizationPct": 0,
            "QueueDepthPeak": snap["queue_peak"],
            "DeferredRetries": 0,
            "OutstandingCandidates": 0,
            "EnumeratorsConfigured": len(enumerators),
            "EnumeratorProcessesAlive": 0,
            "EnumeratorsActive": 0,
            "EnumerationTimeouts": snap["enumeration_timeouts"],
            "EnumerationRetries": snap["enumeration_retries"],
            "EnumerationProcessFailures": snap["enumeration_process_failures"],
            "EnumerationCircuitBreakerTrips": snap["enumeration_circuit_breaker_trips"],
            "OldestEnumerationHeartbeatAgeSeconds": 0,
            "OldestEnumerationSourceId": "",
            "OldestEnumerationPathIdentifier": "",
            "EnumerationCircuitBreakerOpen": False,
            "ProcessorsConfigured": args.max_processors,
            "ProcessorsAlive": 0,
            "ProcessorsInFlight": 0,
            "ProcessorUnhandledItemFailures": snap["processor_unhandled_item_failures"],
            "ProcessorProcessFailures": snap["processor_thread_failures"],
            "ProcessorRestarts": snap["processor_restarts"],
            "ProcessingTimeouts": snap["processing_timeouts"],
            "ProcessingRetries": snap["processing_retries"],
            "CircuitBreakerTrips": snap["circuit_breaker_trips"],
            "DedupWriteFailures": snap["dedup_write_failures"],
            "SecondsSinceLastProcessed": round(time.perf_counter() - snap["last_processed_time"], 1) if snap.get("last_processed_time") else "",
            "OldestInFlightSeconds": 0,
            "OldestInFlightFileIdentifier": "",
            "OldestInFlightSourceId": "",
            "OldestInFlightExtension": "",
            "CircuitBreakerOpen": False,
            "CircuitBreakerSecondsRemaining": 0,
            "SourcesCompleted": snap["sources_completed"],
            "SourcesTotal": len(sources),
            "FilesEnumerated": snap["total_files"],
            "CandidateFilesDiscovered": snap["candidates_discovered"],
            "CandidateFilesProcessed": snap["candidates_processed"],
        }
    )
    coverage_rows = []
    with source_stats_lock:
        for source in sources:
            row = dict(source_stats[source.source_id])
            row["SizeGB"] = round(row.pop("BytesEnumerated", 0) / 1024 / 1024 / 1024, 4)
            coverage_rows.append(row)
    return results, exceptions, source_errors, pd.DataFrame(pipeline_rows), pd.DataFrame(coverage_rows), pipeline_start


def size_band(size_bytes: int) -> str:
    mb = size_bytes / 1024 / 1024
    if mb < 1:
        return "<1 MB"
    if mb < 10:
        return "1-10 MB"
    return "10-50 MB"


def apply_tiff_estimates(detail: pd.DataFrame) -> pd.DataFrame:
    if detail.empty:
        return detail
    output = detail.copy()
    output["SizeBand"] = output["file_size_bytes"].fillna(0).astype(int).map(size_band)
    measured = output[
        (output["extension"].isin([".tif", ".tiff"]))
        & (output["processing_status"] == "Measured")
        & (output["planning_transactions"] > 0)
    ]
    targets = output[
        (output["extension"].isin([".tif", ".tiff"]))
        & (output["processing_status"].isin(["NeedsTIFFPageEstimate", "Exception"]))
    ]
    if targets.empty:
        return output
    global_values = measured["planning_transactions"].astype(float).tolist()
    global_mean = sum(global_values) / len(global_values) if global_values else 1.0
    global_max = max(global_values) if global_values else 1.0
    for index, row in targets.iterrows():
        same_source_band = measured[
            (measured["source_id"] == row["source_id"]) & (measured["SizeBand"] == row["SizeBand"])
        ]
        same_band = measured[measured["SizeBand"] == row["SizeBand"]]
        if len(same_source_band) >= 3:
            cohort = same_source_band
            method = "Same source and size band"
            confidence = "Medium"
        elif len(same_band) >= 3:
            cohort = same_band
            method = "Same size band across sources"
            confidence = "Low"
        elif not measured.empty:
            cohort = measured
            method = "All readable TIFF files"
            confidence = "Low"
        else:
            cohort = pd.DataFrame()
            method = "Default one-page TIFF assumption"
            confidence = "Low"
        if cohort.empty:
            planning = 1
            upper = 1
            sample_size = 0
        else:
            planning = max(1, int(round(float(cohort["planning_transactions"].mean()))))
            upper = max(planning, int(cohort["planning_transactions"].max()))
            sample_size = len(cohort)
        output.at[index, "planning_transactions"] = planning
        output.at[index, "gross_candidate_transactions"] = upper
        output.at[index, "assumed_eligible_items"] = planning
        output.at[index, "transaction_confidence"] = confidence
        output.at[index, "processing_status"] = "EstimatedTIFFPages"
        output.at[index, "notes"] = f"{method}; sample size={sample_size}; planning pages={planning}; conservative pages={upper}"
    return output


def apply_non_tiff_image_exception_estimates(detail: pd.DataFrame) -> pd.DataFrame:
    """Assign one transaction to supported standalone non-TIFF images that timed out or failed.

    This preserves the original exception while avoiding a zero-cost bias. TIFF
    remains separate because its transaction count depends on page/frame count.
    """
    if detail.empty:
        return detail
    output = detail.copy()
    targets = output[
        (output["file_category"] == "StandaloneImage")
        & (~output["extension"].isin([".tif", ".tiff"]))
        & (output["processing_status"] == "Exception")
        & (output["file_size_bytes"].fillna(0).astype(int) < MAX_IMAGE_BYTES)
    ]
    for index, row in targets.iterrows():
        output.at[index, "planning_transactions"] = 1
        output.at[index, "gross_candidate_transactions"] = 1
        output.at[index, "assumed_eligible_items"] = 1
        output.at[index, "processing_status"] = "EstimatedImageByExtension"
        output.at[index, "transaction_confidence"] = "Medium"
        output.at[index, "notes"] = (
            "Supported standalone image extension; one transaction estimated because the file could not be inspected; "
            f"original exception retained: {row.get('exception_category', '')}"
        )
    return output


def apply_office_exception_estimates(detail: pd.DataFrame) -> pd.DataFrame:
    """Estimate embedded-image exposure for Office packages that cannot be opened.

    The estimate uses arithmetic averages from successfully inspected comparable
    Office files. It never alters the source file and preserves the exception
    category so the estimate remains visibly distinct from a measured count.
    """
    if detail.empty:
        return detail
    output = detail.copy()
    if "SizeBand" not in output:
        output["SizeBand"] = output["file_size_bytes"].fillna(0).astype(int).map(size_band)
    measured = output[
        output["file_category"].isin(["DocumentedOffice", "OOXMLVariant"])
        & (output["processing_status"] == "Measured")
    ]
    targets = output[
        output["file_category"].isin(["DocumentedOffice", "OOXMLVariant"])
        & (output["processing_status"] == "Exception")
    ]
    if targets.empty:
        return output
    for index, row in targets.iterrows():
        same_source_extension_band = measured[
            (measured["source_id"] == row["source_id"])
            & (measured["extension"] == row["extension"])
            & (measured["SizeBand"] == row["SizeBand"])
        ]
        same_extension_band = measured[
            (measured["extension"] == row["extension"])
            & (measured["SizeBand"] == row["SizeBand"])
        ]
        same_extension = measured[measured["extension"] == row["extension"]]
        same_category = measured[measured["file_category"] == row["file_category"]]
        if len(same_source_extension_band) >= 3:
            cohort = same_source_extension_band
            method = "Same source, extension, and size band"
            confidence = "Medium"
        elif len(same_extension_band) >= 3:
            cohort = same_extension_band
            method = "Same extension and size band across sources"
            confidence = "Low"
        elif not same_extension.empty:
            cohort = same_extension
            method = "Same Office extension"
            confidence = "Low"
        elif not same_category.empty:
            cohort = same_category
            method = "Same Office support category"
            confidence = "Low"
        else:
            cohort = pd.DataFrame()
            method = "No comparable successfully inspected Office files"
            confidence = "None"
        if cohort.empty:
            output.at[index, "notes"] = f"{row.get('notes', '')}; {method}; no transaction estimate applied".strip("; ")
            continue
        planning = max(0, int(round(float(cohort["planning_transactions"].mean()))))
        upper = max(planning, int(cohort["gross_candidate_transactions"].max()))
        output.at[index, "planning_transactions"] = planning
        output.at[index, "gross_candidate_transactions"] = upper
        output.at[index, "assumed_eligible_items"] = planning
        output.at[index, "processing_status"] = "EstimatedOfficeImages"
        output.at[index, "transaction_confidence"] = confidence
        output.at[index, "notes"] = (
            f"{method}; sample size={len(cohort)}; planning embedded images={planning}; "
            f"conservative embedded images={upper}; original exception retained: {row.get('exception_category', '')}"
        )
    return output


def enrich_with_sources(frame: pd.DataFrame, sources: Sequence[Source]) -> pd.DataFrame:
    if frame.empty:
        return frame
    source_frame = pd.DataFrame([asdict(source) for source in sources])
    return frame.merge(source_frame, on=["source_id", "unc_path"], how="left")


def inventory_frame(counters: Counters) -> pd.DataFrame:
    snap = counters.snapshot()
    rows = []
    for extension, count in snap["extension_counts"].items():
        category = classify_extension(extension) if extension != "[no extension]" else "Other"
        rows.append(
            {
                "Extension": extension,
                "FileCategory": category,
                "FileCount": int(count),
                "TotalSizeGB": round(int(snap["extension_bytes"].get(extension, 0)) / 1024 / 1024 / 1024, 4),
                "OCRCostScannerTreatment": {
                    "DocumentedOffice": "Embedded images inspected and included in documented Office scenarios",
                    "OOXMLVariant": "Embedded images inspected but reported as unverified exposure",
                    "StandaloneImage": "Included using image/file or TIFF-page transaction rules",
                    "LegacyOffice": "Inventory only; embedded-image OCR is not documented for this format",
                    "PDFDelegated": "Delegated to the Purview PDF Readiness Scanner",
                    "Other": "Inventory only; no OCR transaction estimate",
                }.get(category, "Inventory only"),
            }
        )
    return pd.DataFrame(rows).sort_values(["FileCategory", "FileCount"], ascending=[True, False]) if rows else pd.DataFrame()


def sum_int(frame: pd.DataFrame, column: str, mask: Optional[pd.Series] = None) -> int:
    if frame.empty or column not in frame:
        return 0
    selected = frame.loc[mask, column] if mask is not None else frame[column]
    return int(pd.to_numeric(selected, errors="coerce").fillna(0).sum())


def load_pdf_exposure(pdf_workbook: Optional[Path]) -> Tuple[pd.DataFrame, pd.DataFrame, Dict[str, Any]]:
    if not pdf_workbook:
        return pd.DataFrame(), pd.DataFrame(), {}
    if not pdf_workbook.exists():
        raise FileNotFoundError(f"PDF workbook not found: {pdf_workbook}")
    exposure = pd.read_excel(pdf_workbook, sheet_name="Purview OCR Exposure", engine="openpyxl")
    try:
        team = pd.read_excel(pdf_workbook, sheet_name="Team OCR Exposure", engine="openpyxl")
    except Exception:
        team = pd.DataFrame()
    values: Dict[str, Any] = {}
    if not exposure.empty and "Scenario" in exposure:
        scenario_map = exposure.set_index("Scenario")
        for scenario in ["Combined Expected Remediation", "Combined Maximum Exposure", "Image-Based Exposure (Measured)"]:
            if scenario in scenario_map.index:
                row = scenario_map.loc[scenario]
                if isinstance(row, pd.DataFrame):
                    row = row.iloc[0]
                values[scenario] = int(row.get("EstimatedOCRTransactions", 0) or 0)
    return exposure, team, values


def cost_summary(
    detail: pd.DataFrame,
    dedup_store: DedupStore,
    cost: float,
    pdf_values: Dict[str, Any],
    included_monthly_capacity: int = 0,
    migration_months: int = 1,
) -> pd.DataFrame:
    documented = detail[detail["file_category"] == "DocumentedOffice"] if not detail.empty else pd.DataFrame()
    variants = detail[detail["file_category"] == "OOXMLVariant"] if not detail.empty else pd.DataFrame()
    images = detail[detail["file_category"] == "StandaloneImage"] if not detail.empty else pd.DataFrame()

    standalone_planning = sum_int(images, "planning_transactions")
    standalone_upper = sum_int(images, "gross_candidate_transactions")
    office_planning = sum_int(documented, "planning_transactions")
    office_gross = sum_int(documented, "gross_candidate_transactions")
    dedup_status = dedup_store.status()
    if dedup_status["healthy"]:
        office_global_unique = dedup_store.unique_count(documented=True, include_unknown=False)
        office_global_upper = dedup_store.unique_count(documented=True, include_unknown=True)
        corpus_lower_note = "Unique eligible image bytes across all DOCX/PPTX/XLSX files; useful lower bound, not a guaranteed billing scope"
        corpus_unknown_note = "Unique image/graphic bytes across the corpus, including formats whose OCR eligibility could not be verified"
    else:
        # Do not present a partial SQLite population as a valid lower bound.
        office_global_unique = office_planning
        office_global_upper = office_gross
        corpus_lower_note = f"Corpus deduplication unavailable ({dedup_status['last_error']}); document-deduplicated planning count substituted"
        corpus_unknown_note = f"Corpus deduplication unavailable ({dedup_status['last_error']}); gross documented Office count substituted"
    variant_planning = sum_int(variants, "planning_transactions")
    variant_upper = sum_int(variants, "gross_candidate_transactions")

    non_pdf_lower = standalone_planning + office_global_unique
    non_pdf_planning = standalone_planning + office_planning
    non_pdf_upper = standalone_upper + office_gross
    non_pdf_planning_with_variants = non_pdf_planning + variant_planning
    non_pdf_maximum_with_variants = non_pdf_upper + variant_upper
    pdf_expected = int(pdf_values.get("Combined Expected Remediation", 0) or 0)
    pdf_maximum = int(pdf_values.get("Combined Maximum Exposure", 0) or 0)
    pdf_measured_images = int(pdf_values.get("Image-Based Exposure (Measured)", 0) or 0)

    rows = [
        ("Standalone images - planning", len(images), standalone_planning, "Measured one transaction per supported image; TIFF by measured or cohort-estimated page count"),
        ("Standalone images - conservative", len(images), standalone_upper, "Same as planning except unreadable TIFF uses the maximum page count from its comparison cohort"),
        ("Documented Office - corpus deduplicated lower bound", len(documented), office_global_unique, corpus_lower_note),
        ("Documented Office - document deduplicated planning", len(documented), office_planning, "Unique eligible image bytes within each DOCX/PPTX/XLSX file"),
        ("Documented Office - gross conservative", len(documented), office_gross, "All eligible, assumed eligible, and unknown embedded graphic occurrences with no de-duplication credit"),
        ("Documented Office - corpus unique including unknown graphics", len(documented), office_global_upper, corpus_unknown_note),
        ("Unverified OOXML variants - planning exposure", len(variants), variant_planning, "Embedded images measured in macro-enabled/template variants; not included in documented baseline"),
        ("Unverified OOXML variants - conservative exposure", len(variants), variant_upper, "Gross embedded graphic exposure in unverified OOXML variants"),
        ("Non-PDF lower bound", len(images) + len(documented), non_pdf_lower, "Standalone image estimate plus corpus-deduplicated documented Office images"),
        ("Non-PDF planning estimate", len(images) + len(documented), non_pdf_planning, "Standalone image estimate plus document-deduplicated documented Office images"),
        ("Non-PDF conservative documented estimate", len(images) + len(documented), non_pdf_upper, "Standalone conservative estimate plus gross documented Office embedded-image exposure"),
        ("Non-PDF planning including unverified OOXML", len(images) + len(documented) + len(variants), non_pdf_planning_with_variants, "Non-PDF planning estimate plus separately measured unverified OOXML variant exposure"),
        ("Non-PDF maximum including unverified OOXML", len(images) + len(documented) + len(variants), non_pdf_maximum_with_variants, "Documented conservative estimate plus gross unverified OOXML variant exposure"),
    ]
    combined_planning = non_pdf_planning + pdf_expected
    combined_conservative = non_pdf_upper + pdf_maximum
    combined_planning_with_variants = non_pdf_planning_with_variants + pdf_expected
    combined_maximum_with_variants = non_pdf_maximum_with_variants + pdf_maximum
    if pdf_values:
        rows.extend(
            [
                ("Imported PDF measured image exposure", 0, pdf_measured_images, "Imported from the PDF scanner workbook"),
                ("Imported PDF expected remediation", 0, pdf_expected, "Imported Combined Expected Remediation from the PDF scanner workbook"),
                ("Imported PDF maximum exposure", 0, pdf_maximum, "Imported Combined Maximum Exposure from the PDF scanner workbook"),
                ("Combined migration planning estimate", 0, combined_planning, "Non-PDF planning estimate plus imported PDF expected remediation"),
                ("Combined migration conservative documented estimate", 0, combined_conservative, "Non-PDF documented conservative estimate plus imported PDF maximum exposure"),
                ("Combined migration planning including unverified OOXML", 0, combined_planning_with_variants, "Combined planning estimate plus unverified OOXML variant exposure"),
                ("Combined migration maximum including unverified OOXML", 0, combined_maximum_with_variants, "Combined documented conservative estimate plus gross unverified OOXML variant exposure"),
            ]
        )
    included_capacity = max(int(included_monthly_capacity), 0) * max(int(migration_months), 1)
    if included_capacity > 0:
        if pdf_values:
            rows.extend(
                [
                    ("Combined planning after supplied included capacity", 0, max(0, combined_planning - included_capacity), f"Planning estimate less {included_capacity:,} supplied included transactions across {migration_months} month(s); assumes capacity is unused by other OCR activity"),
                    ("Combined maximum including unverified after supplied capacity", 0, max(0, combined_maximum_with_variants - included_capacity), f"Maximum including unverified OOXML less {included_capacity:,} supplied included transactions across {migration_months} month(s); assumes capacity is unused by other OCR activity"),
                ]
            )
        else:
            rows.extend(
                [
                    ("Non-PDF planning after supplied included capacity", 0, max(0, non_pdf_planning - included_capacity), f"Planning estimate less {included_capacity:,} supplied included transactions across {migration_months} month(s); assumes capacity is unused by other OCR activity"),
                    ("Non-PDF maximum including unverified after supplied capacity", 0, max(0, non_pdf_maximum_with_variants - included_capacity), f"Maximum including unverified OOXML less {included_capacity:,} supplied included transactions across {migration_months} month(s); assumes capacity is unused by other OCR activity"),
                ]
            )
    output_rows = []
    for scenario, files, transactions, basis in rows:
        output_rows.append(
            {
                "Scenario": scenario,
                "CandidateFiles": int(files),
                "EstimatedOCRTransactions": int(transactions),
                "EstimatedCostUSD": round(float(transactions) * cost, 4),
                "OCRTransactionCostUSD": cost,
                "Basis": basis,
            }
        )
    return pd.DataFrame(output_rows)


def team_summary(
    detail: pd.DataFrame,
    sources: Sequence[Source],
    cost: float,
    pdf_team: pd.DataFrame,
) -> pd.DataFrame:
    if detail.empty:
        return pd.DataFrame()
    enriched = enrich_with_sources(detail, sources)
    rows: List[Dict[str, Any]] = []
    for _, row in enriched.iterrows():
        teams = {str(row.get("team_1", "")).strip(), str(row.get("team_2", "")).strip()} - {""}
        for team in teams:
            item = row.to_dict()
            item["Team"] = team
            rows.append(item)
    if not rows:
        return pd.DataFrame()
    expanded = pd.DataFrame(rows)
    output: List[Dict[str, Any]] = []
    pdf_lookup: Dict[str, Dict[str, Any]] = {}
    if not pdf_team.empty and "Team" in pdf_team:
        for _, row in pdf_team.iterrows():
            pdf_lookup[str(row["Team"])] = row.to_dict()
    for team, group in expanded.groupby("Team"):
        images = group[group["file_category"] == "StandaloneImage"]
        office = group[group["file_category"] == "DocumentedOffice"]
        variants = group[group["file_category"] == "OOXMLVariant"]
        non_pdf_planning = sum_int(images, "planning_transactions") + sum_int(office, "planning_transactions")
        non_pdf_upper = sum_int(images, "gross_candidate_transactions") + sum_int(office, "gross_candidate_transactions")
        pdf_row = pdf_lookup.get(str(team), {})
        pdf_expected = int(pdf_row.get("CombinedExpectedOCRTransactions", 0) or 0)
        pdf_maximum = int(pdf_row.get("CombinedMaximumOCRTransactions", 0) or 0)
        output.append(
            {
                "Team": team,
                "StandaloneImageFiles": len(images),
                "StandalonePlanningTransactions": sum_int(images, "planning_transactions"),
                "DocumentedOfficeFiles": len(office),
                "OfficePlanningTransactions": sum_int(office, "planning_transactions"),
                "OfficeGrossTransactions": sum_int(office, "gross_candidate_transactions"),
                "UnverifiedOOXMLFiles": len(variants),
                "UnverifiedOOXMLPlanningExposure": sum_int(variants, "planning_transactions"),
                "NonPDFPlanningTransactions": non_pdf_planning,
                "NonPDFPlanningCostUSD": round(non_pdf_planning * cost, 4),
                "NonPDFConservativeTransactions": non_pdf_upper,
                "NonPDFConservativeCostUSD": round(non_pdf_upper * cost, 4),
                "ImportedPDFExpectedTransactions": pdf_expected,
                "ImportedPDFMaximumTransactions": pdf_maximum,
                "CombinedPlanningTransactions": non_pdf_planning + pdf_expected,
                "CombinedPlanningCostUSD": round((non_pdf_planning + pdf_expected) * cost, 4),
                "CombinedConservativeTransactions": non_pdf_upper + pdf_maximum,
                "CombinedConservativeCostUSD": round((non_pdf_upper + pdf_maximum) * cost, 4),
                "CombinedMaximumIncludingUnverifiedTransactions": non_pdf_upper + sum_int(variants, "gross_candidate_transactions") + pdf_maximum,
                "CombinedMaximumIncludingUnverifiedCostUSD": round((non_pdf_upper + sum_int(variants, "gross_candidate_transactions") + pdf_maximum) * cost, 4),
            }
        )
    return pd.DataFrame(output).sort_values("CombinedMaximumIncludingUnverifiedCostUSD", ascending=False)


def folder_summary(detail: pd.DataFrame, sources: Sequence[Source], cost: float) -> pd.DataFrame:
    if detail.empty:
        return pd.DataFrame()
    enriched = enrich_with_sources(detail, sources)
    rows: List[Dict[str, Any]] = []
    for unc_path, group in enriched.groupby("unc_path", dropna=False):
        images = group[group["file_category"] == "StandaloneImage"]
        office = group[group["file_category"] == "DocumentedOffice"]
        variants = group[group["file_category"] == "OOXMLVariant"]
        planning = sum_int(images, "planning_transactions") + sum_int(office, "planning_transactions")
        upper = sum_int(images, "gross_candidate_transactions") + sum_int(office, "gross_candidate_transactions")
        first = group.iloc[0]
        rows.append(
            {
                "UNCPath": unc_path,
                "Team1": first.get("team_1", ""),
                "Team2": first.get("team_2", ""),
                "PrimaryGatekeeper": first.get("gatekeeper_1_name", "") or first.get("gatekeeper_1", ""),
                "SecondaryGatekeeper": first.get("gatekeeper_2_name", "") or first.get("gatekeeper_2", ""),
                "CandidateFileCount": len(group),
                "StandaloneImageFiles": len(images),
                "DocumentedOfficeFiles": len(office),
                "UnverifiedOOXMLFiles": len(variants),
                "EmbeddedMediaParts": sum_int(office, "embedded_media_parts"),
                "PlanningTransactions": planning,
                "PlanningCostUSD": round(planning * cost, 4),
                "ConservativeTransactions": upper,
                "ConservativeCostUSD": round(upper * cost, 4),
                "UnverifiedVariantPlanningExposure": sum_int(variants, "planning_transactions"),
                "MaximumIncludingUnverifiedTransactions": upper + sum_int(variants, "gross_candidate_transactions"),
                "MaximumIncludingUnverifiedCostUSD": round((upper + sum_int(variants, "gross_candidate_transactions")) * cost, 4),
                "ExceptionOrEstimateCount": int((group["exception_category"].fillna("").astype(str).str.len() > 0).sum()),
            }
        )
    return pd.DataFrame(rows).sort_values("MaximumIncludingUnverifiedCostUSD", ascending=False)


def runtime_statistics(
    start: dt.datetime,
    end: dt.datetime,
    sources: Sequence[Source],
    args: argparse.Namespace,
    detail: pd.DataFrame,
    counters: Counters,
    log_path: Path,
    output_path: Path,
    resource_summary: Dict[str, Any],
    pipeline_start: float,
    cost: float,
    pdf_workbook: Optional[Path],
    included_monthly_capacity: int,
    migration_months: int,
) -> pd.DataFrame:
    snap = counters.snapshot()
    rows: List[Tuple[str, Any]] = [
        ("ScannerVersion", VERSION),
        ("StartTime", start.isoformat(timespec="seconds")),
        ("EndTime", end.isoformat(timespec="seconds")),
        ("DurationSeconds", round((end - start).total_seconds(), 3)),
        ("MachineName", socket.gethostname()),
        ("RunAsUser", getpass.getuser()),
        ("OperatingSystem", platform.platform()),
        ("SourceLocationsFile", str(args.source_locations)),
        ("SourceWorksheet", args.sheet or ""),
        ("SourceUNCPathCount", len(sources)),
        ("MaxEnumerators", args.max_enumerators),
        ("MaxProcessors", args.max_processors),
        ("QueueSize", args.queue_size),
        ("StallWarningSeconds", args.stall_warning_seconds),
        ("EnumerationTimeoutSeconds", args.enumeration_timeout_seconds),
        ("MaxEnumerationRetries", args.max_enumeration_retries),
        ("EnumerationRetryDelaySeconds", args.enumeration_retry_delay_seconds),
        ("EnumerationCircuitBreakerTimeouts", args.enumeration_circuit_breaker_timeouts or max(1, math.ceil(args.max_enumerators / 2))),
        ("EnumerationCircuitBreakerWindowSeconds", args.enumeration_circuit_breaker_window_seconds),
        ("EnumerationCircuitBreakerCooldownSeconds", args.enumeration_circuit_breaker_cooldown_seconds),
        ("FileTimeoutSeconds", args.file_timeout_seconds),
        ("MaxFileRetries", args.max_file_retries),
        ("RetryDelaySeconds", args.retry_delay_seconds),
        ("CircuitBreakerTimeouts", args.circuit_breaker_timeouts or max(2, math.ceil(args.max_processors / 2))),
        ("CircuitBreakerWindowSeconds", args.circuit_breaker_window_seconds),
        ("CircuitBreakerCooldownSeconds", args.circuit_breaker_cooldown_seconds),
        ("MaxProcessorRestarts", args.max_processor_restarts),
        ("AllFilesEnumerated", snap["total_files"]),
        ("AllFilesSizeGB", round(snap["total_bytes"] / 1024 / 1024 / 1024, 4)),
        ("CandidateFilesDiscovered", snap["candidates_discovered"]),
        ("CandidateFilesProcessed", snap["candidates_processed"]),
        ("DocumentedOfficeFiles", int((detail["file_category"] == "DocumentedOffice").sum()) if not detail.empty else 0),
        ("OOXMLVariantFiles", int((detail["file_category"] == "OOXMLVariant").sum()) if not detail.empty else 0),
        ("StandaloneImageFiles", int((detail["file_category"] == "StandaloneImage").sum()) if not detail.empty else 0),
        ("FilesWithExceptionsOrEstimates", int((detail["exception_category"].fillna("").astype(str).str.len() > 0).sum()) if not detail.empty else 0),
        ("QueueDepthPeak", snap["queue_peak"]),
        ("OverlappingSourceDuplicateFilesSkipped", snap.get("overlapping_source_duplicates", 0)),
        ("EnumeratorProcessesAliveAtCompletion", snap.get("enumerator_processes_alive", 0)),
        ("EnumerationTimeouts", snap.get("enumeration_timeouts", 0)),
        ("EnumerationRetries", snap.get("enumeration_retries", 0)),
        ("EnumerationProcessFailures", snap.get("enumeration_process_failures", 0)),
        ("EnumerationCircuitBreakerTrips", snap.get("enumeration_circuit_breaker_trips", 0)),
        ("ProcessorProcessesAliveAtCompletion", snap.get("processor_threads_alive", 0)),
        ("ProcessorUnhandledItemFailures", snap.get("processor_unhandled_item_failures", 0)),
        ("ProcessorThreadFailures", snap.get("processor_thread_failures", 0)),
        ("ProcessorRestarts", snap.get("processor_restarts", 0)),
        ("ProcessingTimeouts", snap.get("processing_timeouts", 0)),
        ("ProcessingRetries", snap.get("processing_retries", 0)),
        ("CircuitBreakerTrips", snap.get("circuit_breaker_trips", 0)),
        ("DedupWriteFailures", snap.get("dedup_write_failures", 0)),
        ("OCRTransactionCostUSD", cost),
        ("PDFWorkbookImported", str(pdf_workbook) if pdf_workbook else ""),
        ("IncludedMonthlyOCRCapacitySupplied", included_monthly_capacity),
        ("MigrationMonthsForIncludedCapacity", migration_months),
        ("SecondsUntilFirstCandidateDiscovered", round(snap["first_candidate_time"] - pipeline_start, 3) if snap["first_candidate_time"] else ""),
        ("SecondsUntilFirstCandidateProcessed", round(snap["first_processed_time"] - pipeline_start, 3) if snap["first_processed_time"] else ""),
        ("LogFile", str(log_path)),
        ("OutputWorkbook", str(output_path)),
    ]
    rows.extend(resource_summary.items())
    return pd.DataFrame(rows, columns=["Metric", "Value"])


def style_workbook(path: Path) -> None:
    workbook = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    warning_fill = PatternFill("solid", fgColor="FFF2CC")
    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for index, column in enumerate(worksheet.columns, 1):
            width = min(max(max((len(str(cell.value)) for cell in column if cell.value is not None), default=8) + 2, 10), 90)
            worksheet.column_dimensions[get_column_letter(index)].width = width
        if worksheet.title in {"Migration Cost Summary", "Runtime Statistics"}:
            for row in worksheet.iter_rows(min_row=2):
                if row and isinstance(row[0].value, str) and ("conservative" in row[0].value.lower() or "unverified" in row[0].value.lower()):
                    for cell in row:
                        cell.fill = warning_fill
    workbook.save(path)


def write_report(output_path: Path, frames: Sequence[Tuple[str, pd.DataFrame]]) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, frame in frames:
            frame.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    style_workbook(output_path)


def hide_document_names(frame: pd.DataFrame) -> pd.DataFrame:
    if frame.empty:
        return frame
    return frame.drop(columns=[column for column in ["file_path", "file_name", "relative_path"] if column in frame], errors="ignore")


def main() -> int:
    parser = argparse.ArgumentParser(description="Estimate SharePoint/Purview OCR transactions for Office embedded images and standalone images.")
    parser.add_argument("--source-locations", "--gatekeepers", dest="source_locations", default="Source_Locations.csv", help="CSV with UNC_Path header, or compatible Excel workbook")
    parser.add_argument("--sheet", help="Excel worksheet name; ignored for CSV files")
    parser.add_argument("--output")
    parser.add_argument("--log-dir", default="Logs")
    parser.add_argument("--pdf-workbook", help="Optional PDF Readiness Scanner workbook to import for combined migration totals")
    parser.add_argument("--max-processors", type=int, default=16)
    parser.add_argument("--max-enumerators", type=int, default=12)
    parser.add_argument("--queue-size", type=int, default=20000)
    parser.add_argument("--log-sample-seconds", type=float, default=30)
    parser.add_argument("--resource-sample-seconds", type=float, default=30)
    parser.add_argument("--stall-warning-seconds", type=float, default=300, help="Warn whenever outstanding work makes no completion progress for this many seconds")
    parser.add_argument("--enumeration-timeout-seconds", type=float, default=900, help="Terminate one source enumerator after this many seconds without a heartbeat")
    parser.add_argument("--max-enumeration-retries", type=int, default=1, help="Retries for a source after enumeration timeout or process failure")
    parser.add_argument("--enumeration-retry-delay-seconds", type=float, default=300, help="Delay before retrying a failed or timed-out source enumeration")
    parser.add_argument("--enumeration-circuit-breaker-timeouts", type=int, default=0, help="Enumeration timeouts within the circuit window that pause new source attempts; 0 means half the enumerators")
    parser.add_argument("--enumeration-circuit-breaker-window-seconds", type=float, default=120)
    parser.add_argument("--enumeration-circuit-breaker-cooldown-seconds", type=float, default=300)
    parser.add_argument("--enumeration-batch-size", type=int, default=250, help=argparse.SUPPRESS)
    parser.add_argument("--file-timeout-seconds", type=float, default=900, help="Hard timeout for one file inspection before its isolated process is terminated")
    parser.add_argument("--max-file-retries", type=int, default=1, help="Deferred retries after a timeout or processor failure")
    parser.add_argument("--retry-delay-seconds", type=float, default=300, help="Delay before retrying a timed-out file")
    parser.add_argument("--circuit-breaker-timeouts", type=int, default=0, help="Timeouts within the circuit window that pause all processing; 0 means half the processors")
    parser.add_argument("--circuit-breaker-window-seconds", type=float, default=120)
    parser.add_argument("--circuit-breaker-cooldown-seconds", type=float, default=300)
    parser.add_argument("--max-processor-restarts", type=int, default=500, help="Maximum supervised child-process replacements")
    parser.add_argument("--ocr-transaction-cost", type=float, default=DEFAULT_OCR_TRANSACTION_COST)
    parser.add_argument("--included-monthly-capacity", type=int, default=0, help="Optional OCR transactions per month available at no charge; default 0 avoids assuming tenant capacity is unused")
    parser.add_argument("--migration-months", type=int, default=1, help="Number of months over which supplied included capacity can be applied")
    parser.add_argument("--include-document-names", action="store_true")
    parser.add_argument("--verbose", action="store_true")
    args = parser.parse_args()

    if args.max_processors < 1 or args.max_enumerators < 1:
        parser.error("--max-processors and --max-enumerators must be at least 1")
    if args.queue_size < 1:
        parser.error("--queue-size must be at least 1")
    if (args.max_processor_restarts < 0 or args.max_file_retries < 0 or args.circuit_breaker_timeouts < 0
            or args.max_enumeration_retries < 0 or args.enumeration_circuit_breaker_timeouts < 0):
        parser.error("restart, retry, and circuit-breaker counts cannot be negative")
    if args.file_timeout_seconds < 10 or args.retry_delay_seconds < 0:
        parser.error("--file-timeout-seconds must be at least 10 and --retry-delay-seconds cannot be negative")
    if args.enumeration_timeout_seconds < 10 or args.enumeration_retry_delay_seconds < 0:
        parser.error("--enumeration-timeout-seconds must be at least 10 and --enumeration-retry-delay-seconds cannot be negative")
    if args.enumeration_circuit_breaker_window_seconds < 10 or args.enumeration_circuit_breaker_cooldown_seconds < 1:
        parser.error("enumeration circuit-breaker window must be at least 10 seconds and cooldown at least 1 second")
    if args.enumeration_batch_size < 1:
        parser.error("--enumeration-batch-size must be at least 1")
    if args.circuit_breaker_window_seconds < 10 or args.circuit_breaker_cooldown_seconds < 1:
        parser.error("circuit-breaker window must be at least 10 seconds and cooldown at least 1 second")
    if args.ocr_transaction_cost < 0:
        parser.error("--ocr-transaction-cost cannot be negative")
    if args.included_monthly_capacity < 0 or args.migration_months < 1:
        parser.error("--included-monthly-capacity cannot be negative and --migration-months must be at least 1")
    args.log_sample_seconds = max(float(args.log_sample_seconds), 1.0)
    args.resource_sample_seconds = max(float(args.resource_sample_seconds), 1.0)
    args.stall_warning_seconds = max(float(args.stall_warning_seconds), 10.0)

    start = dt.datetime.now()
    stamp = start.strftime("%Y%m%d_%H%M%S")
    output_path = Path(args.output) if args.output else Path(f"Purview_Migration_OCR_Cost_v121_{stamp}.xlsx")
    log_dir = Path(args.log_dir)
    log_path = setup_logging(log_dir, args.verbose)
    resource_csv = log_dir / f"ResourceMetrics_MigrationOCR_v121_{stamp}.csv"
    hash_db = log_dir / f"EmbeddedImageHashes_v121_{stamp}.sqlite"
    counters = Counters()
    monitor = ResourceMonitor(resource_csv, args.resource_sample_seconds, counters, args.max_processors, args.max_enumerators)
    dedup_store = DedupStore(hash_db)
    monitor.start()
    try:
        sources = load_sources(Path(args.source_locations), args.sheet)
        logging.info("Loaded %s source paths", len(sources))
        results, exception_records, source_errors, pipeline_frame, source_coverage, pipeline_start = scan_sources(sources, args, counters, dedup_store)
        monitor.stop()
        detail = pd.DataFrame([asdict(result) for result in results])
        if detail.empty:
            detail = pd.DataFrame(columns=[field.name for field in FileResult.__dataclass_fields__.values()])
        detail = apply_tiff_estimates(detail)
        detail = apply_non_tiff_image_exception_estimates(detail)
        detail = apply_office_exception_estimates(detail)
        exceptions = pd.DataFrame([asdict(record) for record in exception_records])
        source_errors_frame = pd.DataFrame(source_errors)
        inventory = inventory_frame(counters)
        pdf_exposure, pdf_team, pdf_values = load_pdf_exposure(Path(args.pdf_workbook) if args.pdf_workbook else None)
        summary = cost_summary(
            detail, dedup_store, args.ocr_transaction_cost, pdf_values,
            args.included_monthly_capacity, args.migration_months,
        )
        teams = team_summary(detail, sources, args.ocr_transaction_cost, pdf_team)
        folders = folder_summary(detail, sources, args.ocr_transaction_cost)
        duplicates = dedup_store.duplicate_summary()
        enriched_detail = enrich_with_sources(detail, sources)
        office_detail = enriched_detail[enriched_detail["file_category"].isin(["DocumentedOffice", "OOXMLVariant"])].copy()
        image_detail = enriched_detail[enriched_detail["file_category"] == "StandaloneImage"].copy()
        if not args.include_document_names:
            office_detail = hide_document_names(office_detail)
            image_detail = hide_document_names(image_detail)
            exceptions = hide_document_names(exceptions)
        end = dt.datetime.now()
        runtime = runtime_statistics(
            start,
            end,
            sources,
            args,
            detail,
            counters,
            log_path,
            output_path,
            monitor.summary(),
            pipeline_start,
            args.ocr_transaction_cost,
            Path(args.pdf_workbook) if args.pdf_workbook else None,
            args.included_monthly_capacity,
            args.migration_months,
        )
        resource_frame = pd.read_csv(resource_csv) if resource_csv.exists() else pd.DataFrame()
        frames: List[Tuple[str, pd.DataFrame]] = [
            ("Migration Cost Summary", summary),
            ("Team Cost Summary", teams),
            ("Folder Cost Summary", folders),
            ("File Type Inventory", inventory),
            ("Office Document Detail", office_detail),
            ("Image File Detail", image_detail),
            ("Duplicate Image Summary", duplicates),
            ("Exceptions", exceptions),
            ("Source Coverage", source_coverage),
            ("Source Errors", source_errors_frame),
            ("Pipeline Metrics", pipeline_frame),
            ("Resource Metrics", resource_frame),
            ("Runtime Statistics", runtime),
        ]
        if not pdf_exposure.empty:
            frames.insert(1, ("Imported PDF Exposure", pdf_exposure))
        write_report(output_path, frames)
        logging.info("Scan complete: %s", output_path.resolve())
        logging.info("Embedded image hash database retained for audit: %s", hash_db.resolve())
        logging.info("Embedded image deduplication status: %s", dedup_store.status())
        return 0
    except Exception as exc:
        try:
            monitor.stop()
        except Exception:
            pass
        logging.error("Fatal error: %s", exc)
        logging.debug(traceback.format_exc())
        return 1
    finally:
        dedup_store.close()


if __name__ == "__main__":
    mp.freeze_support()
    raise SystemExit(main())
