"""Atomic UTF-8 I/O, zero-mojibake verification, hashing, and Windows RSS telemetry."""

from __future__ import annotations

import ctypes
import hashlib
import json
import os
import re
import sys
import tempfile
import time
from pathlib import Path
from typing import Any, Dict, List


MOJIBAKE_PATTERNS: List[re.Pattern[str]] = [
    re.compile("\ufffd"),
    re.compile("锟斤拷"),
    re.compile("烫烫烫"),
    re.compile("Ã[\x80-\xbf]"),
    re.compile("æ[\x80-\xbf]{2}"),
]


class Timer:
    """High-resolution wall-clock timer returning milliseconds."""

    def __init__(self) -> None:
        self._start = 0.0
        self.elapsed_ms = 0.0

    def __enter__(self) -> "Timer":
        self._start = time.perf_counter()
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        self.elapsed_ms = round((time.perf_counter() - self._start) * 1000.0, 2)


def atomic_write_bytes(path: Path | str, data: bytes) -> Path:
    """Atomically write raw bytes to target path (creates parent directories)."""
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=str(target.parent), prefix=f".{target.name}.", suffix=".tmp")
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
            fh.flush()
            os.fsync(fh.fileno())
        for attempt in range(4):
            try:
                os.replace(tmp_path, target)
                break
            except PermissionError:
                if attempt == 3:
                    raise
                time.sleep(0.015 * (attempt + 1))
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise
    return target


def atomic_write_text(path: Path | str, content: str) -> Path:
    """Atomically write strict UTF-8 text (LF newlines, no BOM)."""
    encoded = content.replace("\r\n", "\n").encode("utf-8")
    return atomic_write_bytes(path, encoded)


def atomic_write_json(path: Path | str, payload: Any, *, indent: int = 2) -> Path:
    """Atomically write UTF-8 formatted JSON with ensure_ascii=False."""
    serialized = json.dumps(payload, ensure_ascii=False, indent=indent) + "\n"
    return atomic_write_text(path, serialized)


def check_utf8_mojibake(text: str) -> Dict[str, Any]:
    """Check decoded text for replacement chars or common GBK/UTF-8 mojibake artifacts."""
    hits: List[str] = []
    for rx in MOJIBAKE_PATTERNS:
        m = rx.search(text or "")
        if m:
            hits.append(repr(m.group(0)))
    return {
        "clean": len(hits) == 0,
        "issue_count": len(hits),
        "samples": hits[:10],
    }


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path | str, chunk_size: int = 1 << 20) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        while True:
            chunk = fh.read(chunk_size)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def safe_resolve_under(base_dir: Path | str, candidate: Path | str) -> Path:
    """Resolve candidate path and verify it stays strictly within base_dir."""
    base = Path(base_dir).resolve()
    resolved = (base / candidate).resolve()
    try:
        resolved.relative_to(base)
    except ValueError as exc:
        raise ValueError(f"Path traversal blocked: {candidate} escapes {base}") from exc
    return resolved


def get_process_rss_mb() -> float:
    """Return current process resident set size (RSS) in MiB without external deps."""
    if sys.platform == "win32":
        class PROCESS_MEMORY_COUNTERS(ctypes.Structure):
            _fields_ = [
                ("cb", ctypes.c_ulong),
                ("PageFaultCount", ctypes.c_ulong),
                ("PeakWorkingSetSize", ctypes.c_size_t),
                ("WorkingSetSize", ctypes.c_size_t),
                ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
                ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                ("PagefileUsage", ctypes.c_size_t),
                ("PeakPagefileUsage", ctypes.c_size_t),
            ]

        counters = PROCESS_MEMORY_COUNTERS()
        counters.cb = ctypes.sizeof(PROCESS_MEMORY_COUNTERS)
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.GetCurrentProcess.restype = ctypes.c_void_p
        handle = k32.GetCurrentProcess()
        fn = getattr(k32, "K32GetProcessMemoryInfo", None)
        if fn is None:
            psapi = ctypes.WinDLL("psapi", use_last_error=True)
            fn = psapi.GetProcessMemoryInfo
        fn.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong]
        fn.restype = ctypes.c_int
        ok = fn(handle, ctypes.byref(counters), counters.cb)
        if ok:
            return round(counters.WorkingSetSize / (1024.0 * 1024.0), 2)
    try:
        import resource  # type: ignore

        rss_kb = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        return round(rss_kb / 1024.0, 2)
    except Exception:
        return 0.0
