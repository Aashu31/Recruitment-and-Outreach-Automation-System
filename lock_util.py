"""
Word COM Mutex & Hung Process Recovery
Recruitment and Outreach Automation System

Provides a cross-process file-based mutex for serializing MS Word COM
conversions (`docx2pdf`) and a hung-process cleanup helper for Windows.
"""

import os
import time
import errno
import subprocess
import threading
from contextlib import contextmanager
from pathlib import Path
from typing import Optional


# =============================================================================
# Configuration
# =============================================================================

DEFAULT_LOCK_DIR = Path("scratch")
DEFAULT_LOCK_FILE = "word_com.lock"
DEFAULT_TIMEOUT = 60.0      # seconds
DEFAULT_POLL_INTERVAL = 0.1 # seconds


# =============================================================================
# File-Based Mutex (Cross-Process Safe)
# =============================================================================

class LockTimeoutError(Exception):
    """Raised when lock acquisition times out."""
    pass


class WordCOMLock:
    """
    Cross-process file-based mutex for serializing Word COM access.
    Uses an exclusive lock file with atomic creation (O_EXCL) for safety.
    """

    def __init__(
        self,
        lock_dir: Path = DEFAULT_LOCK_DIR,
        lock_file: str = DEFAULT_LOCK_FILE,
        timeout: float = DEFAULT_TIMEOUT,
        poll_interval: float = DEFAULT_POLL_INTERVAL,
    ):
        self.lock_path = Path(lock_dir) / lock_file
        self.timeout = timeout
        self.poll_interval = poll_interval
        self._fd: Optional[int] = None
        self._acquired = False

    def acquire(self) -> bool:
        """
        Attempt to acquire the lock with timeout.
        Returns True if acquired, raises LockTimeoutError on timeout.
        """
        start = time.monotonic()
        self.lock_path.parent.mkdir(parents=True, exist_ok=True)

        while True:
            try:
                # O_CREAT | O_EXCL | O_WRONLY — atomic exclusive creation
                self._fd = os.open(
                    self.lock_path,
                    os.O_CREAT | os.O_EXCL | os.O_WRONLY,
                    0o600,
                )
                self._acquired = True
                return True

            except OSError as e:
                if e.errno != errno.EEXIST:
                    raise

                # Lock exists — wait and retry
                if time.monotonic() - start >= self.timeout:
                    raise LockTimeoutError(
                        f"Could not acquire Word COM lock within {self.timeout}s "
                        f"(lock file: {self.lock_path})"
                    )
                time.sleep(self.poll_interval)

    def release(self) -> None:
        """Release the lock (idempotent)."""
        if self._acquired and self._fd is not None:
            try:
                os.close(self._fd)
            except OSError:
                pass
            self._fd = None
            self._acquired = False
            try:
                self.lock_path.unlink(missing_ok=True)
            except OSError:
                pass

    def __enter__(self) -> "WordCOMLock":
        self.acquire()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        self.release()
        return False  # Don't suppress exceptions


@contextmanager
def word_com_lock(
    lock_dir: Path = DEFAULT_LOCK_DIR,
    lock_file: str = DEFAULT_LOCK_FILE,
    timeout: float = DEFAULT_TIMEOUT,
    poll_interval: float = DEFAULT_POLL_INTERVAL,
):
    """
    Context manager for Word COM lock.
    Usage:
        with word_com_lock() as lock:
            docx2pdf.convert(docx_path, pdf_path)
    """
    lock = WordCOMLock(lock_dir=lock_dir, lock_file=lock_file, timeout=timeout, poll_interval=poll_interval)
    try:
        lock.acquire()
        yield lock
    finally:
        lock.release()


# =============================================================================
# Hung Word Process Cleanup (Windows Only)
# =============================================================================

def cleanup_hung_word() -> Tuple[int, str]:
    """
    Terminate hung Microsoft Word processes on Windows.
    Returns (exit_code, stdout+stderr).
    Safe to call whether Word is running or not.
    """
    if os.name != "nt":
        return 0, "cleanup_hung_word: skipped (not Windows)"

    try:
        result = subprocess.run(
            ["taskkill", "/f", "/im", "winword.exe"],
            capture_output=True,
            text=True,
            timeout=15,
        )
        return result.returncode, result.stdout + result.stderr
    except subprocess.TimeoutExpired:
        return -1, "taskkill timed out"
    except Exception as e:
        return -1, f"cleanup_hung_word failed: {e}"


def cleanup_hung_word_if_needed(max_instances: int = 1) -> bool:
    """
    Check for hung Word instances and clean up if more than expected.
    Returns True if cleanup was performed, False otherwise.
    """
    if os.name != "nt":
        return False

    try:
        # Count running winword.exe processes
        result = subprocess.run(
            ["tasklist", "/fi", "imagename eq winword.exe", "/fo", "csv", "/nh"],
            capture_output=True,
            text=True,
            timeout=10,
        )
        count = max(0, result.stdout.strip().count("winword.exe"))
        if count > max_instances:
            cleanup_hung_word()
            return True
    except Exception:
        pass
    return False


# =============================================================================
# Thread-Safe Lock (for intra-process serialization)
# =============================================================================

_thread_lock = threading.Lock()


@contextmanager
def thread_safe_com_lock(
    lock_dir: Path = DEFAULT_LOCK_DIR,
    lock_file: str = DEFAULT_LOCK_FILE,
    timeout: float = DEFAULT_TIMEOUT,
    poll_interval: float = DEFAULT_POLL_INTERVAL,
):
    """
    Thread-safe + cross-process lock: acquires Python thread lock first,
    then file-based cross-process lock. Ensures intra-process serialization
    doesn't deadlock the file lock.
    """
    with _thread_lock:
        with word_com_lock(
            lock_dir=lock_dir,
            lock_file=lock_file,
            timeout=timeout,
            poll_interval=poll_interval,
        ):
            yield


# =============================================================================
# Usage Example (for resume_customizer.py)
# =============================================================================
"""
# In resume_customizer.py:
from lock_util import thread_safe_com_lock, cleanup_hung_word
import docx2pdf

def compile_pdf(docx_path: Path, pdf_path: Path) -> Path:
    '''
    Compile DOCX to PDF with locked Word COM access and hung-process recovery.
    '''
    pdf_path = Path(pdf_path)
    pdf_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        with thread_safe_com_lock():
            docx2pdf.convert(str(docx_path), str(pdf_path))
        return pdf_path

    except Exception as e:
        # Attempt hung Word recovery and retry once
        cleanup_hung_word()
        with thread_safe_com_lock():
            docx2pdf.convert(str(docx_path), str(pdf_path))
        return pdf_path
"""


# =============================================================================
# Self-Test / Verification
# =============================================================================

def run_verification() -> bool:
    """
    Verification checklist for Sub-Phase 1.5.
    Returns True if all checks pass.
    """
    print("=== Phase 1.5 Verification ===")
    all_pass = True

    # 1. Single thread acquires and releases cleanly
    print("1. Single thread lock acquire/release...")
    lock = WordCOMLock(timeout=2.0)
    try:
        lock.acquire()
        assert lock._acquired
    finally:
        lock.release()
    assert not lock._acquired
    print("  [OK] Single thread acquires and releases cleanly")

    # 2. Context manager works
    print("2. Context manager...")
    with word_com_lock(timeout=1.0) as lock:
        assert lock._acquired
    print("  [OK] Context manager acquires/releases correctly")

    # 3. Two competing threads serialize access
    print("3. Two threads serialize access...")
    results = []
    def worker(results_list, idx):
        with word_com_lock(timeout=5.0):
            time.sleep(0.05)
            results_list.append(idx)

    t1 = threading.Thread(target=worker, args=(results, 1))
    t2 = threading.Thread(target=worker, args=(results, 2))
    start = time.monotonic()
    t1.start()
    t2.start()
    t1.join()
    t2.join()
    elapsed = time.monotonic() - start
    # Should take ~0.1s total (sequential), not 0.05s (parallel)
    assert elapsed >= 0.08, f"Threads ran in parallel: {elapsed:.3f}s"
    assert set(results) == {1, 2}
    print(f"  [OK] Threads serialized (elapsed: {elapsed:.3f}s)")

    # 4. Timeout triggers on held lock
    print("4. Timeout on held lock...")
    lock1 = WordCOMLock(timeout=0.5)
    lock1.acquire()
    lock2 = WordCOMLock(timeout=0.3)
    try:
        lock2.acquire()
        assert False, "Should have timed out"
    except LockTimeoutError:
        pass
    finally:
        lock1.release()
    print("  [OK] Timeout triggers correctly")

    # 5. cleanup_hung_word runs safely
    print("5. cleanup_hung_word runs safely...")
    code, out = cleanup_hung_word()
    # Either succeeds (returncode 0 or 128 if no process) or handled
    assert isinstance(code, int)
    assert isinstance(out, str)
    print(f"  [OK] cleanup_hung_word runs (code={code})")

    # 6. cleanup_hung_word_if_needed runs safely
    print("6. cleanup_hung_word_if_needed runs safely...")
    result = cleanup_hung_word_if_needed()
    assert isinstance(result, bool)
    print(f"  [OK] cleanup_hung_word_if_needed runs (cleaned={result})")

    # 7. Lock file is cleaned up on context exit even with exception
    print("7. Lock cleanup on exception...")
    lock_path = DEFAULT_LOCK_DIR / DEFAULT_LOCK_FILE
    try:
        with word_com_lock():
            raise ValueError("test exception")
    except ValueError:
        pass
    assert not (DEFAULT_LOCK_DIR / DEFAULT_LOCK_FILE).exists(), "Lock file not cleaned up"
    print("  [OK] Lock file cleaned up on exception")

    print()
    print("=== ALL VERIFICATION CHECKS PASSED ===")
    return True


if __name__ == "__main__":
    run_verification()