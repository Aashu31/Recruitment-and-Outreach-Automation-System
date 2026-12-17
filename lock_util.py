"""
Word COM Mutex & Hung Process Recovery
Recruitment and Outreach Automation System

Provides a cross-process file-based mutex for serializing MS Word COM
conversions (`docx2pdf`) and a hung-process cleanup helper for Windows.
"""

import errno
import os
import subprocess
import threading
import time
import uuid
from contextlib import contextmanager
from pathlib import Path
from typing import Optional, Tuple


# =============================================================================
# Configuration
# =============================================================================

DEFAULT_LOCK_DIR = Path("scratch")
DEFAULT_LOCK_FILE = "word_com.lock"
DEFAULT_TIMEOUT = 60.0      # seconds
DEFAULT_POLL_INTERVAL = 0.1 # seconds
DEFAULT_STALE_AFTER = 600.0 # seconds before an orphaned lock is reclaimed


# =============================================================================
# File-Based Mutex (Cross-Process Safe)
# =============================================================================

class LockTimeoutError(Exception):
    """Raised when lock acquisition times out."""
    pass


def _pid_is_alive(pid: int) -> Optional[bool]:
    """
    Best-effort liveness probe for a lock holder PID.

    Returns True/False when determinable, or None if the platform cannot tell.
    Never signals or terminates the process (os.kill on Windows would terminate).
    """
    if not isinstance(pid, int) or pid <= 0:
        return False
    if os.name == "nt":
        try:
            import ctypes
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            STILL_ACTIVE = 259
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
            if not handle:
                return False
            try:
                exit_code = ctypes.c_ulong(0)
                if not kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                    return False
                return exit_code.value == STILL_ACTIVE
            finally:
                kernel32.CloseHandle(handle)
        except Exception:
            return None
    try:
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return None


class WordCOMLock:
    """
    Cross-process file-based mutex for serializing Word COM access.
    Uses an exclusive lock file with atomic creation (O_EXCL) and stores a
    `pid:token` owner stamp so only the owner can release it.
    """

    def __init__(
        self,
        lock_dir: Path = DEFAULT_LOCK_DIR,
        lock_file: str = DEFAULT_LOCK_FILE,
        timeout: float = DEFAULT_TIMEOUT,
        poll_interval: float = DEFAULT_POLL_INTERVAL,
        stale_after: float = DEFAULT_STALE_AFTER,
    ):
        self.lock_path = Path(lock_dir) / lock_file
        self.timeout = timeout
        self.poll_interval = poll_interval
        self.stale_after = stale_after
        self._fd: Optional[int] = None
        self._acquired = False
        self._token: Optional[str] = None

    def _read_lock_text(self) -> Optional[str]:
        try:
            return self.lock_path.read_text(encoding="utf-8", errors="replace")
        except OSError:
            return None

    @staticmethod
    def _parse_owner(text: Optional[str]) -> Optional[Tuple[int, str]]:
        if not text:
            return None
        first = text.strip().splitlines()[0].strip() if text.strip() else ""
        if ":" not in first:
            return None
        pid_text, token = first.split(":", 1)
        try:
            pid = int(pid_text)
        except ValueError:
            return None
        if not token:
            return None
        return pid, token

    def _is_stale(self) -> bool:
        """A lock is stale when aged out or its recorded owner PID is dead."""
        try:
            stat = self.lock_path.stat()
        except OSError:
            return False
        age = time.time() - stat.st_mtime
        if age >= self.stale_after:
            return True
        owner = self._parse_owner(self._read_lock_text())
        # Give a live holder a short grace window to finish stamping the file.
        if owner is not None and age > 0.25:
            alive = _pid_is_alive(owner[0])
            if alive is False:
                return True
        return False

    def _reclaim_stale(self) -> bool:
        """Remove a stale lock file without touching a freshly created lock."""
        try:
            before_stat = self.lock_path.stat()
            before_text = self._read_lock_text()
        except OSError:
            return False
        if not self._is_stale():
            return False
        try:
            now_stat = self.lock_path.stat()
            now_text = self._read_lock_text()
        except OSError:
            return False
        if now_stat.st_mtime_ns != before_stat.st_mtime_ns or now_text != before_text:
            return False  # Someone just replaced it; re-evaluate on next loop.
        try:
            tombstone = self.lock_path.with_name(
                f"{self.lock_path.name}.stale.{os.getpid()}.{uuid.uuid4().hex[:8]}"
            )
            os.replace(self.lock_path, tombstone)
            try:
                tombstone.unlink(missing_ok=True)
            except OSError:
                pass
            return True
        except OSError:
            return False

    def acquire(self) -> bool:
        """
        Attempt to acquire the lock with timeout.
        Returns True if acquired, raises LockTimeoutError on timeout.
        """
        start = time.monotonic()
        self.lock_path.parent.mkdir(parents=True, exist_ok=True)
        token = f"{os.getpid()}:{uuid.uuid4().hex}"
        deadline_msg = (
            f"Could not acquire Word COM lock within {self.timeout}s "
            f"(lock file: {self.lock_path})"
        )

        while True:
            try:
                # O_CREAT | O_EXCL | O_WRONLY — atomic exclusive creation
                fd = os.open(
                    self.lock_path,
                    os.O_CREAT | os.O_EXCL | os.O_WRONLY,
                    0o600,
                )
            except OSError as e:
                if e.errno != errno.EEXIST:
                    raise
                if self._is_stale():
                    if time.monotonic() - start >= self.timeout:
                        raise LockTimeoutError(deadline_msg)
                    self._reclaim_stale()
                    time.sleep(self.poll_interval)
                    continue
                if time.monotonic() - start >= self.timeout:
                    raise LockTimeoutError(deadline_msg)
                time.sleep(self.poll_interval)
                continue

            # Stamp ownership immediately so other processes can detect staleness.
            try:
                os.write(fd, token.encode("utf-8"))
                try:
                    os.fsync(fd)
                except OSError:
                    pass
            except OSError:
                try:
                    os.close(fd)
                except OSError:
                    pass
                try:
                    self.lock_path.unlink(missing_ok=True)
                except OSError:
                    pass
                raise
            try:
                os.close(fd)
            except OSError:
                pass

            self._fd = None
            self._token = token
            self._acquired = True
            return True

    def release(self) -> None:
        """Release the lock (idempotent; only removes a lock this owner holds)."""
        if self._fd is not None:
            try:
                os.close(self._fd)
            except OSError:
                pass
            self._fd = None
        if not self._acquired:
            return
        token = self._token
        try:
            content = self.lock_path.read_text(encoding="utf-8", errors="replace")
            if token is not None and content.strip() == token:
                try:
                    self.lock_path.unlink(missing_ok=True)
                except OSError:
                    pass
        except OSError:
            pass
        finally:
            self._token = None
            self._acquired = False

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
    stale_after: float = DEFAULT_STALE_AFTER,
):
    """
    Context manager for Word COM lock.
    Usage:
        with word_com_lock() as lock:
            docx2pdf.convert(docx_path, pdf_path)
    """
    lock = WordCOMLock(
        lock_dir=lock_dir,
        lock_file=lock_file,
        timeout=timeout,
        poll_interval=poll_interval,
        stale_after=stale_after,
    )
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
    stale_after: float = DEFAULT_STALE_AFTER,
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
            stale_after=stale_after,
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
            assert lock_path.read_text(encoding="utf-8").startswith(f"{os.getpid()}:")
            raise ValueError("test exception")
    except ValueError:
        pass
    assert not (DEFAULT_LOCK_DIR / DEFAULT_LOCK_FILE).exists(), "Lock file not cleaned up"
    print("  [OK] Lock file owned/tokenized and cleaned up on exception")

    # 8. Stale lock from a dead/crashed holder is reclaimed
    print("8. Stale lock reclaim...")
    import tempfile
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        stale = tmp_path / DEFAULT_LOCK_FILE
        stale.write_text("99999:dead", encoding="utf-8")
        old = time.time() - 10000
        os.utime(stale, (old, old))
        with WordCOMLock(lock_dir=tmp_path, timeout=1.0, stale_after=600):
            pass
        assert not stale.exists(), "Stale lock was not reclaimed/removed"
    print("  [OK] Stale lock reclaimed and released")

    print()
    print("=== ALL VERIFICATION CHECKS PASSED ===")
    return True


if __name__ == "__main__":
    run_verification()