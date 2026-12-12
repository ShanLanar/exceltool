"""
pytest-Tests für run_lock.py (Einzelinstanz-Schutz). Reine Logik, kein tkinter.

Lauf:  pytest test_run_lock.py   (oder:  python test_run_lock.py)
"""

import os
import tempfile

from run_lock import RunLock, RunLockError


def check(cond, msg):
    if cond:
        print(f"  ok   - {msg}")
    else:
        print(f"  FAIL - {msg}")
        raise AssertionError(msg)


def test_acquire_creates_lock_file():
    print("test_acquire_creates_lock_file")
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, "test.lock")
        lock = RunLock(path)
        check(lock.acquire(), "erste Sperre erfolgreich")
        check(os.path.exists(path), "Lock-Datei wurde angelegt")
        with open(path, encoding="utf-8") as f:
            pid_line = f.readline().strip()
        check(pid_line == str(os.getpid()), f"Lock-Datei enthält eigene PID -> {pid_line!r}")
        lock.release()
        check(not os.path.exists(path), "Lock-Datei nach release() entfernt")


def test_second_acquire_blocked_while_running():
    print("test_second_acquire_blocked_while_running")
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, "test.lock")
        lock1 = RunLock(path)
        check(lock1.acquire(), "erste Sperre erfolgreich")
        lock2 = RunLock(path)
        check(not lock2.acquire(), "zweite Sperre blockiert, solange Prozess läuft")
        lock1.release()
        check(lock2.acquire(), "nach release() wieder frei")
        lock2.release()


def test_stale_lock_is_overwritten():
    print("test_stale_lock_is_overwritten")
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, "test.lock")
        # Lock mit einer garantiert nicht laufenden PID simulieren
        with open(path, "w", encoding="utf-8") as f:
            f.write("999999999\n2000-01-01 00:00:00\n")
        lock = RunLock(path)
        check(lock.acquire(), "Stale Lock wird überschrieben, Sperre gelingt")
        lock.release()


def test_context_manager_raises_when_locked():
    print("test_context_manager_raises_when_locked")
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, "test.lock")
        lock1 = RunLock(path)
        with lock1:
            raised = False
            try:
                with RunLock(path):
                    pass
            except RunLockError:
                raised = True
            check(raised, "RunLockError bei bereits aktiver Sperre")
        check(not os.path.exists(path), "Lock-Datei nach with-Block entfernt")


def main():
    tests = [
        test_acquire_creates_lock_file,
        test_second_acquire_blocked_while_running,
        test_stale_lock_is_overwritten,
        test_context_manager_raises_when_locked,
    ]
    failures = []
    for t in tests:
        try:
            t()
        except AssertionError as e:
            failures.append(f"{t.__name__}: {e}")
        except Exception as e:  # noqa: BLE001
            failures.append(f"{t.__name__}: unerwartet {e!r}")
    print("\n" + ("=" * 50))
    if failures:
        print(f"FEHLGESCHLAGEN: {len(failures)} Test(s)")
        for m in failures:
            print(f"  - {m}")
        raise SystemExit(1)
    print("ALLE TESTS BESTANDEN")


if __name__ == "__main__":
    main()
