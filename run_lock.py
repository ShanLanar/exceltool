# run_lock.py – Einzelinstanz-Schutz via Lock-File
#
# Verhindert, dass zwei exceltool-Instanzen gleichzeitig im selben Verzeichnis
# laufen. Reine Logik, kein tkinter -> headless testbar.

import logging
import os
import time

log = logging.getLogger(__name__)


class RunLockError(Exception):
    """Wird geworfen, wenn bereits eine aktive Instanz läuft."""


class RunLock:
    """
    Context-Manager, der beim Eintritt eine Lock-Datei erzeugt und beim
    Verlassen löscht.

    Existiert bereits eine Lock-Datei und der Prozess läuft noch
    -> RunLockError. Existiert die Lock-Datei, aber der Prozess läuft nicht
    mehr (Absturz) -> Stale-Lock wird überschrieben.
    """

    def __init__(self, lock_path: str):
        self.path = lock_path
        self._owned = False

    def acquire(self) -> bool:
        """Versucht die Sperre zu setzen. Gibt True zurück, wenn erfolgreich."""
        if os.path.exists(self.path):
            try:
                with open(self.path, encoding="utf-8") as f:
                    data = f.read().strip().split("\n")
                old_pid = int(data[0]) if data and data[0] else 0
                if _pid_running(old_pid):
                    log.warning(
                        "Instanz bereits aktiv (PID %s). Neuer Start wird übersprungen.",
                        old_pid)
                    return False
                log.info(
                    "Stale Lock-Datei gefunden (PID %s nicht aktiv), wird überschrieben.",
                    old_pid)
            except Exception:
                pass  # Unlesbare Lock-Datei -> überschreiben

        pid = os.getpid()
        ts = time.strftime("%Y-%m-%d %H:%M:%S")
        try:
            with open(self.path, "w", encoding="utf-8") as f:
                f.write(f"{pid}\n{ts}\n")
            self._owned = True
            return True
        except Exception as e:
            log.error("Lock-Datei konnte nicht erstellt werden: %s", e)
            return True  # im Zweifel weiterarbeiten, Doppellauf ist besser als kein Lauf

    def release(self) -> None:
        """Gibt die Sperre frei."""
        if self._owned and os.path.exists(self.path):
            try:
                os.unlink(self.path)
                self._owned = False
            except Exception as e:
                log.warning("Lock-Datei konnte nicht gelöscht werden: %s", e)

    def __enter__(self) -> "RunLock":
        if not self.acquire():
            raise RunLockError("Instanz bereits aktiv – dieser Start wird übersprungen.")
        return self

    def __exit__(self, *_exc) -> None:
        self.release()


def _pid_running(pid: int) -> bool:
    """Prüft, ob ein Prozess mit dieser PID noch läuft."""
    if pid <= 0:
        return False
    try:
        import psutil
        return psutil.pid_exists(pid)
    except ImportError:
        pass
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False
