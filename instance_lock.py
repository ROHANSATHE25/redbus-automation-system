"""
Single-Instance Process Lock for RedBus Automation.

Prevents two automation instances from concurrently writing to the same SQLite
store or Excel output workbooks. Uses atomic lockfile creation with PID liveness
verification so stale locks from crashed processes are safely recovered.
"""

import json
import os
import time
from datetime import datetime
from typing import Optional


def _is_pid_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    if os.name == "nt":
        try:
            import ctypes
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            handle = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
            if not handle:
                return False
            try:
                exit_code = ctypes.c_ulong()
                if ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                    STILL_ACTIVE = 259
                    return exit_code.value == STILL_ACTIVE
                return True
            finally:
                ctypes.windll.kernel32.CloseHandle(handle)
        except Exception:
            return False
    else:
        try:
            os.kill(pid, 0)
            return True
        except OSError:
            return False


class InstanceLockError(RuntimeError):
    """Raised when another active RedBus Automation process holds the lock."""


class InstanceLock:
    """Context-managed PID-verified single-instance lockfile."""

    def __init__(self, lock_path: str, owner_label: str = "pipeline"):
        self.lock_path = os.path.abspath(lock_path)
        self.owner_label = owner_label
        self._acquired = False

    def acquire(self) -> None:
        os.makedirs(os.path.dirname(self.lock_path), exist_ok=True)
        for _ in range(2):
            try:
                fd = os.open(self.lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                try:
                    payload = {
                        "pid": os.getpid(),
                        "owner": self.owner_label,
                        "acquired_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    }
                    os.write(fd, json.dumps(payload, indent=2).encode("utf-8"))
                finally:
                    os.close(fd)
                self._acquired = True
                return
            except FileExistsError:
                # Inspect existing lockfile to check if holder PID is still alive
                existing_pid = 0
                existing_owner = "unknown"
                try:
                    with open(self.lock_path, "r", encoding="utf-8") as f:
                        info = json.load(f)
                        existing_pid = int(info.get("pid", 0))
                        existing_owner = str(info.get("owner", "unknown"))
                except Exception:
                    existing_pid = 0

                if existing_pid == os.getpid():
                    self._acquired = True
                    return

                if existing_pid > 0 and _is_pid_alive(existing_pid):
                    raise InstanceLockError(
                        f"Another RedBus Automation instance is active "
                        f"(PID={existing_pid}, owner='{existing_owner}', lock='{self.lock_path}')."
                    )

                # Stale lock from a dead process — remove and retry once
                try:
                    os.remove(self.lock_path)
                except OSError:
                    time.sleep(0.05)

        raise InstanceLockError(f"Failed to acquire instance lock: {self.lock_path}")

    def release(self) -> None:
        if not self._acquired:
            return
        try:
            if os.path.isfile(self.lock_path):
                with open(self.lock_path, "r", encoding="utf-8") as f:
                    info = json.load(f)
                if int(info.get("pid", 0)) == os.getpid():
                    os.remove(self.lock_path)
        except Exception:
            try:
                if os.path.isfile(self.lock_path):
                    os.remove(self.lock_path)
            except OSError:
                pass
        finally:
            self._acquired = False

    def __enter__(self) -> "InstanceLock":
        self.acquire()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        self.release()
