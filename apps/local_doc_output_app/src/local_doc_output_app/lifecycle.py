"""Single cross-entry application lifecycle lock and lock ordering contract."""

from __future__ import annotations

import os
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Iterator


class ApplicationLifecycleBusy(RuntimeError):
    """Another launcher or maintenance transaction owns the application lifecycle."""


@contextmanager
def application_lifecycle_lock(
    control_home: Path,
    *,
    timeout_seconds: float = 0.0,
) -> Iterator[None]:
    """Serialize start/stop/update/uninstall/resume across processes.

    Fixed order for callers is: application lifecycle -> launcher record ->
    package lifecycle -> package runtime claim -> workspace mutation.
    """

    if not isinstance(control_home, Path):
        raise TypeError("control_home must be a pathlib.Path")
    if type(timeout_seconds) not in {int, float} or timeout_seconds < 0:
        raise ValueError("timeout_seconds must be non-negative")
    root = Path(os.path.abspath(control_home.expanduser()))
    root.mkdir(parents=True, exist_ok=True)
    isjunction = getattr(os.path, "isjunction", None)
    if root.is_symlink() or (isjunction is not None and isjunction(root)):
        raise ApplicationLifecycleBusy("application lifecycle root is indirect")
    path = root / ".application-lifecycle.lock"
    if path.is_symlink() or (isjunction is not None and isjunction(path)):
        raise ApplicationLifecycleBusy("application lifecycle lock is indirect")
    stream = path.open("a+b")
    locked = False
    deadline = time.monotonic() + float(timeout_seconds)
    try:
        if stream.seek(0, os.SEEK_END) == 0:
            stream.write(b"\0")
            stream.flush()
            os.fsync(stream.fileno())
        while True:
            stream.seek(0)
            try:
                if os.name == "nt":
                    import msvcrt

                    msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
                else:
                    import fcntl

                    fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
                locked = True
                break
            except OSError as exc:
                if time.monotonic() >= deadline:
                    raise ApplicationLifecycleBusy(
                        "another launcher or maintenance transaction owns the application lifecycle"
                    ) from exc
                time.sleep(0.05)
        yield
    finally:
        if locked:
            stream.seek(0)
            if os.name == "nt":
                import msvcrt

                msvcrt.locking(stream.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl

                fcntl.flock(stream.fileno(), fcntl.LOCK_UN)
        stream.close()
