"""Package-bound Phase B workspace layout and containment checks."""

from __future__ import annotations

import os
import shutil
import time
from collections.abc import Callable
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Iterator

from .canonical_json import parse_canonical_json_bytes, stable_json_bytes
from .errors import RunContractError, StableJsonError, WorkspaceContractError
from .manifest import PhaseBManifest


WORKSPACE_SCHEMA = "phase-b-workspace:v1"
# The app's report-backup watcher holds the lock for a moment every few seconds.
_LOCK_WAIT_SECONDS = 2.0


def replace_directory(source: Path, target: Path) -> None:
    """Replace one directory, tolerating only a short Windows scanner race."""

    for attempt in range(3):
        try:
            os.replace(source, target)
            return
        except PermissionError:
            if os.name != "nt" or attempt == 2:
                raise
            time.sleep(0.05 * (attempt + 1))


# Back-off between the 5 attempts of one state-file replacement (0.75 s total).
STATE_REPLACE_RETRY_DELAYS = (0.05, 0.1, 0.2, 0.4)


def replace_file(source: Path, target: Path) -> None:
    """Replace one file without deleting the destination first; retry bounded Windows access denial.

    On Windows ``os.replace`` fails with ``PermissionError`` (WinError 5) while
    another process holds the source or target open without delete sharing.
    Retry only that error, only on Windows, with a short bounded back-off; the
    last error propagates unchanged so callers keep their failure code.
    """

    for delay in (*STATE_REPLACE_RETRY_DELAYS, None):
        try:
            os.replace(source, target)
            return
        except PermissionError:
            if os.name != "nt" or delay is None:
                raise
            time.sleep(delay)


def _is_link_or_junction(path: Path) -> bool:
    if path.is_symlink():
        return True
    isjunction = getattr(os.path, "isjunction", None)
    return bool(isjunction is not None and isjunction(path))


def ensure_contained(
    root: Path,
    candidate: Path,
    *,
    must_exist: bool = False,
) -> Path:
    """Resolve a path, reject link/junction components, and prove containment."""

    if not isinstance(root, Path) or not isinstance(candidate, Path):
        raise TypeError("root and candidate must be pathlib.Path values")
    lexical_root = Path(os.path.abspath(root))
    lexical_candidate = Path(os.path.abspath(candidate))
    if _is_link_or_junction(lexical_root):
        raise WorkspaceContractError(
            "INVALID_WORKSPACE_ROOT",
            "workspace root must not be a link or junction",
        )
    try:
        lexical_relative = lexical_candidate.relative_to(lexical_root)
        resolved_root = lexical_root.resolve(strict=True)
    except (OSError, RuntimeError) as exc:
        raise WorkspaceContractError(
            "INVALID_WORKSPACE_ROOT",
            "workspace root cannot be resolved",
        ) from exc
    except ValueError as exc:
        raise WorkspaceContractError(
            "WORKSPACE_PATH_ESCAPE",
            "path is outside the assigned workspace",
        ) from exc
    if _is_link_or_junction(resolved_root) or not resolved_root.is_dir():
        raise WorkspaceContractError(
            "INVALID_WORKSPACE_ROOT",
            "workspace root must be a real directory",
        )
    try:
        cursor = lexical_root
        for segment in lexical_relative.parts:
            cursor = cursor / segment
            if (cursor.exists() or cursor.is_symlink()) and _is_link_or_junction(cursor):
                raise WorkspaceContractError(
                    "WORKSPACE_LINK_FORBIDDEN",
                    f"workspace path component {segment!r} is a link or junction",
                )
        resolved_candidate = lexical_candidate.resolve(strict=must_exist)
        relative = resolved_candidate.relative_to(resolved_root)
    except WorkspaceContractError:
        raise
    except (OSError, RuntimeError, ValueError) as exc:
        raise WorkspaceContractError(
            "WORKSPACE_PATH_ESCAPE",
            "path is outside the assigned workspace",
        ) from exc
    return resolved_candidate


def ensure_regular_file(
    root: Path,
    candidate: Path,
    *,
    must_exist: bool = True,
) -> Path:
    """Prove lexical containment and reject an indirect/non-file target."""

    resolved = ensure_contained(root, candidate, must_exist=must_exist)
    lexical = Path(os.path.abspath(candidate))
    if _is_link_or_junction(lexical):
        raise WorkspaceContractError(
            "WORKSPACE_LINK_FORBIDDEN",
            f"file path {lexical.name!r} is a link or junction",
        )
    if must_exist and not lexical.is_file():
        raise WorkspaceContractError(
            "INVALID_WORKSPACE_FILE",
            f"required file is missing: {lexical.name}",
        )
    if lexical.exists() and not lexical.is_file():
        raise WorkspaceContractError(
            "INVALID_WORKSPACE_FILE",
            f"path is not a regular file: {lexical.name}",
        )
    return resolved


def regular_tree_files(root: Path, directory: Path) -> tuple[Path, ...]:
    """Enumerate a real contained tree, checking each directory before descent."""
    resolved = ensure_contained(root, directory, must_exist=True)
    if not resolved.is_dir():
        raise WorkspaceContractError("INVALID_WORKSPACE_LAYOUT", "artifact root is not a directory")
    result = []
    pending = [resolved]
    while pending:
        current = pending.pop()
        for path in sorted(current.iterdir()):
            checked = ensure_contained(root, path, must_exist=True)
            if checked.is_dir():
                pending.append(checked)
            else:
                result.append(ensure_regular_file(root, path, must_exist=True))
    return tuple(sorted(result, key=lambda path: path.relative_to(resolved).as_posix()))


def atomic_write_json(
    path: Path,
    value: dict[str, object],
    *,
    root: Path | None = None,
) -> None:
    """Create or replace one stable JSON state file in its real parent."""

    if not isinstance(path, Path):
        raise TypeError("path must be a pathlib.Path")
    guard_root = path.parent if root is None else root
    ensure_contained(guard_root, path.parent, must_exist=True)
    ensure_regular_file(guard_root, path, must_exist=False)
    parent = Path(os.path.abspath(path.parent))
    data = stable_json_bytes(value)
    temporary = parent / f".{path.name}.{os.getpid()}.tmp"
    if temporary.exists() or temporary.is_symlink():
        raise WorkspaceContractError(
            "STATE_TEMP_PATH_EXISTS",
            f"temporary state path already exists: {temporary.name}",
        )
    try:
        with temporary.open("xb") as stream:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        if temporary.read_bytes() != data:
            raise OSError("state write verification failed")
        replace_file(temporary, path)
        if path.read_bytes() != data:
            raise OSError("state replacement verification failed")
    except Exception as exc:
        try:
            temporary.unlink(missing_ok=True)
        except OSError:
            pass
        if isinstance(exc, WorkspaceContractError):
            raise
        raise WorkspaceContractError(
            "STATE_ATOMIC_WRITE_FAILED",
            f"could not persist {path.name}",
        ) from exc


def exclusive_write_json(
    path: Path,
    value: dict[str, object],
    *,
    root: Path,
) -> None:
    """Create one stable JSON state file without replacing a concurrent claim."""

    ensure_contained(root, path.parent, must_exist=True)
    ensure_regular_file(root, path, must_exist=False)
    data = stable_json_bytes(value)
    try:
        with path.open("xb") as stream:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        if path.read_bytes() != data:
            raise OSError("exclusive state write verification failed")
    except FileExistsError as exc:
        raise WorkspaceContractError(
            "STATE_PATH_ALREADY_EXISTS",
            f"state path already exists: {path.name}",
        ) from exc
    except Exception as exc:
        try:
            if path.exists() and not _is_link_or_junction(path):
                path.unlink(missing_ok=True)
        except OSError:
            pass
        if isinstance(exc, WorkspaceContractError):
            raise
        raise WorkspaceContractError(
            "STATE_EXCLUSIVE_WRITE_FAILED",
            f"could not exclusively persist {path.name}",
        ) from exc


def read_stable_json(
    path: Path,
    *,
    root: Path | None = None,
) -> dict[str, object]:
    if not isinstance(path, Path):
        raise TypeError("path must be a pathlib.Path")
    guard_root = path.parent if root is None else root
    ensure_regular_file(guard_root, path, must_exist=True)
    try:
        data = path.read_bytes()
    except OSError as exc:
        raise WorkspaceContractError(
            "STATE_READ_FAILED",
            f"could not read {path.name}",
        ) from exc
    try:
        return parse_canonical_json_bytes(data)
    except StableJsonError as exc:
        raise WorkspaceContractError(
            "INVALID_STATE_BYTES",
            f"{path.name} is not canonical stable JSON ({exc.code})",
        ) from exc


@dataclass(frozen=True, slots=True)
class WorkspaceLayout:
    root: Path
    metadata_directory: Path
    workspace_record: Path
    active_run_record: Path
    inputs: Path
    references: Path
    state_current: Path
    state_backups: Path
    runs: Path
    outputs: Path
    history: Path

    @classmethod
    def at(cls, root: Path) -> "WorkspaceLayout":
        # Preserve the lexical root so validation can still see a symlink or
        # junction instead of resolving it away before the security check.
        root = Path(os.path.abspath(root))
        metadata = root / ".ldos"
        return cls(
            root=root,
            metadata_directory=metadata,
            workspace_record=metadata / "workspace.json",
            active_run_record=metadata / "active_run.json",
            inputs=root / "inputs",
            references=root / "references",
            state_current=root / "state" / "current",
            state_backups=root / "state" / "backups",
            runs=root / "runs",
            outputs=root / "outputs",
            history=root / "history",
        )

    @property
    def formal_output_current(self) -> Path:
        return self.outputs / "current"

    @property
    def mutation_lock(self) -> Path:
        return self.metadata_directory / "mutation.lock"

    def run_root(self, run_id: str) -> Path:
        if not isinstance(run_id, str) or not run_id or any(
            character not in "abcdefghijklmnopqrstuvwxyz0123456789-"
            for character in run_id
        ):
            raise WorkspaceContractError("INVALID_RUN_ID", "run_id is invalid")
        return ensure_contained(self.root, self.runs / run_id)


@contextmanager
def workspace_mutation_lock(layout: WorkspaceLayout) -> Iterator[None]:
    """Hold a process-released exclusive lock around one workspace mutation."""

    validate_workspace(layout)
    lock_path = layout.mutation_lock
    ensure_regular_file(layout.root, lock_path, must_exist=False)
    stream = lock_path.open("a+b")
    locked = False
    try:
        if stream.seek(0, os.SEEK_END) == 0:
            stream.write(b"\0")
            stream.flush()
            os.fsync(stream.fileno())
        deadline = time.monotonic() + _LOCK_WAIT_SECONDS
        while not locked:
            stream.seek(0)
            try:
                if os.name == "nt":
                    import msvcrt

                    msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
                else:
                    import fcntl

                    fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
                locked = True
            except OSError as exc:
                if time.monotonic() >= deadline:
                    raise WorkspaceContractError(
                        "WORKSPACE_MUTATION_BUSY",
                        "another process is mutating the active workspace",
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


def _workspace_record(
    manifest: PhaseBManifest,
    package_identity: str,
    workspace_id: str,
) -> dict[str, object]:
    return {
        "schema_version": WORKSPACE_SCHEMA,
        "workspace_id": workspace_id,
        "package_id": manifest.package_id,
        "package_version": manifest.package_version,
        "package_identity": package_identity,
        "lifecycle_mode": manifest.lifecycle_mode,
    }


def create_workspace(
    workspace_parent: Path,
    manifest: PhaseBManifest,
    package_identity: str,
) -> WorkspaceLayout:
    """Create or verify one deterministic package-bound workspace."""

    if not isinstance(workspace_parent, Path):
        raise TypeError("workspace_parent must be a pathlib.Path")
    if not isinstance(manifest, PhaseBManifest):
        raise TypeError("manifest must be a PhaseBManifest")
    if (
        not isinstance(package_identity, str)
        or len(package_identity) != 64
        or any(character not in "0123456789abcdef" for character in package_identity)
    ):
        raise WorkspaceContractError(
            "INVALID_PACKAGE_IDENTITY",
            "package_identity must be lowercase SHA-256",
        )
    workspace_parent.mkdir(parents=True, exist_ok=True)
    if _is_link_or_junction(workspace_parent):
        raise WorkspaceContractError(
            "WORKSPACE_LINK_FORBIDDEN",
            "workspace parent must not be a link or junction",
        )
    workspace_id = f"ws-{manifest.package_id}-{package_identity[:16]}"
    root = workspace_parent / workspace_id
    expected_record = _workspace_record(manifest, package_identity, workspace_id)
    if _is_link_or_junction(root):
        raise WorkspaceContractError(
            "WORKSPACE_LINK_FORBIDDEN",
            "workspace root must not be a link or junction",
        )
    if root.exists():
        layout = WorkspaceLayout.at(root)
        actual = read_stable_json(layout.workspace_record, root=layout.root)
        if actual != expected_record:
            raise WorkspaceContractError(
                "WORKSPACE_IDENTITY_MISMATCH",
                "existing workspace is bound to a different package identity",
            )
        validate_workspace(layout, expected_record)
        return layout

    temporary = workspace_parent / f".{workspace_id}.create"
    if temporary.exists() or _is_link_or_junction(temporary):
        raise WorkspaceContractError(
            "WORKSPACE_TEMP_PATH_EXISTS",
            "workspace creation path already exists",
        )
    try:
        layout = WorkspaceLayout.at(temporary)
        for directory in (
            layout.metadata_directory,
            layout.inputs,
            layout.references,
            layout.state_current,
            layout.state_backups,
            layout.runs,
            layout.outputs,
            layout.history,
        ):
            directory.mkdir(parents=True, exist_ok=True)
        atomic_write_json(layout.workspace_record, expected_record, root=layout.root)
        replace_directory(temporary, root)
    except Exception as exc:
        try:
            if temporary.exists() and not _is_link_or_junction(temporary):
                shutil.rmtree(temporary)
        except OSError:
            pass
        if isinstance(exc, WorkspaceContractError):
            raise
        raise WorkspaceContractError(
            "WORKSPACE_CREATE_FAILED",
            "could not create the package workspace",
        ) from exc
    final_layout = WorkspaceLayout.at(root)
    validate_workspace(final_layout, expected_record)
    return final_layout


def validate_workspace(
    layout: WorkspaceLayout,
    expected_record: dict[str, object] | None = None,
) -> dict[str, object]:
    if not isinstance(layout, WorkspaceLayout):
        raise TypeError("layout must be a WorkspaceLayout")
    if _is_link_or_junction(layout.root) or not layout.root.is_dir():
        raise WorkspaceContractError(
            "INVALID_WORKSPACE_ROOT",
            "workspace root is missing or indirect",
        )
    for directory in (
        layout.metadata_directory,
        layout.inputs,
        layout.references,
        layout.state_current,
        layout.state_backups,
        layout.runs,
        layout.outputs,
        layout.history,
    ):
        if directory == layout.state_current and not directory.exists():
            from .history_restore import allows_interrupted_state_gap
            if allows_interrupted_state_gap(layout):
                continue
        ensure_contained(layout.root, directory, must_exist=True)
        if not directory.is_dir():
            raise WorkspaceContractError(
                "INVALID_WORKSPACE_LAYOUT",
                f"required directory is missing: {directory.relative_to(layout.root)}",
            )
    ensure_contained(layout.root, layout.workspace_record, must_exist=True)
    if _is_link_or_junction(layout.workspace_record) or not layout.workspace_record.is_file():
        raise WorkspaceContractError(
            "INVALID_WORKSPACE_LAYOUT",
            "workspace record is missing or indirect",
        )
    record = read_stable_json(layout.workspace_record, root=layout.root)
    if expected_record is not None and record != expected_record:
        raise WorkspaceContractError(
            "WORKSPACE_IDENTITY_MISMATCH",
            "workspace record does not match the assigned package",
        )
    return record


def _is_valid_candidate_dir_name(name: object) -> bool:
    if type(name) is not str:
        return False
    if name == "candidate":
        return True
    if not name.startswith("candidate-selected-"):
        return False
    suffix = name.removeprefix("candidate-selected-")
    return len(suffix) == 32 and all(c in "0123456789abcdef" for c in suffix)


def _has_any_candidate_dir(layout: WorkspaceLayout) -> bool:
    if _is_link_or_junction(layout.runs) or not layout.runs.is_dir():
        return False
    try:
        run_dirs = list(layout.runs.iterdir())
    except OSError:
        return False
    for run_dir in run_dirs:
        if _is_link_or_junction(run_dir) or not run_dir.is_dir():
            continue
        try:
            for child in run_dir.iterdir():
                if child.name == "candidate" or child.name.startswith("candidate-selected-"):
                    return True
        except OSError:
            continue
    return False


def _safe_remove_workspace_tree(path: Path, root: Path) -> None:
    if not path.exists():
        return
    ensure_contained(root, path, must_exist=True)
    if _is_link_or_junction(path) or not path.is_dir():
        raise WorkspaceContractError(
            "INVALID_WORKSPACE_LAYOUT",
            f"refusing to remove indirect path {path.name!r}",
        )
    shutil.rmtree(path)


def cleanup_residual_candidates(
    layout: WorkspaceLayout,
    *,
    remove_tree: Callable[[Path, Path], None] | None = None,
) -> tuple[Path, ...]:
    """Best-effort delete recorded residual candidate dirs for settled runs.

    Caller must hold ``workspace_mutation_lock(layout)``. Never raises or
    blocks; returns any recorded residual directories that still remain on disk.
    """
    if _is_link_or_junction(layout.runs) or not layout.runs.is_dir():
        return ()
    remover = _safe_remove_workspace_tree if remove_tree is None else remove_tree
    active_run_id: str | None = None
    if layout.active_run_record.exists() and not _is_link_or_junction(layout.active_run_record):
        try:
            active_record = read_stable_json(layout.active_run_record, root=layout.root)
            candidate_active_id = active_record.get("run_id")
            if type(candidate_active_id) is str:
                active_run_id = candidate_active_id
        except (OSError, WorkspaceContractError, ValueError):
            active_run_id = None
    try:
        run_dirs = sorted(layout.runs.iterdir(), key=lambda item: item.name)
    except OSError:
        return ()
    unresolved: list[Path] = []
    for run_dir in run_dirs:
        if _is_link_or_junction(run_dir) or not run_dir.is_dir():
            continue
        if active_run_id is not None and run_dir.name == active_run_id:
            continue
        try:
            has_candidate_child = any(
                child.name == "candidate" or child.name.startswith("candidate-selected-")
                for child in run_dir.iterdir()
            )
        except OSError:
            continue
        if not has_candidate_child:
            continue
        settlement_path = run_dir / "settlement.json"
        run_json_path = run_dir / "run.json"
        if (
            _is_link_or_junction(settlement_path)
            or not settlement_path.is_file()
            or _is_link_or_junction(run_json_path)
            or not run_json_path.is_file()
        ):
            continue
        try:
            settlement = read_stable_json(settlement_path, root=layout.root)
            run_record = read_stable_json(run_json_path, root=layout.root)
        except (OSError, WorkspaceContractError, ValueError):
            continue
        settlement_run_id = settlement.get("run_id")
        settlement_disposition = settlement.get("disposition")
        if (
            type(settlement_run_id) is not str
            or settlement_run_id != run_dir.name
            or run_record.get("run_id") != settlement_run_id
            or run_record.get("state") != "IDLE"
            or run_record.get("actionable_candidate") is not False
            or type(settlement_disposition) is not str
            or not settlement_disposition
            or run_record.get("settlement_disposition") != settlement_disposition
        ):
            continue
        residual = run_record.get("residual_candidate_dirs")
        if type(residual) is not list or not residual:
            continue
        if not all(_is_valid_candidate_dir_name(name) for name in residual):
            continue
        remaining: list[str] = []
        for name in residual:
            target = run_dir / name
            if not target.exists() and not _is_link_or_junction(target):
                continue
            if _is_link_or_junction(target) or not target.is_dir():
                remaining.append(name)
                unresolved.append(target)
                continue
            try:
                ensure_contained(run_dir, target, must_exist=True)
                remover(target, layout.root)
            except (OSError, WorkspaceContractError, RunContractError):
                pass
            if target.exists() or _is_link_or_junction(target):
                remaining.append(name)
                unresolved.append(target)
        if remaining != residual:
            run_record["residual_candidate_dirs"] = remaining
            try:
                atomic_write_json(run_json_path, run_record, root=layout.root)
            except (OSError, WorkspaceContractError):
                pass
    return tuple(unresolved)


def is_workspace_stable_idle(layout: WorkspaceLayout) -> bool:
    """Return true only when no active run or actionable candidate remains."""

    validate_workspace(layout)
    if (layout.metadata_directory / "history_restore.json").exists():
        return False
    if layout.active_run_record.exists() or layout.active_run_record.is_symlink():
        return False
    for parent in (layout.outputs, layout.state_current.parent):
        for path in parent.iterdir():
            if path.name.startswith((".next-", ".previous-", ".restore-")):
                return False
    for run_directory in layout.runs.iterdir():
        if _is_link_or_junction(run_directory) or not run_directory.is_dir():
            return False
        settlement = run_directory / "settlement.json"
        if _is_link_or_junction(settlement) or not settlement.is_file():
            return False
        try:
            settlement_data = read_stable_json(settlement, root=layout.root)
        except WorkspaceContractError:
            return False
        candidate = run_directory / "candidate"
        if candidate.exists() or _is_link_or_junction(candidate):
            if _is_link_or_junction(candidate) or not candidate.is_dir():
                return False
            run_record_path = run_directory / "run.json"
            if _is_link_or_junction(run_record_path) or not run_record_path.is_file():
                return False
            try:
                run_record = read_stable_json(run_record_path, root=layout.root)
            except WorkspaceContractError:
                return False
            settlement_run_id = settlement_data.get("run_id")
            settlement_disposition = settlement_data.get("disposition")
            residual = run_record.get("residual_candidate_dirs")
            if (
                type(settlement_run_id) is not str
                or settlement_run_id != run_directory.name
                or run_record.get("run_id") != settlement_run_id
                or run_record.get("state") != "IDLE"
                or run_record.get("actionable_candidate") is not False
                or type(settlement_disposition) is not str
                or not settlement_disposition
                or run_record.get("settlement_disposition") != settlement_disposition
                or type(residual) is not list
                or "candidate" not in residual
                or not all(_is_valid_candidate_dir_name(name) for name in residual)
            ):
                return False
    return True
