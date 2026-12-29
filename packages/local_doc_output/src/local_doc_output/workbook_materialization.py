"""Business-neutral materialization for supported source workbooks."""

from __future__ import annotations

import os
import hashlib
import json
import shutil
import subprocess
import time
import warnings
from dataclasses import dataclass, field
from pathlib import Path
from tempfile import TemporaryDirectory, gettempdir, mkstemp
from typing import Mapping, Protocol


SUPPORTED_SOURCE_WORKBOOK_SUFFIXES = frozenset({".xls", ".xlsx"})
LEGACY_XLS_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")
DEFAULT_LIBREOFFICE_TIMEOUT_SECONDS = 120
LIBREOFFICE_PROFILE_PREFIX = "ldos-lo-profile-"


class WorkbookMaterializationError(ValueError):
    """A source workbook could not be materialized for neutral serialization."""


class TemporaryCleanupWarning(RuntimeWarning):
    """An owned, non-transactional scratch directory could not yet be removed."""


class NonCriticalTemporaryDirectory(TemporaryDirectory):
    """Keep Windows error 145 scratch cleanup separate from conversion results.

    Use only for disposable tool scratch/profile directories, never candidates,
    snapshots, backups or formal transaction directories. Other cleanup errors
    still fail a successful operation. During an existing failure, cleanup must
    not replace that original exception (including cancellation).
    """

    def __exit__(self, exc_type, exc_value, traceback):
        try:
            return super().__exit__(exc_type, exc_value, traceback)
        except OSError as cleanup_error:
            winerror = getattr(cleanup_error, "winerror", None)
            if exc_value is None and winerror != 145:
                raise
            # No exception text or tool output: either can contain input data.
            notice = (
                "Disposable tool directory cleanup deferred "
                f"({type(cleanup_error).__name__}, winerror={winerror}, "
                f"errno={cleanup_error.errno}); the primary result is retained."
            )
            if exc_value is not None:
                exc_value.add_note(notice)
            try:
                warnings.warn(notice, TemporaryCleanupWarning, stacklevel=2)
            except Exception:
                # A warnings-as-errors policy cannot turn successful conversion
                # into invalid material, or replace the original tool failure.
                pass
            return False


class LegacyWorkbookConverter(Protocol):
    """Convert one legacy .xls workbook into one isolated .xlsx workbook."""

    def convert(
        self,
        source_path: Path,
        destination_directory: Path,
    ) -> Path:
        """Return the converted .xlsx path inside destination_directory."""


def _windows_user_temp() -> Path:
    # App/launcher TEMP may point deep into its control directory. Read the user's
    # actual Windows setting, without changing the app or machine environment.
    import winreg
    candidates = []
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, "Environment") as key:
            value, _ = winreg.QueryValueEx(key, "TEMP")
            if isinstance(value, str):
                candidates.append(Path(os.path.expandvars(value)))
    except OSError:
        pass
    if os.environ.get("LOCALAPPDATA"):
        candidates.append(Path(os.environ["LOCALAPPDATA"]) / "Temp")
    for path in candidates:
        if path.is_absolute() and path.is_dir():
            return path.resolve()
    raise WorkbookMaterializationError("Windows user temporary directory is unavailable")


def office_temporary_environment() -> tuple[Path, dict[str, str]]:
    """Isolate only Office's TEMP/profile; retain all other child settings."""
    root = _windows_user_temp() if os.name == "nt" else Path(gettempdir())
    environment = os.environ.copy()
    environment.update(TEMP=str(root), TMP=str(root))
    if "TMPDIR" in environment:
        environment["TMPDIR"] = str(root)
    return root, environment


def _environment_value(environment: Mapping[str, str], key: str) -> str | None:
    target = key.casefold()
    for candidate_key, value in environment.items():
        if candidate_key.casefold() == target and value.strip():
            return value.strip()
    return None


def _executable_candidates(path: Path) -> tuple[Path, ...]:
    if path.is_file():
        return (path,)
    return tuple(
        candidate
        for directory in (path, path / "program")
        for candidate in (
            directory / "soffice.com",
            directory / "soffice.exe",
            directory / "soffice",
            directory / "libreoffice",
        )
    )


def _first_existing_file(candidates: tuple[Path, ...]) -> Path | None:
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def discover_libreoffice_executable(
    environment: Mapping[str, str] | None = None,
) -> Path:
    """Resolve one explicit or locally installed LibreOffice executable."""

    current_environment = os.environ if environment is None else environment
    for key in ("SOFFICE_PATH", "LIBREOFFICE_PATH"):
        configured = _environment_value(current_environment, key)
        if configured is None:
            continue
        resolved = _first_existing_file(_executable_candidates(Path(configured)))
        if resolved is None:
            raise WorkbookMaterializationError(
                f"{key} does not identify a LibreOffice executable"
            )
        return resolved

    path_value = _environment_value(current_environment, "PATH")
    for name in ("soffice.com", "soffice.exe", "soffice", "libreoffice"):
        located = shutil.which(name, path=path_value)
        if located:
            path = Path(located)
            if path.is_file():
                return path.resolve()

    standard_candidates: list[Path] = []
    for key in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"):
        root = _environment_value(current_environment, key)
        if root:
            standard_candidates.extend(
                _executable_candidates(Path(root) / "LibreOffice")
            )
    local_app_data = _environment_value(current_environment, "LOCALAPPDATA")
    if local_app_data:
        standard_candidates.extend(
            _executable_candidates(
                Path(local_app_data) / "Programs" / "LibreOffice"
            )
        )

    resolved = _first_existing_file(tuple(standard_candidates))
    if resolved is not None:
        return resolved
    raise WorkbookMaterializationError(
        "LibreOffice executable was not found; install LibreOffice or set "
        "SOFFICE_PATH"
    )


def validate_legacy_xls_signature(path: Path) -> None:
    """Reject a mislabeled or truncated legacy workbook before conversion."""

    try:
        with path.open("rb") as stream:
            signature = stream.read(len(LEGACY_XLS_SIGNATURE))
    except OSError as exc:
        raise WorkbookMaterializationError(
            f"legacy workbook {path.name!r} could not be read"
        ) from exc
    if signature != LEGACY_XLS_SIGNATURE:
        raise WorkbookMaterializationError(
            f"legacy workbook {path.name!r} does not have an OLE2 .xls signature"
        )


@dataclass(frozen=True, slots=True)
class LibreOfficeWorkbookConverter:
    """Use one explicit LibreOffice executable for isolated .xls conversion."""

    executable: Path
    timeout_seconds: int = DEFAULT_LIBREOFFICE_TIMEOUT_SECONDS
    cache_directory: Path | None = None
    batch_sources: tuple[Path, ...] = ()
    _batch_failures: dict[str, Exception] = field(default_factory=dict, compare=False, repr=False)
    _batch_completed: set[str] = field(default_factory=set, compare=False, repr=False)

    def __post_init__(self) -> None:
        if not isinstance(self.executable, Path):
            raise TypeError("executable must be a pathlib.Path")
        if not self.executable.is_file():
            raise WorkbookMaterializationError(
                "LibreOffice executable does not name an existing file"
            )
        if type(self.timeout_seconds) is not int or self.timeout_seconds <= 0:
            raise ValueError("timeout_seconds must be a positive integer")

    @classmethod
    def discover(
        cls,
        environment: Mapping[str, str] | None = None,
    ) -> "LibreOfficeWorkbookConverter":
        return cls(discover_libreoffice_executable(environment))

    def _cache_paths(self, source_path):
        from local_doc_output.phase_b.workspaces import ensure_contained
        if source_path.is_symlink() or not source_path.is_file() or source_path.suffix.lower() != ".xls":
            raise WorkbookMaterializationError("source must be a regular .xls file")
        digest = hashlib.sha256(source_path.read_bytes()).hexdigest()
        stat = self.executable.stat()
        tool = hashlib.sha256(f"xls-batch-v1:{self.executable.resolve()}:{stat.st_size}:{stat.st_mtime_ns}".encode()).hexdigest()
        root = ensure_contained(self.cache_directory, self.cache_directory / tool)
        root.mkdir(exist_ok=True)
        return digest, ensure_contained(self.cache_directory, root / (digest + ".xlsx")), ensure_contained(self.cache_directory, root / (digest + ".json"))

    def copy_cached(self, source_path: Path, destination_directory: Path) -> Path | None:
        """Copy a verified derivative into the existing per-material scratch contract."""
        if self.cache_directory is None:
            return None
        digest, artifact, receipt = self._cache_paths(source_path)
        if not artifact.is_file() or not receipt.is_file():
            return None
        try:
            binding = json.loads(receipt.read_text(encoding="utf-8"))
            data = artifact.read_bytes()
            if binding != {"source_sha256": digest, "converted_sha256": hashlib.sha256(data).hexdigest()}:
                return None
        except (ValueError, OSError, UnicodeError):
            return None
        if destination_directory.is_symlink() or not destination_directory.is_dir() or any(destination_directory.iterdir()):
            raise WorkbookMaterializationError("destination_directory must be an empty regular directory")
        output = destination_directory / (source_path.stem + ".xlsx")
        output.write_bytes(data)
        return output.resolve()

    def convert(self, source_path: Path, destination_directory: Path) -> Path:
        if self.cache_directory is None:
            return self._convert(source_path, destination_directory, suffix=".xls")
        result = self.copy_cached(source_path, destination_directory)
        if result is not None:
            return result
        if str(source_path) not in self._batch_completed:
            self._convert_batch(tuple(dict.fromkeys((*self.batch_sources, source_path))))
        result = self.copy_cached(source_path, destination_directory)
        if result is None:
            raise self._batch_failures.get(str(source_path), WorkbookMaterializationError(
                f"LibreOffice conversion did not produce a result for {source_path.name}"))
        return result

    def _convert_batch(self, sources: tuple[Path, ...]) -> None:
        from local_doc_output.phase_b.workspaces import atomic_write_json, replace_file
        temporary_root, environment = office_temporary_environment()
        with NonCriticalTemporaryDirectory(prefix="ldos-xls-batch-", dir=temporary_root) as temporary:
            scratch = Path(temporary)
            inputs, outputs, profile = scratch / "inputs", scratch / "outputs", scratch / "profile"
            inputs.mkdir(); outputs.mkdir(); profile.mkdir()
            pending = {}
            for source in sources:
                self._batch_completed.add(str(source))
                try:
                    validate_legacy_xls_signature(source)
                    digest, artifact, receipt = self._cache_paths(source)
                    # Check through the same cache validation, without entering convert/Office.
                    with NonCriticalTemporaryDirectory(prefix="cache-check-", dir=scratch) as check:
                        if self.copy_cached(source, Path(check)) is not None:
                            continue
                    isolated = inputs / (digest + ".xls")
                    if not isolated.exists():
                        isolated.write_bytes(source.read_bytes())
                    if hashlib.sha256(isolated.read_bytes()).hexdigest() != digest:
                        raise WorkbookMaterializationError("XLS source changed before batch conversion")
                    pending[str(source)] = (source, digest, artifact, receipt)
                except Exception as error:
                    self._batch_failures[str(source)] = error
            if not pending:
                return
            command = (str(self.executable.resolve()), f"-env:UserInstallation={profile.resolve().as_uri()}",
                       "--headless", "--nologo", "--nodefault", "--nofirststartwizard", "--norestore",
                       "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(outputs.resolve()),
                       *(str(path.resolve()) for path in sorted(inputs.iterdir())))
            failure = None
            attempt = {"attempt": 1, "substep": "xls_to_xlsx"}
            started = time.monotonic()
            try:
                completed = subprocess.run(command, check=False, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                           timeout=self.timeout_seconds, env=environment)
                attempt["returncode"] = completed.returncode
                if completed.returncode:
                    attempt["outcome"] = "failed"
                    failure = f"LibreOffice conversion failed with exit code {completed.returncode}"
            except (OSError, subprocess.TimeoutExpired) as error:
                attempt["outcome"] = "timeout" if isinstance(error, subprocess.TimeoutExpired) else type(error).__name__
                failure = f"LibreOffice batch conversion could not complete ({type(error).__name__})"
            stored = set()
            for key, (source, digest, artifact, receipt) in pending.items():
                outcome = attempt.get("outcome")
                try:
                    output = outputs / (digest + ".xlsx")
                    if source.is_symlink() or hashlib.sha256(source.read_bytes()).hexdigest() != digest:
                        raise WorkbookMaterializationError("original XLS changed during batch conversion")
                    if digest in stored:
                        continue
                    if output.is_symlink() or not output.is_file() or not output.stat().st_size:
                        outcome = outcome or "missing_output"
                        raise WorkbookMaterializationError(failure or "LibreOffice did not produce the expected XLSX")
                    # A timed-out Office process can leave a nonempty partial ZIP.
                    # Cache only a completely readable workbook; valid siblings survive.
                    from openpyxl import load_workbook
                    workbook = load_workbook(output)
                    workbook.close()
                    data = output.read_bytes()
                    # Office's TEMP and the workspace cache may be on different
                    # drives; stage beside the cache entry, then replace atomically.
                    handle, staged_name = mkstemp(prefix=f".{artifact.name}.", suffix=".tmp", dir=artifact.parent)
                    staged = Path(staged_name)
                    try:
                        with os.fdopen(handle, "wb") as stream:
                            stream.write(data)
                        replace_file(staged, artifact)
                    finally:
                        staged.unlink(missing_ok=True)
                    atomic_write_json(receipt, {"source_sha256": digest, "converted_sha256": hashlib.sha256(data).hexdigest()})
                    stored.add(digest)
                except Exception as error:
                    wrapped = WorkbookMaterializationError(f"{source.name}: {error}")
                    wrapped.diagnostic_component = "conversion"
                    wrapped.operation_diagnostic = {"component": "conversion", "stage": "CONVERTING",
                        "substep": attempt["substep"],
                        "conversion_attempts": [{**attempt, "outcome": outcome or type(error).__name__}],
                        "tool_path": str(self.executable.resolve()), "source_names": [source.name],
                        "elapsed_ms": round((time.monotonic() - started) * 1000), "timeout_ms": self.timeout_seconds * 1000}
                    self._batch_failures[key] = wrapped

    def recalculate(self, source_path: Path, destination_directory: Path) -> "RecalculatedWorkbook":
        """Recalculate an isolated XLSX copy; never give Office the original path."""
        if source_path.suffix.lower() != ".xlsx" or source_path.is_symlink() or not source_path.is_file():
            raise WorkbookMaterializationError("source must be a regular .xlsx file")
        temporary_root, environment = office_temporary_environment()
        with NonCriticalTemporaryDirectory(prefix="ldos-xlsx-input-", dir=temporary_root) as temporary:
            isolated = Path(temporary) / "source.xlsx"
            shutil.copyfile(source_path, isolated)
            result = self._convert(isolated, destination_directory, suffix=".xlsx")
            version = subprocess.run((str(self.executable.resolve()), "--version"),
                                     capture_output=True, timeout=self.timeout_seconds, env=environment)
            tool_version = version.stdout.decode("utf-8", errors="replace").strip()
            if version.returncode or not tool_version.startswith("LibreOffice "):
                raise WorkbookMaterializationError("LibreOffice version is unavailable")
            return RecalculatedWorkbook(result, tool_version)

    def _convert(
        self, source_path: Path, destination_directory: Path, *, suffix: str,
    ) -> Path:
        if not isinstance(source_path, Path):
            raise TypeError("source_path must be a pathlib.Path")
        if not isinstance(destination_directory, Path):
            raise TypeError("destination_directory must be a pathlib.Path")
        if (
            source_path.suffix.lower() != suffix
            or source_path.is_symlink()
            or not source_path.is_file()
        ):
            raise WorkbookMaterializationError(
                f"source_path must name an existing non-symlink {suffix} file"
            )
        if suffix == ".xls":
            validate_legacy_xls_signature(source_path)
        if (
            destination_directory.is_symlink()
            or not destination_directory.exists()
            or not destination_directory.is_dir()
            or any(destination_directory.iterdir())
        ):
            raise WorkbookMaterializationError(
                "destination_directory must be an existing empty non-symlink directory"
            )

        expected_output = destination_directory / f"{source_path.stem}.xlsx"
        temporary_root, child_environment = office_temporary_environment()
        with NonCriticalTemporaryDirectory(prefix=LIBREOFFICE_PROFILE_PREFIX, dir=temporary_root) as profile_root:
            profile_directory = Path(profile_root)
            command = (
                str(self.executable.resolve()),
                f"-env:UserInstallation={profile_directory.resolve().as_uri()}",
                "--headless",
                "--nologo",
                "--nodefault",
                "--nofirststartwizard",
                "--norestore",
                "--convert-to",
                'xlsx:Calc MS Excel 2007 XML',
                "--outdir",
                str(destination_directory.resolve()),
                str(source_path.resolve()),
            )
            started = time.monotonic()
            def conversion_error(message):
                error = WorkbookMaterializationError(message)
                error.diagnostic_component = "conversion"
                error.operation_diagnostic = {"component": "conversion", "stage": "CONVERTING",
                    "tool_path": str(self.executable.resolve()), "source_names": [source_path.name],
                    "elapsed_ms": round((time.monotonic() - started) * 1000),
                    "timeout_ms": round(self.timeout_seconds * 1000)}
                return error
            try:
                completed = subprocess.run(
                    command,
                    check=False,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    timeout=self.timeout_seconds,
                    env=child_environment,
                )
            except FileNotFoundError as exc:
                raise conversion_error(
                    "LibreOffice executable disappeared before conversion"
                ) from exc
            except subprocess.TimeoutExpired as exc:
                raise conversion_error(
                    "LibreOffice conversion timed out"
                ) from exc
            except OSError as exc:
                raise conversion_error(
                    "LibreOffice conversion could not start"
                ) from exc

            if completed.returncode != 0:
                error = conversion_error(
                    "LibreOffice conversion failed with exit code "
                    f"{completed.returncode}"
                )
                error.returncode = completed.returncode
                raise error
            if (
                expected_output.is_symlink()
                or not expected_output.is_file()
                or expected_output.stat().st_size == 0
            ):
                raise conversion_error(
                    "LibreOffice conversion did not produce the expected .xlsx file"
                )
        return expected_output.resolve()


@dataclass(frozen=True, slots=True)
class RecalculatedWorkbook:
    path: Path
    tool_version: str


class XlsxFormulaRecalculator(Protocol):
    def recalculate(self, source_path: Path, destination_directory: Path) -> RecalculatedWorkbook:
        """Return a controlled derivative and the calculation tool version."""
