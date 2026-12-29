"""Build a fixed Windows portable suite; never import the application or run pip.

Run only in LOCAL_BASELINE after the independent fixed-candidate audit. The
builder reads a clean exact Git commit and a hash-pinned isolated download cache.
All products are first assembled under a private staging directory. A completed
output directory is published by one rename; an exception leaves no final output.
"""
from __future__ import annotations

import argparse
import ast
import base64
import csv
import hashlib
import importlib
import io
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import tempfile
import tomllib
import unicodedata
import urllib.parse
import urllib.request
import uuid
from contextlib import contextmanager
from dataclasses import dataclass
from email import policy
from email.parser import BytesParser
from pathlib import Path, PurePosixPath
from typing import Any, BinaryIO, Iterator
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile, ZipInfo

LOCK_SCHEMA = "ldos-release-runtime-lock:v1"
SUITE_SCHEMA = "ldos-installed-suite-manifest:v1"
SUITE_IDENTITY_SCHEMA = "ldos-application-suite-identity:v1"
UPDATE_SCHEMA = "ldos-offline-app-suite:v1"
SITE = "runtime/Lib/site-packages"
MANIFEST = "APP_SUITE_MANIFEST.json"
IDENTITY = "APP_BUNDLE_IDENTITY.json"
MAX_FILES = 20000
MAX_FILE_BYTES = 512 * 1024 * 1024
MAX_TOTAL_BYTES = 4 * 1024 * 1024 * 1024
MAX_METADATA_BYTES = 8 * 1024 * 1024
MAX_ARCHIVE_BYTES = 1024 * 1024 * 1024
MAX_RATIO = 10000
APP_SOURCE = "apps/local_doc_output_app/src/local_doc_output_app/"
KERNEL_SOURCE = "packages/local_doc_output/src/local_doc_output/"
INVOICE_SOURCE = "packages/local_doc_output/spec_packages/invoice_pl/"
SHIPPED_SOURCE = "packages/local_doc_output/spec_packages/shipped_purchase_order_management/"
# Explicit runtime closure; fixtures, human specifications and audit receipts
# remain development/documentation assets, never runtime package members.
SHIPPED_RUNTIME_MEMBERS = (
    "__init__.py", "canonical_runtime.py", "implementation.py", "runtime_contracts.py", "payment_dates.py", "compact_refs.py",
    "semantic_regions.py", "order_identity.py", "logistics.py", "invoice_versions.py", "pi_references.py",
    "phase_b_adapter.py", "notice_adapter.py", "audit_closure.py", "audit_delta.py", "audit_history.py",
    "audit_trace.py", "code_closure_v1_2_3.py", "currency.py", "trace_closure.py", "prompt.txt", "relation_prompt.txt",
    "spec_package.json", "execution_preferences.json", "templates/已出货采购订单管理表.xlsx", "templates/B_采购已出货订单报表.xlsx",
)
DOCUMENT_DESENSITIZATION_SOURCE = "packages/local_doc_output/spec_packages/document_desensitization/"
REFERENCE_PALLET_SOURCE = "packages/local_doc_output/spec_packages/reference_pallet_pl/"
MONTHLY_TRUCKING_SOURCE = "packages/local_doc_output/spec_packages/monthly_trucking_fee_audit/"
ATTENDANCE_SOURCE = "packages/local_doc_output/spec_packages/attendance_analysis/"
PACKAGE_SOURCES = {
    INVOICE_SOURCE: "invoice-pl",
    ATTENDANCE_SOURCE: "attendance_analysis",
    SHIPPED_SOURCE: "shipped_purchase_order_management",
    "packages/local_doc_output/spec_packages/purchasing_pl_output/": "purchasing_pl_output",
    "packages/local_doc_output/spec_packages/bl_review_final_docs/": "bl_review_final_docs",
    "packages/local_doc_output/spec_packages/customs_documents/": "customs_documents",
    "packages/local_doc_output/spec_packages/order_delivery_management/": "order_delivery_management",
    "packages/local_doc_output/spec_packages/accounts_payable_detail/": "accounts_payable_detail",
    "packages/local_doc_output/spec_packages/preship_pl/": "preship_pl",
    "packages/local_doc_output/spec_packages/invoice_detail_report/": "invoice_detail_report",
    "packages/local_doc_output/spec_packages/customer_product_packing_master/": "customer_product_packing_master",
    REFERENCE_PALLET_SOURCE: "reference-pallet-pl",
    DOCUMENT_DESENSITIZATION_SOURCE: "document_desensitization",
    MONTHLY_TRUCKING_SOURCE: "monthly_trucking_fee_audit",
    "packages/local_doc_output/spec_packages/factory_invoice_contract_delivery/": "factory_invoice_contract_delivery",
    "packages/local_doc_output/spec_packages/independent_customs_fee_settlement/": "independent_customs_fee_settlement",
    "packages/local_doc_output/spec_packages/inland_transport_misc_expenses/": "inland_transport_misc_expenses",
    "packages/local_doc_output/spec_packages/freight_forwarder_fee_audit/": "freight_forwarder_fee_audit",
    "packages/local_doc_output/spec_packages/logistics_fee_summary/": "logistics_fee_summary",
}


def package_runtime_source(name: str) -> bool:
    for prefix in PACKAGE_SOURCES:
        if not name.startswith(prefix):
            continue
        member = name[len(prefix):]
        if "__pycache__" in member.split("/") or member.endswith((".pyc", ".pyo")):
            return False
        if prefix in {INVOICE_SOURCE, DOCUMENT_DESENSITIZATION_SOURCE, ATTENDANCE_SOURCE}:
            return True  # Preserve complete closures, including specifications, guides and calendar data.
        if prefix == MONTHLY_TRUCKING_SOURCE and member == "README.md":
            return True
        if prefix == SHIPPED_SOURCE:
            return member in SHIPPED_RUNTIME_MEMBERS
        if prefix == REFERENCE_PALLET_SOURCE and (
            member == "baseline_identity.json" or member.startswith(("baseline/", "layouts/"))
        ):
            return True
        return (("/" not in member and (member.endswith((".py", ".txt"))
                                       or member in {"spec_package.json", "execution_preferences.json",
                                                     "recognition_policy.json", "fixed_columns.json", "candidate.schema.json"}))
                or member.startswith("templates/")
                or (member.startswith("prompts/") and member.endswith((".txt", ".schema.json"))))
    return False


LOGO_SOURCE = "apps/local_doc_output_app/design/phase_c/claude_r2_handoff/prototype/assets/ai_data_toolbox_logo.svg"
GUIDE_SOURCE = "docs/03_user_guides/应用指南/使用说明.md"
GUIDE_ASSETS = {
    "应用指南/" + name: "docs/03_user_guides/应用指南/" + name
    for name in ("1_安装与日常使用图文指南.pdf", "2_智能服务配置图文指南.pdf", "3_应用详细使用说明.pdf")
}
GUIDE_PACKS_SOURCE = "docs/03_user_guides/功能指南包/"
LOCK_PATH = "scripts/app/release-runtime-lock.json"
ENTRYPOINTS = (
    "启动文档本地输出.cmd", "停止文档本地输出.cmd", "继续上次工作.cmd",
    "配置文档本地输出.cmd", "更新文档本地输出.cmd", "卸载文档本地输出.cmd",
    "安装与修复文档本地输出.cmd", "卸载旧版应用（保留数据）.cmd",
)
LEGACY_START_ALIASES = ("继续上次工作.cmd", "配置文档本地输出.cmd")
PTH_BYTES = b"python313.zip\n.\nLib/site-packages\nimport site\n"
COMPATIBILITY = {"platform": "win_amd64", "python_abi": "cp313",
                 "kernel_contract": "phase-b-kernel:v1", "config_schema": "ldos-desktop-config:v2"}
TARGET = {"implementation_name": "cpython", "implementation_version": "3.13.15",
          "os_name": "nt", "platform_machine": "AMD64", "platform_python_implementation": "CPython",
          "platform_release": "11", "platform_system": "Windows", "platform_version": "10.0.26200",
          "python_full_version": "3.13.15", "python_version": "3.13", "sys_platform": "win32"}
_SHA = re.compile(r"[0-9a-f]{64}\Z")
_OID = re.compile(r"[0-9a-f]{40}\Z")
_RESERVED = {"con", "prn", "aux", "nul", *(f"com{i}" for i in range(1, 10)), *(f"lpt{i}" for i in range(1, 10))}


class BuildError(RuntimeError):
    """A fixed input or its projection is unsafe, incomplete or inconsistent."""


def stable(value: object, *, compact: bool = False) -> bytes:
    if compact:
        return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"), allow_nan=False).encode("utf-8")
    return (json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2, allow_nan=False) + "\n").encode("utf-8")


def sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def file_hash(path: Path) -> str:
    with path.open("rb") as stream:
        return stream_hash(stream)


def stream_hash(stream: BinaryIO) -> str:
    digest = hashlib.sha256()
    while chunk := stream.read(1024 * 1024):
        digest.update(chunk)
    return digest.hexdigest()


def strict_json(data: bytes) -> Any:
    if len(data) > MAX_METADATA_BYTES or data.startswith(b"\xef\xbb\xbf"):
        raise BuildError("JSON is oversized or has a BOM")
    def unique(pairs):
        value = {}
        for k, v in pairs:
            if k in value:
                raise BuildError("JSON repeats an object key")
            value[k] = v
        return value
    def invalid(_text):
        raise BuildError("JSON contains a non-finite number")
    try:
        return json.loads(data.decode("utf-8"), object_pairs_hook=unique, parse_constant=invalid)
    except (UnicodeError, ValueError) as exc:
        raise BuildError("invalid JSON") from exc


def safe_path(name: object) -> str:
    if type(name) is not str or not name or unicodedata.normalize("NFC", name) != name:
        raise BuildError("path is empty or not NFC")
    p = PurePosixPath(name)
    if p.is_absolute() or p.as_posix() != name or "\\" in name:
        raise BuildError("path is not a canonical relative path")
    for part in p.parts:
        if (part in {"", ".", ".."} or part.endswith((".", " "))
                or part.split(".", 1)[0].casefold() in _RESERVED
                or any(ord(c) < 32 or c in '<>:"|?*\x7f' or 0xD800 <= ord(c) <= 0xDFFF for c in part)):
            raise BuildError("path has a traversal, Windows alias or forbidden character")
    return name


class Paths:
    """Detect aliases in every ancestor, as well as file/directory conflicts."""
    def __init__(self) -> None:
        self.nodes: dict[str, tuple[str, bool]] = {}
        self.explicit: set[str] = set()

    def add(self, path: str, *, directory: bool = False) -> None:
        safe_path(path)
        key = path.casefold()
        if key in self.explicit:
            raise BuildError("duplicate/case-colliding archive or projected path")
        self.explicit.add(key)
        parts = path.split("/")
        for i in range(1, len(parts) + 1):
            name = "/".join(parts[:i]); is_dir = i < len(parts) or directory
            old = self.nodes.get(name.casefold())
            if old is not None and old != (name, is_dir):
                raise BuildError("path ancestor has a case or file/directory collision")
            self.nodes[name.casefold()] = (name, is_dir)


def indirect(path: Path) -> bool:
    p = Path(os.path.abspath(path))
    cursor = Path(p.anchor)
    for part in p.parts[1:]:
        cursor /= part
        if cursor.is_symlink() or (getattr(os.path, "isjunction", lambda _: False)(cursor)):
            return True
        if cursor.exists() and getattr(cursor.stat(), "st_file_attributes", 0) & 0x400:
            return True
    return False


def overlap(a: Path, b: Path) -> bool:
    a, b = a.resolve(), b.resolve()
    return a == b or a in b.parents or b in a.parents


def archive_entries(archive: ZipFile) -> dict[str, ZipInfo]:
    infos = archive.infolist()
    if not infos or len(infos) > MAX_FILES + 1:
        raise BuildError("archive entry count exceeds limit")
    paths = Paths(); result = {}; total = 0
    for info in infos:
        directory = info.is_dir()
        name = info.filename[:-1] if directory else info.filename
        paths.add(name, directory=directory)
        mode = (info.external_attr >> 16) & 0xFFFF
        if (info.flag_bits & 1 or info.compress_type not in {ZIP_STORED, ZIP_DEFLATED}
                or (info.create_system == 3 and stat.S_IFMT(mode) not in ({0, stat.S_IFDIR} if directory else {0, stat.S_IFREG}))
                or info.external_attr & 0x400):
            raise BuildError("archive contains encrypted, linked, or non-regular content")
        if directory:
            if info.file_size != 0:
                raise BuildError("archive directory has content")
            continue
        if not 0 <= info.file_size <= MAX_FILE_BYTES or info.compress_size < 0:
            raise BuildError("archive member exceeds limit")
        if info.file_size and (not info.compress_size or info.file_size / info.compress_size > MAX_RATIO):
            raise BuildError("archive compression ratio exceeds limit")
        total += info.file_size
        if total > MAX_TOTAL_BYTES:
            raise BuildError("archive aggregate limit exceeded")
        result[name] = info
    return result


def chunks(archive: ZipFile, info: ZipInfo) -> Iterator[bytes]:
    total = 0
    with archive.open(info) as stream:
        while chunk := stream.read(min(1024 * 1024, info.file_size + 1 - total)):
            total += len(chunk)
            if total > info.file_size or total > MAX_FILE_BYTES:
                raise BuildError("archive member expanded beyond its identity")
            yield chunk
    if total != info.file_size:
        raise BuildError("archive member is truncated")


def control_bytes(archive: ZipFile, info: ZipInfo) -> bytes:
    if info.file_size > MAX_METADATA_BYTES:
        raise BuildError("control member exceeds metadata limit")
    return b"".join(chunks(archive, info))


def normalize_name(value: str) -> str:
    return re.sub(r"[-_.]+", "-", value).lower()


def validate_url(url: object, host: str) -> str:
    if type(url) is not str:
        raise BuildError("download URL is not a string")
    parsed = urllib.parse.urlsplit(url)
    if (parsed.scheme != "https" or parsed.hostname != host or parsed.username is not None
            or parsed.password is not None or parsed.port is not None or parsed.query or parsed.fragment
            or any(ord(c) <= 32 for c in url) or "\\" in url):
        raise BuildError("download URL is outside the fixed official origin")
    return url


def validate_license_supplement(wheel: dict) -> dict | None:
    """One optional, version-bound upstream input; not a license fallback service."""
    if "license_supplement" not in wheel:
        return None
    source = wheel["license_supplement"]
    if type(source) is not dict or set(source) != {"filename", "url", "bytes", "sha256"}:
        raise BuildError("license supplement fields are invalid")
    if (wheel["name"] != "streamlit" or wheel["version"] != "1.59.1"
            or source["filename"] != "streamlit-1.59.1-LICENSE"
            or source["url"] != "https://raw.githubusercontent.com/streamlit/streamlit/1b7a13b7db9cf5c41f1e2254e902f41275f40976/LICENSE"):
        raise BuildError("license supplement is not bound to the fixed Streamlit version/source")
    safe_path(source["filename"])
    validate_url(source["url"], "raw.githubusercontent.com")
    if type(source["bytes"]) is not int or not 0 < source["bytes"] <= MAX_METADATA_BYTES:
        raise BuildError("license supplement byte length is invalid")
    if type(source["sha256"]) is not str or _SHA.fullmatch(source["sha256"]) is None:
        raise BuildError("license supplement digest is invalid")
    return source


def validate_lock(value: object) -> dict:
    fields = {"schema_version", "status", "basis", "runtime", "target_environment", "direct_dependencies",
              "wheels", "source_metadata_sha256", "safety", "build_policy", "input_evidence"}
    if type(value) is not dict or set(value) != fields or value["schema_version"] != LOCK_SCHEMA:
        raise BuildError("release lock schema/fields are invalid")
    if value["target_environment"] != TARGET:
        raise BuildError("release lock target must be the explicit CPython 3.13.15 Windows x64 environment")
    runtime = value["runtime"]
    if (type(runtime) is not dict or runtime.get("implementation") != "CPython" or runtime.get("version") != "3.13.15"
            or runtime.get("abi") != "cp313" or runtime.get("platform") != "win_amd64"
            or runtime.get("gil") != "enabled" or runtime.get("bytes") != 11009825
            or runtime.get("sha256") != "d1f04d990aee1253d8569e8e5104e30fa9f5fa830899f14843448872d936a2cf"
            or runtime.get("filename") != "python-3.13.15-embed-amd64.zip"
            or runtime.get("url") != "https://www.python.org/ftp/python/3.13.15/python-3.13.15-embed-amd64.zip"):
        raise BuildError("runtime is not the fixed ordinary-GIL input")
    validate_url(runtime["url"], "www.python.org")
    wheels = value["wheels"]
    if type(wheels) is not list or len(wheels) != 51:
        raise BuildError("release lock requires all 51 fixed distribution candidates")
    names = set(); filenames = Paths()
    for wheel in wheels:
        required = {"name", "version", "requires_python", "metadata_url", "metadata_sha256", "filename", "bytes", "sha256", "url"}
        if type(wheel) is not dict or set(wheel) not in (required, required | {"license_supplement"}):
            raise BuildError("wheel lock fields are invalid")
        for field in ("name", "version", "requires_python", "filename"):
            if type(wheel[field]) is not str or not wheel[field]:
                raise BuildError("wheel lock string is invalid")
        name = normalize_name(wheel["name"])
        if name in names:
            raise BuildError("lock repeats a normalized distribution name")
        names.add(name); filenames.add(wheel["filename"])
        if "/" in wheel["filename"] or not wheel["filename"].endswith(".whl"):
            raise BuildError("wheel lock filename is invalid")
        if type(wheel["bytes"]) is not int or not 0 < wheel["bytes"] <= MAX_ARCHIVE_BYTES:
            raise BuildError("wheel lock byte length is invalid")
        if any(type(wheel[key]) is not str or _SHA.fullmatch(wheel[key]) is None for key in ("sha256", "metadata_sha256")):
            raise BuildError("wheel lock digest is invalid")
        validate_url(wheel["url"], "files.pythonhosted.org")
        validate_url(wheel["metadata_url"], "pypi.org")
        if urllib.parse.unquote(urllib.parse.urlsplit(wheel["url"]).path.rsplit("/", 1)[-1]) != wheel["filename"]:
            raise BuildError("wheel URL/filename differs")
        supplement = validate_license_supplement(wheel)
        if supplement is not None:
            filenames.add(supplement["filename"])
    if set(value["direct_dependencies"]) != {"streamlit", "openpyxl", "pillow", "pypdf", "python-docx", "olefile", "pymupdf"}:
        raise BuildError("release lock direct dependencies differ")
    expected_policy = {"site": SITE, "bytecode": "disabled--B", "installer": "fixed-wheel-spread-no-pip",
                       "max_files": MAX_FILES, "max_file_bytes": MAX_FILE_BYTES,
                       "max_total_bytes": MAX_TOTAL_BYTES, "max_manifest_bytes": MAX_METADATA_BYTES,
                       "publication": "atomic-new-directory", "runtime_acceptance": "LOCAL_BASELINE_REQUIRED"}
    if value["build_policy"] != expected_policy:
        raise BuildError("release build policy differs from the bounded implementation")
    return value


class OfficialRedirects(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        host = urllib.parse.urlsplit(req.full_url).hostname
        validate_url(newurl, host)
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def cached_input(cache: Path, record: dict, *, allow_download: bool) -> Path:
    """Address cache files by digest and filename, never accept partial content."""
    if indirect(cache):
        raise BuildError("cache root is indirect")
    cache.mkdir(parents=True, exist_ok=True)
    path = cache / f"{record['sha256']}-{record['filename']}"
    if path.exists() or path.is_symlink():
        if indirect(path) or not path.is_file() or path.stat().st_size != record["bytes"] or file_hash(path) != record["sha256"]:
            raise BuildError("existing cache input does not match its locked identity")
        return path
    if not allow_download:
        raise BuildError(f"locked cache input is absent: {record['filename']} (use --download in the authorized local stage)")
    descriptor, tempname = tempfile.mkstemp(prefix=".download-", dir=cache)
    temporary = Path(tempname)
    try:
        opener = urllib.request.build_opener(OfficialRedirects())
        with os.fdopen(descriptor, "wb") as out, opener.open(record["url"], timeout=60) as incoming:
            validate_url(incoming.geturl(), urllib.parse.urlsplit(record["url"]).hostname)
            total = 0; digest = hashlib.sha256()
            while block := incoming.read(min(1024 * 1024, record["bytes"] + 1 - total)):
                total += len(block)
                if total > record["bytes"]:
                    raise BuildError("download exceeds locked byte length")
                out.write(block); digest.update(block)
            out.flush(); os.fsync(out.fileno())
        if total != record["bytes"] or digest.hexdigest() != record["sha256"]:
            raise BuildError("download does not match locked bytes/hash")
        if path.exists():
            raise BuildError("concurrent cache publication; do not overwrite")
        os.replace(temporary, path)
        return path
    finally:
        temporary.unlink(missing_ok=True)


@dataclass(frozen=True)
class WheelInfo:
    path: Path
    lock: dict
    dist_info: str
    members: tuple[str, ...]
    requires: tuple[str, ...]
    extras: tuple[str, ...]
    requires_python: str
    tags: tuple[str, ...]
    license_files: tuple[str, ...]
    license_expression: str | None
    metadata_sha256: str
    supplement_bytes: bytes | None = None


def inspect_wheel(path: Path, record: dict, *, license_supplement: Path | None = None) -> WheelInfo:
    """Validate original wheel RECORD and any separately locked license input."""
    supplement = validate_license_supplement(record)
    supplement_data = None
    if supplement is not None:
        if (license_supplement is None or indirect(license_supplement) or not license_supplement.is_file()
                or license_supplement.stat().st_size != supplement["bytes"]):
            raise BuildError("locked license supplement is absent or has wrong identity")
        supplement_data = license_supplement.read_bytes()
        if len(supplement_data) != supplement["bytes"] or sha(supplement_data) != supplement["sha256"]:
            raise BuildError("locked license supplement bytes/hash differ")
    elif license_supplement is not None:
        raise BuildError("license supplement was supplied without a lock entry")
    if indirect(path) or not path.is_file() or path.stat().st_size != record["bytes"] or file_hash(path) != record["sha256"]:
        raise BuildError("wheel bytes differ from the lock")
    with ZipFile(path) as archive:
        entries = archive_entries(archive)
        roots = {name.split("/", 1)[0] for name in entries if name.split("/", 1)[0].endswith(".dist-info")}
        if len(roots) != 1:
            raise BuildError("wheel must contain exactly one dist-info directory")
        dist = roots.pop(); base = dist[:-10]
        if "-" not in base:
            raise BuildError("wheel dist-info name is invalid")
        distribution, version = base.rsplit("-", 1)
        if normalize_name(distribution) != normalize_name(record["name"]) or version != record["version"]:
            raise BuildError("wheel dist-info name/version differs from lock")
        required = [f"{dist}/{tail}" for tail in ("METADATA", "WHEEL", "RECORD")]
        if not set(required) <= entries.keys():
            raise BuildError("wheel is missing METADATA, WHEEL or RECORD")
        metadata_bytes = control_bytes(archive, entries[required[0]])
        metadata = BytesParser(policy=policy.default).parsebytes(metadata_bytes)
        wheel = BytesParser(policy=policy.default).parsebytes(control_bytes(archive, entries[required[1]]))
        for key in ("Name", "Version", "Metadata-Version"):
            if len(metadata.get_all(key, [])) != 1:
                raise BuildError("wheel METADATA repeats/misses a singleton field")
        if (normalize_name(metadata["Name"]) != normalize_name(record["name"])
                or str(metadata["Version"]) != record["version"]):
            raise BuildError("wheel METADATA identity differs from lock")
        requires_python = metadata.get_all("Requires-Python", [])
        if len(requires_python) != 1:
            raise BuildError("wheel Requires-Python is missing or repeated")
        for key in ("Wheel-Version", "Root-Is-Purelib"):
            if len(wheel.get_all(key, [])) != 1:
                raise BuildError("wheel WHEEL repeats/misses a singleton field")
        if wheel["Wheel-Version"] != "1.0" or wheel["Root-Is-Purelib"] not in {"true", "false"}:
            raise BuildError("unsupported wheel format or installation scheme")
        rows = csv.reader(io.StringIO(control_bytes(archive, entries[required[2]]).decode("utf-8"), newline=""), strict=True)
        records = {}; seen = Paths()
        for row in rows:
            if len(row) != 3:
                raise BuildError("wheel RECORD row has wrong field count")
            name, encoded, length = row; seen.add(name)
            if name not in entries:
                raise BuildError("wheel RECORD refers to a missing member")
            records[name] = (encoded, length)
        signatures = {f"{dist}/RECORD.jws", f"{dist}/RECORD.p7s"}
        if set(records) != set(entries) - (set(entries) & signatures):
            raise BuildError("wheel RECORD does not cover the entire regular file set")
        for name, info in entries.items():
            if name in signatures:
                for _ in chunks(archive, info):
                    pass
                continue
            encoded, length = records[name]
            if name == required[2]:
                if encoded or length:
                    raise BuildError("wheel RECORD must not hash itself")
                continue
            try:
                algorithm, expected = encoded.split("=", 1)
                if algorithm not in {"sha256", "sha384", "sha512"} or not re.fullmatch(r"[0-9]+", length):
                    raise ValueError
                digest = hashlib.new(algorithm)
                expected_raw = base64.b64decode(expected + "=" * (-len(expected) % 4), altchars=b"-_", validate=True)
                if len(expected_raw) != digest.digest_size or int(length) != info.file_size:
                    raise ValueError
            except (ValueError, TypeError) as exc:
                raise BuildError("wheel RECORD identity is malformed") from exc
            for block in chunks(archive, info):
                digest.update(block)
            if digest.digest() != expected_raw:
                raise BuildError("wheel RECORD member digest mismatch")
        # PEP 639 license paths are relative to dist-info/licenses for metadata >=2.4.
        try:
            metadata_version = tuple(int(n) for n in str(metadata["Metadata-Version"]).split("."))
        except ValueError as exc:
            raise BuildError("invalid core metadata version") from exc
        declared_licenses = [str(value) for value in metadata.get_all("License-File", [])]
        licenses = set()
        for relative in declared_licenses:
            safe_path(relative)
            choices = [f"{dist}/licenses/{relative}"] if metadata_version >= (2, 4) else [f"{dist}/{relative}", f"{dist}/licenses/{relative}"]
            found = next((candidate for candidate in choices if candidate in entries), None)
            if found is None:
                raise BuildError("wheel is missing a declared license source")
            licenses.add(found)
        for name in entries:
            leaf = PurePosixPath(name).name.casefold()
            if (leaf.startswith(("license", "licence", "copying", "notice", "authors", "copyright"))
                    or name.startswith(f"{dist}/licenses/")):
                licenses.add(name)
        if supplement_data is not None and str(metadata.get("License-Expression", "")) != "Apache-2.0":
            raise BuildError("Streamlit license supplement differs from its wheel license expression")
        if not licenses and supplement_data is None:
            # Preserve an actual embedded license text when a legacy wheel has no file.
            text = metadata.get("License")
            if not text or str(text).strip().upper() in {"UNKNOWN", "BSD", "MIT", "APACHE", "APACHE-2.0"} or len(str(text)) < 100:
                raise BuildError("wheel supplies no usable license text/file; do not invent a license")
        return WheelInfo(path, record, dist, tuple(sorted(entries)), tuple(metadata.get_all("Requires-Dist", [])),
                         tuple(metadata.get_all("Provides-Extra", [])), str(requires_python[0]),
                         tuple(wheel.get_all("Tag", [])), tuple(sorted(licenses)),
                         metadata.get("License-Expression") or metadata.get("License"), sha(metadata_bytes), supplement_data)


@contextmanager
def packaging_tools(wheel: WheelInfo, parent: Path):
    """Bootstrap only the already pinned/RECORD-verified pure packaging wheel."""
    if normalize_name(wheel.lock["name"]) != "packaging" or wheel.lock["version"] != "26.2" or set(wheel.tags) != {"py3-none-any"}:
        raise BuildError("packaging bootstrap is not the fixed pure tooling wheel")
    if any(name == "packaging" or name.startswith("packaging.") for name in sys.modules):
        raise BuildError("build process already imported unpinned packaging; start a fresh interpreter")
    if file_hash(wheel.path) != wheel.lock["sha256"]:
        raise BuildError("packaging tooling wheel changed after verification")
    with tempfile.TemporaryDirectory(prefix=".packaging-", dir=parent) as name:
        root = Path(name)
        with ZipFile(wheel.path) as archive:
            entries = archive_entries(archive)
            for path in wheel.members:
                if not path.startswith("packaging/"):
                    continue
                destination = root.joinpath(*path.split("/")); destination.parent.mkdir(parents=True, exist_ok=True)
                with destination.open("xb") as stream:
                    for block in chunks(archive, entries[path]):
                        stream.write(block)
        if file_hash(wheel.path) != wheel.lock["sha256"]:
            raise BuildError("packaging tooling wheel changed during extraction")
        sys.path.insert(0, str(root)); previous = sys.dont_write_bytecode; sys.dont_write_bytecode = True
        try:
            modules = {name: importlib.import_module("packaging." + name) for name in ("requirements", "specifiers", "tags", "utils", "version")}
            for module in modules.values():
                if root not in Path(module.__file__).resolve().parents:
                    raise BuildError("packaging tooling escaped the verified bootstrap")
            yield modules
        finally:
            sys.path.remove(str(root)); sys.dont_write_bytecode = previous
            for key in list(sys.modules):
                if key == "packaging" or key.startswith("packaging."):
                    del sys.modules[key]


def dependency_closure(wheels: list[WheelInfo], roots: list[str], target: dict, tools: dict) -> dict:
    """Resolve markers, extras and constraints against the target, not the host."""
    by_name = {normalize_name(w.lock["name"]): w for w in wheels}
    if len(by_name) != len(wheels):
        raise BuildError("duplicate distributions")
    tags = set(tools["tags"].cpython_tags((3, 13), abis=["cp313"], platforms=["win_amd64"]))
    tags.update(tools["tags"].compatible_tags((3, 13), interpreter="cp313", platforms=["win_amd64"]))
    Specifier = tools["specifiers"].SpecifierSet; Requirement = tools["requirements"].Requirement
    for name, item in by_name.items():
        parsed_name, version, _build, filename_tags = tools["utils"].parse_wheel_filename(item.lock["filename"])
        declared_tags = set()
        for value in item.tags:
            declared_tags.update(tools["tags"].parse_tag(value))
        if (parsed_name != name or str(version) != item.lock["version"] or not filename_tags & tags
                or filename_tags != declared_tags):
            raise BuildError("wheel filename/WHEEL tags do not match the fixed target")
        if Specifier(item.requires_python) != Specifier(item.lock["requires_python"]):
            raise BuildError("wheel Requires-Python differs semantically from fixed metadata")
        if not Specifier(item.requires_python).contains(target["python_full_version"], prereleases=False):
            raise BuildError("wheel Requires-Python excludes the fixed target")
    selected = {name: {""} for name in by_name}  # Every shipped distribution's base requirements are checked.
    edges = set()
    def consume(raw: str, owner: str, extras: set[str]) -> bool:
        requirement = Requirement(raw)
        if requirement.url is not None:
            raise BuildError("direct URL requirements cannot bypass the fixed wheel lock")
        if requirement.marker is not None and not any(requirement.marker.evaluate({**target, "extra": extra}) for extra in extras):
            return False
        name = normalize_name(requirement.name)
        if name not in by_name:
            raise BuildError(f"target dependency is missing: {owner} -> {name}")
        if not requirement.specifier.contains(by_name[name].lock["version"], prereleases=False):
            raise BuildError(f"target dependency version conflicts: {owner} -> {name}")
        declared = {normalize_name(e) for e in by_name[name].extras}
        wanted = {normalize_name(e) for e in requirement.extras}
        if not wanted <= declared:
            raise BuildError(f"requested dependency extra is undeclared: {owner} -> {name}")
        old = set(selected[name]); selected[name].update(wanted); edges.add((owner, name, raw))
        return selected[name] != old
    for root in roots:
        consume(root, "application", {""})
    changed = True
    while changed:
        changed = False
        for name, item in by_name.items():
            for requirement in item.requires:
                changed = consume(requirement, name, selected[name]) or changed
    return {"target_environment": target, "distribution_count": len(wheels),
            "selected_extras": {name: sorted(e - {""}) for name, e in sorted(selected.items())},
            "edges": [list(edge) for edge in sorted(edges)], "status": "TARGET_METADATA_CLOSURE_VERIFIED_NOT_RUNTIME_ACCEPTANCE"}


def supported_dependency_closure(wheels: list[WheelInfo], roots: list[str], tools: dict) -> dict:
    closure = dependency_closure(wheels, roots, TARGET, tools)
    closure["compatibility_checks"] = {"windows10_x64": dependency_closure(
        wheels, roots, {**TARGET, "platform_release": "10", "platform_version": "10.0.19045"}, tools)}
    return closure


def projected_wheel_path(wheel: WheelInfo, name: str) -> str:
    root, sep, rest = name.partition("/")
    data_root = wheel.dist_info[:-10] + ".data"
    if root.endswith(".data"):
        if root != data_root or not sep:
            raise BuildError("unexpected wheel data directory")
        kind, sep, tail = rest.partition("/")
        if not sep:
            raise BuildError("wheel data member is missing its scheme path")
        schemes = {"purelib": SITE, "platlib": SITE, "scripts": "runtime/Scripts",
                   "data": "runtime", "headers": f"runtime/Include/{normalize_name(wheel.lock['name'])}"}
        if kind not in schemes:
            raise BuildError("wheel uses an unknown installation scheme")
        return safe_path(f"{schemes[kind]}/{tail}")
    return safe_path(f"{SITE}/{name}")


class Payload:
    def __init__(self, root: Path):
        self.root = root; self.paths = Paths(); self.files: dict[str, dict] = {}; self.total = 0
        root.mkdir()

    def put(self, name: str, blocks: Iterator[bytes], *, origin: str) -> dict:
        self.paths.add(name)
        if len(self.files) >= MAX_FILES:
            raise BuildError("projected suite exceeds file-count limit")
        destination = self.root.joinpath(*name.split("/")); destination.parent.mkdir(parents=True, exist_ok=True)
        digest = hashlib.sha256(); count = 0
        with destination.open("xb") as stream:
            for block in blocks:
                count += len(block); self.total += len(block)
                if count > MAX_FILE_BYTES or self.total > MAX_TOTAL_BYTES:
                    raise BuildError("projected suite exceeds byte limits")
                stream.write(block); digest.update(block)
        record = {"path": name, "byte_length": count, "sha256": digest.hexdigest()}
        self.files[name] = record
        return record

    def bytes(self, name: str, data: bytes, *, origin: str) -> dict:
        return self.put(name, iter((data,)), origin=origin)

    def entries(self) -> list[dict]:
        return [self.files[key] for key in sorted(self.files)]


def spread_wheel(payload: Payload, wheel: WheelInfo) -> dict:
    installed = []; projections = {}
    supplement = validate_license_supplement(wheel.lock)
    if supplement is not None:
        if (type(wheel.supplement_bytes) is not bytes or len(wheel.supplement_bytes) != supplement["bytes"]
                or sha(wheel.supplement_bytes) != supplement["sha256"]):
            raise BuildError("verified license supplement bytes/hash differ before projection")
    elif wheel.supplement_bytes is not None:
        raise BuildError("license supplement was supplied without a lock entry")
    if wheel.path.stat().st_size != wheel.lock["bytes"] or file_hash(wheel.path) != wheel.lock["sha256"]:
        raise BuildError("wheel changed after integrity verification")
    with ZipFile(wheel.path) as archive:
        entries = archive_entries(archive)
        for name in wheel.members:
            destination = projected_wheel_path(wheel, name)
            projections[name] = destination
            if name == f"{wheel.dist_info}/RECORD":
                continue  # Regenerated after spreading; the original is retained separately.
            record = payload.put(destination, chunks(archive, entries[name]), origin=wheel.lock["filename"])
            installed.append(record)
            if name.startswith(wheel.dist_info[:-10] + ".data/scripts/"):
                first = b""
                with (payload.root / destination).open("rb") as stream:
                    first = stream.readline(256).rstrip(b"\r\n")
                if first in {b"#!python", b"#!pythonw"}:
                    # Relative Windows wrapper preserves relocation. The Python shebang
                    # remains the original wheel byte sequence and is not an absolute path.
                    leaf = PurePosixPath(destination).name
                    if any(c in leaf for c in "%!\r\n"):
                        raise BuildError("wheel script name cannot be safely wrapped")
                    exe = "pythonw.exe" if first == b"#!pythonw" else "python.exe"
                    wrapper = (f'@echo off\r\nsetlocal DisableDelayedExpansion\r\n"%~dp0..\\{exe}" -I -B "%~dp0{leaf}" %*\r\nexit /b %ERRORLEVEL%\r\n').encode("utf-8")
                    installed.append(payload.bytes(destination + ".cmd", wrapper, origin="portable-script-wrapper"))
        original_record = control_bytes(archive, entries[f"{wheel.dist_info}/RECORD"])
    if file_hash(wheel.path) != wheel.lock["sha256"]:
        raise BuildError("wheel changed during projection")
    license_files = [projections[name] for name in wheel.license_files]
    if supplement is not None:
        supplement_path = f"{SITE}/{wheel.dist_info}/licenses/{supplement['filename']}"
        installed.append(payload.bytes(supplement_path, wheel.supplement_bytes, origin=supplement["url"]))
        license_files.append(supplement_path)
    # PEP 376 RECORD paths are relative to site-packages; relocated data can use '..'.
    output = io.StringIO(newline=""); writer = csv.writer(output, lineterminator="\n")
    for record in sorted(installed, key=lambda item: item["path"]):
        relative = os.path.relpath(record["path"], SITE).replace("\\", "/")
        encoded = base64.urlsafe_b64encode(bytes.fromhex(record["sha256"])).rstrip(b"=").decode("ascii")
        writer.writerow((relative, "sha256=" + encoded, record["byte_length"]))
    record_path = f"{SITE}/{wheel.dist_info}/RECORD"
    writer.writerow((f"{wheel.dist_info}/RECORD", "", ""))
    payload.bytes(record_path, output.getvalue().encode("utf-8"), origin="installed-record")
    payload.bytes(f"provenance/wheel-records/{wheel.dist_info}.csv", original_record, origin=wheel.lock["filename"])
    receipt = {"name": wheel.lock["name"], "version": wheel.lock["version"], "source_url": wheel.lock["url"],
               "wheel_sha256": wheel.lock["sha256"], "wheel_bytes": wheel.lock["bytes"],
               "metadata_sha256": wheel.metadata_sha256, "license_expression_or_legacy_text": wheel.license_expression,
               "license_files": license_files, "metadata_path": projections[f"{wheel.dist_info}/METADATA"]}
    if supplement is not None:
        receipt["license_supplement"] = {**supplement, "installed_path": supplement_path}
    return receipt


def git_output(source: Path, *arguments: str) -> bytes:
    process = subprocess.run(["git", "-C", str(source), *arguments], stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False)
    if process.returncode:
        raise BuildError(f"read-only Git command failed: {arguments[0]} (exit {process.returncode})")
    return process.stdout


def read_git_source(source: Path, commit: str) -> tuple[dict[str, bytes], dict]:
    if _OID.fullmatch(commit) is None or indirect(source):
        raise BuildError("source must be a regular worktree and an exact commit SHA")
    top = Path(git_output(source, "rev-parse", "--show-toplevel").decode().strip()).resolve()
    if top != source.resolve() or git_output(source, "rev-parse", "HEAD").decode().strip() != commit:
        raise BuildError("source commit differs from the current clean worktree")
    if git_output(source, "status", "--porcelain=v1", "--untracked-files=normal"):
        raise BuildError("source worktree is not clean")
    # Public edition starts with an independent root commit.
    tree = git_output(source, "rev-parse", commit + "^{tree}").decode().strip()
    raw_entries = git_output(source, "ls-tree", "-r", "-z", commit)
    selected = []; seen = Paths()
    exact = {LOCK_PATH, LOGO_SOURCE, GUIDE_SOURCE, *GUIDE_ASSETS.values(), "scripts/app/build_release_bundle.py", "scripts/app/维护引导.ps1",
             "apps/local_doc_output_app/pyproject.toml", "packages/local_doc_output/pyproject.toml",
             "docs/01_dev_specs/文档本地输出体系_PhaseB规格包声明机器Schema_v0.1.json",
             *[f"scripts/app/{entry}" for entry in ENTRYPOINTS],
             *(SHIPPED_SOURCE + name for name in SHIPPED_RUNTIME_MEMBERS)}
    for record in raw_entries.split(b"\0"):
        if not record:
            continue
        prefix, raw_name = record.split(b"\t", 1); mode, kind, oid = prefix.decode().split(" ")
        name = raw_name.decode("utf-8")
        root_license = "/" not in name and name.casefold().startswith(("license", "licence", "copying", "notice"))
        if not (name in exact or name.startswith((APP_SOURCE, KERNEL_SOURCE, GUIDE_PACKS_SOURCE)) or package_runtime_source(name) or root_license):
            continue
        safe_path(name); seen.add(name)
        if mode not in {"100644", "100755"} or kind != "blob":
            raise BuildError("source includes a symlink/submodule/non-regular file")
        if any(part in {"__pycache__", ".env", ".venv", "node_modules"} for part in name.split("/")) or name.endswith((".pyc", ".pyo")):
            raise BuildError("source includes transient or credential-bearing build input")
        selected.append((name, oid, mode))
    if not exact <= {name for name, _, _ in selected}:
        raise BuildError("fixed source lacks a required builder, entry, logo, schema or guide")
    files = {}; identities = []; total = 0
    with subprocess.Popen(["git", "-C", str(source), "cat-file", "--batch"], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL) as process:
        assert process.stdin is not None and process.stdout is not None
        for name, oid, mode in sorted(selected):
            process.stdin.write((oid + "\n").encode("ascii")); process.stdin.flush()
            fields = process.stdout.readline().decode("ascii").strip().split(" ")
            if len(fields) != 3 or fields[:2] != [oid, "blob"]:
                raise BuildError("Git blob stream identity mismatch")
            size = int(fields[2]); total += size
            if size > MAX_FILE_BYTES or total > MAX_TOTAL_BYTES or len(files) >= MAX_FILES:
                raise BuildError("source materialization exceeds limit")
            data = process.stdout.read(size)
            if len(data) != size or process.stdout.read(1) != b"\n":
                raise BuildError("Git blob stream is truncated")
            actual = hashlib.sha1(b"blob " + str(size).encode("ascii") + b"\0" + data).hexdigest()
            if actual != oid:
                raise BuildError("Git blob bytes differ from source identity")
            files[name] = data
            identities.append({"path": name, "git_blob": oid, "git_mode": mode, "bytes": size, "sha256": sha(data)})
        process.stdin.close(); process.wait()
        if process.returncode:
            raise BuildError("Git blob reader did not exit cleanly")
    pinned_originals = {'packages/local_doc_output/spec_packages/invoice_pl/human_spec.md': '9eda5b41ddacf718532cf47634dfad54ac877a3390e4b1571b8cb0db4bb2a2a0', 'packages/local_doc_output/spec_packages/invoice_pl/templates/b901_invoice_template.xlsx': '2110ca2d7c799469565870306e1e961f2d6c884c8deb6d8685b91c161ba14d19', 'packages/local_doc_output/spec_packages/invoice_pl/templates/b901_packing_template.xlsx': '172888baf47bbfc110045fddb7cbde159689184dde53af80bbf3c9df50699d62', 'packages/local_doc_output/spec_packages/invoice_pl/templates/e901_combined_template.xlsx': 'd1072b25d72e38f409e5169cb1b2625527d99ef4c92bb4dc1d7c68d1457a54f1', 'packages/local_doc_output/spec_packages/invoice_pl/templates/invoice_template.xlsx': '91c74e92affe16f0215a2feda4e4207de87741175a81fb5780c1349a75442e70', 'packages/local_doc_output/spec_packages/invoice_pl/templates/packing_list_template.xlsx': '15bb49e966477f3d1a28cf9f1d305210a8f0aa38bb2f62bbf639a61cfa0c4617'}
    if any(path not in files or sha(files[path]) != digest for path, digest in pinned_originals.items()):
        raise BuildError("public candidate Invoice specification or template identity differs")
    executing = Path(__file__).read_bytes()
    expected_builder = files["scripts/app/build_release_bundle.py"]
    if executing not in {expected_builder, expected_builder.replace(b"\n", b"\r\n")}:
        raise BuildError("executing builder is not the selected commit's exact source")
    return files, {"commit": commit, "tree": tree, "files": identities}


def module_version(data: bytes) -> str:
    module = ast.parse(data)
    found = []
    for node in module.body:
        if isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id == "__version__" for t in node.targets):
            found.append(ast.literal_eval(node.value))
    if len(found) != 1 or type(found[0]) is not str:
        raise BuildError("module does not declare one literal version")
    return found[0]


def fixed_zip(path: Path, files: dict[str, bytes | Path]) -> None:
    names = Paths()
    if path.exists():
        raise BuildError("ZIP output already exists")
    with ZipFile(path, "x", compression=ZIP_STORED, allowZip64=True) as archive:
        for name, source in sorted(files.items()):
            names.add(name)
            info = ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0)); info.create_system = 3
            info.external_attr = (stat.S_IFREG | 0o644) << 16; info.compress_type = ZIP_STORED
            with archive.open(info, "w", force_zip64=True) as stream:
                if isinstance(source, Path):
                    with source.open("rb") as incoming:
                        shutil.copyfileobj(incoming, stream, 1024 * 1024)
                else:
                    stream.write(source)


def add_local_distribution(payload: Payload, source_files: dict[str, bytes], prefix: str, project_path: str) -> dict:
    project = tomllib.loads(source_files[project_path].decode("utf-8"))["project"]
    package = "local_doc_output_app" if prefix == APP_SOURCE else "local_doc_output"
    if module_version(source_files[prefix + "__init__.py"]) != project["version"]:
        raise BuildError("pyproject/module version mismatch")
    installed = []
    for path, data in sorted(source_files.items()):
        if path.startswith(prefix):
            installed.append(payload.bytes(f"{SITE}/{package}/{path[len(prefix):]}", data, origin=path))
    dist = project["name"].replace("-", "_") + "-" + project["version"] + ".dist-info"
    metadata = (f"Metadata-Version: 2.1\nName: {project['name']}\nVersion: {project['version']}\nRequires-Python: {project['requires-python']}\n"
                + "".join(f"Requires-Dist: {r}\n" for r in project.get("dependencies", [])) + "\n").encode("utf-8")
    installed.append(payload.bytes(f"{SITE}/{dist}/METADATA", metadata, origin=project_path))
    installed.append(payload.bytes(f"{SITE}/{dist}/INSTALLER", b"ldos-fixed-source-builder\n", origin="builder"))
    record = io.StringIO(newline=""); writer = csv.writer(record, lineterminator="\n")
    for item in installed:
        digest = base64.urlsafe_b64encode(bytes.fromhex(item["sha256"])).rstrip(b"=").decode("ascii")
        writer.writerow((item["path"][len(SITE) + 1:], "sha256=" + digest, item["byte_length"]))
    writer.writerow((dist + "/RECORD", "", ""))
    payload.bytes(f"{SITE}/{dist}/RECORD", record.getvalue().encode("utf-8"), origin="builder")
    return project


def windows_entry_bytes(name: str, data: bytes) -> bytes:
    """Git stores LF; Windows CMD needs CRLF even after chcp 65001.

    PowerShell's existing encoding/BOM and every other source remain intact.
    """
    if name.endswith(".cmd"):
        return data.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
    return data


def add_guide_packs(payload: "Payload", directory: Path) -> None:
    """Use an explicitly supplied directory in place of the fixed commit's guide packs."""
    root = Path(os.path.abspath(directory))
    if not root.is_dir() or indirect(root):
        raise BuildError("guide pack directory must be a direct existing directory")
    found = 0
    for path in sorted(root.rglob("*")):
        relative = path.relative_to(root).as_posix()
        if path.is_symlink():
            raise BuildError("guide packs must not contain links")
        if path.is_dir():
            continue
        if not path.is_file() or path.name.startswith(("~$", ".")):
            raise BuildError("guide packs contain a non-regular or hidden file")
        payload.bytes(safe_path("功能指南包/" + relative), path.read_bytes(), origin="external-guide-packs/" + relative)
        found += 1
    if not found:
        raise BuildError("guide pack directory is empty")


def _require_cumulative_compatibility_check(declaration: dict, members: dict[str, bytes]) -> None:
    if declaration.get("lifecycle", {}).get("mode") != "cumulative_update":
        return
    hook = "validate_state_compatibility_v1"
    factory = declaration.get("entrypoint", {}).get("factory", "")
    entry = factory.partition(":")[0]
    try:
        statements = ast.parse(members[entry]).body
        for statement in statements:
            if isinstance(statement, ast.FunctionDef) and statement.name == hook:
                return
            if not isinstance(statement, ast.ImportFrom) or statement.level != 1 or not statement.module:
                continue
            for name in statement.names:
                if (name.asname or name.name) != hook:
                    continue
                prefix = entry.rpartition("/")[0]
                relative = statement.module.replace(".", "/")
                module = f"{prefix}/{relative}" if prefix else relative
                imported = members.get(module + ".py", members.get(module + "/__init__.py"))
                if imported is not None and any(
                    isinstance(item, ast.FunctionDef) and item.name == name.name
                    for item in ast.parse(imported).body
                ):
                    return
    except (KeyError, SyntaxError) as exc:
        raise BuildError(f"{declaration['package_id']}: cannot read cumulative compatibility entrypoint") from exc
    raise BuildError(f"{declaration['package_id']}: cumulative package requires {hook}")


def assemble_suite(source_files: dict[str, bytes], provenance: dict, lock: dict,
                   runtime: Path, wheels: list[WheelInfo], closure: dict, destination: Path,
                   native_inputs: Path | None = None, guide_packs: Path | None = None) -> dict:
    """Actual assembly shared by the CLI and synthetic-layout tests."""
    if runtime.stat().st_size != lock["runtime"]["bytes"] or file_hash(runtime) != lock["runtime"]["sha256"]:
        raise BuildError("runtime changed after locked cache verification")
    payload = Payload(destination)
    with ZipFile(runtime) as archive:
        entries = archive_entries(archive)
        essential = {"python.exe", "pythonw.exe", "python313.dll", "python313.zip", "python313._pth", "LICENSE.txt"}
        if not essential <= entries.keys() or any("/" in name for name in entries):
            raise BuildError("embedded runtime layout is not the fixed flat distribution")
        for name, info in sorted(entries.items()):
            if name == "python313._pth":
                continue
            payload.put(f"runtime/{name}", chunks(archive, info), origin=lock["runtime"]["filename"])
        # Original hash-pinned layout is recorded; only the isolated relative _pth is replaced.
        original_pth = control_bytes(archive, entries["python313._pth"])
    if file_hash(runtime) != lock["runtime"]["sha256"]:
        raise BuildError("runtime changed during extraction")
    payload.bytes("runtime/python313._pth", PTH_BYTES, origin="reviewed-relative-import-layout")
    payload.bytes("provenance/original-python313._pth", original_pth, origin="runtime")
    licenses = []
    for wheel in sorted(wheels, key=lambda w: normalize_name(w.lock["name"])):
        licenses.append(spread_wheel(payload, wheel))
    app = add_local_distribution(payload, source_files, APP_SOURCE, "apps/local_doc_output_app/pyproject.toml")
    kernel = add_local_distribution(payload, source_files, KERNEL_SOURCE, "packages/local_doc_output/pyproject.toml")
    spec = strict_json(source_files[INVOICE_SOURCE + "spec_package.json"])
    if spec.get("package_id") != "invoice-pl" or spec.get("required_kernel_contract") != "phase-b-kernel:v1":
        raise BuildError("Invoice declaration identity/contract differs")
    versions = {"app": app["version"], "kernel": kernel["version"], "invoice-pl": spec["package_version"], "python": lock["runtime"]["version"]}
    if versions != {"app": "0.29.0", "kernel": "0.19.0", "invoice-pl": "0.7.6", "python": "3.13.15"}:
        raise BuildError("source is not the authorized engineering version tuple")
    current_entries = (tuple(name for name in ENTRYPOINTS if name not in LEGACY_START_ALIASES)
                       if tuple(map(int, versions["app"].split("."))) >= (0, 5, 0) else ENTRYPOINTS)
    if tuple(map(int, versions["app"].split("."))) >= (0, 5, 1):
        current_entries = tuple(name for name in current_entries if name != "更新文档本地输出.cmd")
    for entry in (*current_entries, "维护引导.ps1"):
        payload.bytes(entry, windows_entry_bytes(entry, source_files[f"scripts/app/{entry}"]), origin=f"scripts/app/{entry}")
    payload.bytes("runtime/Lib/design/phase_c/claude_r2_handoff/prototype/assets/ai_data_toolbox_logo.svg", source_files[LOGO_SOURCE], origin=LOGO_SOURCE)
    # Include the current machine schema, including optional measured execution preferences.
    schema_path = "docs/01_dev_specs/文档本地输出体系_PhaseB规格包声明机器Schema_v0.1.json"
    payload.bytes("resources/" + Path(schema_path).name, source_files[schema_path], origin=schema_path)
    payload.bytes("使用说明.md", source_files[GUIDE_SOURCE], origin=GUIDE_SOURCE)
    for guide_name, guide_source in GUIDE_ASSETS.items():
        payload.bytes(guide_name, source_files[guide_source], origin=guide_source)
    if guide_packs is not None:
        add_guide_packs(payload, guide_packs)
    else:
        guide_paths = [path for path in source_files if path.startswith(GUIDE_PACKS_SOURCE)]
        if not guide_paths:
            raise BuildError("fixed source lacks feature guide packs")
        for path in sorted(guide_paths):
            relative = path.removeprefix(GUIDE_PACKS_SOURCE)
            payload.bytes("功能指南包/" + relative, source_files[path], origin=path)
    package_receipts = []
    for prefix, package_id in PACKAGE_SOURCES.items():
        members = {path[len(prefix):]: data for path, data in source_files.items() if path.startswith(prefix)}
        if "package_files.sha256.json" in members:
            raise BuildError("source package includes a stale generated content manifest")
        required = {"__init__.py", "spec_package.json"}
        if prefix == INVOICE_SOURCE:
            required.add("human_spec.md")
        elif prefix == SHIPPED_SOURCE:
            required.update(SHIPPED_RUNTIME_MEMBERS)
        if not required <= members.keys() or (prefix == SHIPPED_SOURCE and set(members) != required):
            raise BuildError("specification runtime source closure is incomplete or includes development assets")
        declaration = strict_json(members["spec_package.json"])
        if (declaration.get("package_id") != package_id
                or declaration.get("required_kernel_contract") != "phase-b-kernel:v1"
                or re.fullmatch(r"(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)",
                                str(declaration.get("package_version"))) is None):
            raise BuildError("specification declaration identity/contract differs")
        _require_cumulative_compatibility_check(declaration, members)
        if len(members) >= 2048 or sum(map(len, members.values())) > 512 * 1024 * 1024 or any(len(data) > 64 * 1024 * 1024 for data in members.values()):
            raise BuildError("specification package exceeds the unchanged Phase B package limits")
        package_manifest = {"manifest_version": "ldos-package-files:v1", "algorithm": "sha256",
                            "files": [{"path": name, "size_bytes": len(data), "sha256": sha(data)} for name, data in sorted(members.items())]}
        manifest_data = stable(package_manifest, compact=True)
        members["package_files.sha256.json"] = manifest_data
        relative = f"spec_packages/{package_id}-{declaration['package_version']}.ldospkg"
        with tempfile.TemporaryDirectory(prefix=".spec-package-", dir=destination.parent) as temp:
            artifact = Path(temp) / "package.ldospkg"; fixed_zip(artifact, members)
            with artifact.open("rb") as stream:
                installed = payload.put(relative, iter(lambda: stream.read(1024 * 1024), b""), origin="fixed-source-specification-package")
        package_receipts.append({"package_id": package_id, "package_version": declaration["package_version"],
                                 "path": relative, "package_identity": installed["sha256"],
                                 "manifest_identity": sha(manifest_data), "source_prefix": prefix})
    for path, data in source_files.items():
        if "/" not in path and path.casefold().startswith(("license", "licence", "copying", "notice")):
            payload.bytes("licenses/project/" + path, data, origin=path)
    project_licenses = sorted(name for name in payload.files if name.startswith("licenses/project/"))
    license_report = {"schema_version": "ldos-license-inventory:v1", "distributions": licenses,
                      "runtime": {"name": "CPython", "version": versions["python"], "source_url": lock["runtime"]["url"], "license_file": "runtime/LICENSE.txt"},
                      "project": {"source_commit": provenance["commit"], "license_files": project_licenses,
                                  "redistribution": "No public redistribution grant is inferred; RELEASE authorization and actual license review remain required."}}
    payload.bytes("LICENSES.json", stable(license_report), origin="verified-wheel-license-sources")
    payload.bytes("release-runtime-lock.json", source_files[LOCK_PATH], origin=LOCK_PATH)
    payload.bytes("DEPENDENCY_CLOSURE.json", stable(closure), origin="actual-wheel-target-metadata")
    source_report = {"schema_version": "ldos-suite-source:v1", **provenance,
                     "entrypoint_projection": {"transformation": "cmd-newlines-to-CRLF",
                                               "paths": list(current_entries)},
                     "runtime": lock["runtime"], "runtime_lock_sha256": sha(source_files[LOCK_PATH]),
                     "versions": versions, "spec_packages": package_receipts, "invoice_human_spec_sha256": sha(source_files[INVOICE_SOURCE + "human_spec.md"]),
                     "specification_note": "v0.29.0 / kernel0.19.0 本版更新：新增采购用PL输出；单据统一沿用 PI 商品编号并带出采购单号；兼容数量清零的行；提单审核、应付明细、管理表更新。共 19 个功能。Previous v0.28.5 / kernel0.18.1 所有输入都能设置来源文件夹和起始日期；三个物流费用功能更新。monthly_trucking_fee_audit 0.2.4, independent_customs_fee_settlement 0.1.4, freight_forwarder_fee_audit 0.1.2. Previous v0.28.4 / kernel0.18.1 bundles bl_review_final_docs 0.5.6: a run whose process ended is closed as not completed on the next start, the user can stop a run, every model request has a wait limit, blank replies are asked once more, documents placed in the wrong input folder are recognized, the bill review report is a single page led by its conclusion, notices say where and what to do, missing optional inputs are explained before a run, structural package updates let the user keep or clear the original workspace, and the work page shows import folders in a collapsed status card. Notice cards show actions and counts, and unreadable files are identified separately. Updated names, input folders and grouped notices ship with invoice-pl 0.7.5, reference-pallet-pl 0.2.5, preship_pl 0.1.4, customer_product_packing_master 1.0.3, customs_documents 1.4.4, attendance_analysis 0.1.3, invoice_detail_report 0.3.3 and logistics_fee_summary 0.1.1. Monthly trucking checks shipment weights (monthly_trucking_fee_audit 0.2.3), and independent_customs_fee_settlement 0.1.3 flags unresolved totals without suppressing payment requests. factory_invoice_contract_delivery 0.4.3 distinguishes PDF restrictions and explains unselected contract rows. freight_forwarder_fee_audit 0.1.1 clarifies fee rules and isolates incomplete bills. document_desensitization 0.2.1 improves redaction and preserves XLS print areas. accounts_payable_detail 0.4.6 narrows trucking fee splitting and retains payee details from payment notices. Previous v0.28.3 / kernel0.18.0 bundles accounts_payable_detail 0.4.5, shipped_purchase_order_management 0.4.3, invoice-pl 0.7.4, customs_documents 1.4.3, reference-pallet-pl 0.2.4, bl_review_final_docs 0.5.5 and preship_pl 0.1.3: detail rows and totals of invoices, packing lists, customs sheets and estimated packing lists are cell formulas with stored results, requests default to 20 at a time unless the user sets a number, a reply cut off at the output limit is asked once more before the fallback model takes over, and payable rows of one payment request keep their merged cells. Previous v0.28.2 / kernel0.18.0 bundles shipped_purchase_order_management 0.4.2, accounts_payable_detail 0.4.3, order_delivery_management 0.1.9, bl_review_final_docs 0.5.4, preship_pl 0.1.2 and factory_invoice_contract_delivery 0.4.1: addendum orders are independent orders, one order may carry two of our numbers, purchase numbers shared by several sales orders stay separate, and cumulative tables of shipped orders and payables alternate a light colour per saved batch. Previous v0.28.1 / kernel0.18.0 bundles order_delivery_management 0.1.8, factory_invoice_contract_delivery 0.4.0 and accounts_payable_detail 0.4.1 with updated guides. Previous v0.28.0 / kernel0.18.0 supports multiple source folders and subfolders with an optional start date and model-based import triage, excludes cloud placeholders and temporary files, skips and names individual files that fail conversion, and renders workbooks after removing external-only images; Windows uninstall can retry locked files or resume from the original entry point; shipped_purchase_order_management 0.4.0 preserves full sales order numbers and matches by base number; invoice-pl 0.7.2 checks carton volume for unpalletized shipments, honors the no-pallet instruction, extracts the G-prefixed purchase number from remarks, merges descriptions and compresses E901 images. Prior v0.27.1 / kernel0.17.1 bundles accounts_payable_detail 0.4.0 and isolates damaged embedded workbook images so readable content remains available. Prior v0.27.0 / kernel0.17.0 bundles 18 specification packages, including logistics_fee_summary 0.1.0 and factory_invoice_contract_delivery 0.3.0. Adds shared archiving, the merged XLS fix and streamlined result notices. Prior v0.26.0 / kernel0.16.0 includes import checks for misplaced batch inputs and bundles 17 specification packages, including freight_forwarder_fee_audit 0.1.0. Prior v0.25.0 / kernel0.16.0 (common app and logistics wording integration): bundles 16 specification packages, including monthly_trucking_fee_audit 0.2.2, independent_customs_fee_settlement 0.1.2 and inland_transport_misc_expenses 0.1.1. Prior v0.24.0 / kernel0.15.0 (attendance integration): bundles 16 specification packages including attendance_analysis 0.1.1 and its 2004–2026 calendars. Missing-year holiday searches share the physical request budget with model calls. Prior v0.23.0 / kernel0.14.0 (batch compatibility integration): declared text run options, batch XLS conversion and cross-drive cache, and reprocess after a save is refused. Bundles 15 packages, including invoice-pl 0.7.0, accounts_payable_detail 0.3.0, monthly_trucking_fee_audit 0.2.0, independent_customs_fee_settlement 0.1.0, inland_transport_misc_expenses 0.1.0, factory_invoice_contract_delivery 0.2.0, customs_documents 1.4.0 and bl_review_final_docs 0.5.0. Prior v0.22.0 / kernel0.13.0 (C1+C3+C4 common increments integration): kernel adds ai.text.model-role request/response role selection and outputs.row-selection.keep-unsaved.v1 per-purpose save retention; app adds Provider SSE streaming reads with whole-request wait limits and conditional discard label alongside the 11 bundled spec packages (invoice-pl 0.6.5, document_desensitization 0.2.0, bl_review_final_docs 0.4.2, customs_documents 1.3.0, shipped_purchase_order_management 0.3.1, order_delivery_management 0.1.4, accounts_payable_detail 0.1.9, invoice_detail_report 0.3.1, customer_product_packing_master 1.0.1, reference-pallet-pl 0.2.1, preship_pl 0.1.0). Prior v0.21.1 / kernel0.12.0 (invoice-pl 0.6.5 layout & notice folding integration): bundles invoice-pl 0.6.5 (B901/E901 customer layouts aligned to manual reference workbooks, out-of-print source remark columns and same-level/same-issue notice folding; pinned Git blob identities updated for human_spec.md and customer templates) alongside the unchanged 9 bundled spec packages (bl_review_final_docs 0.4.2, customs_documents 1.3.0, shipped_purchase_order_management 0.3.1, order_delivery_management 0.1.4, accounts_payable_detail 0.1.9, invoice_detail_report 0.3.1, customer_product_packing_master 1.0.1, reference-pallet-pl 0.2.1, preship_pl 0.1.0); shared kernel remains 0.12.0. Prior v0.21.0 / kernel0.12.0 (Stage 2 final compatibility merge): registers invoice_detail_report 0.3.1, customer_product_packing_master 1.0.1 and reference-pallet-pl 0.2.1 in the release bundle alongside bl_review_final_docs 0.4.2, customs_documents 1.3.0, shipped_purchase_order_management 0.3.1, order_delivery_management 0.1.4, accounts_payable_detail 0.1.9, invoice-pl 0.6.4 and preship_pl 0.1.0; shared kernel remains 0.12.0. Prior v0.20.0 / kernel0.12.0 (Stage 2 interim merge, declared input selection + order_delivery 0.1.4): kernel adds inputs.declared-selection.v1 and manifest input_selection declarations; app adds declarative source selection and fixed reference directory settings while resolving packing handoff and reference inputs dynamically from package declarations without hardcoded package IDs; bundles order_delivery_management 0.1.4 (header-name indexing, row-level isolation, important/general notice grading and manual-save backup declaration). Prior v0.19.1 / kernel0.11.0 (plan 0.7 step 14, BL 0.4.1 + customs 1.2.2): bundles bl_review_final_docs 0.4.1 (S14-A customs exchange source declarations, PL header facts and notice grading) and customs_documents 1.2.2 (S14-B customs retest fixes, XLSX formula result opt-in, destination/final country source rules, base-master conflict boundaries and stale issue withdrawal); shared app and kernel source unchanged. Prior v0.19.0 / kernel0.11.0: explicitly opted-in XLSX missing formula results are recovered from an isolated Office derivative, preserving original caches and separately recording recalculated provenance including valid empty strings. Existing package versions unchanged; customs package binding and business acceptance remain separate. Prior v0.18.0 / kernel0.10.0 (C1b lifecycle integration): complete committed checkpoints and resumable history restoration preserve user edits, run-start snapshots are copy-only, and verified workspace migration retains the source. Package business versions unchanged. Prior v0.17.0 / kernel0.9.0 (C1a lifecycle integration): safe task closure preserves current user files, workspace-root management, Windows replacement helper, controlled table headers and backup declarations. C1b rollback and migration remain pending. Package business versions unchanged. Prior v0.16.0 / kernel0.8.1 (plan 0.7 steps 13 and 12): kernel field states keep process notes and a withheld-for-review state, provider attempts carry their evaluation run group (P1 leftovers D32); bundles bl_review_final_docs 0.4.0 (purchase-order batch selection, manual purchase-order folder first, exchange C1 v1, P1 guards and evaluation) and customs_documents 1.2.1 (D32 fixes). Prior v0.15.0 / kernel0.8.0 (plan 0.7 step 10, P1 r2): kernel adds the common recognition mechanisms local_doc_output.extraction (merged-cell view, completeness guard, field states, evidence, targeted re-ask, replay, evaluation); app defaults the fallback model to kimi-k3.1-pro with its required temperature and per-request wait caps; bundles customs_documents 1.2.0 (P1 pilot, optional SO/entry slip/booking input). Prior v0.14.0 / kernel0.7.0 (common-app integration round 3): bundles invoice-pl 0.6.3 (ported from shared 0.8.1 onto common app 0.12 / kernel 0.7; Phase D-era tests rewritten or deleted per current spec); Demo v0.2 engine Phase D runner tests retired. No kernel change. Prior v0.13.0 / kernel0.7.0 (common-app integration round 2): bundles shipped_purchase_order_management 0.3.0 (logistics record table and customs-type base table replace the cancelled export-company mapping and salesperson inputs; payment rules by loading date) and order_delivery_management 0.1.3; release runtime members add ShippedPO logistics.py and semantic_regions.py. No kernel change. Prior v0.12.1 / kernel0.7.0: release bundle now ships package-local recognition_policy.json (BL 0.3.0 reads it at runtime); no package or kernel behavior change. Prior v0.12.0 / kernel0.7.0 (common-app integration round 1): package-level model_defaults; per-purpose output selection and saving; package-declared handoffs (BL packing handoff to the customer packing master, available once that package is installed); provider error codes in diagnostics. Bundles bl_review_final_docs 0.3.0 and customs_documents 1.1.0 (P0 fallback baseline, text fields need manual checking). Prior v0.11.2 / kernel0.6.3: Windows state-file replacement retries a transient PermissionError (bounded back-off) so saving active_run.json no longer fails on a short scanner hold; package behavior unchanged. Prior v0.11.1 / kernel0.6.2 customs compatibility candidate: Common source folders, content-identity import and declared-format page adding from adb5e119; optional guide-pack builder input. Existing manifest-declared per-run options and AWAITING_INPUT observation retained from this customs task. Bundled specification sources/versions remain this task branch; no ShippedPO0.3.0 business upgrade is included. Prior v0.10.2 / kernel0.6.2: Shared embedded workbook image and anchor support restores AccountsPayable0.1.8 compatibility; package-declared run options and native Office services support DocumentDesensitization0.1.0; reference-pallet input selection and snapshot behavior are preserved. Package business payloads remain unchanged. Prior v0.10.1: Drive-independent registry and bounded portable converter discovery; explicit existing-tool directories; Windows 10 x64 metadata closure validated alongside Windows 11. Prior v0.10.0: Required converters are detected, prepared automatically and conversion-tested; settings are read-only. Uninstall preserves user-modified files. Default deepseek-v4.1-flash and configurable concurrency up to500. Backup originals remain protected and editable copies are exported. Prior v0.9.0: Accounts payable detail0.1.0 adds append-only mail extraction, preflight deduplication, explicit row selection, manual-save protection and elapsed execution display; entrypoint v3 requires kernel0.6.0. Other package business payloads are unchanged. Prior v0.8.3: ShippedPO0.2.4 uses model-owned payment-date semantics with deterministic calendar execution, preserves complete customer codes, and compresses request-local evidence references. Results provide read-only backup previews and copy-before-open. Prior v0.8.1: InvoicePL0.6.0 supports source-owned multiple shipping PIs, historical PL, standard/B901/E901 templates, display-only pallet consolidation and optional packaging observations. Companion app freezes per-run output choices. Prior v0.8.0: Shared nonblocking priority notices, grouped duplicate issues and collapsed recognition explanations with source locations across five packages. Package entrypoint v2 requires the companion application; v1 packages remain supported. Build success is not model or user acceptance. Previous v0.7.1: Preserve adjacent user input backups during package updates; show active package version on the work page; InvoicePL0.4.1 reviews unexplained blanks and source summaries without blocking output. Previous v0.7.0: InvoicePL0.4.0 adds bounded adaptive joint/grouped recognition, supported per-request reasoning intent, lazy full-sheet visual evidence, image-only input support and lossless relationship identifiers. Existing explicit settings and other packages remain compatible. Build success is not model or user acceptance. Previous v0.6.1: InvoicePL0.3.1 returns LLM business explanations with recognition and review, binds notices to final blank/retained values, and preserves all user notices on screen. Existing technical failure messages remain. Previous v0.6.0: InvoicePL0.3.0 delegates business facts to the LLM, renders uncertain fields and dependent totals blank, scopes pallet groups by source, accounts for identified pallet tare, and supports bounded local review with on-demand worksheet visuals. Build success is not model or user acceptance. Previous v0.5.9: preserve-data removal ignores retained intake; local package catalogue verifies actual directory contents and reads manifest versions. ShippedPO0.2.2 supports registered legacy currency-less state without guessing currencies. Five package families are bundled; source receipts remain immutable. Previous v0.5.8: controlled worksheet visual copies remove standard external hyperlink actions while preserving source cells and rejecting data/resource links. Previous v0.5.7: CustomsDocs0.1.0 is separately installable and requires opt-in safe relative directories across candidate validation, commit identity, publication and UI. Previous v0.5.6: BLFinalDocs0.1.0 is separately installable and requires this companion runtime for opt-in PDF text plus images, editable XLS derivatives, isolated material content failures and multiple output files per deliverable. Previous v0.5.5: cumulative packages may use the existing history recovery hook; order-delivery0.1.0 is supplied as a separately installable package. Shared application plans required material content with the installed specification package before acquiring conversion tools. ShippedPO0.1.4 includes relation coverage and skips reusable originals before visual conversion and model extraction; preserved facts and manual output fields remain in cumulative processing. Original InvoicePL templates are retained. Build success is not acceptance.",
                     "acceptance": "BUILT_NOT_DEVICE_PROVIDER_OFFICE_OR_USER_ACCEPTED"}
    payload.bytes("SOURCE.json", stable(source_report), origin="exact-build-source")
    identity = {"schema_version": SUITE_IDENTITY_SCHEMA, "app_id": "local-doc-output-app", "bundle_format": "portable-python-suite:v1",
                "destructive_ownership": "exact-sentinel-root-only", "versions": versions, "compatibility": COMPATIBILITY}
    payload.bytes(IDENTITY, stable(identity), origin="suite-identity")
    if native_inputs is not None:
        inputs = strict_json(source_files[APP_SOURCE + "DEPENDENCY_INSTALL_INPUTS.json"])["tools"]
        for tool, row in inputs.items():
            archive = native_inputs / row["filename"]
            if (indirect(archive) or not archive.is_file() or archive.stat().st_size != row["bytes"]
                    or file_hash(archive) != row["sha256"]):
                raise BuildError(f"native input identity differs: {tool}")
            with archive.open("rb") as stream:
                payload.put("工具安装包/" + row["filename"], iter(lambda: stream.read(1024 * 1024), b""), origin=row["url"])
    manifest = {"schema_version": SUITE_SCHEMA, "identity": identity, "source_commit": provenance["commit"],
                "source_tree": provenance["tree"], "runtime_lock_sha256": sha(source_files[LOCK_PATH]), "files": payload.entries()}
    manifest_data = stable(manifest)
    if len(manifest_data) > MAX_METADATA_BYTES:
        raise BuildError("suite manifest exceeds its fixed bound")
    payload.bytes(MANIFEST, manifest_data, origin="suite-content-manifest-excludes-self")
    verify_assembled(destination, payload.entries())
    return {"identity": identity, "files": payload.entries(), "manifest_sha256": sha(manifest_data)}


def verify_assembled(root: Path, entries: list[dict]) -> None:
    expected = {entry["path"]: entry for entry in entries}
    actual = set(); paths = Paths()
    for path in root.rglob("*"):
        if indirect(path):
            raise BuildError("assembled tree contains an indirect path")
        if path.is_dir():
            continue
        name = path.relative_to(root).as_posix(); paths.add(name); actual.add(name)
        item = expected.get(name)
        if item is None or not path.is_file() or path.stat().st_size != item["byte_length"] or file_hash(path) != item["sha256"]:
            raise BuildError("assembled tree bytes/file set differ")
    if actual != set(expected):
        raise BuildError("assembled tree is incomplete")


def build(source: Path, commit: str, cache: Path, output: Path, *, download: bool = False, native_inputs: Path | None = None,
          guide_packs: Path | None = None) -> dict:
    source, cache, output = (Path(os.path.abspath(path)) for path in (source, cache, output))
    if any(indirect(path) for path in (source, cache, output, output.parent)):
        raise BuildError("build roots must not be indirect")
    if any(overlap(a, b) for a, b in ((source, cache), (source, output), (cache, output))):
        raise BuildError("source/cache/output roots must be disjoint")
    if output.exists() or output.is_symlink() or not output.parent.is_dir():
        raise BuildError("output must be a new child of an existing controlled directory")
    files, provenance = read_git_source(source, commit)
    lock = validate_lock(strict_json(files[LOCK_PATH]))
    runtime = cached_input(cache, lock["runtime"], allow_download=download)
    wheels = []
    for item in lock["wheels"]:
        wheel_path = cached_input(cache, item, allow_download=download)
        supplement = validate_license_supplement(item)
        license_path = cached_input(cache, supplement, allow_download=download) if supplement is not None else None
        wheels.append(inspect_wheel(wheel_path, item, license_supplement=license_path))
    packaging = next(wheel for wheel in wheels if normalize_name(wheel.lock["name"]) == "packaging")
    with tempfile.TemporaryDirectory(prefix=".ldos-build-", dir=output.parent) as temp:
        stage = Path(temp)
        with packaging_tools(packaging, stage) as tools:
            roots = []
            for path in ("apps/local_doc_output_app/pyproject.toml", "packages/local_doc_output/pyproject.toml"):
                project = tomllib.loads(files[path].decode("utf-8"))["project"]
                if not tools["specifiers"].SpecifierSet(project["requires-python"]).contains(TARGET["python_full_version"]):
                    raise BuildError("application Requires-Python excludes the fixed target")
                for raw in project["dependencies"]:
                    requirement = tools["requirements"].Requirement(raw)
                    if normalize_name(requirement.name) == "local-doc-output":
                        version = tomllib.loads(files["packages/local_doc_output/pyproject.toml"].decode())["project"]["version"]
                        if requirement.url or not requirement.specifier.contains(version):
                            raise BuildError("app/kernel source dependency conflicts")
                    else:
                        roots.append(raw)
            if {normalize_name(tools['requirements'].Requirement(raw).name) for raw in roots} != set(lock["direct_dependencies"]):
                raise BuildError("source direct dependencies differ from locked direct dependencies")
            closure = supported_dependency_closure(wheels, roots, tools)
        result = package_candidate(files, provenance, lock, runtime, wheels, closure, output, native_inputs=native_inputs, guide_packs=guide_packs)

    return result


def _offline_update_payload(source_files: dict[str, bytes], suite: Path,
                            assembled: dict) -> tuple[list[dict], dict, str]:
    """Use the same source/runtime, adding only old-updater start aliases.

    The fresh directory/ZIP remains unchanged. Each ZIP has its own truthful
    installed and outer manifests; no new identity schema or migration stage.
    """
    inventory = assembled["files"]
    payloads = {item["path"]: suite / item["path"] for item in inventory}
    version = tuple(map(int, assembled["identity"]["versions"]["app"].split(".")))
    if version < (0, 5, 0):
        return inventory, payloads, assembled["manifest_sha256"]
    entries = {item["path"]: item for item in inventory if item["path"] != MANIFEST}
    if any(name in entries for name in LEGACY_START_ALIASES):
        raise BuildError("fresh suite unexpectedly contains legacy entry aliases")
    start = source_files["scripts/app/启动文档本地输出.cmd"]
    for name in LEGACY_START_ALIASES:
        data = source_files["scripts/app/" + name]
        if data != start:
            raise BuildError("compatibility entries must be exact unified-start aliases")
        payloads[name] = data
        entries[name] = {"path": name, "byte_length": len(data), "sha256": sha(data)}
    manifest = strict_json((suite / MANIFEST).read_bytes())
    manifest["files"] = [entries[name] for name in sorted(entries)]
    manifest_data = stable(manifest)
    if len(manifest_data) > MAX_METADATA_BYTES:
        raise BuildError("compatibility suite manifest exceeds its fixed bound")
    payloads[MANIFEST] = manifest_data
    entries[MANIFEST] = {"path": MANIFEST, "byte_length": len(manifest_data), "sha256": sha(manifest_data)}
    return [entries[name] for name in sorted(entries)], payloads, sha(manifest_data)


def package_candidate(files: dict[str, bytes], provenance: dict, lock: dict, runtime: Path,
                      wheels: list[WheelInfo], closure: dict, output: Path, *, native_inputs: Path | None = None,
                      guide_packs: Path | None = None) -> dict:
    """Full production assembly/publication, also exercised by synthetic tests."""
    if indirect(output) or output.exists() or output.is_symlink() or not output.parent.is_dir():
        raise BuildError("candidate output must be a new direct path")
    with tempfile.TemporaryDirectory(prefix=".ldos-package-", dir=output.parent) as temp:
        stage = Path(temp)
        ready = stage / "ready"; ready.mkdir()
        suite = ready / "文档本地输出"
        assembled = assemble_suite(files, provenance, lock, runtime, wheels, closure, suite, native_inputs=native_inputs, guide_packs=guide_packs)
        inventory = assembled["files"]
        app_version = assembled["identity"]["versions"]["app"]
        install = ready / f"文档本地输出-{app_version}-win_amd64.zip"
        fixed_zip(install, {"文档本地输出/" + item["path"]: suite / item["path"] for item in inventory})
        # Re-read the full-install ZIP, not just its in-memory file list.
        with ZipFile(install) as archive:
            actual = archive_entries(archive)
            prefix = "文档本地输出/"
            if set(actual) != {prefix + item["path"] for item in inventory}:
                raise BuildError("final archive file set differs")
            for item in inventory:
                digest = hashlib.sha256(); total = 0
                for chunk in chunks(archive, actual[prefix + item["path"]]):
                    digest.update(chunk); total += len(chunk)
                if total != item["byte_length"] or digest.hexdigest() != item["sha256"]:
                    raise BuildError("final archive member identity differs")
        result = {"status": "LOCAL_ARTIFACT_BUILT_ACCEPTANCE_PENDING", "source_commit": provenance["commit"],
                  "source_tree": provenance["tree"], "runtime_lock_sha256": sha(files[LOCK_PATH]),
                  "suite_manifest_sha256": assembled["manifest_sha256"], "suite_files": len(inventory),
                  "artifacts": [{"filename": path.name, "bytes": path.stat().st_size, "sha256": file_hash(path)} for path in (install,)],
                  "provider_calls": 0, "product_executed": False, "tests_executed": False}
        (ready / "BUILD_RESULT.json").write_bytes(stable(result))
        (ready / "SHA256SUMS").write_text("".join(f"{item['sha256']}  {item['filename']}\n" for item in result["artifacts"]), encoding="utf-8")
        if output.exists():
            raise BuildError("output appeared concurrently; refusing publication")
        os.replace(ready, output)
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--source-commit", required=True)
    parser.add_argument("--cache", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--native-inputs", type=Path, help="Include the two hash-verified native installers for offline preparation")
    parser.add_argument("--guide-packs", type=Path, help="Override the default docs/03_user_guides/功能指南包/ from the selected Git commit")
    parser.add_argument("--download", action="store_true", help="Explicitly download only missing fixed inputs (local authorized build only)")
    arguments = parser.parse_args(argv)
    try:
        result = build(arguments.source, arguments.source_commit, arguments.cache, arguments.output, download=arguments.download, native_inputs=arguments.native_inputs,
                       guide_packs=arguments.guide_packs)
    except Exception as exc:
        print(f"BUILD_REJECT: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2
    print(stable(result).decode("utf-8"), end="")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
