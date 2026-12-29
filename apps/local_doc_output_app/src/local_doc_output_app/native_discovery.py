"""Bounded discovery of existing local converters, independent of drive letter."""
from __future__ import annotations

import ctypes
import itertools
import os
import re
from pathlib import Path
from typing import Mapping

from . import dependencies as dep

COMMON_FOLDERS = ("Program Files", "Program Files (x86)", "Programs", "Apps", "Applications",
                  "Software", "Tools", "PortableApps", "软件", "工具", "应用", "绿色软件")
MAX_ENTRIES = 256


def local_drives() -> tuple[Path, ...]:
    """Win10-compatible API; never enumerate network shares or inaccessible drives."""
    if os.name != "nt":
        return ()
    from ctypes import wintypes
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.GetLogicalDrives.argtypes = []; kernel.GetLogicalDrives.restype = wintypes.DWORD
    kernel.GetDriveTypeW.argtypes = [wintypes.LPCWSTR]; kernel.GetDriveTypeW.restype = wintypes.UINT
    mask = kernel.GetLogicalDrives()
    return tuple(Path(f"{chr(65 + index)}:/") for index in range(26)
                 if mask & (1 << index) and kernel.GetDriveTypeW(f"{chr(65 + index)}:/") in (2, 3))


def location(raw: object, environment: Mapping[str, str], *, icon: bool = False) -> Path | None:
    if not isinstance(raw, str):
        return None
    text = raw.strip()
    if icon:
        text = re.sub(r",\s*-?\d+\s*$", "", text).strip()
    if len(text) >= 2 and text[0] == text[-1] == '"':
        text = text[1:-1]
    env = {key.upper(): value for key, value in environment.items()}
    text = re.sub(r"%([^%]+)%", lambda m: env.get(m[1].upper(), m[0]), text)
    try:
        return dep._path(text)
    except (OSError, ValueError):
        return None


def children(path: Path) -> tuple[Path, ...]:
    result = []
    try:
        path = dep._path(path)
        if not path.is_dir():
            return ()
        # Bound enumeration itself. One unreadable child must not hide its siblings.
        with os.scandir(path) as entries:
            for entry in itertools.islice(entries, MAX_ENTRIES):
                try:
                    child = Path(entry.path)
                    if entry.is_dir(follow_symlinks=False) and not dep._has_indirect_component(child):
                        result.append(child)
                except OSError:
                    continue
    except (OSError, ValueError):
        pass
    return tuple(result)


def layouts(root: Path, tool: str) -> tuple[Path, ...]:
    names = ("soffice.com", "soffice.exe") if tool == "libreoffice" else ("pdftoppm.exe",)
    if root.name.lower() in names:
        return tuple(root.with_name(name) for name in names)
    folders = ("", "program", "LibreOffice/program", "App/libreoffice/program") if tool == "libreoffice" else ("", "bin", "Library/bin")
    return tuple(root / folder / name for folder in folders for name in names)


def in_tool_root(root: Path, tool: str) -> tuple[Path, ...]:
    # Root or bin/program from a registry record, plus one version directory (Scoop/Poppler).
    result = list(layouts(root, tool))
    if root.suffix.lower() not in (".exe", ".com"):
        for child in children(root):
            if child.name.lower() in ("current", "persist"):
                continue
            result.extend(layouts(child, tool))
    return tuple(result)


def registry_candidates(tool: str, environment: Mapping[str, str], registry=None) -> tuple[Path, ...]:
    if registry is None:
        if os.name != "nt":
            return ()
        import winreg as registry
    result = []
    app_paths = "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\"
    keys = ((r"SOFTWARE\LibreOffice\UNO\InstallPath", ""),
            (app_paths + "soffice.exe", ""), (app_paths + "soffice.com", "")) if tool == "libreoffice" else ((app_paths + "pdftoppm.exe", ""),)
    def consume(raw, icon=False):
        path = location(raw, environment, icon=icon)
        if path is not None:
            result.extend(in_tool_root(path, tool))
    for hive in (registry.HKEY_CURRENT_USER, registry.HKEY_LOCAL_MACHINE):
        for view in (registry.KEY_WOW64_64KEY, registry.KEY_WOW64_32KEY):
            access = registry.KEY_READ | view
            for key, value in keys:
                try:
                    with registry.OpenKey(hive, key, 0, access) as handle:
                        consume(registry.QueryValueEx(handle, value)[0])
                except OSError:
                    pass
            try:
                with registry.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall", 0, access) as key:
                    for index in range(min(registry.QueryInfoKey(key)[0], 2000)):
                        try:
                            with registry.OpenKey(key, registry.EnumKey(key, index)) as item:
                                name = str(registry.QueryValueEx(item, "DisplayName")[0]).lower()
                                if ("libreoffice" if tool == "libreoffice" else "poppler") not in name:
                                    continue
                                for value in ("InstallLocation", "DisplayIcon"):
                                    try:
                                        consume(registry.QueryValueEx(item, value)[0], value == "DisplayIcon")
                                    except OSError:
                                        pass
                        except OSError:
                            continue
            except OSError:
                pass
    return tuple(dict.fromkeys(result))


def portable_candidates(bundle: Path, tool: str, environment: Mapping[str, str],
                        search_roots: tuple[Path, ...] = ()) -> tuple[Path, ...]:
    result = []
    # Explicit one-off directories cover arbitrary custom layouts without disk-wide recursion.
    for root in search_roots:
        result.extend(in_tool_root(root, tool))
    roots = [bundle.parent, bundle.parent / "文档转换工具"]
    for drive in local_drives():
        roots.append(drive)
        roots.extend(drive / name for name in COMMON_FOLDERS)
    for key in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        if environment.get(key):
            base = location(environment[key], environment)
            if base is not None:
                roots.extend((base, base / "Programs"))
    scoop = [environment.get("SCOOP"), environment.get("SCOOP_GLOBAL")]
    if environment.get("USERPROFILE"):
        scoop.append(str(Path(environment["USERPROFILE"]) / "scoop"))
    if environment.get("ProgramData"):
        scoop.append(str(Path(environment["ProgramData"]) / "scoop"))
    for raw in scoop:
        base = location(raw, environment)
        if base is not None:
            result.extend(in_tool_root(base / "apps" / ("libreoffice" if tool == "libreoffice" else "poppler"), tool))
    prefixes = ("libreoffice", "ldos-libreoffice") if tool == "libreoffice" else ("poppler", "pdftoppm", "ldos-pdftoppm")
    for root in dict.fromkeys(roots):
        result.extend(layouts(root, tool))
        for child in children(root):
            if child.name.lower().startswith(prefixes):
                result.extend(in_tool_root(child, tool))
    return tuple(dict.fromkeys(result))
