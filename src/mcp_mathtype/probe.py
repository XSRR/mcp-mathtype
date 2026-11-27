from __future__ import annotations

import os
import sys
import winreg
from pathlib import Path
from typing import Any


PROGIDS = [
    "MathType.Application",
    "MathType.Application.6",
    "MathType.Application.7",
    "MathType 7.0 Equation",
    "MathType Equation",
    "Equation.DSMT4",
    "Equation.DSMT5",
    "Equation.DSMT6",
    "Equation.DSMT7",
    "WIRIS.MathType",
    "DesignScience.MathType",
]


SOFTWARE_KEYS = [
    r"Software\Design Science",
    r"Software\WIRIS",
    r"Software\MathType",
    r"Software\Classes\MathType.Application",
    r"Software\Classes\Equation.DSMT4",
    r"Software\Classes\Equation.DSMT5",
    r"Software\Classes\Equation.DSMT6",
    r"Software\Classes\Equation.DSMT7",
]


APP_PATH_KEYS = [
    r"Software\Microsoft\Windows\CurrentVersion\App Paths\MathType.exe",
    r"Software\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\MathType.exe",
]


ADDIN_KEYS = [
    r"Software\Microsoft\Office\Word\Addins",
    r"Software\WOW6432Node\Microsoft\Office\Word\Addins",
    r"Software\Kingsoft\Office\Addins",
    r"Software\Kingsoft\Office\6.0\plugins",
]


def _read_reg_value(root: int, subkey: str, value_name: str = "") -> str | None:
    try:
        with winreg.OpenKey(root, subkey) as key:
            value, _kind = winreg.QueryValueEx(key, value_name)
            return str(value)
    except OSError:
        return None


def _key_exists(root: int, subkey: str) -> bool:
    try:
        with winreg.OpenKey(root, subkey):
            return True
    except OSError:
        return False


def _enum_subkeys(root: int, subkey: str, limit: int = 300) -> list[str]:
    names: list[str] = []
    try:
        with winreg.OpenKey(root, subkey) as key:
            index = 0
            while index < limit:
                try:
                    names.append(winreg.EnumKey(key, index))
                except OSError:
                    break
                index += 1
    except OSError:
        pass
    return names


def _program_files_candidates() -> list[Path]:
    roots = [
        os.environ.get("ProgramFiles"),
        os.environ.get("ProgramFiles(x86)"),
        os.environ.get("ProgramW6432"),
        os.environ.get("LOCALAPPDATA"),
        os.environ.get("APPDATA"),
    ]
    rels = [
        Path("MathType"),
        Path("Design Science") / "MathType",
        Path("WIRIS") / "MathType",
        Path("MathType") / "MathType.exe",
        Path("Design Science") / "MathType" / "MathType.exe",
        Path("WIRIS") / "MathType" / "MathType.exe",
        Path("MathType") / "MT6.DLL",
        Path("Design Science") / "MathType" / "MT6.DLL",
        Path("WIRIS") / "MathType" / "MT6.DLL",
    ]
    candidates: list[Path] = []
    for root in roots:
        if not root:
            continue
        for rel in rels:
            candidates.append(Path(root) / rel)
    return candidates


def _dedupe_paths(paths: list[Path]) -> list[Path]:
    seen: set[str] = set()
    result: list[Path] = []
    for path in paths:
        key = str(path).lower()
        if key in seen:
            continue
        seen.add(key)
        result.append(path)
    return result


def _addin_file_candidates() -> list[Path]:
    appdata = os.environ.get("APPDATA")
    local = os.environ.get("LOCALAPPDATA")
    roots = [Path(p) for p in [appdata, local] if p]
    rels = [
        Path("Microsoft") / "Word" / "STARTUP",
        Path("Kingsoft") / "office6" / "addons",
        Path("Kingsoft") / "wps" / "addons",
    ]
    candidates: list[Path] = []
    for root in roots:
        for rel in rels:
            folder = root / rel
            if folder.exists():
                for name in folder.iterdir():
                    low = name.name.lower()
                    if "mathtype" in low or "wiris" in low or "design" in low:
                        candidates.append(name)
    return candidates


def probe_mathtype() -> dict[str, Any]:
    """Read-only MathType capability probe.

    This intentionally uses registry and filesystem reads only. It does not
    instantiate COM objects because Dispatch can launch applications.
    """

    progids = []
    for progid in PROGIDS:
        subkey = progid + r"\CLSID"
        clsid = _read_reg_value(winreg.HKEY_CLASSES_ROOT, subkey)
        progids.append(
            {
                "progid": progid,
                "registered": clsid is not None,
                "clsid": clsid,
            }
        )

    software = []
    for root_name, root in [
        ("HKCU", winreg.HKEY_CURRENT_USER),
        ("HKLM", winreg.HKEY_LOCAL_MACHINE),
    ]:
        for key in SOFTWARE_KEYS:
            software.append({"root": root_name, "key": key, "exists": _key_exists(root, key)})

    app_paths = []
    for root_name, root in [
        ("HKCU", winreg.HKEY_CURRENT_USER),
        ("HKLM", winreg.HKEY_LOCAL_MACHINE),
    ]:
        for key in APP_PATH_KEYS:
            value = _read_reg_value(root, key)
            app_paths.append({"root": root_name, "key": key, "path": value, "exists": value is not None})

    dynamic_file_candidates = _program_files_candidates()
    for item in app_paths:
        value = item.get("path")
        if not value:
            continue
        exe = Path(value)
        dynamic_file_candidates.append(exe)
        dynamic_file_candidates.append(exe.parent / "MT6.DLL")

    file_candidates = []
    for path in _dedupe_paths(dynamic_file_candidates):
        file_candidates.append({"path": str(path), "exists": path.exists()})

    addins = []
    for root_name, root in [
        ("HKCU", winreg.HKEY_CURRENT_USER),
        ("HKLM", winreg.HKEY_LOCAL_MACHINE),
    ]:
        for key in ADDIN_KEYS:
            children = _enum_subkeys(root, key)
            matches = [
                name
                for name in children
                if any(token in name.lower() for token in ["mathtype", "wiris", "design"])
            ]
            addins.append({"root": root_name, "key": key, "exists": bool(children), "matches": matches})

    addin_files = [{"path": str(path), "exists": path.exists()} for path in _addin_file_candidates()]

    registered_progids = [item["progid"] for item in progids if item["registered"]]
    existing_files = [item["path"] for item in file_candidates if item["exists"]]
    existing_app_paths = [item["path"] for item in app_paths if item["exists"] and item["path"]]
    plugin_matches = [
        {"root": item["root"], "key": item["key"], "matches": item["matches"]}
        for item in addins
        if item["matches"]
    ]

    return {
        "platform": sys.platform,
        "read_only": True,
        "com_activation_attempted": False,
        "detected": bool(registered_progids or existing_files or existing_app_paths or plugin_matches or addin_files),
        "registered_progids": registered_progids,
        "progids": progids,
        "software_keys": software,
        "app_paths": app_paths,
        "file_candidates": file_candidates,
        "addin_registry": addins,
        "addin_files": addin_files,
        "automation": {
            "available": False,
            "reason": "This probe did not instantiate COM objects; no safe MathType automation API is available in this pure-stdlib server.",
        },
    }
