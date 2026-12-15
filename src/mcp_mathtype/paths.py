"""Desktop program and diagnostic paths. No machine-specific installation paths."""
import os
from pathlib import Path
import re
import tempfile
import winreg


def find_mathtype() -> Path:
    override = os.environ.get("MATHTYPE_EXE")
    if override:
        path = Path(os.path.expandvars(override.strip('"')))
        if not path.is_absolute() or path.name.lower() != "mathtype.exe":
            raise ValueError("MATHTYPE_EXE must be the absolute path to MathType.exe")
        return path

    # Prefer the program associated with the OLE class required for editing.
    try:
        clsid = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, r"Equation.DSMT4\CLSID")
        command = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\LocalServer32")
        match = re.match(r'^\s*"?([^"]*?\\MathType\.exe)"?(?:\s|$)', os.path.expandvars(command), re.I)
        if match:
            path = Path(match.group(1))
            if path.is_absolute() and path.is_file():
                return path
    except OSError:
        pass

    for key in ("ProgramFiles(x86)", "ProgramFiles", "ProgramW6432"):
        root = os.environ.get(key)
        if root:
            for vendor in ("", "Design Science", "WIRIS"):
                path = Path(root) / vendor / "MathType" / "MathType.exe"
                if path.is_file():
                    return path
    # Leave probe/inspection usable on systems without MathType.
    return Path(os.environ["ProgramFiles"]) / "MathType" / "MathType.exe"


DIAGNOSTICS = Path(tempfile.gettempdir()) / "mcp-mathtype"
