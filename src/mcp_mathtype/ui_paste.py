from __future__ import annotations

import ctypes
import json
import subprocess
import sys
import tempfile
import time
from ctypes import wintypes
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .docx_inspect import inspect_docx
from .paths import DIAGNOSTICS, find_mathtype

try:
    import win32clipboard as _win32clipboard
except ImportError:
    _win32clipboard = None


MATHTYPE_EXE = find_mathtype()
UI_PASTE_OUTPUT = DIAGNOSTICS / "mathtype_ui_paste_test.docx"
DEFAULT_FORMULA = r"\frac{\sum_{i=1}^{n}(X_i-\mu)^2}{\sigma^2}\sim\chi^2(n)"
WORKER_DIAG_DIR = DIAGNOSTICS / "_mathtype_diag"
WORKER_TOTAL_TIMEOUT_SEC = 120.0

_WORKER_PROGRESS_FILE: Path | None = None
_WORKER_TARGET: Path | None = None
_WORKER_LAST_CLIPBOARD_FORMATS: list[dict[str, Any]] = []

CF_UNICODETEXT = 13
CF_TEXT = 1
CF_OEMTEXT = 7
GMEM_MOVEABLE = 0x0002
SW_RESTORE = 9
KEYEVENTF_KEYUP = 0x0002
VK_CONTROL = 0x11
VK_A = 0x41
VK_C = 0x43
VK_V = 0x56
VK_DELETE = 0x2E

user32 = ctypes.windll.user32
kernel32 = ctypes.windll.kernel32


EnumWindowsProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

user32.EnumWindows.argtypes = [EnumWindowsProc, wintypes.LPARAM]
user32.IsWindowVisible.argtypes = [wintypes.HWND]
user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.GetForegroundWindow.argtypes = []
user32.GetForegroundWindow.restype = wintypes.HWND
user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
user32.SetForegroundWindow.argtypes = [wintypes.HWND]
user32.OpenClipboard.argtypes = [wintypes.HWND]
user32.EmptyClipboard.argtypes = []
user32.GetClipboardData.argtypes = [wintypes.UINT]
user32.GetClipboardData.restype = wintypes.HANDLE
user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
user32.CloseClipboard.argtypes = []
user32.IsClipboardFormatAvailable.argtypes = [wintypes.UINT]
user32.EnumClipboardFormats.argtypes = [wintypes.UINT]
user32.GetClipboardFormatNameW.argtypes = [wintypes.UINT, wintypes.LPWSTR, ctypes.c_int]
kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
kernel32.GlobalLock.restype = ctypes.c_void_p
kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
kernel32.GlobalSize.argtypes = [wintypes.HGLOBAL]
kernel32.GlobalSize.restype = ctypes.c_size_t
kernel32.lstrlenW.argtypes = [wintypes.LPCWSTR]


def _window_title(hwnd: int) -> str:
    length = user32.GetWindowTextLengthW(hwnd)
    if length <= 0:
        return ""
    buffer = ctypes.create_unicode_buffer(length + 1)
    user32.GetWindowTextW(hwnd, buffer, length + 1)
    return buffer.value


def _window_class(hwnd: int) -> str:
    buffer = ctypes.create_unicode_buffer(256)
    user32.GetClassNameW(hwnd, buffer, 256)
    return buffer.value


def _visible_windows() -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []

    @EnumWindowsProc
    def callback(hwnd: int, _lparam: int) -> bool:
        if user32.IsWindowVisible(hwnd):
            title = _window_title(hwnd)
            cls = _window_class(hwnd)
            if title or cls:
                items.append({"hwnd": int(hwnd), "title": title, "class": cls})
        return True

    user32.EnumWindows(callback, 0)
    return items


def _mathtype_windows() -> list[dict[str, Any]]:
    windows = []
    for win in _visible_windows():
        probe = (win["title"] + " " + win["class"]).lower()
        if "mathtype" in probe or "equation" in probe:
            windows.append(win)
    return windows


def _activate_window(hwnd: int) -> bool:
    user32.ShowWindow(hwnd, SW_RESTORE)
    time.sleep(0.2)
    return bool(user32.SetForegroundWindow(hwnd))


def _key_down(vk: int) -> None:
    user32.keybd_event(vk, 0, 0, 0)


def _key_up(vk: int) -> None:
    user32.keybd_event(vk, 0, KEYEVENTF_KEYUP, 0)


def _hotkey(*keys: int, delay: float = 0.15) -> None:
    for key in keys:
        _key_down(key)
        time.sleep(0.03)
    for key in reversed(keys):
        _key_up(key)
        time.sleep(0.03)
    time.sleep(delay)


def _press(key: int, delay: float = 0.1) -> None:
    _key_down(key)
    time.sleep(0.03)
    _key_up(key)
    time.sleep(delay)


def _open_clipboard(retries: int = 20) -> None:
    for _ in range(retries):
        if user32.OpenClipboard(0):
            return
        time.sleep(0.1)
    raise RuntimeError("OpenClipboard failed")


def get_clipboard_text() -> str | None:
    if _win32clipboard is not None:
        opened = False
        for attempt in range(3):
            try:
                _win32clipboard.OpenClipboard()
                opened = True
                break
            except Exception:
                if attempt < 2:
                    time.sleep(0.2)
        if not opened:
            return None

        try:
            if not _win32clipboard.IsClipboardFormatAvailable(CF_UNICODETEXT):
                return None
            try:
                value = _win32clipboard.GetClipboardData(CF_UNICODETEXT)
            except Exception:
                return None
            return value if isinstance(value, str) else None
        finally:
            try:
                _win32clipboard.CloseClipboard()
            except Exception:
                pass

    opened = False
    for attempt in range(3):
        if user32.OpenClipboard(0):
            opened = True
            break
        if attempt < 2:
            time.sleep(0.2)
    if not opened:
        return None

    handle = None
    ptr = None
    try:
        if not user32.IsClipboardFormatAvailable(CF_UNICODETEXT):
            return None
        handle = user32.GetClipboardData(CF_UNICODETEXT)
        if not handle:
            return None

        size = int(kernel32.GlobalSize(handle))
        if size < 2 or size > 16 * 1024 * 1024:
            return None

        ptr = kernel32.GlobalLock(handle)
        if not ptr:
            return None

        try:
            raw = ctypes.string_at(ptr, size - (size % 2))
            value = raw.decode("utf-16le", errors="strict")
            return value.split("\x00", 1)[0]
        except (OSError, ValueError, UnicodeError):
            return None
    finally:
        if ptr and handle:
            kernel32.GlobalUnlock(handle)
        user32.CloseClipboard()


def set_clipboard_text(text: str) -> None:
    unicode_data = (text + "\0").encode("utf-16le")
    ansi_data = text.encode("ascii", errors="replace") + b"\0"

    unicode_handle = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(unicode_data))
    if not unicode_handle:
        raise RuntimeError("GlobalAlloc failed for Unicode text")
    ptr = kernel32.GlobalLock(unicode_handle)
    if not ptr:
        raise RuntimeError("GlobalLock failed for Unicode text")
    try:
        ctypes.memmove(ptr, unicode_data, len(unicode_data))
    finally:
        kernel32.GlobalUnlock(unicode_handle)

    text_handle = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(ansi_data))
    if not text_handle:
        raise RuntimeError("GlobalAlloc failed for ANSI text")
    ptr = kernel32.GlobalLock(text_handle)
    if not ptr:
        raise RuntimeError("GlobalLock failed for ANSI text")
    try:
        ctypes.memmove(ptr, ansi_data, len(ansi_data))
    finally:
        kernel32.GlobalUnlock(text_handle)

    oem_handle = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(ansi_data))
    if not oem_handle:
        raise RuntimeError("GlobalAlloc failed for OEM text")
    ptr = kernel32.GlobalLock(oem_handle)
    if not ptr:
        raise RuntimeError("GlobalLock failed for OEM text")
    try:
        ctypes.memmove(ptr, ansi_data, len(ansi_data))
    finally:
        kernel32.GlobalUnlock(oem_handle)

    _open_clipboard()
    try:
        user32.EmptyClipboard()
        if not user32.SetClipboardData(CF_UNICODETEXT, unicode_handle):
            raise RuntimeError("SetClipboardData failed for Unicode text")
        if not user32.SetClipboardData(CF_TEXT, text_handle):
            raise RuntimeError("SetClipboardData failed for ANSI text")
        if not user32.SetClipboardData(CF_OEMTEXT, oem_handle):
            raise RuntimeError("SetClipboardData failed for OEM text")
    finally:
        user32.CloseClipboard()


def _has_object_like_clipboard(formats: list[dict[str, Any]]) -> bool:
    object_ids = {2, 3, 8, 14, 17}
    standard_text_ids = {1, 7, 13, 16}
    for item in formats:
        fmt = int(item.get("id") or 0)
        name = item.get("name") or ""
        if fmt in object_ids:
            return True
        if name and any(token in name for token in ["MathType", "Equation", "Native", "Object", "MTEF"]):
            return True
    return any(int(item.get("id") or 0) not in standard_text_ids for item in formats)


def _clipboard_formats() -> list[dict[str, Any]]:
    formats: list[dict[str, Any]] = []
    _open_clipboard()
    try:
        fmt = 0
        while True:
            fmt = user32.EnumClipboardFormats(fmt)
            if fmt == 0:
                break
            name = ""
            if fmt >= 0xC000:
                buffer = ctypes.create_unicode_buffer(256)
                if user32.GetClipboardFormatNameW(fmt, buffer, 256):
                    name = buffer.value
            formats.append({"id": int(fmt), "name": name})
    finally:
        user32.CloseClipboard()
    return formats


class _StageFailure(RuntimeError):
    def __init__(self, stage: str, message: str) -> None:
        super().__init__(message)
        self.stage = stage


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _active_window_info() -> dict[str, Any]:
    hwnd = int(user32.GetForegroundWindow() or 0)
    return {
        "active_window_hwnd": hwnd,
        "active_window_title": _window_title(hwnd) if hwnd else "",
        "active_window_class": _window_class(hwnd) if hwnd else "",
    }


def _dialog_titles() -> list[str]:
    return [
        str(win.get("title") or "")
        for win in _visible_windows()
        if win.get("class") == "#32770" and win.get("title")
    ]


def _clipboard_flags(formats: list[dict[str, Any]]) -> dict[str, bool]:
    names = " | ".join(str(item.get("name") or "") for item in formats).lower()
    return {
        "math_type_ef_detected": "mathtype ef" in names,
        "native_detected": "native" in names,
        "embedded_object_detected": "embedded object" in names,
    }


def _configure_worker_progress(progress_file: str | Path, target: str | Path) -> None:
    global _WORKER_PROGRESS_FILE, _WORKER_TARGET, _WORKER_LAST_CLIPBOARD_FORMATS
    _WORKER_PROGRESS_FILE = Path(progress_file)
    _WORKER_TARGET = Path(target)
    _WORKER_LAST_CLIPBOARD_FORMATS = []
    _WORKER_PROGRESS_FILE.parent.mkdir(parents=True, exist_ok=True)


def _append_worker_progress(
    stage: str,
    status: str,
    *,
    elapsed_seconds: float = 0.0,
    error: str = "",
    clipboard_formats: list[dict[str, Any]] | None = None,
) -> None:
    global _WORKER_LAST_CLIPBOARD_FORMATS
    if _WORKER_PROGRESS_FILE is None:
        return
    if clipboard_formats is not None:
        _WORKER_LAST_CLIPBOARD_FORMATS = clipboard_formats
    event = {
        "stage": stage,
        "status": status,
        "elapsed_seconds": round(elapsed_seconds, 3),
        **_active_window_info(),
        "clipboard_formats": _WORKER_LAST_CLIPBOARD_FORMATS,
        "target_exists": bool(_WORKER_TARGET and _WORKER_TARGET.exists()),
        "error": error,
        "timestamp": _utc_now(),
    }
    with _WORKER_PROGRESS_FILE.open("a", encoding="utf-8", newline="\n") as stream:
        stream.write(json.dumps(event, ensure_ascii=False, separators=(",", ":")) + "\n")
        stream.flush()


def _run_stage(
    progress: list[dict[str, Any]],
    name: str,
    timeout_sec: float,
    action: Any,
    details: Any | None = None,
) -> Any:
    started_at = _utc_now()
    started = time.monotonic()
    _append_worker_progress(name, "started")
    try:
        value = action(started + timeout_sec)
        elapsed = time.monotonic() - started
        if elapsed > timeout_sec:
            raise TimeoutError(f"{name} exceeded {timeout_sec:.1f}s")
        entry: dict[str, Any] = {
            "stage": name,
            "started_at": started_at,
            "elapsed_seconds": round(elapsed, 3),
            "success": True,
            **_active_window_info(),
            "dialog_titles": _dialog_titles(),
        }
        if details is not None:
            entry["details"] = details()
        progress.append(entry)
        stage_formats = None
        if isinstance(entry.get("details"), dict):
            stage_formats = entry["details"].get("clipboard_formats")
        _append_worker_progress(
            name,
            "success",
            elapsed_seconds=elapsed,
            clipboard_formats=stage_formats,
        )
        return value
    except Exception as exc:
        entry = {
            "stage": name,
            "started_at": started_at,
            "elapsed_seconds": round(time.monotonic() - started, 3),
            "success": False,
            "error": str(exc),
            **_active_window_info(),
            "dialog_titles": _dialog_titles(),
        }
        if details is not None:
            entry["details"] = details()
        progress.append(entry)
        stage_formats = None
        if isinstance(entry.get("details"), dict):
            stage_formats = entry["details"].get("clipboard_formats")
        _append_worker_progress(
            name,
            "failure",
            elapsed_seconds=time.monotonic() - started,
            error=str(exc),
            clipboard_formats=stage_formats,
        )
        raise _StageFailure(name, str(exc)) from exc


def _read_jsonl_events(path: Path) -> list[dict[str, Any]]:
    if not path.exists():
        return []
    try:
        lines = path.read_text(encoding="utf-8-sig").splitlines()
    except (OSError, UnicodeError):
        return []
    events: list[dict[str, Any]] = []
    for line in lines:
        try:
            event = json.loads(line)
        except json.JSONDecodeError:
            continue
        if isinstance(event, dict):
            events.append(event)
    return events


def _run_word_paste(output_path: Path) -> dict[str, Any]:
    stage_timeouts = {
        "word_start": 20.0,
        "word_paste_ole": 30.0,
        "word_save": 30.0,
    }
    with tempfile.TemporaryDirectory(prefix="mcp_mathtype_word_") as tmp:
        tmp_path = Path(tmp)
        script = tmp_path / "paste_word.ps1"
        events_path = tmp_path / "word_progress.jsonl"
        escaped_output = str(output_path).replace("'", "''")
        escaped_events = str(events_path).replace("'", "''")
        script_text = f"""
$ErrorActionPreference = 'Stop'
$out = '{escaped_output}'
$events = '{escaped_events}'
$result = [ordered]@{{ word_started = $false; pasted = $false; saved = $false; paste_mode = $null; errors = @() }}
$word = $null
$doc = $null
$currentStage = $null
$stageStarted = $null
function Write-StageEvent([string]$stage, [string]$status, [string]$message = '') {{
  $now = Get-Date
  $elapsed = if ($null -ne $script:stageStarted) {{ ($now - $script:stageStarted).TotalSeconds }} else {{ 0 }}
  [ordered]@{{
    stage = $stage
    status = $status
    started_at = if ($null -ne $script:stageStarted) {{ $script:stageStarted.ToUniversalTime().ToString('o') }} else {{ $now.ToUniversalTime().ToString('o') }}
    elapsed_seconds = [math]::Round($elapsed, 3)
    message = $message
  }} | ConvertTo-Json -Compress | Add-Content -LiteralPath $events -Encoding UTF8
}}
try {{
  New-Item -ItemType Directory -Path (Split-Path -Parent $out) -Force | Out-Null
  if (Test-Path -LiteralPath $out) {{ Remove-Item -LiteralPath $out -Force }}

  $currentStage = 'word_start'
  $stageStarted = Get-Date
  Write-StageEvent $currentStage 'started'
  $word = New-Object -ComObject Word.Application
  $result.word_started = $true
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Add()
  Write-StageEvent $currentStage 'success'

  $currentStage = 'word_paste_ole'
  $stageStarted = Get-Date
  Write-StageEvent $currentStage 'started'
  $word.Selection.PasteSpecial($null, $false, 0, $false, 0) | Out-Null
  $result.pasted = $true
  $result.paste_mode = 'PasteSpecial OLE'
  Write-StageEvent $currentStage 'success'

  $currentStage = 'word_save'
  $stageStarted = Get-Date
  Write-StageEvent $currentStage 'started'
  $doc.SaveAs2($out, 16)
  $result.saved = Test-Path -LiteralPath $out
  if (-not $result.saved) {{ throw 'SaveAs2 returned without creating the target DOCX' }}
  Write-StageEvent $currentStage 'success'
}} catch {{
  $result.errors += $_.Exception.Message
  if ($null -ne $currentStage) {{ Write-StageEvent $currentStage 'failure' $_.Exception.Message }}
}} finally {{
  if ($null -ne $doc) {{ try {{ $doc.Close($false) | Out-Null }} catch {{}} }}
  if ($null -ne $word) {{ try {{ $word.Quit() | Out-Null }} catch {{}} }}
}}
$result | ConvertTo-Json -Depth 6 -Compress
"""
        script.write_text(script_text, encoding="utf-8-sig")
        process = subprocess.Popen(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script)],
            text=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        failed_stage = None
        timeout_message = None
        current_stage = "word_start"
        current_started = time.monotonic()
        seen_event_count = 0
        while process.poll() is None:
            events = _read_jsonl_events(events_path)
            if len(events) > seen_event_count:
                for event in events[seen_event_count:]:
                    _append_worker_progress(
                        str(event.get("stage") or "word_automation"),
                        str(event.get("status") or "progress"),
                        elapsed_seconds=float(event.get("elapsed_seconds") or 0.0),
                        error=str(event.get("message") or ""),
                    )
                    if event.get("status") == "started":
                        current_stage = str(event.get("stage") or "word_start")
                        current_started = time.monotonic()
                seen_event_count = len(events)
            timeout_sec = stage_timeouts.get(current_stage, 20.0)
            if time.monotonic() - current_started > timeout_sec:
                failed_stage = current_stage
                timeout_message = f"{current_stage} timed out after {timeout_sec:.0f}s"
                _append_worker_progress(
                    current_stage,
                    "failure",
                    elapsed_seconds=timeout_sec,
                    error=timeout_message,
                )
                process.kill()
                break
            time.sleep(0.1)
        try:
            stdout, stderr = process.communicate(timeout=5)
        except subprocess.TimeoutExpired:
            process.kill()
            stdout, stderr = process.communicate()

        events = _read_jsonl_events(events_path)
        if failed_stage is None:
            failed_event = next(
                (event for event in reversed(events) if event.get("status") == "failure"),
                None,
            )
            if failed_event is not None:
                failed_stage = str(failed_event.get("stage") or "word_automation")
        progress: list[dict[str, Any]] = []
        for event in events:
            if event.get("status") not in {"success", "failure"}:
                continue
            progress.append(
                {
                    "stage": event.get("stage"),
                    "started_at": event.get("started_at"),
                    "elapsed_seconds": event.get("elapsed_seconds"),
                    "success": event.get("status") == "success",
                    "message": event.get("message") or "",
                    **_active_window_info(),
                    "dialog_titles": _dialog_titles(),
                }
            )
        if failed_stage:
            started_event = next(
                (
                    event
                    for event in reversed(events)
                    if event.get("stage") == failed_stage and event.get("status") == "started"
                ),
                {},
            )
            progress.append(
                {
                    "stage": failed_stage,
                    "started_at": started_event.get("started_at") or _utc_now(),
                    "elapsed_seconds": (
                        stage_timeouts[failed_stage]
                        if timeout_message
                        else started_event.get("elapsed_seconds", 0)
                    ),
                    "success": False,
                    "error": timeout_message or "Word automation stage failed",
                    **_active_window_info(),
                    "dialog_titles": _dialog_titles(),
                }
            )

    try:
        payload = json.loads(stdout) if stdout.strip() else {}
    except json.JSONDecodeError:
        payload = {"raw_stdout": stdout}
    payload["returncode"] = process.returncode
    payload["stderr"] = stderr.strip()
    payload["progress"] = progress
    payload["failed_stage"] = failed_stage
    if timeout_message:
        payload.setdefault("errors", []).append(timeout_message)
    payload["target_exists"] = output_path.exists()
    return payload


def _ui_paste_latex_to_docx_direct(
    output_path: str | Path = UI_PASTE_OUTPUT,
    formula: str = DEFAULT_FORMULA,
    wait_after_paste_sec: float = 2.5,
    diagnostic: bool = False,
) -> dict[str, Any]:
    output = Path(output_path)
    started = time.monotonic()
    progress: list[dict[str, Any]] = []
    result: dict[str, Any] = {
        "path": "A",
        "diagnostic": diagnostic,
        "output_path": str(output),
        "mathtype_exe": str(MATHTYPE_EXE),
        "mathtype_started": False,
        "mathtype_window_activated": False,
        "latex_pasted": False,
        "conversion_confirmed": False,
        "formula_copied_from_mathtype": False,
        "word_paste": {},
        "clipboard_text_saved": False,
        "clipboard_restored": False,
        "clipboard_formats_after_copy": [],
        "progress": progress,
        "failed_stage": None,
        "errors": [],
    }

    saved_clipboard_text = _run_stage(
        progress,
        "read_existing_clipboard",
        5.0,
        lambda _deadline: get_clipboard_text(),
    )
    result["clipboard_text_saved"] = saved_clipboard_text is not None

    before_hwnds = {win["hwnd"] for win in _mathtype_windows()}
    process = None
    try:
        if not MATHTYPE_EXE.exists():
            raise FileNotFoundError(str(MATHTYPE_EXE))

        def start_and_activate(deadline: float) -> dict[str, Any]:
            nonlocal process
            process = subprocess.Popen([str(MATHTYPE_EXE)])
            result["mathtype_started"] = True
            target_window = None
            while time.monotonic() < deadline:
                windows = _mathtype_windows()
                new_windows = [win for win in windows if win["hwnd"] not in before_hwnds]
                candidates = new_windows or windows
                if candidates:
                    target_window = candidates[0]
                    if _activate_window(target_window["hwnd"]):
                        time.sleep(0.5)
                        return target_window
                time.sleep(0.25)
            if not target_window:
                raise TimeoutError("MathType window not found within 15s")
            raise TimeoutError("MathType window activation failed within 15s")

        target = _run_stage(progress, "mathtype_start_activate", 15.0, start_and_activate)
        result["mathtype_window"] = target
        result["mathtype_window_activated"] = True

        # Clear a fresh/new equation editor area and paste the LaTeX text.
        def clear_editor(deadline: float) -> None:
            if not _activate_window(target["hwnd"]):
                raise RuntimeError("MathType window activation failed before clear")
            _hotkey(VK_CONTROL, VK_A)
            _press(VK_DELETE)
            if time.monotonic() > deadline:
                raise TimeoutError("MathType clear editor timed out")

        _run_stage(progress, "mathtype_clear_editor", 10.0, clear_editor)
        _run_stage(
            progress,
            "write_latex_clipboard",
            5.0,
            lambda _deadline: set_clipboard_text(formula),
        )

        def paste_latex(deadline: float) -> None:
            if not _activate_window(target["hwnd"]):
                raise RuntimeError("MathType window activation failed before paste")
            _hotkey(VK_CONTROL, VK_V)
            if time.monotonic() > deadline:
                raise TimeoutError("MathType Ctrl+V timed out")

        _run_stage(progress, "mathtype_ctrl_v", 10.0, paste_latex)
        result["latex_pasted"] = True
        _run_stage(
            progress,
            "wait_mathtype_conversion",
            20.0,
            lambda _deadline: time.sleep(min(max(wait_after_paste_sec, 0.0), 20.0)),
        )

        # Copy the converted MathType content back to the clipboard.
        def copy_formula(deadline: float) -> None:
            if not _activate_window(target["hwnd"]):
                raise RuntimeError("MathType window activation failed before copy")
            _hotkey(VK_CONTROL, VK_A)
            _hotkey(VK_CONTROL, VK_C)
            if time.monotonic() > deadline:
                raise TimeoutError("MathType Ctrl+A/Ctrl+C timed out")

        _run_stage(progress, "mathtype_ctrl_a_ctrl_c", 10.0, copy_formula)
        clipboard_state: dict[str, Any] = {"formats": []}

        def wait_for_object(deadline: float) -> list[dict[str, Any]]:
            while time.monotonic() < deadline:
                clipboard_state["formats"] = _clipboard_formats()
                if _has_object_like_clipboard(clipboard_state["formats"]):
                    return clipboard_state["formats"]
                time.sleep(0.25)
            raise TimeoutError("MathType object clipboard format not detected within 20s")

        formats = _run_stage(
            progress,
            "wait_mathtype_clipboard_object",
            20.0,
            wait_for_object,
            details=lambda: {
                "clipboard_formats": clipboard_state["formats"],
                **_clipboard_flags(clipboard_state["formats"]),
            },
        )
        result["clipboard_formats_after_copy"] = formats
        result.update(_clipboard_flags(formats))
        text_after_copy = get_clipboard_text()
        result["clipboard_text_after_copy"] = text_after_copy

        result["formula_copied_from_mathtype"] = _has_object_like_clipboard(formats)
        result["conversion_confirmed"] = bool(
            result["formula_copied_from_mathtype"]
            and text_after_copy != formula
            and (text_after_copy is None or "\\frac" not in text_after_copy)
        )

        result["word_paste"] = _run_word_paste(output)
        progress.extend(result["word_paste"].get("progress") or [])
        if result["word_paste"].get("failed_stage"):
            raise _StageFailure(
                str(result["word_paste"]["failed_stage"]),
                "; ".join(result["word_paste"].get("errors") or ["Word automation failed"]),
            )
        if not result["word_paste"].get("saved"):
            raise _StageFailure("word_save", "Word did not save the target DOCX")
        result["inspection"] = inspect_docx(output)
    except _StageFailure as exc:
        result["failed_stage"] = exc.stage
        result["errors"].append(str(exc))
        result["inspection"] = inspect_docx(output)
    except Exception as exc:
        result["failed_stage"] = result["failed_stage"] or "unclassified"
        result["errors"].append(str(exc))
        result["inspection"] = inspect_docx(output)
    finally:
        if saved_clipboard_text is not None:
            try:
                set_clipboard_text(saved_clipboard_text)
                result["clipboard_restored"] = True
            except Exception as exc:
                result["errors"].append("clipboard restore failed: " + str(exc))
        else:
            result["clipboard_restored"] = False
        # Do not close or kill MathType. It may have been already running, and
        # the user explicitly asked not to terminate unrelated processes.
        _ = process

    inspection = result.get("inspection") or {}
    result["elapsed_seconds"] = round(time.monotonic() - started, 3)
    result.update(_active_window_info())
    result["dialog_titles"] = _dialog_titles()
    formats = result.get("clipboard_formats_after_copy") or []
    result.update(_clipboard_flags(formats))
    result["word_started"] = bool((result.get("word_paste") or {}).get("word_started"))
    result["target_exists"] = output.exists()
    result["mathtype_ole_created"] = bool(inspection.get("math_type_ole"))
    result["formula_double_click_edit_expected"] = bool(inspection.get("math_type_ole"))
    return result


def ui_paste_latex_to_docx(
    output_path: str | Path = UI_PASTE_OUTPUT,
    formula: str = DEFAULT_FORMULA,
    wait_after_paste_sec: float = 2.5,
    diagnostic: bool = False,
) -> dict[str, Any]:
    output = Path(output_path)
    WORKER_DIAG_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    progress_file = WORKER_DIAG_DIR / f"mathtype_progress_{stamp}.jsonl"
    result_file = WORKER_DIAG_DIR / f"mathtype_result_{stamp}.json"
    worker_script = Path(__file__).with_name("ui_paste_worker.py")
    command = [
        sys.executable,
        str(worker_script),
        "--output-path",
        str(output),
        "--formula",
        formula,
        "--wait-after-paste-sec",
        str(wait_after_paste_sec),
        "--progress-file",
        str(progress_file),
        "--result-file",
        str(result_file),
    ]
    if diagnostic:
        command.append("--diagnostic")

    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    started = time.monotonic()
    worker = subprocess.Popen(
        command,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=creationflags,
    )
    timed_out = False
    while True:
        if result_file.exists():
            break
        returncode = worker.poll()
        if returncode is not None:
            break
        if time.monotonic() - started >= WORKER_TOTAL_TIMEOUT_SEC:
            timed_out = True
            worker.kill()
            try:
                worker.wait(timeout=5)
            except subprocess.TimeoutExpired:
                pass
            break
        time.sleep(0.2)

    events = _read_jsonl_events(progress_file)
    last_progress = events[-1] if events else None
    elapsed = round(time.monotonic() - started, 3)

    if timed_out:
        return {
            "success": False,
            "isError": True,
            "failed_stage": "worker_total_timeout",
            "errors": [f"worker exceeded {WORKER_TOTAL_TIMEOUT_SEC:.0f}s"],
            "worker_timed_out": True,
            "worker_pid": worker.pid,
            "worker_returncode": worker.returncode,
            "worker_stderr": "",
            "elapsed_seconds": elapsed,
            "progress_file": str(progress_file),
            "last_progress": last_progress,
            "target_exists": output.exists(),
            "output_path": str(output),
            "diagnostic": diagnostic,
        }

    try:
        payload = json.loads(result_file.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        payload = {
            "success": False,
            "isError": True,
            "failed_stage": "worker_result_missing",
            "errors": [f"worker result unavailable: {exc}"],
        }

    payload["worker_timed_out"] = False
    payload["worker_pid"] = worker.pid
    payload["worker_returncode"] = worker.poll()
    payload["worker_stderr"] = ""
    payload["worker_elapsed_seconds"] = elapsed
    payload["progress_file"] = str(progress_file)
    payload["result_file"] = str(result_file)
    payload["last_progress"] = last_progress
    payload["target_exists"] = output.exists()
    payload["output_path"] = str(output)
    payload["diagnostic"] = diagnostic
    payload["success"] = bool(
        not payload.get("failed_stage")
        and payload.get("mathtype_ole_created")
        and payload["target_exists"]
    )
    payload["isError"] = not payload["success"]
    return payload
