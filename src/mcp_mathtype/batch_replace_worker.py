from __future__ import annotations

import argparse
import ctypes
import json
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    from mcp_mathtype.docx_inspect import inspect_docx
    from mcp_mathtype import ui_paste as ui
else:
    from .docx_inspect import inspect_docx
    from . import ui_paste as ui

WM_CLOSE = 0x0010
ui.user32.PostMessageW.argtypes = [ui.wintypes.HWND, ui.wintypes.UINT, ui.wintypes.WPARAM, ui.wintypes.LPARAM]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("--request", required=True)
    parser.add_argument("--result", required=True)
    parser.add_argument("--progress", required=True)
    return parser.parse_args()


def append_progress(
    path: Path,
    *,
    stage: str,
    index: int,
    placeholder: str,
    title: str,
    started: float,
    before_count: int,
    owned: set[int],
    working: Path,
    error: str = "",
    formats: list[dict[str, Any]] | None = None,
) -> None:
    active = ui._active_window_info()
    event = {
        "stage": stage,
        "formula_index": index,
        "placeholder": placeholder,
        "formula_title": title,
        "elapsed_seconds": round(time.monotonic() - started, 3),
        "active_window_title": active["active_window_title"],
        "active_window_class": active["active_window_class"],
        "mathtype_window_count": len(ui._mathtype_windows()),
        "owned_mathtype_window_count": len(owned),
        "clipboard_formats": formats or [],
        "target_exists": working.exists(),
        "working_docx": str(working),
        "error": error,
        "initial_mathtype_window_count": before_count,
        "timestamp": datetime.now().isoformat(),
    }
    with path.open("a", encoding="utf-8", newline="\n") as stream:
        stream.write(json.dumps(event, ensure_ascii=False, separators=(",", ":")) + "\n")
        stream.flush()


def create_word_bridge(script: Path) -> None:
    script.write_text(
        r"""
$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$working = $args[0]
$word = $null
$doc = $null
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Open($working, $false, $false)
  [Console]::Out.WriteLine('{"status":"ready","word_started":true}')
  [Console]::Out.Flush()
  while (($line = [Console]::In.ReadLine()) -ne $null) {
    $response = [ordered]@{ status='error'; error=''; placeholder=''; saved=$false }
    try {
      $cmd = $line | ConvertFrom-Json
      if ($cmd.command -eq 'close') {
        $response.status = 'closed'
        [Console]::Out.WriteLine(($response | ConvertTo-Json -Compress))
        [Console]::Out.Flush()
        break
      }
      if ($cmd.command -ne 'replace') { throw 'Unknown command' }
      $response.placeholder = [string]$cmd.placeholder
      $range = $doc.Content.Duplicate
      $find = $range.Find
      $find.ClearFormatting()
      $found = $find.Execute([string]$cmd.placeholder)
      if (-not $found) { throw 'placeholder_not_found' }
      $range.Text = ''
      $range.Select()
      $word.Selection.PasteSpecial($null, $false, 0, $false, 0) | Out-Null
      $doc.Save()
      $response.status = 'success'
      $response.saved = $true
    } catch {
      $response.error = $_.Exception.Message
    }
    [Console]::Out.WriteLine(($response | ConvertTo-Json -Compress))
    [Console]::Out.Flush()
  }
} catch {
  [Console]::Out.WriteLine((([ordered]@{status='fatal';error=$_.Exception.Message}) | ConvertTo-Json -Compress))
  [Console]::Out.Flush()
} finally {
  if ($null -ne $doc) { try { $doc.Close($true) | Out-Null } catch {} }
  if ($null -ne $word) { try { $word.Quit() | Out-Null } catch {} }
}
""",
        encoding="utf-8-sig",
    )


def main() -> int:
    args = parse_args()
    request = json.loads(Path(args.request).read_text(encoding="utf-8"))
    result_path = Path(args.result)
    progress_path = Path(args.progress)
    progress_path.parent.mkdir(parents=True, exist_ok=True)
    target = Path(request["target_docx"])
    output = Path(request["output_docx"])
    formulas = request["formulas"]
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    working = output.with_name(f"{output.stem}.working_{stamp}.docx")
    shutil.copy2(target, working)
    before_windows = ui._mathtype_windows()
    before_handles = {int(item["hwnd"]) for item in before_windows}
    owned: set[int] = set()
    saved_clipboard = ui.get_clipboard_text()
    word = None
    failed_stage = None
    error = ""
    last_formats: list[dict[str, Any]] = []
    started_all = time.monotonic()
    try:
        if before_windows:
            mt_window = before_windows[0]
        else:
            subprocess.Popen(
                [str(ui.MATHTYPE_EXE)],
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            deadline = time.monotonic() + 15
            mt_window = None
            while time.monotonic() < deadline:
                for item in ui._mathtype_windows():
                    if int(item["hwnd"]) not in before_handles:
                        mt_window = item
                        owned.add(int(item["hwnd"]))
                        break
                if mt_window:
                    break
                time.sleep(0.25)
            if not mt_window:
                raise RuntimeError("mathtype_window_not_found")

        bridge_script = progress_path.with_suffix(".word_bridge.ps1")
        create_word_bridge(bridge_script)
        word = subprocess.Popen(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(bridge_script), str(working)],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
            encoding="utf-8",
        )
        assert word.stdout is not None
        ready = json.loads(word.stdout.readline())
        if ready.get("status") != "ready":
            raise RuntimeError("word_start_failed")

        for index, item in enumerate(formulas, 1):
            stage_started = time.monotonic()
            placeholder = str(item["placeholder"])
            title = str(item.get("title") or "")
            latex = str(item["latex"])
            append_progress(progress_path, stage="formula_started", index=index, placeholder=placeholder, title=title, started=stage_started, before_count=len(before_windows), owned=owned, working=working)
            if not ui._activate_window(int(mt_window["hwnd"])):
                failed_stage = "mathtype_activate"
                raise RuntimeError("MathType window activation failed")
            ui._hotkey(ui.VK_CONTROL, ui.VK_A)
            ui._press(ui.VK_DELETE)
            ui.set_clipboard_text(latex)
            ui._activate_window(int(mt_window["hwnd"]))
            ui._hotkey(ui.VK_CONTROL, ui.VK_V)
            time.sleep(2.5)
            ui._activate_window(int(mt_window["hwnd"]))
            ui._hotkey(ui.VK_CONTROL, ui.VK_A)
            ui._hotkey(ui.VK_CONTROL, ui.VK_C)
            deadline = time.monotonic() + 20
            last_formats = []
            while time.monotonic() < deadline:
                last_formats = ui._clipboard_formats()
                if ui._has_object_like_clipboard(last_formats):
                    break
                time.sleep(0.25)
            else:
                failed_stage = "mathtype_clipboard_object"
                raise RuntimeError("MathType object clipboard format not detected")

            assert word.stdin is not None and word.stdout is not None
            word.stdin.write(json.dumps({"command": "replace", "placeholder": placeholder}, ensure_ascii=False) + "\n")
            word.stdin.flush()
            response = json.loads(word.stdout.readline())
            if response.get("status") != "success":
                if response.get("error") == "placeholder_not_found":
                    failed_stage = "placeholder_not_found"
                else:
                    failed_stage = "word_paste_ole"
                raise RuntimeError(str(response.get("error") or "Word replacement failed"))
            append_progress(progress_path, stage="formula_success", index=index, placeholder=placeholder, title=title, started=stage_started, before_count=len(before_windows), owned=owned, working=working, formats=last_formats)

        assert word.stdin is not None and word.stdout is not None
        word.stdin.write('{"command":"close"}\n')
        word.stdin.flush()
        word.stdout.readline()
        word.wait(timeout=20)
        word = None
        shutil.copy2(working, output)
        inspection = inspect_docx(output)
        result = {
            "success": True,
            "failed_stage": None,
            "error": "",
            "target_docx": str(target),
            "output_docx": str(output),
            "working_docx": str(working),
            "progress_file": str(progress_path),
            "formula_count": len(formulas),
            "initial_mathtype_window_count": len(before_windows),
            "final_mathtype_window_count": len(ui._mathtype_windows()),
            "owned_mathtype_window_count": len(owned),
            "inspection": inspection,
            "elapsed_seconds": round(time.monotonic() - started_all, 3),
        }
        result_path.write_text(json.dumps(result, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
        return 0
    except Exception as exc:
        error = str(exc)
        if failed_stage is None:
            failed_stage = "batch_worker"
        append_progress(progress_path, stage="failure", index=locals().get("index", 0), placeholder=locals().get("placeholder", ""), title=locals().get("title", ""), started=locals().get("stage_started", started_all), before_count=len(before_windows), owned=owned, working=working, error=error, formats=last_formats)
        result = {
            "success": False,
            "failed_stage": failed_stage,
            "error": error,
            "target_docx": str(target),
            "output_docx": str(output),
            "working_docx": str(working),
            "progress_file": str(progress_path),
            "last_progress": json.loads(progress_path.read_text(encoding="utf-8").splitlines()[-1]),
            "initial_mathtype_window_count": len(before_windows),
            "final_mathtype_window_count": len(ui._mathtype_windows()),
            "owned_mathtype_window_count": len(owned),
            "target_exists": output.exists(),
        }
        result_path.write_text(json.dumps(result, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
        return 1
    finally:
        if word is not None:
            try:
                if word.stdin:
                    word.stdin.write('{"command":"close"}\n')
                    word.stdin.flush()
                word.wait(timeout=10)
            except Exception:
                pass
        if saved_clipboard is not None:
            try:
                ui.set_clipboard_text(saved_clipboard)
            except Exception:
                pass
        for hwnd in owned:
            ui.user32.PostMessageW(hwnd, WM_CLOSE, 0, 0)


if __name__ == "__main__":
    raise SystemExit(main())
