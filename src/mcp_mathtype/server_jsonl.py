from __future__ import annotations

import contextlib
import json
import subprocess
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    from mcp_mathtype.server import TOOLS, _handle, _tool_result, marker_insert
    from mcp_mathtype.ui_paste import ui_paste_latex_to_docx
else:
    from .server import TOOLS, _handle, _tool_result, marker_insert
    from .ui_paste import ui_paste_latex_to_docx


def _error_response(
    code: int,
    message: str,
    *,
    msg_id: Any = None,
    data: Any = None,
) -> dict[str, Any]:
    error: dict[str, Any] = {"code": code, "message": message}
    if data is not None:
        error["data"] = data
    return {"jsonrpc": "2.0", "id": msg_id, "error": error}


def _write_message(message: dict[str, Any]) -> None:
    line = json.dumps(message, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    sys.stdout.buffer.write(line + b"\n")
    sys.stdout.buffer.flush()


def _tools_with_diagnostic() -> list[dict[str, Any]]:
    tools = json.loads(json.dumps(TOOLS))
    for tool in tools:
        if tool.get("name") != "mathtype_ui_paste_latex_to_docx":
            continue
        schema = tool.setdefault("inputSchema", {})
        properties = schema.setdefault("properties", {})
        properties["diagnostic"] = {
            "type": "boolean",
            "description": "Run the isolated single-formula diagnostic workflow.",
        }
    tools.append(
        {
            "name": "mathtype_batch_replace_placeholders_in_docx",
            "description": "Replace multiple placeholders in one DOCX with MathType OLE formulas using one Word session and one reused MathType window.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "target_docx": {"type": "string"},
                    "output_docx": {"type": "string"},
                    "formulas": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "placeholder": {"type": "string"},
                                "latex": {"type": "string"},
                                "title": {"type": "string"},
                            },
                            "required": ["placeholder", "latex"],
                            "additionalProperties": False,
                        },
                    },
                    "progress_dir": {"type": "string"},
                },
                "required": ["target_docx", "output_docx", "formulas", "progress_dir"],
                "additionalProperties": False,
            },
        }
    )
    return tools


def _run_batch_replace(arguments: dict[str, Any]) -> dict[str, Any]:
    progress_dir = Path(arguments["progress_dir"])
    progress_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    request_file = progress_dir / f"batch_request_{stamp}.json"
    result_file = progress_dir / f"batch_result_{stamp}.json"
    progress_file = progress_dir / f"batch_progress_{stamp}.jsonl"
    request_file.write_text(
        json.dumps(arguments, ensure_ascii=False, separators=(",", ":")),
        encoding="utf-8",
    )
    worker_script = Path(__file__).with_name("batch_replace_worker.py")
    worker = subprocess.Popen(
        [
            sys.executable,
            str(worker_script),
            "--request",
            str(request_file),
            "--result",
            str(result_file),
            "--progress",
            str(progress_file),
        ],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    formulas = arguments.get("formulas") or []
    timeout_sec = max(120.0, 60.0 * len(formulas) + 30.0)
    started = time.monotonic()
    while True:
        if result_file.exists():
            return json.loads(result_file.read_text(encoding="utf-8"))
        if worker.poll() is not None:
            break
        if time.monotonic() - started >= timeout_sec:
            worker.kill()
            try:
                worker.wait(timeout=5)
            except subprocess.TimeoutExpired:
                pass
            events = []
            if progress_file.exists():
                for line in progress_file.read_text(encoding="utf-8").splitlines():
                    try:
                        events.append(json.loads(line))
                    except json.JSONDecodeError:
                        pass
            return {
                "success": False,
                "isError": True,
                "failed_stage": "batch_worker_timeout",
                "error": f"batch worker exceeded {timeout_sec:.0f}s",
                "worker_pid": worker.pid,
                "progress_file": str(progress_file),
                "last_progress": events[-1] if events else None,
                "target_exists": Path(arguments["output_docx"]).exists(),
            }
        time.sleep(0.2)
    events = []
    if progress_file.exists():
        for line in progress_file.read_text(encoding="utf-8").splitlines():
            try:
                events.append(json.loads(line))
            except json.JSONDecodeError:
                pass
    return {
        "success": False,
        "isError": True,
        "failed_stage": "batch_worker_result_missing",
        "error": f"batch worker exited with code {worker.returncode} without result",
        "worker_pid": worker.pid,
        "progress_file": str(progress_file),
        "last_progress": events[-1] if events else None,
        "target_exists": Path(arguments["output_docx"]).exists(),
    }


def _process_line(line: str) -> dict[str, Any] | None:
    try:
        message = json.loads(line)
    except json.JSONDecodeError as exc:
        return _error_response(
            -32700,
            "Parse error",
            data={"message": str(exc)},
        )

    if not isinstance(message, dict):
        return _error_response(-32600, "Invalid Request")

    params = message.get("params")
    if message.get("method") == "tools/call" and isinstance(params, dict) and params.get("name") in (
        "mathtype_ui_paste_latex_to_docx", "mathtype_batch_replace_placeholders_in_docx",
        "mathtype_create_ole_test", marker_insert.TOOL["name"],
    ):
        try:
            with marker_insert.clipboard_lock():
                return _dispatch(message)
        except (OSError, RuntimeError) as exc:
            result = _tool_result({"success": False, "failed_stage": "clipboard_lock",
                                   "error": str(exc)}, is_error=True)
            return {"jsonrpc": "2.0", "id": message.get("id"), "result": result}
    return _dispatch(message)


def _dispatch(message: dict[str, Any]) -> dict[str, Any] | None:
    try:
        # Keep stdout protocol-clean even if a reused business function prints.
        with contextlib.redirect_stdout(sys.stderr):
            msg_id = message.get("id")
            method = message.get("method")
            if msg_id is not None and method == "tools/list":
                return {
                    "jsonrpc": "2.0",
                    "id": msg_id,
                    "result": {"tools": _tools_with_diagnostic()},
                }
            if msg_id is not None and method == "tools/call":
                params = message.get("params") or {}
                if params.get("name") == "mathtype_batch_replace_placeholders_in_docx":
                    payload = _run_batch_replace(params.get("arguments") or {})
                    result = _tool_result(
                        payload,
                        is_error=not bool(payload.get("success")),
                    )
                    return {"jsonrpc": "2.0", "id": msg_id, "result": result}
                if params.get("name") == "mathtype_ui_paste_latex_to_docx":
                    arguments = params.get("arguments") or {}
                    kwargs: dict[str, Any] = {
                        "diagnostic": bool(arguments.get("diagnostic", False))
                    }
                    if arguments.get("output_path"):
                        kwargs["output_path"] = arguments["output_path"]
                    if arguments.get("formula"):
                        kwargs["formula"] = arguments["formula"]
                    payload = ui_paste_latex_to_docx(**kwargs)
                    result = _tool_result(
                        payload,
                        is_error=bool(payload.get("isError", not payload.get("success"))),
                    )
                    return {"jsonrpc": "2.0", "id": msg_id, "result": result}
            return _handle(message)
    except Exception as exc:
        return _error_response(
            -32603,
            "Internal error",
            msg_id=message.get("id"),
            data={"message": str(exc), "traceback": traceback.format_exc()},
        )


def main() -> None:
    while True:
        raw_line = sys.stdin.buffer.readline()
        if not raw_line:
            return
        try:
            line = raw_line.decode("utf-8").strip()
        except UnicodeDecodeError as exc:
            _write_message(
                _error_response(
                    -32700,
                    "Invalid UTF-8 request",
                    data={"message": str(exc)},
                )
            )
            continue
        if not line:
            continue
        response = _process_line(line)
        if response is not None:
            _write_message(response)


if __name__ == "__main__":
    main()
