from __future__ import annotations

import json
import sys
import traceback
from pathlib import Path
from typing import Any

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    from mcp_mathtype.docx_inspect import inspect_docx
    from mcp_mathtype.mathtype_bridge import DEFAULT_FORMULA, DEFAULT_OUTPUT, latex_to_docx_test
    from mcp_mathtype.ole_create import REAL_OLE_OUTPUT, create_ole_test
    from mcp_mathtype.probe import probe_mathtype
    from mcp_mathtype.ui_paste import UI_PASTE_OUTPUT, ui_paste_latex_to_docx
else:
    from .docx_inspect import inspect_docx
    from .mathtype_bridge import DEFAULT_FORMULA, DEFAULT_OUTPUT, latex_to_docx_test
    from .ole_create import REAL_OLE_OUTPUT, create_ole_test
    from .probe import probe_mathtype
    from .ui_paste import UI_PASTE_OUTPUT, ui_paste_latex_to_docx


if __package__ in (None, ""):
    from mcp_mathtype import __version__, marker_insert
else:
    from . import __version__, marker_insert

SERVER_INFO = {"name": "mcp-mathtype", "version": __version__}


TOOLS = [
    marker_insert.TOOL,
    {
        "name": "mathtype_probe",
        "description": "Read-only probe for MathType, Design Science, WIRIS, OLE, COM, DLL, and plugin traces.",
        "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
    },
    {
        "name": "mathtype_latex_to_docx_test",
        "description": "Legacy bridge smoke test. Does not claim MathType success when no OLE automation path is available.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "output_path": {"type": "string", "description": "DOCX output path."},
                "formula": {"type": "string", "description": "LaTeX formula to test."},
            },
            "additionalProperties": False,
        },
    },
    {
        "name": "mathtype_inspect_docx_object_type",
        "description": "Inspect DOCX object types: MathType OLE, OMML, image, plain text, or unknown.",
        "inputSchema": {
            "type": "object",
            "properties": {"path": {"type": "string", "description": "DOCX path to inspect."}},
            "required": ["path"],
            "additionalProperties": False,
        },
    },
    {
        "name": "mathtype_create_ole_test",
        "description": "Create a controlled DOCX test containing an Equation.DSMT4 OLE object when Word or WPS Writer allows it.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "output_path": {"type": "string", "description": "DOCX output path."},
                "formula": {
                    "type": "string",
                    "description": "LaTeX formula to try. Import status is reported separately from OLE creation.",
                },
            },
            "additionalProperties": False,
        },
    },
    {
        "name": "mathtype_ui_paste_latex_to_docx",
        "description": "Automate the manual clipboard flow: paste LaTeX into MathType, copy MathType content, paste into Word, save DOCX.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "output_path": {"type": "string", "description": "DOCX output path."},
                "formula": {"type": "string", "description": "LaTeX formula to paste into MathType."},
            },
            "additionalProperties": False,
        },
    },
]


def _tool_result(payload: Any, is_error: bool = False) -> dict[str, Any]:
    return {
        "content": [
            {
                "type": "text",
                "text": json.dumps(payload, ensure_ascii=False, indent=2),
            }
        ],
        "isError": is_error,
    }


def _handle_tool_call(name: str, arguments: dict[str, Any] | None) -> dict[str, Any]:
    args = arguments or {}
    if name == marker_insert.TOOL['name']:
        try:
            with marker_insert.clipboard_lock():
                payload = marker_insert.insert(**args)
        except (RuntimeError, OSError) as exc:
            return _tool_result({'success':False,'failed_stage':'clipboard_lock','error':str(exc)},is_error=True)
        except TypeError as exc:
            return _tool_result({'success':False,'failed_stage':'validate','error':str(exc)},is_error=True)
        return _tool_result(payload, is_error=not payload['success'])
    if name == "mathtype_probe":
        return _tool_result(probe_mathtype())
    if name == "mathtype_latex_to_docx_test":
        output_path = args.get("output_path") or str(DEFAULT_OUTPUT)
        formula = args.get("formula") or DEFAULT_FORMULA
        return _tool_result(latex_to_docx_test(output_path=output_path, formula=formula))
    if name == "mathtype_inspect_docx_object_type":
        return _tool_result(inspect_docx(args["path"]))
    if name == "mathtype_create_ole_test":
        output_path = args.get("output_path") or str(REAL_OLE_OUTPUT)
        formula = args.get("formula") or DEFAULT_FORMULA
        return _tool_result(create_ole_test(output_path=output_path, formula=formula))
    if name == "mathtype_ui_paste_latex_to_docx":
        output_path = args.get("output_path") or str(UI_PASTE_OUTPUT)
        formula = args.get("formula") or DEFAULT_FORMULA
        return _tool_result(ui_paste_latex_to_docx(output_path=output_path, formula=formula))
    return _tool_result({"error": f"Unknown tool: {name}"}, is_error=True)


def _handle(message: dict[str, Any]) -> dict[str, Any] | None:
    msg_id = message.get("id")
    method = message.get("method")

    if msg_id is None:
        return None

    try:
        if method == "initialize":
            params = message.get("params") or {}
            return {
                "jsonrpc": "2.0",
                "id": msg_id,
                "result": {
                    "protocolVersion": params.get("protocolVersion", "2024-11-05"),
                    "capabilities": {"tools": {"listChanged": False}},
                    "serverInfo": SERVER_INFO,
                },
            }
        if method == "tools/list":
            return {"jsonrpc": "2.0", "id": msg_id, "result": {"tools": TOOLS}}
        if method == "tools/call":
            params = message.get("params") or {}
            result = _handle_tool_call(params.get("name", ""), params.get("arguments") or {})
            return {"jsonrpc": "2.0", "id": msg_id, "result": result}
        if method == "ping":
            return {"jsonrpc": "2.0", "id": msg_id, "result": {}}
        return {
            "jsonrpc": "2.0",
            "id": msg_id,
            "error": {"code": -32601, "message": f"Method not found: {method}"},
        }
    except Exception as exc:
        return {
            "jsonrpc": "2.0",
            "id": msg_id,
            "error": {
                "code": -32000,
                "message": str(exc),
                "data": traceback.format_exc(),
            },
        }


def _read_message() -> dict[str, Any] | None:
    first = sys.stdin.buffer.readline()
    if not first:
        return None

    if first.startswith(b"Content-Length:"):
        length = int(first.split(b":", 1)[1].strip())
        while True:
            line = sys.stdin.buffer.readline()
            if line in (b"\r\n", b"\n", b""):
                break
        body = sys.stdin.buffer.read(length)
        return json.loads(body.decode("utf-8"))

    return json.loads(first.decode("utf-8"))


def _write_message(message: dict[str, Any]) -> None:
    body = json.dumps(message, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    sys.stdout.buffer.write(b"Content-Length: " + str(len(body)).encode("ascii") + b"\r\n\r\n" + body)
    sys.stdout.buffer.flush()


def main() -> None:
    while True:
        message = _read_message()
        if message is None:
            return
        response = _handle(message)
        if response is not None:
            _write_message(response)


if __name__ == "__main__":
    main()
