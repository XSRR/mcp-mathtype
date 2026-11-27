from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path


PYTHON = Path(r"D:\ProgramData\Miniconda3\python.exe")
SERVER = Path(r"C:\Users\HP\Documents\Codex\mcp-mathtype\src\mcp_mathtype\server.py")
GLOBAL_TEST_DOCX = Path(r"D:\Users\桌面\电子系统集成\mathtype_global_mcp_test.docx")


def send(proc: subprocess.Popen[bytes], payload: dict) -> dict:
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    proc.stdin.write(b"Content-Length: " + str(len(body)).encode("ascii") + b"\r\n\r\n" + body)
    proc.stdin.flush()

    header = proc.stdout.readline()
    if not header.startswith(b"Content-Length:"):
        raise RuntimeError(f"bad header: {header!r}")
    length = int(header.split(b":", 1)[1].strip())
    blank = proc.stdout.readline()
    if blank not in (b"\r\n", b"\n"):
        raise RuntimeError(f"bad separator: {blank!r}")
    response = proc.stdout.read(length)
    return json.loads(response.decode("utf-8"))


def main() -> None:
    proc = subprocess.Popen(
        [str(PYTHON), str(SERVER)],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    assert proc.stdin is not None
    assert proc.stdout is not None

    try:
        init = send(
            proc,
            {
                "jsonrpc": "2.0",
                "id": 1,
                "method": "initialize",
                "params": {"protocolVersion": "2024-11-05", "capabilities": {}, "clientInfo": {"name": "smoke", "version": "1"}},
            },
        )
        tools = send(proc, {"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
        probe = send(proc, {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "mathtype_probe", "arguments": {}}})
        bridge = send(
            proc,
            {
                "jsonrpc": "2.0",
                "id": 4,
                "method": "tools/call",
                "params": {
                    "name": "mathtype_latex_to_docx_test",
                    "arguments": {"output_path": str(GLOBAL_TEST_DOCX)},
                },
            },
        )
        inspect = send(
            proc,
            {
                "jsonrpc": "2.0",
                "id": 5,
                "method": "tools/call",
                "params": {
                    "name": "mathtype_inspect_docx_object_type",
                    "arguments": {"path": str(GLOBAL_TEST_DOCX)},
                },
            },
        )
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()

    summary = {
        "initialize_ok": "result" in init,
        "tools": [tool["name"] for tool in tools["result"]["tools"]],
        "probe": json.loads(probe["result"]["content"][0]["text"]),
        "bridge": json.loads(bridge["result"]["content"][0]["text"]),
        "inspect": json.loads(inspect["result"]["content"][0]["text"]),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
