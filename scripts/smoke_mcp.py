"""Check the real JSONL entry point without starting Word or MathType."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile


SERVER = Path(__file__).resolve().parents[1] / "src" / "mcp_mathtype" / "server_jsonl.py"


def request(index, method, **params):
    return dict(jsonrpc="2.0", id=index, method=method, params=params)


def main():
    with tempfile.TemporaryDirectory() as folder:
        output = Path(folder) / "must-not-exist.docx"
        messages = [
            request(1, "initialize", protocolVersion="2024-11-05", capabilities={},
                    clientInfo={"name": "smoke", "version": "1"}),
            {"jsonrpc": "2.0", "method": "notifications/initialized"},
            request(2, "tools/list"),
            request(3, "tools/call", name="mathtype_probe", arguments={}),
            request(4, "tools/call", name="mathtype_insert_at_marker", arguments={
                "input_docx": str(output), "output_docx": str(output),
                "marker": "[[EQ_001]]", "latex": "x^2",
            }),
        ]
        proc = subprocess.run(
            [sys.executable, "-B", str(SERVER)],
            input="".join(json.dumps(msg) + "\n" for msg in messages).encode("utf-8"),
            stdout=subprocess.PIPE, check=True, timeout=30,
        )
        results = {msg["id"]: msg["result"] for msg in map(json.loads, proc.stdout.splitlines())}
        names = [t["name"] for t in results[2]["tools"]]
        probe = json.loads(results[3]["content"][0]["text"])
        failure = json.loads(results[4]["content"][0]["text"])
        if (len(set(names)) != 7 or "mathtype_insert_at_marker" not in names
                or not probe["read_only"] or not results[4]["isError"]
                or failure.get("failed_stage") != "validate" or output.exists()):
            raise RuntimeError("Unexpected MCP response")
        print(json.dumps({"server": results[1]["serverInfo"], "tools": names,
                          "probe": "ok", "invalid_input": "rejected"}, indent=2))


if __name__ == "__main__":
    main()
