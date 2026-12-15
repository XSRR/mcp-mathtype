"""Preview the Codex registration. Explicit --apply appends a missing entry."""
import argparse
import json
import os
from pathlib import Path
import sys


ROOT = Path(__file__).resolve().parents[1]
SERVER = ROOT / "src" / "mcp_mathtype" / "server_jsonl.py"


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--apply", action="store_true", help="Append the entry if absent (Python 3.11+)")
    parser.add_argument("--mathtype-exe", type=Path, help="Path to MathType.exe for a custom installation")
    args = parser.parse_args()
    if not SERVER.is_file():
        parser.error(f"Missing server: {SERVER}")

    def quote(path: Path) -> str:
        return json.dumps(str(path.resolve()), ensure_ascii=False)

    block = (
        "[mcp_servers.mathtype]\n"
        f"command = {quote(Path(sys.executable))}\n"
        f"args = [{quote(SERVER)}]\n"
        f"cwd = {quote(ROOT)}\n"
        "startup_timeout_sec = 30\n"
        "tool_timeout_sec = 300\n"
    )
    if args.mathtype_exe:
        exe = args.mathtype_exe
        if not exe.is_file() or exe.name.lower() != "mathtype.exe":
            parser.error("Provide an existing MathType.exe")
        block += f"\n[mcp_servers.mathtype.env]\nMATHTYPE_EXE = {quote(exe)}\n"
    if not args.apply:
        print(block, end="")
        return

    if sys.version_info < (3, 11):
        parser.error("Use Python 3.11+ for --apply or copy the preview into config.toml")
    import tomllib

    config = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex") / "config.toml"
    config.parent.mkdir(parents=True, exist_ok=True)
    with config.open("a+b") as file:
        file.seek(0)
        original = file.read()
        text = original.decode("utf-8-sig")
        if "mathtype" in tomllib.loads(text).get("mcp_servers", {}):
            print(f"Unchanged: mathtype already exists in {config}")
            return
        addition = ("\n\n" if text else "") + block
        tomllib.loads(text + addition)
        file.seek(0)
        if file.read() != original:
            parser.error("Configuration changed during registration; retry")
        file.write(addition.encode("utf-8"))
    print(f"Registered mathtype in {config}")


if __name__ == "__main__":
    main()
