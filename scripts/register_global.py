from __future__ import annotations

import datetime
import shutil
import tomllib
from pathlib import Path


CONFIG = Path(r"C:\Users\HP\.codex\config.toml")
PYTHON = Path(r"D:\ProgramData\Miniconda3\python.exe")
SERVER = Path(r"C:\Users\HP\Documents\Codex\mcp-mathtype\src\mcp_mathtype\server.py")


def main() -> None:
    with CONFIG.open("rb") as fh:
        tomllib.load(fh)

    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = CONFIG.with_name(f"config.toml.bak_mathtype_mcp_{timestamp}")
    shutil.copy2(CONFIG, backup)

    text = CONFIG.read_text(encoding="utf-8")
    if "[mcp_servers.mathtype]" in text:
        print(f"backup={backup}")
        print("changed=False")
        print("reason=mcp_servers.mathtype already exists")
        return

    block = f"""

[mcp_servers.mathtype]
command = '{PYTHON}'
args = ['{SERVER}']
startup_timeout_sec = 30
"""
    CONFIG.write_text(text.rstrip() + block, encoding="utf-8")
    with CONFIG.open("rb") as fh:
        tomllib.load(fh)

    print(f"backup={backup}")
    print("changed=True")
    print(f"command={PYTHON}")
    print(f"args={SERVER}")


if __name__ == "__main__":
    main()
