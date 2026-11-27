from __future__ import annotations

import argparse
import json
import sys
import traceback
from pathlib import Path

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    from mcp_mathtype.ui_paste import (
        _active_window_info,
        _append_worker_progress,
        _configure_worker_progress,
        _ui_paste_latex_to_docx_direct,
    )
else:
    from .ui_paste import (
        _active_window_info,
        _append_worker_progress,
        _configure_worker_progress,
        _ui_paste_latex_to_docx_direct,
    )


def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("--output-path", required=True)
    parser.add_argument("--formula", required=True)
    parser.add_argument("--wait-after-paste-sec", type=float, default=2.5)
    parser.add_argument("--progress-file", required=True)
    parser.add_argument("--result-file", required=True)
    parser.add_argument("--diagnostic", action="store_true")
    return parser.parse_args()


def main() -> int:
    args = _parse_args()
    output = Path(args.output_path)
    result_path = Path(args.result_file)
    result_path.parent.mkdir(parents=True, exist_ok=True)
    _configure_worker_progress(args.progress_file, output)
    _append_worker_progress("worker_start", "started")
    exit_code = 0
    try:
        result = _ui_paste_latex_to_docx_direct(
            output_path=output,
            formula=args.formula,
            wait_after_paste_sec=args.wait_after_paste_sec,
            diagnostic=args.diagnostic,
        )
        _append_worker_progress(
            "worker_finish",
            "success" if not result.get("failed_stage") else "failure",
            elapsed_seconds=float(result.get("elapsed_seconds") or 0.0),
            error="; ".join(result.get("errors") or []),
            clipboard_formats=result.get("clipboard_formats_after_copy") or [],
        )
        exit_code = 0 if not result.get("failed_stage") else 1
    except Exception as exc:
        exit_code = 1
        _append_worker_progress(
            "worker_exception",
            "failure",
            error=str(exc),
        )
        result = {
            "success": False,
            "isError": True,
            "failed_stage": "worker_exception",
            "errors": [str(exc)],
            "traceback": traceback.format_exc(),
            "output_path": str(output),
            "target_exists": output.exists(),
            **_active_window_info(),
        }
    result_path.write_text(
        json.dumps(result, ensure_ascii=False, separators=(",", ":")),
        encoding="utf-8",
    )
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
