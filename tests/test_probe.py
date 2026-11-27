from __future__ import annotations

from pathlib import Path

from mcp_mathtype.docx_inspect import inspect_docx
from mcp_mathtype.mathtype_bridge import latex_to_docx_test
from mcp_mathtype.probe import probe_mathtype


def test_probe_is_read_only_shape() -> None:
    result = probe_mathtype()
    assert result["read_only"] is True
    assert result["com_activation_attempted"] is False
    assert "progids" in result


def test_latex_to_docx_fallback_creates_explanation(tmp_path: Path) -> None:
    output = tmp_path / "mathtype_bridge_test.docx"
    result = latex_to_docx_test(output)
    assert output.exists()
    assert result["mathtype_ole_created"] is False
    inspection = inspect_docx(output)
    assert inspection["valid_docx"] is True
    assert inspection["math_type_ole"] is False
    assert inspection["omml"] is False
    assert inspection["images"] is False
