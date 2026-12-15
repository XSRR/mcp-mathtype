from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from mcp_mathtype.docx_inspect import inspect_docx
from mcp_mathtype.mathtype_bridge import latex_to_docx_test
from mcp_mathtype.probe import probe_mathtype


class ProbeTests(unittest.TestCase):
    def test_probe_is_read_only_shape(self):
        result = probe_mathtype()
        self.assertTrue(result["read_only"])
        self.assertFalse(result["com_activation_attempted"])
        self.assertIn("progids", result)

    def test_latex_to_docx_fallback_creates_explanation(self):
        with TemporaryDirectory() as folder:
            output = Path(folder) / "mathtype_bridge_test.docx"
            result = latex_to_docx_test(output)
            self.assertTrue(output.exists())
            self.assertFalse(result["mathtype_ole_created"])
            inspection = inspect_docx(output)
            self.assertTrue(inspection["valid_docx"])
            for key in ("math_type_ole", "omml", "images"):
                self.assertFalse(inspection[key])


if __name__ == "__main__":
    unittest.main()
