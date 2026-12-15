from __future__ import annotations

import html
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .docx_inspect import inspect_docx
from .paths import DIAGNOSTICS
from .probe import probe_mathtype


DEFAULT_OUTPUT = DIAGNOSTICS / "mathtype_bridge_test.docx"
DEFAULT_FORMULA = r"\frac{\sum_{i=1}^{n}(X_i-\mu)^2}{\sigma^2}\sim\chi^2(n)"


def _content_types() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
"""


def _root_rels() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"""


def _document_xml(paragraphs: list[str]) -> str:
    body = []
    for paragraph in paragraphs:
        body.append(
            "<w:p><w:r><w:t>"
            + html.escape(paragraph)
            + "</w:t></w:r></w:p>"
        )
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    {body}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>
""".format(body="\n    ".join(body))


def _doc_rels() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>
"""


def _core_props() -> str:
    now = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>MathType MCP bridge test</dc:title>
  <dc:creator>mcp-mathtype</dc:creator>
  <cp:lastModifiedBy>mcp-mathtype</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>
"""


def _app_props() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>mcp-mathtype</Application>
</Properties>
"""


def write_explanation_docx(path: Path, paragraphs: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _content_types())
        zf.writestr("_rels/.rels", _root_rels())
        zf.writestr("word/document.xml", _document_xml(paragraphs))
        zf.writestr("word/_rels/document.xml.rels", _doc_rels())
        zf.writestr("docProps/core.xml", _core_props())
        zf.writestr("docProps/app.xml", _app_props())


def latex_to_docx_test(output_path: str | Path = DEFAULT_OUTPUT, formula: str = DEFAULT_FORMULA) -> dict[str, Any]:
    output = Path(output_path)
    probe = probe_mathtype()

    if not probe["automation"]["available"]:
        write_explanation_docx(
            output,
            [
                "MathType MCP conversion test",
                "本机未检测到可自动化调用的 MathType OLE/COM/API 组件，因此未生成 MathType 公式对象。",
                "该文件是说明文档，不包含 MathType OLE 公式对象，也不使用 OMML 或图片冒充成功。",
            ],
        )
        inspection = inspect_docx(output)
        return {
            "success": False,
            "generated_docx": str(output),
            "mathtype_ole_created": False,
            "reason": probe["automation"]["reason"],
            "probe_detected": probe["detected"],
            "registered_progids": probe["registered_progids"],
            "inspection": inspection,
        }

    return {
        "success": False,
        "generated_docx": None,
        "mathtype_ole_created": False,
        "reason": "MathType automation backend is not implemented in this server.",
        "probe_detected": probe["detected"],
        "registered_progids": probe["registered_progids"],
    }
