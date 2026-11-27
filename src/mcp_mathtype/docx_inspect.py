from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET


FORBIDDEN_LATEX = [r"\frac", r"\sum", r"\mu", r"\sigma", r"\chi"]
FORBIDDEN_PLAIN = ["sum", "sigma", "chi2", "X_i"]
MATHTYPE_RE = re.compile(r"(MathType|Equation\.DSMT|Design Science|WIRIS)", re.I)


def _read_zip_text(zf: zipfile.ZipFile, name: str) -> str:
    try:
        return zf.read(name).decode("utf-8", errors="replace")
    except KeyError:
        return ""


def _extract_text(document_xml: str) -> str:
    if not document_xml:
        return ""
    try:
        root = ET.fromstring(document_xml)
    except ET.ParseError:
        return ""
    texts = []
    for elem in root.iter():
        if elem.tag.endswith("}t") and elem.text:
            texts.append(elem.text)
    return "\n".join(texts)


def _embedding_markers(zf: zipfile.ZipFile, names: list[str]) -> dict[str, list[str]]:
    markers: dict[str, list[str]] = {}
    needles = [
        b"Equation.DSMT4",
        b"Equation.DSMT5",
        b"MathType",
        b"Design Science",
        b"WIRIS",
    ]
    for name in names:
        if not name.startswith("word/embeddings/"):
            continue
        try:
            data = zf.read(name)
        except KeyError:
            continue
        found: list[str] = []
        for needle in needles:
            if needle in data or needle.decode("ascii").encode("utf-16le") in data:
                found.append(needle.decode("ascii"))
        markers[name] = found
    return markers


def inspect_docx(path: str | Path) -> dict[str, Any]:
    docx_path = Path(path)
    result: dict[str, Any] = {
        "path": str(docx_path),
        "exists": docx_path.exists(),
        "valid_docx": False,
        "object_types": [],
        "math_type_ole": False,
        "equation_dsmt4": False,
        "omml": False,
        "images": False,
        "plain_text": False,
        "unknown_objects": False,
        "forbidden_latex_found": [],
        "forbidden_plain_found": [],
        "text_preview": "",
        "details": {},
    }
    if not docx_path.exists():
        return result

    try:
        with zipfile.ZipFile(docx_path) as zf:
            names = zf.namelist()
            document_xml = _read_zip_text(zf, "word/document.xml")
            rels_xml = _read_zip_text(zf, "word/_rels/document.xml.rels")
            content_types = _read_zip_text(zf, "[Content_Types].xml")
            embedding_markers = _embedding_markers(zf, names)
    except zipfile.BadZipFile:
        result["details"]["error"] = "Not a zip-based DOCX file."
        return result

    result["valid_docx"] = True
    text = _extract_text(document_xml)
    result["text_preview"] = text[:800]

    searchable = document_xml + rels_xml + content_types
    searchable_lower = searchable.lower()
    embedding_files = [name for name in names if name.startswith("word/embeddings/")]
    media_files = [name for name in names if name.startswith("word/media/")]

    has_omml = "<m:omath" in document_xml.lower() or "<m:omathpara" in document_xml.lower()
    has_ole_markers = "oleobject" in searchable_lower or bool(embedding_files)
    has_mathtype_markers = bool(MATHTYPE_RE.search(searchable)) or any(
        marker for markers in embedding_markers.values() for marker in markers
    )
    has_dsmt4 = "Equation.DSMT4" in searchable or any(
        "Equation.DSMT4" in markers for markers in embedding_markers.values()
    )

    result["omml"] = has_omml
    result["images"] = bool(media_files)
    result["equation_dsmt4"] = has_dsmt4
    result["math_type_ole"] = bool(has_ole_markers and has_mathtype_markers)
    result["unknown_objects"] = bool(has_ole_markers and not has_mathtype_markers)

    result["forbidden_latex_found"] = [pattern for pattern in FORBIDDEN_LATEX if pattern in text]
    result["forbidden_plain_found"] = [pattern for pattern in FORBIDDEN_PLAIN if pattern in text]
    result["plain_text"] = bool(text.strip()) and not (has_omml or result["math_type_ole"] or media_files)

    object_types = []
    if result["math_type_ole"]:
        object_types.append("MathType OLE")
    if result["omml"]:
        object_types.append("OMML")
    if result["images"]:
        object_types.append("image")
    if result["plain_text"]:
        object_types.append("plain_text")
    if result["unknown_objects"]:
        object_types.append("unknown")
    if not object_types:
        object_types.append("unknown")
    result["object_types"] = object_types
    result["details"] = {
        "embedding_files": embedding_files,
        "embedding_markers": embedding_markers,
        "media_files": media_files,
        "has_ole_markers": has_ole_markers,
        "has_mathtype_markers": has_mathtype_markers,
        "has_equation_dsmt4": has_dsmt4,
    }
    return result
