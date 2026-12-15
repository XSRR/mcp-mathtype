"""Read-only check of planned marker positions in a Word main story."""
import argparse
import json
from pathlib import Path
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
O = "{urn:schemas-microsoft-com:office:office}OLEObject"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
OBJECT = "\x01"  # XML 1.0 text cannot contain this character.


def story(package):
    body = ET.fromstring(package.read("word/document.xml")).find(W + "body")
    if body is None:
        raise ValueError("No Word main story")
    objects = []

    def walk(node):
        if node.tag in (W+"txbxContent", W+"del", W+"moveFrom"):
            return
        if node.tag == W+"object":
            objects.append(node.find(".//" + O))
            yield OBJECT
        elif node.tag == W+"t":
            yield node.text or ""
        elif node.tag in (W+"br", W+"tab", W+"cr", W+"drawing", W+"pict"):
            yield "\x00"
        else:
            for child in node:
                yield from walk(child)
            if node.tag == W+"p":
                yield "\n"

    return "".join(walk(body)), objects


def check(draft, markers, final=None):
    with ZipFile(draft) as package:
        original, previous = story(package)
    spans = []
    for marker in markers:
        if not marker.strip() or not marker.isprintable() or len(marker) > 120:
            raise ValueError("Use a printable marker up to 120 characters")
        hits = list(re.finditer("(?=" + re.escape(marker) + ")", original))
        if len(hits) != 1:
            raise ValueError(f"{marker}: found {len(hits)} occurrences in main story")
        spans.append((hits[0].start(), marker))
    parts, targets, end = [], [], 0
    for i, (start, marker) in enumerate(sorted(spans)):
        if start < end:
            raise ValueError(f"Overlapping or repeated marker: {marker}")
        targets.append((marker, original.count(OBJECT, 0, start) + i))
        parts.extend([original[end:start], OBJECT])
        end = start + len(marker)
    expected = "".join(parts) + original[end:]
    result = dict(markers_in_order=[m for m, _ in targets], existing_objects=len(previous))
    if final is None:
        return result
    with ZipFile(final) as package:
        actual, objects = story(package)
        if actual != expected:
            raise ValueError("Body mismatch: text, paragraph breaks or object positions changed")
        rels = ET.fromstring(package.read("word/_rels/document.xml.rels"))
        used = set()
        for marker, index in targets:
            ole = objects[index]
            if ole is None or ole.get("ProgID") != "Equation.DSMT4" or ole.get("Type") != "Embed":
                raise ValueError(f"{marker}: expected an embedded Equation.DSMT4")
            refs = [x for x in rels if ole.get(RID) and x.get("Id") == ole.get(RID)]
            if len(refs) != 1 or refs[0].get("TargetMode") == "External" or not refs[0].get("Type", "").endswith("/oleObject"):
                raise ValueError(f"{marker}: invalid OLE relationship")
            target = refs[0].get("Target", "")
            if target in used or not re.fullmatch(r"embeddings/[^/\\]+\.bin", target):
                raise ValueError(f"{marker}: unexpected or shared embedded part")
            used.add(target)
            data = package.read("word/" + target)
            if not data.startswith(bytes.fromhex("D0CF11E0A1B11AE1")) or "Equation Native".encode("utf-16le") not in data:
                raise ValueError(f"{marker}: missing native equation data")
        result.update(verified_positions=len(used), final_objects=len(objects))
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("draft", type=Path)
    parser.add_argument("markers", nargs="+")
    parser.add_argument("--final", type=Path)
    args = parser.parse_args()
    try:
        print(json.dumps(check(args.draft, args.markers, args.final), ensure_ascii=False))
    except (ValueError, OSError, KeyError, BadZipFile, ET.ParseError, RuntimeError) as exc:
        print(f"Check failed: {exc}", file=sys.stderr)
        sys.exit(1)
