"""Check that a rebuilt .xlsx has the same content as the committed one.

A byte comparison of the workbook is brittle: an .xlsx is a zip archive, and the
same sheets compress to different bytes under another zlib build, and openpyxl
writes XML slightly differently with or without lxml. This script compares what
the workbook actually contains: the list of parts, and every XML part as a parsed
tree (tags, attributes, text), so cells, formulas, styles and tables must match.

Usage: python tools/xlsx_same.py output/Workbook.xlsx [git-ref, default HEAD]
"""
import io
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile


def tree(elem):
    return (
        elem.tag,
        sorted(elem.attrib.items()),
        (elem.text or "").strip(),
        (elem.tail or "").strip(),
        [tree(child) for child in elem],
    )


def parts(data: bytes) -> dict:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        out = {}
        for name in z.namelist():
            raw = z.read(name)
            if name.endswith((".xml", ".rels")):
                out[name] = tree(ET.fromstring(raw))
            else:
                out[name] = raw
        return out


def main() -> int:
    path = sys.argv[1]
    ref = sys.argv[2] if len(sys.argv) > 2 else "HEAD"
    committed = subprocess.run(
        ["git", "show", f"{ref}:{path}"], check=True, capture_output=True
    ).stdout
    with open(path, "rb") as f:
        rebuilt = f.read()
    a, b = parts(committed), parts(rebuilt)
    diff = sorted(set(a) ^ set(b)) + sorted(n for n in set(a) & set(b) if a[n] != b[n])
    if diff:
        print(f"{path}: rebuilt workbook differs from {ref} in: {', '.join(diff)}")
        print("Rebuild it and commit the result.")
        return 1
    print(f"{path}: content matches {ref}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
