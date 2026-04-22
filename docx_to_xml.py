"""Parse a Microsoft .docx file and emit an XML document of its paragraphs.

The parser is split into one function per WordprocessingML element we care about
so each layer can be unit-tested in isolation and extended independently:

    parse_docx(path)        -> <document>...</document>   (top-level entry point)
      -> parse_body(elem)   -> <document>...</document>   (walks a w:body / w:document)
        -> parse_paragraph(w:p)  -> <paragraph>text</paragraph>
          -> parse_run(w:r)      -> str
            -> parse_text(w:t)   -> str

Usage
-----
CLI::

    python docx_to_xml.py input.docx output.xml

Library::

    from docx_to_xml import parse_docx
    root = parse_docx("input.docx")  # xml.etree.ElementTree.Element
"""

from __future__ import annotations

import argparse
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

WORDML_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

_W_P = f"{{{WORDML_NS}}}p"
_W_R = f"{{{WORDML_NS}}}r"
_W_T = f"{{{WORDML_NS}}}t"
_W_TAB = f"{{{WORDML_NS}}}tab"
_W_BR = f"{{{WORDML_NS}}}br"

_DOCUMENT_MEMBER = "word/document.xml"


def parse_docx(path: str | Path) -> ET.Element:
    """Read a .docx file and return a <document> element of <paragraph> children."""
    xml_bytes = _read_document_xml(path)
    root = ET.fromstring(xml_bytes)
    return parse_body(root)


def parse_body(body_elem: ET.Element) -> ET.Element:
    """Build <document> from any ancestor of w:p elements (w:document or w:body).

    Uses descendant iteration, so paragraphs nested inside tables, text boxes,
    etc. are included in document order.
    """
    document = ET.Element("document")
    for p in body_elem.iter(_W_P):
        document.append(parse_paragraph(p))
    return document


def parse_paragraph(p_elem: ET.Element) -> ET.Element:
    """Convert a w:p into a <paragraph> element whose text is the concatenated runs."""
    paragraph = ET.Element("paragraph")
    text = "".join(parse_run(r) for r in p_elem.iter(_W_R))
    if text:
        paragraph.text = text
    return paragraph


def parse_run(r_elem: ET.Element) -> str:
    """Return the visible text of a w:r (text, tabs, breaks). Skips field codes."""
    parts: list[str] = []
    for child in r_elem:
        tag = child.tag
        if tag == _W_T:
            parts.append(parse_text(child))
        elif tag == _W_TAB:
            parts.append("\t")
        elif tag == _W_BR:
            parts.append("\n")
        # Everything else (w:rPr, w:instrText, w:drawing, ...) is ignored.
    return "".join(parts)


def parse_text(t_elem: ET.Element) -> str:
    """Return the string content of a w:t element (empty string if absent)."""
    return t_elem.text or ""


def _read_document_xml(path: str | Path) -> bytes:
    try:
        with zipfile.ZipFile(path) as zf:
            try:
                return zf.read(_DOCUMENT_MEMBER)
            except KeyError as exc:
                raise ValueError(
                    f"not a valid .docx: missing {_DOCUMENT_MEMBER}"
                ) from exc
    except zipfile.BadZipFile as exc:
        raise ValueError(f"not a valid .docx: {path} is not a zip archive") from exc


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extract paragraphs from a .docx file into a simple XML document.",
    )
    parser.add_argument("input", help="Path to the .docx file to read.")
    parser.add_argument("output", help="Path to the XML file to write.")
    args = parser.parse_args()

    root = parse_docx(args.input)
    ET.ElementTree(root).write(args.output, encoding="utf-8", xml_declaration=True)


if __name__ == "__main__":  # pragma: no cover
    main()
