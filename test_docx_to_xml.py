"""Unit tests for docx_to_xml.

Run with::

    python -m unittest

The parser is split per WordprocessingML element, and each class below targets
one of those layers.
"""

from __future__ import annotations

import io
import os
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock
from xml.etree import ElementTree as ET

import docx_to_xml
from docx_to_xml import (
    WORDML_NS,
    parse_body,
    parse_docx,
    parse_paragraph,
    parse_run,
    parse_text,
    _read_document_xml,
)

W = WORDML_NS


def _elem(xml_snippet: str) -> ET.Element:
    """Parse a snippet that uses the ``w:`` prefix into an Element.

    The snippet does not need to declare the namespace itself — we wrap it.
    """
    wrapped = f'<w:wrap xmlns:w="{W}">{xml_snippet}</w:wrap>'
    return list(ET.fromstring(wrapped))[0]


def _build_docx(document_xml: str) -> bytes:
    """Build a minimal .docx as an in-memory bytes buffer."""
    content_types = (
        "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Override PartName="/word/document.xml"'
        ' ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    rels = (
        "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1"'
        ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"'
        ' Target="word/document.xml"/>'
        "</Relationships>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", document_xml)
    return buf.getvalue()


def _wrap_body(inner: str) -> str:
    return (
        "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"
        f'<w:document xmlns:w="{W}"><w:body>{inner}</w:body></w:document>'
    )


# --------------------------------------------------------------------------- #
# parse_text
# --------------------------------------------------------------------------- #


class TestParseText(unittest.TestCase):
    def test_returns_text_content(self):
        t = _elem("<w:t>hello</w:t>")
        self.assertEqual(parse_text(t), "hello")

    def test_returns_empty_for_no_text(self):
        t = _elem("<w:t/>")
        self.assertEqual(parse_text(t), "")

    def test_preserves_leading_and_trailing_spaces(self):
        t = _elem('<w:t xml:space="preserve">  spaced  </w:t>')
        self.assertEqual(parse_text(t), "  spaced  ")

    def test_preserves_unicode(self):
        t = _elem("<w:t>éàñ 中文 😀</w:t>")
        self.assertEqual(parse_text(t), "éàñ 中文 😀")


# --------------------------------------------------------------------------- #
# parse_run
# --------------------------------------------------------------------------- #


class TestParseRun(unittest.TestCase):
    def test_single_text_child(self):
        r = _elem("<w:r><w:t>hi</w:t></w:r>")
        self.assertEqual(parse_run(r), "hi")

    def test_concatenates_multiple_text_children(self):
        r = _elem("<w:r><w:t>foo</w:t><w:t>bar</w:t></w:r>")
        self.assertEqual(parse_run(r), "foobar")

    def test_tab_renders_as_tab_character(self):
        r = _elem("<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r>")
        self.assertEqual(parse_run(r), "a\tb")

    def test_break_renders_as_newline(self):
        r = _elem("<w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r>")
        self.assertEqual(parse_run(r), "a\nb")

    def test_skips_run_properties(self):
        r = _elem("<w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r>")
        self.assertEqual(parse_run(r), "bold")

    def test_skips_instr_text_field_codes(self):
        r = _elem(
            "<w:r>"
            "<w:instrText>PAGE \\* MERGEFORMAT</w:instrText>"
            "<w:t>visible</w:t>"
            "</w:r>"
        )
        self.assertEqual(parse_run(r), "visible")

    def test_empty_run_returns_empty_string(self):
        r = _elem("<w:r/>")
        self.assertEqual(parse_run(r), "")

    def test_run_with_only_properties_returns_empty(self):
        r = _elem("<w:r><w:rPr><w:i/></w:rPr></w:r>")
        self.assertEqual(parse_run(r), "")


# --------------------------------------------------------------------------- #
# parse_paragraph
# --------------------------------------------------------------------------- #


class TestParseParagraph(unittest.TestCase):
    def test_output_tag_is_paragraph(self):
        p = _elem("<w:p><w:r><w:t>x</w:t></w:r></w:p>")
        result = parse_paragraph(p)
        self.assertEqual(result.tag, "paragraph")

    def test_single_run(self):
        p = _elem("<w:p><w:r><w:t>first</w:t></w:r></w:p>")
        self.assertEqual(parse_paragraph(p).text, "first")

    def test_multiple_runs_concatenated(self):
        p = _elem(
            "<w:p>"
            "<w:r><w:t>Bold </w:t></w:r>"
            "<w:r><w:t>italic.</w:t></w:r>"
            "</w:p>"
        )
        self.assertEqual(parse_paragraph(p).text, "Bold italic.")

    def test_empty_paragraph_has_no_text_attribute(self):
        p = _elem("<w:p/>")
        self.assertIsNone(parse_paragraph(p).text)

    def test_paragraph_with_only_properties_is_empty(self):
        p = _elem("<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr></w:p>")
        self.assertIsNone(parse_paragraph(p).text)

    def test_field_code_is_stripped(self):
        p = _elem(
            "<w:p>"
            "<w:r><w:t>Page </w:t></w:r>"
            "<w:r><w:instrText>PAGE</w:instrText></w:r>"
            "<w:r><w:t> of 3.</w:t></w:r>"
            "</w:p>"
        )
        self.assertEqual(parse_paragraph(p).text, "Page  of 3.")

    def test_tabs_and_breaks(self):
        p = _elem(
            "<w:p>"
            "<w:r><w:t>col1</w:t><w:tab/><w:t>col2</w:t></w:r>"
            "<w:r><w:br/><w:t>next</w:t></w:r>"
            "</w:p>"
        )
        self.assertEqual(parse_paragraph(p).text, "col1\tcol2\nnext")

    def test_unicode_text(self):
        p = _elem("<w:p><w:r><w:t>éàñ 中文 😀</w:t></w:r></w:p>")
        self.assertEqual(parse_paragraph(p).text, "éàñ 中文 😀")

    def test_run_inside_hyperlink_is_included(self):
        # w:hyperlink wraps runs; parse_paragraph uses descendant iteration so
        # hyperlinked text should still be captured.
        p = _elem(
            "<w:p>"
            "<w:r><w:t>see </w:t></w:r>"
            "<w:hyperlink><w:r><w:t>this link</w:t></w:r></w:hyperlink>"
            "</w:p>"
        )
        self.assertEqual(parse_paragraph(p).text, "see this link")


# --------------------------------------------------------------------------- #
# parse_body
# --------------------------------------------------------------------------- #


class TestParseBody(unittest.TestCase):
    def test_root_tag_is_document(self):
        body = _elem("<w:body/>")
        self.assertEqual(parse_body(body).tag, "document")

    def test_empty_body_has_no_children(self):
        body = _elem("<w:body/>")
        self.assertEqual(len(parse_body(body)), 0)

    def test_preserves_paragraph_order(self):
        body = _elem(
            "<w:body>"
            "<w:p><w:r><w:t>one</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>two</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>three</w:t></w:r></w:p>"
            "</w:body>"
        )
        texts = [p.text for p in parse_body(body)]
        self.assertEqual(texts, ["one", "two", "three"])

    def test_keeps_empty_paragraphs(self):
        body = _elem(
            "<w:body>"
            "<w:p><w:r><w:t>filled</w:t></w:r></w:p>"
            "<w:p/>"
            "<w:p><w:r><w:t>after blank</w:t></w:r></w:p>"
            "</w:body>"
        )
        texts = [p.text for p in parse_body(body)]
        self.assertEqual(texts, ["filled", None, "after blank"])

    def test_includes_paragraphs_nested_in_tables(self):
        body = _elem(
            "<w:body>"
            "<w:p><w:r><w:t>before</w:t></w:r></w:p>"
            "<w:tbl><w:tr><w:tc>"
            "<w:p><w:r><w:t>inside table</w:t></w:r></w:p>"
            "</w:tc></w:tr></w:tbl>"
            "<w:p><w:r><w:t>after</w:t></w:r></w:p>"
            "</w:body>"
        )
        texts = [p.text for p in parse_body(body)]
        self.assertEqual(texts, ["before", "inside table", "after"])

    def test_accepts_document_root_too(self):
        doc = _elem(f'<w:document><w:body><w:p><w:r><w:t>hi</w:t></w:r></w:p></w:body></w:document>')
        result = parse_body(doc)
        self.assertEqual([p.text for p in result], ["hi"])


# --------------------------------------------------------------------------- #
# _read_document_xml
# --------------------------------------------------------------------------- #


class TestReadDocumentXml(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.mkdtemp()
        self.addCleanup(self._rmtree, self._tmp)

    @staticmethod
    def _rmtree(path):
        for root, dirs, files in os.walk(path, topdown=False):
            for f in files:
                os.unlink(os.path.join(root, f))
            for d in dirs:
                os.rmdir(os.path.join(root, d))
        os.rmdir(path)

    def _write(self, name: str, data: bytes) -> str:
        path = os.path.join(self._tmp, name)
        with open(path, "wb") as fh:
            fh.write(data)
        return path

    def test_returns_document_xml_bytes(self):
        body = _wrap_body("<w:p><w:r><w:t>hi</w:t></w:r></w:p>")
        path = self._write("ok.docx", _build_docx(body))
        data = _read_document_xml(path)
        self.assertIn(b"<w:t>hi</w:t>", data)

    def test_raises_on_non_zip_file(self):
        path = self._write("plain.docx", b"not a zip")
        with self.assertRaises(ValueError) as cm:
            _read_document_xml(path)
        self.assertIn("not a valid .docx", str(cm.exception))

    def test_raises_when_document_xml_missing(self):
        path = self._write("nodoc.docx", b"")
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("foo.txt", "bar")
        with self.assertRaises(ValueError) as cm:
            _read_document_xml(path)
        self.assertIn("missing word/document.xml", str(cm.exception))

    def test_accepts_path_object(self):
        body = _wrap_body("<w:p><w:r><w:t>ok</w:t></w:r></w:p>")
        path = Path(self._write("ok.docx", _build_docx(body)))
        data = _read_document_xml(path)
        self.assertIn(b"<w:t>ok</w:t>", data)


# --------------------------------------------------------------------------- #
# parse_docx + CLI integration
# --------------------------------------------------------------------------- #


class TestParseDocx(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.mkdtemp()
        self.addCleanup(TestReadDocumentXml._rmtree, self._tmp)

    def _write_docx(self, body_inner_xml: str, name: str = "sample.docx") -> str:
        path = os.path.join(self._tmp, name)
        with open(path, "wb") as fh:
            fh.write(_build_docx(_wrap_body(body_inner_xml)))
        return path

    def test_end_to_end_returns_document_element(self):
        path = self._write_docx(
            "<w:p><w:r><w:t>First.</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>Second.</w:t></w:r></w:p>"
        )
        root = parse_docx(path)
        self.assertIsInstance(root, ET.Element)
        self.assertEqual(root.tag, "document")
        self.assertEqual([p.text for p in root], ["First.", "Second."])

    def test_covers_all_edge_cases_together(self):
        path = self._write_docx(
            # simple
            "<w:p><w:r><w:t>First.</w:t></w:r></w:p>"
            # multi-run + run properties
            "<w:p>"
            "<w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">Bold </w:t></w:r>"
            "<w:r><w:rPr><w:i/></w:rPr><w:t>italic.</w:t></w:r>"
            "</w:p>"
            # empty paragraph
            "<w:p/>"
            # field code stripped
            "<w:p>"
            "<w:r><w:t xml:space=\"preserve\">Page </w:t></w:r>"
            "<w:r><w:instrText>PAGE</w:instrText></w:r>"
            "<w:r><w:t xml:space=\"preserve\"> of 3.</w:t></w:r>"
            "</w:p>"
            # unicode
            "<w:p><w:r><w:t>éàñ 中文 😀</w:t></w:r></w:p>"
        )
        root = parse_docx(path)
        self.assertEqual(
            [p.text for p in root],
            ["First.", "Bold italic.", None, "Page  of 3.", "éàñ 中文 😀"],
        )

    def test_raises_on_plain_text_file(self):
        path = os.path.join(self._tmp, "plain.docx")
        with open(path, "w") as fh:
            fh.write("hello")
        with self.assertRaises(ValueError):
            parse_docx(path)

    def test_raises_on_zip_without_document_xml(self):
        path = os.path.join(self._tmp, "wrong.docx")
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("foo.txt", "bar")
        with self.assertRaises(ValueError):
            parse_docx(path)


class TestCli(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.mkdtemp()
        self.addCleanup(TestReadDocumentXml._rmtree, self._tmp)

    def test_writes_output_file_with_paragraphs(self):
        in_path = os.path.join(self._tmp, "in.docx")
        out_path = os.path.join(self._tmp, "out.xml")
        with open(in_path, "wb") as fh:
            fh.write(
                _build_docx(
                    _wrap_body(
                        "<w:p><w:r><w:t>alpha</w:t></w:r></w:p>"
                        "<w:p><w:r><w:t>beta</w:t></w:r></w:p>"
                    )
                )
            )

        with mock.patch.object(sys, "argv", ["docx_to_xml.py", in_path, out_path]):
            docx_to_xml.main()

        tree = ET.parse(out_path)
        root = tree.getroot()
        self.assertEqual(root.tag, "document")
        self.assertEqual([p.text for p in root], ["alpha", "beta"])

        with open(out_path, "rb") as fh:
            head = fh.read(64)
        self.assertTrue(head.startswith(b"<?xml"), f"missing xml decl: {head!r}")


if __name__ == "__main__":
    unittest.main()
