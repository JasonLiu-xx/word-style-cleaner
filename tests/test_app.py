import json
import os
import tempfile
import unittest
import zipfile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

import app


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REFERENCE_TAGS = {
    "pStyle", "rStyle", "tblStyle", "numStyleLink", "styleLink", "defaultTableStyle",
}
DEPENDENCY_TAGS = {"basedOn", "next", "link"}


def style_names(path):
    with zipfile.ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/styles.xml"))
    return {
        element.find(f"{W}name").get(f"{W}val")
        for element in root.findall(f"{W}style")
        if element.find(f"{W}name") is not None
    }


def dangling_style_references(path):
    dangling = []
    with zipfile.ZipFile(path) as archive:
        styles_root = etree.fromstring(archive.read("word/styles.xml"))
        style_ids = {
            element.get(f"{W}styleId") for element in styles_root.findall(f"{W}style")
        }
        for element in styles_root.iter():
            if etree.QName(element).localname in DEPENDENCY_TAGS:
                value = element.get(f"{W}val")
                if value and value not in style_ids:
                    dangling.append(("word/styles.xml", value))
        for name in archive.namelist():
            if (
                not name.startswith("word/")
                or not name.endswith(".xml")
                or name in {"word/styles.xml", "word/stylesWithEffects.xml"}
            ):
                continue
            root = etree.fromstring(archive.read(name))
            for element in root.iter():
                if etree.QName(element).localname in REFERENCE_TAGS:
                    value = element.get(f"{W}val")
                    if value and value not in style_ids:
                        dangling.append((name, value))
    return dangling


class StyleCleanerTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.client = app.app.test_client()

    def tearDown(self):
        app._cleanup_old_files(force=True)
        self.temp_dir.cleanup()

    def make_complex_document(self):
        path = os.path.join(self.temp_dir.name, "complex.docx")
        document = Document()
        base = document.styles.add_style("ReviewBase", WD_STYLE_TYPE.PARAGRAPH)
        child = document.styles.add_style("ReviewChild", WD_STYLE_TYPE.PARAGRAPH)
        child.base_style = base
        document.add_paragraph("body", style=child)

        header_source = document.styles.add_style(
            "HeaderSource", WD_STYLE_TYPE.PARAGRAPH
        )
        document.styles.add_style("HeaderTarget", WD_STYLE_TYPE.PARAGRAPH)
        document.sections[0].header.add_paragraph("header", style=header_source)

        char_style = document.styles.add_style(
            "TableCharOnly", WD_STYLE_TYPE.CHARACTER
        )
        cell = document.add_table(rows=1, cols=1).cell(0, 0)
        cell.paragraphs[0].add_run("styled", style=char_style)
        nested_style = document.styles.add_style(
            "NestedOnly", WD_STYLE_TYPE.PARAGRAPH
        )
        nested = cell.add_table(rows=1, cols=1)
        nested.cell(0, 0).paragraphs[0].style = nested_style
        document.save(path)
        return path

    def test_clean_preserves_all_stories_and_dependencies(self):
        source = self.make_complex_document()
        output = os.path.join(self.temp_dir.name, "clean.docx")
        app.clean_styles(source, output)
        names = style_names(output)
        self.assertTrue(
            {"ReviewBase", "ReviewChild", "HeaderSource", "TableCharOnly", "NestedOnly"}
            <= names
        )
        self.assertNotIn("HeaderTarget", names)
        self.assertEqual([], dangling_style_references(output))

    def test_replace_reaches_header(self):
        source = self.make_complex_document()
        output = os.path.join(self.temp_dir.name, "replaced.docx")
        catalog = app._read_style_catalog(source)
        old_id = catalog["by_name"]["headersource"][0]["id"]
        new_id = catalog["by_name"]["headertarget"][0]["id"]
        stats = app.replace_styles(source, output, [old_id], new_id)
        self.assertEqual(1, stats["replaced_paragraphs"])
        with zipfile.ZipFile(output) as archive:
            header = etree.fromstring(archive.read("word/header1.xml"))
        self.assertIn(new_id, [node.get(f"{W}val") for node in header.iter(f"{W}pStyle")])

    def test_numbering_usage_follows_content_and_style_references(self):
        source = os.path.join(self.temp_dir.name, "numbering.docx")
        output = os.path.join(self.temp_dir.name, "clean.docx")
        document = Document()
        document.add_paragraph("Numbered", style="List Number")
        document.add_paragraph("Plain")
        document.save(source)

        with open(source, "rb") as stream:
            preview = self.client.post("/preview", data={
                "file": (stream, "numbering.docx"), "mode": "all",
            }).get_json()
        styles = {item["name"]: item for item in preview["all_styles"]}
        self.assertEqual(1, styles["List Number"]["count"])
        self.assertEqual(1, styles["Normal"]["count"])
        self.assertEqual("unused", styles["List Number 2"]["status"])
        self.assertEqual(0, styles["List Number 2"]["count"])
        self.assertEqual("dependency", styles["No List"]["status"])
        self.assertEqual(preview["total"], preview["used_count"] + preview["dependency_count"] + preview["unused_count"])

        app.clean_styles(source, output)
        self.assertNotIn("List Number 2", style_names(output))
        self.assertEqual([], dangling_style_references(output))
        with zipfile.ZipFile(source) as original, zipfile.ZipFile(output) as cleaned:
            self.assertEqual(original.read("word/document.xml"), cleaned.read("word/document.xml"))
            part = "word/numbering.xml"
            before = etree.fromstring(original.read(part))
            after = etree.fromstring(cleaned.read(part))
            self.assertEqual(
                [e.get(W + "numId") for e in before.findall(W + "num")],
                [e.get(W + "numId") for e in after.findall(W + "num")],
            )
            values = [e.get(W + "val") for e in after.iter(W + "pStyle")]
            self.assertIn("ListNumber", values)
            self.assertNotIn("ListNumber2", values)

    def test_revision_only_style_is_retained_without_counting_as_current(self):
        source = os.path.join(self.temp_dir.name, "revision.docx")
        output = os.path.join(self.temp_dir.name, "replaced.docx")
        document = Document()
        old = document.styles.add_style("OldRevisionStyle", WD_STYLE_TYPE.PARAGRAPH)
        plain = document.add_paragraph("Visible text")
        deleted_format = OxmlElement("w:pPrChange")
        deleted_format.set(qn("w:id"), "1")
        old_props = OxmlElement("w:pPr")
        old_style = OxmlElement("w:pStyle")
        old_style.set(qn("w:val"), old.style_id)
        old_props.append(old_style)
        deleted_format.append(old_props)
        plain._p.get_or_add_pPr().append(deleted_format)
        document.save(source)

        styles = {item["id"]: item for item in app.collect_all_styles(source)["all_styles"]}
        self.assertEqual("dependency", styles[old.style_id]["status"])
        self.assertEqual(0, styles[old.style_id]["count"])
        with self.assertRaises(app.DocumentValidationError):
            app.replace_styles(source, output, [old.style_id], "Heading1")
        result = app.replace_styles(source, output, ["Normal"], "Heading1")
        self.assertEqual(1, result["total_replaced"])
        with zipfile.ZipFile(output) as archive:
            body = etree.fromstring(archive.read("word/document.xml"))
        self.assertEqual(["Heading1", old.style_id], [e.get(W + "val") for e in body.iter(W + "pStyle")])

    def test_results_are_isolated(self):
        source = self.make_complex_document()
        ids = []
        for filename in ("FIRST.DOCX", "SECOND.docx"):
            with open(source, "rb") as stream:
                response = self.client.post(
                    "/process",
                    data={"file": (stream, filename)},
                    content_type="multipart/form-data",
                )
            self.assertEqual(200, response.status_code)
            ids.append(response.get_json()["file_id"])
        for file_id in ids:
            response = self.client.get(f"/download?file_id={file_id}")
            try:
                self.assertEqual(200, response.status_code)
            finally:
                response.close()

    def test_bad_json_returns_json_400(self):
        source = self.make_complex_document()
        with open(source, "rb") as stream:
            response = self.client.post(
                "/replace",
                data={"file": (stream, "x.docx"), "old_styles": "not-json", "new_style": "Normal"},
                content_type="multipart/form-data",
            )
        self.assertEqual(400, response.status_code)
        self.assertEqual("application/json", response.content_type)
        self.assertIn("error", response.get_json())

    def test_partial_cleanup_preserves_unselected_dependencies(self):
        source = os.path.join(self.temp_dir.name, "templates.docx")
        document = Document()
        base = document.styles.add_style("TemplateBase", WD_STYLE_TYPE.PARAGRAPH)
        child = document.styles.add_style("TemplateChild", WD_STYLE_TYPE.PARAGRAPH)
        child.base_style = base
        document.styles.add_style("Discard", WD_STYLE_TYPE.PARAGRAPH)
        document.add_paragraph("Text")
        document.save(source)
        with open(source, "rb") as stream:
            result = self.client.post("/process", data={
                "file": (stream, "templates.docx"),
                "style_ids": json.dumps(["TemplateBase", "Discard"]),
            }).get_json()
        self.assertEqual(1, result["removed"])
        output = app._get_result(result["file_id"])["path"]
        self.assertEqual(style_names(source) - {"Discard"}, style_names(output))
        self.assertEqual([], dangling_style_references(output))

    def test_style_names_are_not_rendered_with_inner_html(self):
        template = os.path.join(os.path.dirname(app.__file__), "static", "studio.js")
        with open(template, encoding="utf-8") as stream:
            source = stream.read()
        self.assertNotIn("innerHTML", source)
        self.assertIn("name.textContent = style.name", source)


if __name__ == "__main__":
    unittest.main()
