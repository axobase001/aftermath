from __future__ import annotations

import json
import hashlib
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.docx import (
    build_mathtype_inventory,
    extract_preview_images,
    inspect_docx,
    migrate_mathtype,
    patch_docx,
    write_roundtrip_markdown,
    write_source_json,
)
from aftermath.docx.source_map import read_source_map

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"


def wtag(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def make_docx(path: Path, paragraphs: list[str]) -> None:
    body = "\n".join(
        f"<w:p><w:r><w:t>{escape_xml(text)}</w:t></w:r></w:p>"
        for text in paragraphs
    )
    document = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}">
  <w:body>
    {body}
    <w:sectPr/>
  </w:body>
</w:document>
"""
    content_types = """<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"""
    rels = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", document)


def make_ole_docx(path: Path, paragraphs: list[str], include_placeholder: bool = False) -> None:
    text_body = "\n".join(
        f"<w:p><w:r><w:t>{escape_xml(text)}</w:t></w:r></w:p>"
        for text in paragraphs
    )
    formula_paragraph = '<w:p><w:r><w:t>$$E = mc^2$$</w:t></w:r></w:p>' if include_placeholder else ""
    document = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}" xmlns:o="{O_NS}" xmlns:r="{R_NS}" xmlns:v="{V_NS}">
  <w:body>
    {text_body}
    {formula_paragraph}
    <w:p>
      <w:r>
        <w:object>
          <v:shape id="_x0000_i1025" type="#_x0000_t75">
            <v:imagedata r:id="rIdPreview" o:title=""/>
          </v:shape>
          <o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_123456" r:id="rIdOle"/>
        </w:object>
      </w:r>
    </w:p>
    <w:sectPr/>
  </w:body>
</w:document>
"""
    content_types = """<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/customXml/item1.xml" ContentType="application/xml"/>
</Types>
"""
    root_rels = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""
    document_rels = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdOle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>
  <Relationship Id="rIdPreview" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>
"""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/document.xml", document)
        zf.writestr("word/_rels/document.xml.rels", document_rels)
        zf.writestr("word/embeddings/oleObject1.bin", b"dummy-ole-binary")
        zf.writestr("word/media/image1.png", b"\x89PNG\r\n\x1a\n")
        zf.writestr("customXml/item1.xml", "<root>keep me</root>")


def escape_xml(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def read_document(path: Path) -> ET.Element:
    with zipfile.ZipFile(path, "r") as zf:
        data = zf.read("word/document.xml")
    return ET.fromstring(data)


def document_text(path: Path) -> str:
    root = read_document(path)
    return "".join(t.text or "" for t in root.findall(f".//{wtag('t')}"))


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


DEMO_FORMULAS = [
    r"$$E = mc^2$$",
    r"$$x_i^2$$",
    r"$$\frac{a+b}{c}$$",
    r"$$\sqrt{x}$$",
    r"$$\alpha + \beta = \gamma$$",
    r"$$\theta = \frac{\pi}{2}$$",
    r"$$\hat{y_i}$$",
    r"$$\bar{x}$$",
    r"$$\tilde{x}$$",
    r"$$\sum_i x_i$$",
    r"$$\int_0^1 x dx$$",
    r"$$H_{enc} \in \mathbb{R}^{B \times 30 \times 128}$$",
    r"$$C_n = \frac{1}{n}\sum_i x_i$$",
    r"$$a \leq b$$",
    r"$$a \neq b$$",
    r"$$x \to y$$",
    r"$$\begin{bmatrix}a & b \\ c & d\end{bmatrix}$$",
    r"$$\begin{pmatrix}1 & 0 \\ 0 & 1\end{pmatrix}$$",
    r"$$\begin{cases}x & x > 0 \\ -x & x \leq 0\end{cases}$$",
    r"{{eq: \sqrt{x_i}}}",
]


class PatchE2ETest(unittest.TestCase):
    def run_patch(self, paragraphs: list[str]):
        tmp = tempfile.TemporaryDirectory()
        base = Path(tmp.name)
        input_docx = base / "input.docx"
        output_docx = base / "output.docx"
        report_json = base / "report.json"
        make_docx(input_docx, paragraphs)
        report = patch_docx(input_docx, output_docx, report_path=report_json)
        return tmp, input_docx, output_docx, report_json, report

    def assert_valid_docx_with_omml(self, output_docx: Path):
        self.assertTrue(output_docx.exists())
        with zipfile.ZipFile(output_docx, "r") as zf:
            self.assertIn("word/document.xml", zf.namelist())
        root = read_document(output_docx)
        self.assertGreater(len(root.findall(f".//{{{M_NS}}}oMath")), 0)

    def assert_no_ole_or_fallback_images(self, output_docx: Path):
        root = read_document(output_docx)
        self.assertEqual(len(root.findall(f".//{{{O_NS}}}OLEObject")), 0)
        self.assertEqual(len(root.findall(f".//{wtag('drawing')}")), 0)

    def test_fraction_e2e(self):
        tmp, _, output, _, report = self.run_patch(["Before", r"$$\frac{a+b}{c}$$", "After"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["converted"], 1)
        self.assert_valid_docx_with_omml(output)

    def test_subscript_superscript_e2e(self):
        tmp, _, output, _, report = self.run_patch([r"$$E = mc^2 + x_i$$"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["converted"], 1)
        root = read_document(output)
        self.assertGreater(len(root.findall(f".//{{{M_NS}}}sSup")), 0)
        self.assertGreater(len(root.findall(f".//{{{M_NS}}}sSub")), 0)

    def test_greek_e2e(self):
        tmp, _, output, _, report = self.run_patch([r"$$\alpha + \beta = \gamma$$"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["converted"], 1)
        self.assertIn("α", ET.tostring(read_document(output), encoding="unicode"))

    def test_matrix_e2e(self):
        tmp, _, output, _, report = self.run_patch([r"$$\begin{bmatrix}a & b \\ c & d\end{bmatrix}$$"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["converted"], 1)
        root = read_document(output)
        self.assertGreater(len(root.findall(f".//{{{M_NS}}}m")), 0)

    def test_double_dollar_replaced(self):
        tmp, _, output, _, report = self.run_patch(["$$E = mc^2$$"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["latex_blocks"], 1)
        self.assertNotIn("$$", document_text(output))

    def test_normal_text_preserved(self):
        tmp, _, output, _, report = self.run_patch(["Title", "$$E = mc^2$$", "Plain body text"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["converted"], 1)
        text = document_text(output)
        self.assertIn("Title", text)
        self.assertIn("Plain body text", text)

    def test_numbering_paragraph_preserved(self):
        tmp, _, output, _, report = self.run_patch([r"$$L = \sum_i (y_i - \hat{y_i})^2$$", "(1)"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["converted"], 1)
        self.assertIn("(1)", document_text(output))

    def test_failed_formula_reported_and_kept(self):
        tmp, _, output, report_json, report = self.run_patch([r"$$\unsupportedmacro{x}$$", "after"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["failed"], 1)
        self.assertIn(r"\unsupportedmacro{x}", document_text(output))
        saved = json.loads(report_json.read_text(encoding="utf-8"))
        self.assertEqual(saved["failed"], 1)
        self.assertEqual(saved["failed_count"], 1)
        self.assertEqual(saved["per_formula_records"][0]["output_type"], "kept_source")

    def test_bracket_and_eq_tag_e2e(self):
        tmp, _, output, _, report = self.run_patch([r"\[x^2\]", r"{{eq: \sqrt{x}}}"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["converted"], 2)
        self.assert_valid_docx_with_omml(output)

    def test_20_formula_demo_e2e(self):
        tmp, _, output, report_json, report = self.run_patch(["AfterMath demo", *DEMO_FORMULAS])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["total_latex_blocks"], 20)
        self.assertEqual(report["converted_count"], 20)
        self.assertEqual(report["failed_count"], 0)
        self.assert_valid_docx_with_omml(output)
        self.assert_no_ole_or_fallback_images(output)
        saved = json.loads(report_json.read_text(encoding="utf-8"))
        self.assertIn("per_formula_records", saved)
        self.assertEqual(saved["per_formula_records"][0]["output_type"], "omml")

    def test_number_after_closing_delimiter_is_preserved(self):
        tmp, _, output, _, report = self.run_patch(["$$", "E = mc^2", "$$ （2）"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["converted_count"], 1)
        self.assertIn("（2）", document_text(output))

    def test_inline_text_formula_and_number_preserved(self):
        tmp, _, output, _, report = self.run_patch([r"Energy $$E = mc^2$$ (1)"])
        self.addCleanup(tmp.cleanup)
        self.assertEqual(report["converted_count"], 1)
        text = document_text(output)
        self.assertIn("Energy ", text)
        self.assertIn(" (1)", text)

    def test_strict_cli_returns_nonzero_on_failure(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "input.docx"
        output_docx = base / "output.docx"
        make_docx(input_docx, [r"$$\unsupportedmacro{x}$$"])
        result = subprocess.run(
            ["py", "-m", "aftermath.cli", "patch", str(input_docx), "--out", str(output_docx), "--strict"],
            cwd=Path(__file__).resolve().parents[1],
            text=True,
            capture_output=True,
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertTrue(output_docx.exists())

    def test_no_placeholder_ole_docx_is_not_rewritten_by_default(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "ole.docx"
        output_docx = base / "out.docx"
        report_json = base / "report.json"
        make_ole_docx(input_docx, ["legacy equation object"], include_placeholder=False)
        before_hash = sha256(input_docx)

        report = patch_docx(input_docx, output_docx, report_path=report_json)

        self.assertFalse(output_docx.exists())
        self.assertEqual(before_hash, sha256(input_docx))
        self.assertEqual(report["total_latex_blocks"], 0)
        self.assertEqual(report["patch_action"], "noop_no_write")
        self.assertEqual(report["patch_safety_level"], "no_rewrite_recommended")
        self.assertTrue(report["has_ole"])
        self.assertTrue(report["has_mathtype_like"])
        self.assertEqual(report["ole_object_count"], 1)
        self.assertEqual(report["mathtype_like_count"], 1)
        saved = json.loads(report_json.read_text(encoding="utf-8"))
        self.assertIsNone(saved["output_path"])

    def test_copy_if_noop_is_byte_for_byte_identical(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "ole.docx"
        output_docx = base / "copy.docx"
        make_ole_docx(input_docx, ["legacy equation object"], include_placeholder=False)

        report = patch_docx(input_docx, output_docx, copy_if_noop=True)

        self.assertTrue(output_docx.exists())
        self.assertEqual(sha256(input_docx), sha256(output_docx))
        self.assertEqual(report["patch_action"], "copied_noop")
        self.assertTrue(report["copied_input"])

    def test_ole_parts_and_relationships_survive_safe_patch(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "ole_with_placeholder.docx"
        output_docx = base / "out.docx"
        make_ole_docx(input_docx, ["before"], include_placeholder=True)
        with zipfile.ZipFile(input_docx, "r") as zf:
            original_embedding = zf.read("word/embeddings/oleObject1.bin")
            original_rels = zf.read("word/_rels/document.xml.rels")
            original_custom_xml = zf.read("customXml/item1.xml")

        report = patch_docx(input_docx, output_docx)

        self.assertEqual(report["converted_count"], 1)
        self.assertEqual(report["patch_action"], "patched_document_xml_only")
        with zipfile.ZipFile(output_docx, "r") as zf:
            self.assertIn("word/embeddings/oleObject1.bin", zf.namelist())
            self.assertIn("word/_rels/document.xml.rels", zf.namelist())
            self.assertIn("customXml/item1.xml", zf.namelist())
            self.assertEqual(original_embedding, zf.read("word/embeddings/oleObject1.bin"))
            self.assertEqual(original_rels, zf.read("word/_rels/document.xml.rels"))
            self.assertEqual(original_custom_xml, zf.read("customXml/item1.xml"))
        root = read_document(output_docx)
        self.assertEqual(len(root.findall(f".//{{{O_NS}}}OLEObject")), 1)
        self.assertGreater(len(root.findall(f".//{{{M_NS}}}oMath")), 0)

    def test_preserve_ole_patch_flag_keeps_embeddings_hash(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "mixed.docx"
        output_docx = base / "out.docx"
        make_ole_docx(input_docx, ["mixed"], include_placeholder=True)
        with zipfile.ZipFile(input_docx, "r") as zf:
            before = hashlib.sha256(zf.read("word/embeddings/oleObject1.bin")).hexdigest()

        report = patch_docx(input_docx, output_docx, preserve_ole=True)

        self.assertTrue(report["preserve_ole"])
        self.assertEqual(report["converted_count"], 1)
        with zipfile.ZipFile(output_docx, "r") as zf:
            after = hashlib.sha256(zf.read("word/embeddings/oleObject1.bin")).hexdigest()
        self.assertEqual(before, after)

    def test_inspect_reports_ole_and_mathtype_fields(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "ole.docx"
        report_json = base / "inspect.json"
        make_ole_docx(input_docx, ["legacy equation object"], include_placeholder=False)

        report = inspect_docx(input_docx, report_path=report_json)

        self.assertEqual(report["ole_object_count"], 1)
        self.assertEqual(report["mathtype_like_count"], 1)
        self.assertEqual(report["embedded_binary_parts"], ["word/embeddings/oleObject1.bin"])
        self.assertEqual(report["ole_relationship_count"], 1)
        self.assertEqual(report["patch_safety_level"], "no_rewrite_recommended")
        saved = json.loads(report_json.read_text(encoding="utf-8"))
        self.assertTrue(saved["has_ole"])

    def test_inspect_mathtype_inventory_records_objects(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "ole.docx"
        make_ole_docx(input_docx, ["legacy equation object"], include_placeholder=False)

        inventory = build_mathtype_inventory(input_docx)

        self.assertEqual(inventory["ole_object_count"], 1)
        self.assertEqual(inventory["mathtype_like_count"], 1)
        self.assertEqual(inventory["preview_image_count"], 1)
        self.assertEqual(inventory["nonrecoverable_private_ole_count"], 1)
        self.assertEqual(inventory["objects"][0]["embedded_part_path"], "word/embeddings/oleObject1.bin")
        self.assertEqual(inventory["objects"][0]["preview_image_path"], "word/media/image1.png")
        self.assertEqual(inventory["objects"][0]["recommended_action"], "export_preview_for_manual_review")

    def test_extract_preview_marks_preview_not_editable(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "ole.docx"
        out_dir = base / "extracted"
        make_ole_docx(input_docx, ["legacy equation object"], include_placeholder=False)

        inventory = extract_preview_images(input_docx, out_dir)

        self.assertTrue((out_dir / "equation_001.png").exists())
        self.assertTrue((out_dir / "inventory.json").exists())
        self.assertFalse(inventory["objects"][0]["preview_is_editable_equation"])

    def test_migrate_mathtype_preserves_private_ole_without_mapping(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "ole.docx"
        output_docx = base / "out.docx"
        make_ole_docx(input_docx, ["legacy equation object"], include_placeholder=False)

        report = migrate_mathtype(input_docx, output_docx)

        self.assertEqual(report["migrated_count"], 0)
        self.assertEqual(report["preserved_count"], 1)
        self.assertEqual(sha256(input_docx), sha256(output_docx))
        self.assertIn("private OLE binary", report["objects"][0]["error_message"])

    def test_migrate_mathtype_mapping_converts_object_to_omml(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "ole.docx"
        output_docx = base / "out.docx"
        mapping = base / "equations.csv"
        make_ole_docx(input_docx, ["legacy equation object"], include_placeholder=False)
        mapping.write_text("object_index,latex\n1,E = mc^2\n", encoding="utf-8")

        report = migrate_mathtype(input_docx, output_docx, mapping_path=mapping)

        self.assertEqual(report["migrated_count"], 1)
        root = read_document(output_docx)
        self.assertGreater(len(root.findall(f".//{{{M_NS}}}oMath")), 0)
        self.assertEqual(len(root.findall(f".//{{{O_NS}}}OLEObject")), 0)
        with zipfile.ZipFile(output_docx, "r") as zf:
            self.assertIn("word/embeddings/oleObject1.bin", zf.namelist())

    def test_mathtype_compatible_target_writes_source_map(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "input.docx"
        output_docx = base / "out.docx"
        make_docx(input_docx, [r"$$E = mc^2$$"])

        report = patch_docx(input_docx, output_docx, target="mathtype-compatible")

        self.assertEqual(report["target"], "mathtype-compatible")
        self.assertEqual(report["source_map_equation_count"], 1)
        with zipfile.ZipFile(output_docx, "r") as zf:
            self.assertIn("word/customXml/aftermath_equations.xml", zf.namelist())
        records = read_source_map(output_docx)
        self.assertEqual(records[0]["source_latex"], "E = mc^2")
        self.assertEqual(records[0]["target_type"], "mathtype-compatible")
        root = read_document(output_docx)
        self.assertEqual(len(root.findall(f".//{{{O_NS}}}OLEObject")), 0)

    def test_extract_source_and_roundtrip_recover_latex(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = Path(tmp.name)
        input_docx = base / "input.docx"
        output_docx = base / "out.docx"
        source_json = base / "equations.json"
        roundtrip_md = base / "recovered.md"
        make_docx(input_docx, [r"$$\frac{a}{b}$$"])
        patch_docx(input_docx, output_docx, target="mathtype-compatible")

        payload = write_source_json(output_docx, source_json)
        md_payload = write_roundtrip_markdown(output_docx, roundtrip_md)

        self.assertEqual(payload["equation_count"], 1)
        self.assertEqual(payload["equations"][0]["source_latex"], r"\frac{a}{b}")
        self.assertEqual(md_payload["equation_count"], 1)
        self.assertIn(r"\frac{a}{b}", roundtrip_md.read_text(encoding="utf-8"))

    def test_word_com_can_open_output_when_available(self):
        tmp, _, output, _, report = self.run_patch(["AfterMath demo", *DEMO_FORMULAS])
        self.addCleanup(tmp.cleanup)
        command = (
            "$word=$null; $doc=$null; "
            "try { "
            "$word=New-Object -ComObject Word.Application; "
            "$word.Visible=$false; $word.DisplayAlerts=0; "
            f"$doc=$word.Documents.Open('{str(output)}',$false,$true); "
            "Write-Output ('OMaths=' + $doc.OMaths.Count + ';InlineShapes=' + $doc.InlineShapes.Count); "
            "} finally { if($doc){$doc.Close($false)}; if($word){$word.Quit()} }"
        )
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Command", command],
            text=True,
            capture_output=True,
            timeout=60,
        )
        if result.returncode != 0:
            self.skipTest("Microsoft Word COM is not available")
        self.assertIn("OMaths=20", result.stdout)
        self.assertIn("InlineShapes=0", result.stdout)


if __name__ == "__main__":
    unittest.main()
