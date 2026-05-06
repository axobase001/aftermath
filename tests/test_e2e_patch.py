from __future__ import annotations

import json
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.docx import patch_docx

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"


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


def escape_xml(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def read_document(path: Path) -> ET.Element:
    with zipfile.ZipFile(path, "r") as zf:
        data = zf.read("word/document.xml")
    return ET.fromstring(data)


def document_text(path: Path) -> str:
    root = read_document(path)
    return "".join(t.text or "" for t in root.findall(f".//{wtag('t')}"))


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
