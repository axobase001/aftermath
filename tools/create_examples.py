from __future__ import annotations

import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def escape_xml(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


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
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", document)


def main() -> None:
    EXAMPLES.mkdir(exist_ok=True)
    (EXAMPLES / "output").mkdir(exist_ok=True)

    make_docx(EXAMPLES / "simple_latex.docx", [
        "AfterMath simple example",
        r"$$E = mc^2$$",
        r"$$\frac{a+b}{c}$$",
    ])

    make_docx(EXAMPLES / "numbered_equations.docx", [
        "Numbered equation example",
        r"$$L = \sum_i (y_i - \hat{y_i})^2$$",
        "(1)",
        r"\[\alpha + \beta = \gamma\]",
        "（2）",
    ])

    make_docx(EXAMPLES / "thesis_style_equations.docx", [
        "Thesis-style equations",
        r"$$H_{enc} \in \mathbb{R}^{B \times 30 \times 128}$$",
        r"$$C_n = \frac{1}{n}\sum_i x_i$$",
        r"$$\begin{bmatrix}a & b \\ c & d\end{bmatrix}$$",
    ])

    make_docx(EXAMPLES / "mixed_text_math.docx", [
        "Mixed text with equations",
        r"The energy formula is $$E = mc^2$$ in a sentence.",
        r"{{eq: \sqrt{x_i}}}",
        r"This unsupported formula should remain: $$\unsupportedmacro{x}$$",
    ])

    formulas = [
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
    make_docx(EXAMPLES / "demo_20_formulas.docx", ["AfterMath 20-formula demo", *formulas])


if __name__ == "__main__":
    main()
