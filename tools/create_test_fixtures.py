from __future__ import annotations

import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "tests" / "fixtures"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"


def main() -> None:
    FIXTURES.mkdir(parents=True, exist_ok=True)
    make_docx(FIXTURES / "latex_placeholders.docx", [r"$$E = mc^2$$", r"\[\frac{a}{b}\]"])
    make_docx(FIXTURES / "omml_only.docx", [], include_omml=True)
    make_ole_docx(FIXTURES / "ole_like_preserve.docx", include_placeholder=False, include_omml=False)
    make_ole_docx(FIXTURES / "mixed_omml_ole_latex.docx", include_placeholder=True, include_omml=True)
    make_ole_docx(FIXTURES / "mathtype_like_synthetic.docx", include_placeholder=False, include_omml=False)


def make_docx(path: Path, paragraphs: list[str], include_omml: bool = False) -> None:
    body = "\n".join(f"<w:p><w:r><w:t>{escape(text)}</w:t></w:r></w:p>" for text in paragraphs)
    omml = """
    <w:p><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>
""" if include_omml else ""
    document = document_xml(body + omml)
    write_package(path, document, None)


def make_ole_docx(path: Path, include_placeholder: bool, include_omml: bool) -> None:
    placeholder = '<w:p><w:r><w:t>$$E = mc^2$$</w:t></w:r></w:p>' if include_placeholder else ""
    omml = '<w:p><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></w:p>' if include_omml else ""
    ole = """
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
"""
    write_package(path, document_xml(placeholder + omml + ole), ole_relationships())


def document_xml(body: str) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}" xmlns:o="{O_NS}" xmlns:r="{R_NS}" xmlns:v="{V_NS}">
  <w:body>
    {body}
    <w:sectPr/>
  </w:body>
</w:document>
"""


def write_package(path: Path, document: str, document_rels: str | None) -> None:
    content_types = """<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"""
    root_rels = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/document.xml", document)
        if document_rels:
            zf.writestr("word/_rels/document.xml.rels", document_rels)
            zf.writestr("word/embeddings/oleObject1.bin", b"dummy-ole-binary")
            zf.writestr("word/media/image1.png", b"\x89PNG\r\n\x1a\n")


def ole_relationships() -> str:
    return """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdOle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>
  <Relationship Id="rIdPreview" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>
"""


def escape(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


if __name__ == "__main__":
    main()
