from __future__ import annotations

import xml.etree.ElementTree as ET

from aftermath.errors import ConversionError
from .latex_to_omml import M_NS, W_NS, clone_element, mtag, omml_to_paragraph, wtag

ET.register_namespace("m", M_NS)
ET.register_namespace("w", W_NS)


def mathml_to_omml(mathml: str) -> ET.Element:
    """Placeholder MathML-to-OMML converter for the public module layout.

    The MVP patch path converts supported LaTeX directly to OMML. A full
    MathML backend can replace this function without changing the CLI surface.
    """
    try:
        root = ET.fromstring(mathml)
    except ET.ParseError as exc:
        raise ConversionError(f"invalid MathML: {exc}") from exc
    omath = ET.Element(mtag("oMath"))
    text = "".join(root.itertext()).strip()
    if not text:
        raise ConversionError("MathML contains no text")
    run = ET.SubElement(omath, mtag("r"))
    t = ET.SubElement(run, mtag("t"))
    t.text = text
    return omath


__all__ = ["mathml_to_omml", "omml_to_paragraph", "clone_element", "mtag", "wtag"]
