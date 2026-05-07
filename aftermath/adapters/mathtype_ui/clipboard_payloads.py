from __future__ import annotations

import html
from pathlib import Path


def build_clipboard_payloads(
    latex: str | None = None,
    mathml: str | None = None,
    mathml_path: str | Path | None = None,
) -> list[dict]:
    if mathml_path is not None:
        mathml = Path(mathml_path).read_text(encoding="utf-8")
    payloads: list[dict] = []
    if latex:
        payloads.extend([
            {
                "name": "plain_latex",
                "kind": "text",
                "text": latex,
                "description": "Plain text LaTeX without delimiters.",
            },
            {
                "name": "display_tex",
                "kind": "text",
                "text": f"$${latex}$$",
                "description": "Display TeX delimiters.",
            },
            {
                "name": "inline_tex",
                "kind": "text",
                "text": rf"\({latex}\)",
                "description": "Inline TeX delimiters.",
            },
            {
                "name": "rtf_latex_annotation",
                "kind": "rtf",
                "text": latex,
                "rtf": r"{\rtf1\ansi " + escape_rtf(latex) + "}",
                "description": "RTF carrying only public LaTeX text.",
            },
        ])
    if mathml:
        html_payload = html_clipboard_with_mathml(mathml)
        payloads.extend([
            {
                "name": "plain_mathml",
                "kind": "text",
                "text": mathml,
                "description": "Plain text MathML XML.",
            },
            {
                "name": "html_mathml",
                "kind": "html",
                "text": mathml,
                "html": html_payload,
                "description": "HTML clipboard payload containing MathML.",
            },
        ])
    return payloads


def escape_rtf(text: str) -> str:
    escaped = []
    for char in text:
        if char in "\\{}":
            escaped.append("\\" + char)
        elif ord(char) > 127:
            escaped.append(rf"\u{ord(char)}?")
        else:
            escaped.append(char)
    return "".join(escaped)


def html_clipboard_with_mathml(mathml: str) -> str:
    body = f"<html><body>{mathml}</body></html>"
    # Windows HTML Clipboard Format requires offsets. They are byte offsets in this ASCII header.
    prefix_template = (
        "Version:0.9\r\n"
        "StartHTML:{start_html:010d}\r\n"
        "EndHTML:{end_html:010d}\r\n"
        "StartFragment:{start_fragment:010d}\r\n"
        "EndFragment:{end_fragment:010d}\r\n"
    )
    fragment_start_marker = "<!--StartFragment-->"
    fragment_end_marker = "<!--EndFragment-->"
    html_doc = f"<html><body>{fragment_start_marker}{mathml}{fragment_end_marker}</body></html>"
    dummy = prefix_template.format(start_html=0, end_html=0, start_fragment=0, end_fragment=0)
    start_html = len(dummy.encode("utf-8"))
    start_fragment = start_html + len("<html><body><!--StartFragment-->".encode("utf-8"))
    end_fragment = start_fragment + len(mathml.encode("utf-8"))
    end_html = start_html + len(html_doc.encode("utf-8"))
    prefix = prefix_template.format(
        start_html=start_html,
        end_html=end_html,
        start_fragment=start_fragment,
        end_fragment=end_fragment,
    )
    return prefix + html_doc
