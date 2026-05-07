from __future__ import annotations

import unittest

from aftermath.adapters.mathtype_ui import build_clipboard_payloads


class ClipboardPayloadsTest(unittest.TestCase):
    def test_latex_payloads_include_plain_display_inline_and_rtf(self):
        payloads = build_clipboard_payloads(latex=r"\frac{a}{b}")
        names = {item["name"] for item in payloads}

        self.assertIn("plain_latex", names)
        self.assertIn("display_tex", names)
        self.assertIn("inline_tex", names)
        self.assertIn("rtf_latex_annotation", names)

    def test_mathml_payloads_include_plain_and_html(self):
        payloads = build_clipboard_payloads(mathml="<math><mi>x</mi></math>")
        names = {item["name"] for item in payloads}

        self.assertIn("plain_mathml", names)
        self.assertIn("html_mathml", names)
        html_payload = next(item for item in payloads if item["name"] == "html_mathml")
        self.assertIn("StartHTML", html_payload["html"])
        self.assertIn("<math>", html_payload["html"])


if __name__ == "__main__":
    unittest.main()
