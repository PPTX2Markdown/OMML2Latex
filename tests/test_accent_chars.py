"""Accents written with spacing characters (PowerPoint writes → for a vector arrow)."""

from __future__ import annotations

import unittest
import xml.etree.ElementTree as ET

from omml2latex import convert_omml

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def acc(ch: str | None, base: str = "E") -> ET.Element:
    pr = f'<m:accPr><m:chr m:val="{ch}"/></m:accPr>' if ch is not None else ""
    return ET.fromstring(
        f'<m:oMath xmlns:m="{M}"><m:acc>{pr}<m:e><m:r><m:t>{base}</m:t></m:r></m:e></m:acc></m:oMath>'
    )


def squash(latex: str) -> str:
    return "".join(latex.split()).strip("$")


class AccentChars(unittest.TestCase):
    def test_right_arrow_is_vec(self):
        # ∇·E⃗ = ρ/ε₀ : PowerPoint stores the arrow as U+2192, not the combining U+20D7
        self.assertEqual(squash(convert_omml(acc("→"))), r"\vec{E}")

    def test_combining_right_arrow_is_vec(self):
        self.assertEqual(squash(convert_omml(acc("⃗"))), r"\vec{E}")

    def test_left_arrow(self):
        self.assertEqual(squash(convert_omml(acc("←"))), r"\overleftarrow{E}")

    def test_default_is_hat(self):
        # no m:chr means the combining circumflex
        self.assertEqual(squash(convert_omml(acc(None, "H"))), r"\hat{H}")

    def test_spacing_tilde_and_bar(self):
        self.assertEqual(squash(convert_omml(acc("~", "x"))), r"\tilde{x}")
        self.assertEqual(squash(convert_omml(acc("¯", "x"))), r"\bar{x}")


if __name__ == "__main__":
    unittest.main()
