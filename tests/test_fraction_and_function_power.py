"""Regression tests for linear fractions and powers of functions."""

from __future__ import annotations

import unittest
import xml.etree.ElementTree as ET

from omml2latex import convert_omml

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def omml(body: str) -> ET.Element:
    return ET.fromstring(f'<m:oMath xmlns:m="{M}">{body}</m:oMath>')


def r(text: str) -> str:
    return f"<m:r><m:t>{text}</m:t></m:r>"


def frac(num: str, den: str, ftype: str | None = None) -> str:
    pr = f'<m:fPr><m:type m:val="{ftype}"/></m:fPr>' if ftype else ""
    return f"<m:f>{pr}<m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


def func(name: str, arg: str) -> str:
    return f"<m:func><m:fName>{r(name)}</m:fName><m:e>{arg}</m:e></m:func>"


def ssup(base: str, sup: str) -> str:
    return f"<m:sSup><m:e>{base}</m:e><m:sup>{sup}</m:sup></m:sSup>"


def squash(latex: str) -> str:
    return "".join(latex.split()).strip("$")


class LinearFraction(unittest.TestCase):
    def test_lin_fraction_stays_on_one_line(self):
        # k = A e^{-E_a/(RT)} : 지수 안의 한 줄 분수
        self.assertEqual(squash(convert_omml(omml(frac(r("a"), r("b"), "lin")))), "{a}/{b}")

    def test_bar_fraction_is_frac(self):
        self.assertEqual(squash(convert_omml(omml(frac(r("a"), r("b"))))), r"\frac{a}{b}")

    def test_no_bar_fraction_unchanged(self):
        self.assertIn(r"\genfrac", convert_omml(omml(frac(r("n"), r("k"), "noBar"))))


class FunctionPower(unittest.TestCase):
    def test_power_of_function_goes_on_name(self):
        # sin^2 θ, not {sin θ}^2 (which renders as "sin θ²")
        latex = squash(convert_omml(omml(ssup(func("sin", r("θ")), r("2")))))
        self.assertEqual(latex, r"\sin^{2}{\theta}")

    def test_operatorname_function(self):
        latex = squash(convert_omml(omml(ssup(func("sech", r("x")), r("2")))))
        self.assertEqual(latex, r"\operatorname{sech}^{2}{x}")

    def test_base_with_more_than_a_function_keeps_braces(self):
        latex = squash(convert_omml(omml(ssup(func("sin", r("x")) + r("+1"), r("2")))))
        self.assertTrue(latex.startswith(r"{\sin{x}+1}^{2}"), latex)

    def test_unknown_function_name_unchanged(self):
        latex = squash(convert_omml(omml(ssup(func("f", r("x")), r("2")))))
        self.assertTrue(latex.endswith("^{2}"), latex)


if __name__ == "__main__":
    unittest.main()
