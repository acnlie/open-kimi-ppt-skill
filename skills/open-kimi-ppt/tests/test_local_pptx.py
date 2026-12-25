"""Exercise the public CLI and inspect editable OOXML, without browser or network."""
import io
import json
import shutil
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET

import yaml
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import export_images
import export_pptx

CHART = {
    "elementId": "mixed",
    "elementType": "chart",
    "bounds": [30, 10, 540, 280],
    "data": {"cols": ["year", "rate", "cost", "other"],
             "rows": [["=1+1", 0, 5, 1], ["B", 78, 12, 6], ["C", None, 15, 3]]},
    "seriesDefaults": {"bar": {"stack": "value"}},
    "series": [
        {"type": "bar", "encode": {"x": "year", "y": "cost"}},
        {"type": "bar", "encode": {"x": "year", "y": "other"}},
        {"type": "line", "encode": {"x": "year", "y": "rate"}, "yAxisIndex": 1},
    ],
    "yAxis": [{"max": 20}, {"max": 100}],
}


class LocalWriterTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.manifest = self.root / "deck.pptd"
        self.output = self.root / "deck.pptx"
        self.manifest.write_text(
            "version: v2\nsize: [960, 540]\npages: [one.page]\n"
            "theme:\n  colors: {ink: '#172942'}\n  textStyles: {body: {fontSize: 16, color: $ink}}\n",
            encoding="utf-8",
        )

    def write_page(self, elements, **kw):
        page = {"elements": elements, **kw}
        (self.root / "one.page").write_text(yaml.safe_dump(page), encoding="utf-8")

    def run_local(self, *args, error=False):
        out = io.StringIO()
        err = io.StringIO()
        with patch("subprocess.Popen", side_effect=AssertionError("unexpected process")), \
                patch("socket.socket.connect", side_effect=AssertionError("unexpected connection")), \
                redirect_stdout(out), redirect_stderr(err):
            rc = export_pptx.main([str(self.root), "--engine", "local", *args])
        self.assertEqual(rc, int(error), err.getvalue())
        return err.getvalue() if error else json.loads(out.getvalue())

    def test_chart_has_real_sheet_axes_and_missing_data(self):
        self.write_page([CHART])
        self.assertEqual(self.run_local()["fadeTransitions"], 1)
        with zipfile.ZipFile(self.output) as deck:
            chart = ET.fromstring(deck.read("ppt/charts/chart1.xml"))
            self.assertEqual(len(chart.findall(".//{*}valAx")), 2)
            self.assertEqual(chart.find(".//{*}barChart/{*}grouping").get("val"), "stacked")
            self.assertEqual(chart.find(".//{*}dispBlanksAs").get("val"), "gap")
            points = chart.findall(".//{*}lineChart//{*}numCache/{*}pt")
            self.assertEqual([p.get("idx") for p in points], ["0", "1"])
            self.assertEqual([p[0].text for p in points], ["0", "78"])
            self.assertEqual(chart.find(".//{*}lineChart//{*}numRef/{*}f").text,
                             "Sheet1!$D$2:$D$4")
            self.assertIsNotNone(chart.find("{*}externalData"))
            name, = [n for n in deck.namelist() if n.endswith(".xlsx")]
            with zipfile.ZipFile(io.BytesIO(deck.read(name))) as book:
                sheet = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
                self.assertFalse(sheet.findall(".//{*}f"))
                self.assertIn(b"=1+1", book.read("xl/sharedStrings.xml"))
                vals = {c.get("r"): c[0].text for c in sheet.findall(".//{*}c")}
                self.assertEqual((vals["B2"], vals["C3"], vals["D2"]), ("5", "6", "0"))
                self.assertNotIn("D4", vals)

    def test_text_tables_vectors_images_and_notes(self):
        Image.new("RGB", (24, 12)).save(self.root / "demo.png")
        self.write_page([
            {"elementId": "title", "bounds": [5, 5, 380, 55], "elementType": "text",
             "content": {"style": "$body", "text":
                         '<p><b>α</b><sub>t</sub> <a href="https://example.org">引用</a> $ink</p>'}},
            {"elementId": "table", "bounds": [5, 80, 220, 90], "elementType": "table",
             "columnWidths": [.5, .5], "rowHeights": [.4, .6],
             "rows": [[{"text": "Header", "colSpan": 2}], [{"text": "A"}, {"text": "B"}]]},
            {"elementId": "vector", "bounds": [250, 80, 90, 90], "elementType": "shape",
             "shapeName": "custom", "viewBox": [30, 30], "path": "M0 0 C5 0 10 5 25 25 Z",
             "fill": {"type": "solid", "color": "#FF000080"}},
            {"elementId": "photo", "bounds": [480, 20, 60, 60], "elementType": "image",
             "fit": {"mode": "contain"}, "src": "demo.png"},
        ], notes="演讲备注", background={"type": "image", "src": "demo.png"})
        info = self.run_local("--transition", "none")
        self.assertEqual(info["fadeTransitions"], 0)
        with zipfile.ZipFile(self.output) as deck:
            slide = ET.fromstring(deck.read("ppt/slides/slide1.xml"))
            self.assertIn("演讲备注", deck.read("ppt/notesSlides/notesSlide1.xml").decode())
            self.assertIn("$ink", "".join(slide.itertext()))
            for tag in ["tbl", "bg", "pic", "cubicBezTo", "hlinkClick", "alpha"]:
                self.assertIsNotNone(slide.find(".//{*}" + tag), tag)
            self.assertIsNotNone(slide.find('.//{*}rPr[@baseline="-25000"]'))
            self.assertIsNotNone(slide.find('.//{*}srgbClr[@val="172942"]'))
            self.assertIsNotNone(slide.find('.//{*}tc[@gridSpan="2"]'))

    def test_errors_never_overwrite_or_fall_back(self):
        self.output.write_bytes(b"original")
        self.assertIn("already exists", self.run_local(error=True))
        for path in ("../image.png", "https://example.org/logo.png", "/tmp/image.png"):
            self.write_page([{"elementType": "image", "elementId": "outside",
                              "bounds": [0, 0, 10, 10], "src": path}])
            self.assertIn("one.page / outside", self.run_local("--force", error=True))
        self.write_page([{**CHART, "series": [{"type": "unsupported"}]}])
        self.assertIn("unsupported chart", self.run_local("--force", error=True))
        self.assertEqual(self.output.read_bytes(), b"original")
        self.assertIn("require --engine browser", self.run_local("--embed-fonts", error=True))
        self.assertIn("extension", self.run_local("-o", str(self.manifest), "--force", error=True))

    def test_relative_page_path_cannot_escape(self):
        self.manifest.write_text("version: v2\npages: [../other.page]\n", encoding="utf-8")
        self.assertIn("out-of-project", self.run_local(error=True))
        self.assertFalse(self.output.exists())

    def test_pie_and_animation_warning(self):
        pie = {"type": "pie", "encode": {"category": "year", "value": "cost"},
               "fill": ["$ink", "#EE0088"], "innerRadius": .5}
        self.write_page([{**CHART, "series": [pie]}], animations=[{"effect": "fade"}])
        self.assertIn("animations", str(self.run_local()["warnings"]))
        with zipfile.ZipFile(self.output) as deck:
            chart = ET.fromstring(deck.read("ppt/charts/chart1.xml"))
            self.assertEqual(len(chart.findall(".//{*}doughnutChart//{*}dPt")), 3)

    def test_horizontal_category_mapping(self):
        bar = {"type": "bar", "encode": {"x": "cost", "y": "year"}}
        self.write_page([{**CHART, "series": [bar], "yAxis": {"type": "category"}}])
        self.run_local()
        with zipfile.ZipFile(self.output) as deck:
            root = ET.fromstring(deck.read("ppt/charts/chart1.xml"))
            self.assertEqual(root.find(".//{*}barDir").get("val"), "bar")
            numbers = root.findall(".//{*}numCache/{*}pt/{*}v")
            self.assertEqual([pt.text for pt in numbers], ["5", "12", "15"])

    def test_browser_remains_default(self):
        with patch.object(export_pptx, "export_pptx", return_value={}) as web, \
                redirect_stdout(io.StringIO()):
            self.assertEqual(export_pptx.main([str(self.manifest)]), 0)
        web.assert_called_once_with(self.manifest, self.output, "fade", True, False, False)

    @unittest.skipUnless((shutil.which("soffice") or shutil.which("libreoffice"))
                         and shutil.which("pdftoppm"), "optional local QA binaries missing")
    def test_qa_overview_and_safe_force(self):
        self.write_page([CHART])
        qa = self.root / "qa"
        data = export_images.local_images(self.manifest, qa, False)
        self.assertEqual(data["images"][0]["page"], "one.page")
        self.assertTrue((qa / data["images"][0]["image"]).exists())
        self.assertTrue((qa / "overview.jpg").exists())
        (qa / "preserve.txt").write_text("user file")
        with self.assertRaises(export_pptx.ExportError):
            export_images.local_images(self.manifest, qa, True)
        self.assertTrue((qa / "preserve.txt").exists())
