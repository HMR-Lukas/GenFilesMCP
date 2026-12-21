from io import BytesIO
import json
import os
import shutil
import subprocess
import unittest
from unittest.mock import patch

from pptx import Presentation
from tests.test_powerpoint_changes import apply
from tests.test_powerpoint_reports import render
from utils import powerpoint_schema as schema
from utils.office_export import convert_to_pdf, inspect_uploaded, publish_office
from utils.pdf_inspection import inspect_pdf
from utils.powerpoint_data import KINDS, normalize_chart_schema
from utils.powerpoint_models import Slide


def slides():
    return [Slide(title=kind, chart={"kind": kind, "categories": ["A", "B", "C"],
                  "series": [{"name": "Series", "values": [4, 5, 6]}]}) for kind in KINDS]


def native(slide):
    return next(s for s in slide.shapes if s.has_chart)


def old_deck():
    # Keep one invalid axis ID on purpose, independent of upstream writer defaults.
    deck = Presentation(render(slides()[:1]))
    chart = native(deck.slides[0]).chart
    nodes = chart._chartSpace.xpath(".//c:axId | .//c:crossAx")
    original = nodes[0].get("val")
    for node in nodes:
        node.set("val", "-42" if node.get("val") == original else "1")
    buf = BytesIO()
    deck.save(buf)
    buf.seek(0)
    return buf


class SchemaTests(unittest.TestCase):
    def test_all_chart_types(self):
        data = render(slides())
        deck = Presentation(data)
        for slide, kind in zip(deck.slides, KINDS, strict=True):
            with self.subTest(kind=kind):
                chart = native(slide).chart
                root = chart._chartSpace
                ids = root.xpath(".//c:axId/@val")
                refs = root.xpath(".//c:crossAx/@val")
                if kind not in ("pie", "doughnut"):
                    self.assertEqual(len(set(ids)), 2)
                    self.assertEqual(set(ids), set(refs))
                    self.assertTrue(all(0 <= int(n) <= 0xFFFFFFFF for n in ids))
                self.assertFalse(root.xpath(".//c:radarChart/c:ser/c:smooth"))
                if kind == "line":
                    self.assertTrue(root.xpath(".//c:lineChart/c:ser/c:smooth"))
                before = root.xml
                normalize_chart_schema(chart)
                self.assertEqual(root.xml, before)
                self.assertEqual(list(chart.series[0].values), [4, 5, 6])
        if schema._runtime() or os.getenv("GENFILES_OFFLINE_PDF") == "1":
            result = schema.validate_schema(data)
            self.assertEqual(result["status"], "valid", result)

    def test_edited_chart_and_existing_id(self):
        data = old_deck()
        original = data.getvalue()
        shape = native(Presentation(data).slides[0])
        edited = apply(data, [{"op": "chart", "slide": 1, "shape_id": shape.shape_id,
                               "data": {"kind": "column", "categories": ["Q1", "Q2"],
                                        "series": [{"name": "Sales", "values": [5, 7]}]}}])
        result = native(Presentation(edited).slides[0]).chart
        self.assertEqual(set(result._chartSpace.xpath(".//c:axId/@val")), {"1", "2"})
        self.assertEqual(set(result._chartSpace.xpath(".//c:crossAx/@val")), {"1", "2"})
        self.assertEqual(data.getvalue(), original)
        self.assertEqual(list(result.series[0].values), [5, 7])

    @unittest.skipUnless(shutil.which("soffice") and schema._runtime(), "Requires LibreOffice and SDK")
    def test_invalid_source_reported_without_rewriting(self):
        data = old_deck()
        original = data.getvalue()
        report, _ = inspect_pdf(convert_to_pdf(data, "pptx"), data, "pptx")
        self.assertEqual(report["status"], "review")
        self.assertEqual(report["schema"]["status"], "invalid")
        self.assertEqual(report["schema"]["error_count"], 3)
        self.assertIn("office_schema_invalid", [w["code"] for w in report["warnings"]])
        self.assertIn("chart1.xml", report["schema"]["issues"][0]["part"])
        self.assertNotIn("Series", json.dumps(report["schema"]))
        self.assertEqual(original, data.getvalue())

    def test_timeout_and_missing_validator_are_not_success(self):
        data = old_deck()
        with patch.object(schema, "_runtime", return_value=None):
            report = {}
            schema.attach_schema(report, data)
            self.assertEqual(report["schema"]["status"], "unavailable")
            self.assertIn("office_schema_unavailable", report["unverified"])
        with patch.object(schema, "_runtime", return_value=("/dotnet", "local.dll")), \
                patch.object(subprocess, "run", side_effect=subprocess.TimeoutExpired("dotnet", 15)):
            self.assertEqual(schema.validate_schema(data)["reason"], "validator_timeout")

    def test_upload_schema_without_pdf(self):
        with patch("utils.office_export.download_file", return_value=old_deck()), \
                patch("utils.office_export.convert_to_pdf", side_effect=RuntimeError("busy")), \
                patch.object(schema, "validate_schema", return_value={"status": "invalid", "error_count": 3}):
            report = inspect_uploaded("file", "Test.pptx", {}, "")
        self.assertEqual(report["status"], "unavailable")
        self.assertEqual(report["schema"]["status"], "invalid")
        self.assertEqual(report["warnings"][0]["error_count"], 3)

    def test_pdf_failure_keeps_independent_schema_report(self):
        with patch("utils.office_export.get_user_id", return_value="user"), \
                patch("utils.office_export.upload_file", return_value=({"url": "ok"}, {})), \
                patch("utils.office_export.convert_to_pdf", side_effect=RuntimeError("busy")), \
                patch.object(schema, "validate_schema", return_value={"status": "valid"}):
            result = json.loads(publish_office(old_deck(), "pptx", "Test", {}, "", False, "", quality_check=True))
        self.assertEqual(result["quality"]["status"], "unavailable")
        self.assertEqual(result["quality"]["schema"]["status"], "valid")
