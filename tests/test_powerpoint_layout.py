from io import BytesIO
import shutil
import unittest
from unittest.mock import patch
from typing import get_args

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from tools import powerpoint_tool as tool
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.powerpoint_data import paginate
from utils.powerpoint_layout import plan
from utils.powerpoint_models import PowerPointLayout, Slide


CHART = {"categories": ["Jan", "Feb", "Mär"], "series": [{"name": "Kaffee", "values": [10, 25, 30]}]}
ITEMS = [{"label": label, "text": detail} for label, detail in [
    ("Mahlen", "Die Bohnen direkt vor der Zubereitung mahlen."),
    ("Aufgießen", "Das Wasser langsam und gleichmäßig eingießen."),
    ("Servieren", "Die Tasse kurz vorwärmen.")]]
PICTURE = {"id": "test", "fit": "cover"}


def sample(name):
    data = {"title": "Kaffee zu Hause"}
    if name in ("hero", "centered", "divider"):
        data.update(kind="section", subtitle="Vom Mahlen bis zur ersten Tasse")
    elif name in ("statement", "prose", "editorial", "columns"):
        data.update(text="Wir mahlen die Bohnen vor dem Aufbrühen.\nSo bleibt das Aroma länger erhalten.")
    elif name in ("list", "list_columns"):
        data.update(bullets=["Bohnen abwiegen", "Wasser aufkochen", "Kaffee mahlen", "Filter befüllen"])
    elif name in ("product", "split", "image", "panorama"):
        data.update(image=PICTURE, text="Die neue Mühle" if name in ("split", "product") else "")
    elif name in ("gallery", "image_strip", "feature"):
        data.update(images=[PICTURE]*3)
    elif name in ("data_story", "data_band", "chart"):
        data.update(chart=CHART, text="Der Absatz hat sich verdreifacht." if name != "chart" else "")
    elif name == "table":
        data.update(table={"headers": ["Kaffee", "Preis"], "rows": [["Hausmarke", "15 €"]]})
    elif name in ("kpi", "big_number", "dashboard"):
        data.update(kind="kpi", items=[{"label": "Pakete", "value": "30"}] * (1 if name == "big_number" else 3),
                    chart=CHART if name == "dashboard" else None)
    else:
        kind = {"before_after": "comparison", "index": "agenda", "brief": "summary", "bento": "summary",
                "steps": "process"}.get(name, name)
        data.update(kind=kind, items=(ITEMS*2)[:{"comparison": 2, "swot": 4}.get(kind, 3)])
    return Slide(**data, composition=name)


def render(slides, **options):
    img = BytesIO()
    Image.new("RGB", (240, 160), "teal").save(img, "PNG")
    img.seek(0)
    with patch.object(tool, "download_file", return_value=img), \
            patch.object(tool, "publish_office", side_effect=lambda src, *a, **k: src):
        result = tool.generate_powerpoint(slides, "Test", {"headers": "Bearer test"}, "", False, "",
                                          layout=PowerPointLayout(**options))
    if isinstance(result, str):
        raise ValueError(result)
    return result


class AdaptiveLayoutTests(unittest.TestCase):
    def test_compositions(self):
        names = get_args(Slide.model_fields["composition"].annotation)[1:]
        self.assertGreaterEqual(len(names), 25)
        source = render([sample(name) for name in names], footer="Team", slide_numbers=True)
        deck = Presentation(source)
        self.assertEqual(len(deck.slides), len(names))
        for name, slide in zip(names, deck.slides):
            with self.subTest(name=name):
                self.assertEqual(slide._element.cSld.get("name"), "GenFiles "+name)
                for shape in slide.shapes:
                    self.assertGreaterEqual(min(shape.left, shape.top), 0)
                    self.assertLessEqual(shape.left + shape.width, deck.slide_width)
                    self.assertLessEqual(shape.top + shape.height, deck.slide_height)
        if shutil.which("soffice") and shutil.which("pdftotext"):
            report, _ = inspect_pdf(convert_to_pdf(source, "pptx"), source, "pptx")
            self.assertEqual(report["page_count"], len(names))
            self.assertEqual(report["pages_checked"], len(names))
            self.assertEqual(report["warnings"], [])

    def test_visual_size_and_side(self):
        spec = Slide(title="Text", image=PICTURE, text="Beschreibung")
        portrait = plan(spec, ratio=.65)
        landscape = plan(spec, portrait, 1.8)
        self.assertGreater(portrait.text_width, landscape.text_width)
        self.assertEqual((portrait.name, landscape.name), ("product", "split"))
        self.assertNotEqual(portrait.side, landscape.side)
        explicit = Slide(title="Text", image=PICTURE, text="Beschreibung", visual_side="right")
        self.assertEqual(plan(explicit, portrait).side, "right")
        repeated = Slide(title="A", text="B")
        self.assertEqual(plan(repeated).name, "statement")
        self.assertEqual(plan(repeated, plan(repeated)).name, "editorial")
        self.assertEqual(plan(repeated, plan(repeated, plan(repeated))).name, "statement")

    def test_split_without_losing_content(self):
        for value in ["Wasser und Kaffee. "*60, "長"*1150, "X"*1180]:
            spec = Slide(title="Rezept", text=value, notes="Nur einmal", chart=CHART)
            parts = paginate([spec], PowerPointLayout())
            self.assertGreater(len(parts), 1)
            self.assertEqual("".join("".join(p.text for p in parts).split()), "".join(value.split()))
            self.assertEqual(sum(bool(p.chart) for p in parts), 1)
            self.assertEqual(sum(bool(p.notes) for p in parts), 1)
            self.assertEqual(len(Presentation(render([spec])).slides), len(parts))

    def test_dense_items_and_bullets(self):
        dense = Slide(title="Ablauf", kind="process", items=[{"label": str(i), "text": "B"*123} for i in range(6)])
        parts = paginate([dense], PowerPointLayout())
        self.assertEqual([len(s.items) for s in parts], [3, 3])
        self.assertEqual([i for p in parts for i in p.items], dense.items)
        bullets = Slide(title="A", bullets=["Punkt "+str(i) for i in range(13)])
        deck = Presentation(render([bullets]))
        self.assertEqual(len(deck.slides), 3)
        texts = [p.text for s in deck.slides for obj in s.shapes if obj.has_text_frame
                 for p in obj.text_frame.paragraphs if p.text.startswith("Punkt")]
        self.assertEqual(texts, bullets.bullets)

    def test_table_and_text_continuations(self):
        rows = [[str(i), i] for i in range(17)]
        spec = Slide(title="A", text="Mehr Informationen. "*55, notes="test",
                     table={"headers": ["Ort", "Menge"], "rows": rows})
        parts = paginate([spec], PowerPointLayout())
        self.assertEqual([r for p in parts if p.table for r in p.table.rows], rows)
        self.assertEqual(sum(bool(p.notes) for p in parts), 1)
        self.assertEqual(" ".join([parts[0].text] + [p.text for p in parts if not p.table]).strip(), spec.text.strip())
        deck = Presentation(render([spec]))
        self.assertEqual(len(deck.slides), len(parts))
        widths = {o.width for s in deck.slides for o in s.shapes if o.has_table}
        self.assertEqual(len(widths), 1)

    def test_title_and_legacy_mode(self):
        spec = Slide(title="Ein langer Titel\nund Anlagen\nmit mehreren Zeilen\nfür den Bericht")
        slide = Presentation(render([spec])).slides[0]
        self.assertLess(slide.shapes.title.text_frame.paragraphs[0].font.size.pt, 50)
        classic = Presentation(render([spec], adaptive=False)).slides[0]
        self.assertEqual(classic.shapes.title.left, Inches(.6))
        self.assertEqual(classic.shapes.title.text_frame.paragraphs[0].font.size.pt, 50)

    def test_incompatible_requests(self):
        with self.assertRaisesRegex(ValueError, "compatible composition"):
            render([Slide(title="A", text="B", composition="table")])
        with self.assertRaisesRegex(ValueError, "adaptive layout"):
            render([sample("dashboard")], adaptive=False)
        with patch.object(tool, "load_powerpoint_template", return_value=Presentation()):
            with self.assertRaisesRegex(ValueError, "without a template"):
                render([sample("dashboard")], template_name="Template.pptx")
        with self.assertRaisesRegex(ValueError, "100 slides"):
            paginate([Slide(title="A", bullets=["X"*1000]*20)]*6, PowerPointLayout())
