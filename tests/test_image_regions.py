"""Regression tests for figure crops, proportional sizing, and PDF bounds."""
from pathlib import Path
import sys
import tempfile
import unittest

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.shared import Pt
from PIL import Image, ImageDraw

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))

from extract_pdf_regions import (Box, PageRaster, detect_regions,
                                 painted_graphic, split_oversize)
from inspect_pdf import check_image_bounds
from native_word_layout import add_fitted_picture, fit_picture_size


class RegionTests(unittest.TestCase):
    def setUp(self):
        # Two independent large diagrams with wide white margins and a safe gap.
        image = Image.new("RGB", (400, 650), "white")
        draw = ImageDraw.Draw(image)
        draw.rectangle((80, 40, 320, 190), outline="black", width=3)
        draw.rectangle((70, 390, 330, 540), outline="blue", width=3)
        self.raster = PageRaster(image, (400, 650), 245)
        self.crop = self.raster.to_pixels(Box(0, 0, 400, 650))

    def split(self, protected):
        return split_oversize(self.raster, self.crop, protected,
                              max_height=300, block_height=220, min_scale=.75,
                              min_gap=7, padding=2)

    def test_split_at_white_gap_and_trim_margins(self):
        pieces = self.split([Box(80, 40, 321, 191), Box(70, 390, 331, 541)])
        self.assertEqual(2, len(pieces))
        self.assertLess(pieces[0].bottom, pieces[1].top)
        self.assertEqual((78, 38, 323, 193), pieces[0].pixels())
        self.assertEqual((68, 388, 333, 543), pieces[1].pixels())

    def test_never_cut_an_indivisible_source_object(self):
        pieces = self.split([Box(50, 20, 350, 600)])
        self.assertEqual(1, len(pieces))
        box = self.raster.to_points(pieces[0])
        _, _, scale = fit_picture_size((box.width, box.height), 350, 300)
        self.assertLess(scale, .75)

    def test_white_mask_does_not_count_as_graphic(self):
        self.assertFalse(painted_graphic({"stroke": False, "fill": True,
                                         "non_stroking_color": 1.0}))
        self.assertFalse(painted_graphic({"stroke": True, "fill": False,
                                         "stroking_color": (1.0, 1.0, 1.0)}))
        self.assertTrue(painted_graphic({"stroke": True, "fill": False,
                                        "stroking_color": (0.0, 0.0, 0.0)}))

    def test_same_baseline_fragments_stay_together(self):
        lines = [
            {"box": Box(40, 100, 160, 112), "formula": False, "text": "Parameter R"},
            {"box": Box(162, 104, 167, 112), "formula": True, "text": "1"},
            {"box": Box(167, 100, 230, 112), "formula": True, "text": "=200k"},
            {"box": Box(40, 130, 250, 143), "formula": False, "text": "Ordinary text"},
        ]
        boxes = detect_regions(lines, [], Box(20, 20, 380, 600))
        self.assertEqual(1, len(boxes))
        self.assertTrue(boxes[0].contains(lines[0]["box"]))
        self.assertIsNone(boxes[0].intersect(lines[-1]["box"]))


class WordImageTests(unittest.TestCase):
    def test_fit_preserves_ratio_and_never_upscales(self):
        self.assertEqual((200, 100, 1.0), fit_picture_size((200, 100), 415, 600))
        self.assertEqual((200, 300, .5), fit_picture_size((400, 600), 400, 300))

    def test_overflow_moves_to_next_page_and_uses_natural_line_height(self):
        with tempfile.TemporaryDirectory() as folder:
            png = Path(folder) / "figure.png"
            Image.new("RGB", (800, 400), "white").save(png)
            doc = Document()
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = Pt(12)
            shape = add_fitted_picture(p, png, (400, 200), max_width=380,
                                       max_height=600, remaining_height=100)
            self.assertTrue(p.paragraph_format.page_break_before)
            self.assertEqual(WD_LINE_SPACING.SINGLE, p.paragraph_format.line_spacing_rule)
            self.assertAlmostEqual(shape.width.pt, 380)
            self.assertAlmostEqual(shape.height.pt, 190)
            with self.assertRaises(ValueError):
                add_fitted_picture(doc.add_paragraph(), png, (400, 600),
                                   max_width=400, max_height=200)


class BoundsTests(unittest.TestCase):
    def test_rendered_image_outside_body_is_reported(self):
        result = {"pages": [
            {"page": 1, "width": 595, "height": 842, "images": [{"bbox": [20, 10, 80, 70]}]},
            {"page": 2, "width": 595, "height": 842, "images": [
                {"bbox": [90, 100, 500, 600]},
                {"bbox": [90, -12, 500, 256]},
                {"bbox": [90, 100, 511, 765]},
            ]},
        ]}
        report = check_image_bounds(result, {"skip_pages": [1], "default": [90, 72, 510, 757]})
        self.assertEqual(3, report["checked_images"])
        self.assertEqual([2, 3], [v["image"] for v in report["violations"]])


if __name__ == "__main__":
    unittest.main()
