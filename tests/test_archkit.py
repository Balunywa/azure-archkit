import contextlib
import io
from pathlib import Path
import tempfile
import unittest

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches

from archkit import Deck
from examples.azure_web_app import build_deck


class DrawingTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.deck = Deck("Test footer", icons=self.root)
        self.sheet = self.deck.sheet("Azure", "Title", "Subtitle", "Step notes")

    def save(self, deck=None, name="test.pptx"):
        path = self.root / name
        with contextlib.redirect_stdout(io.StringIO()):
            problems = (deck or self.deck).save(path)
        return problems, Presentation(path)

    def test_round_trip_keeps_editable_shapes_notes_and_arrowheads(self):
        Image.new("RGB", (20, 20), "blue").save(self.root / "service.png")
        self.sheet.box("sub", "subscription", 1, 1.5, 11, 4.5, title="Subscription")
        self.sheet.node("a", "service", 3, 3, "Application")
        self.sheet.node("b", "service", 9, 3, "Database")
        self.sheet.flow("a", "b", label="Data", n=1, both=True)
        problems, prs = self.save()
        self.assertEqual(problems, [])
        self.assertEqual(prs.slide_width, Inches(13.333))
        self.assertEqual(prs.slide_height, Inches(7.5))
        slide = prs.slides[0]
        self.assertIn("Step notes", slide.notes_slide.notes_text_frame.text)
        self.assertEqual(sum(s.shape_type == MSO_SHAPE_TYPE.PICTURE for s in slide.shapes), 2)
        wire = next(s for s in slide.shapes if s.name == "a to b")
        self.assertIsNotNone(wire._element.find(".//" + qn("a:headEnd")))
        self.assertIsNotNone(wire._element.find(".//" + qn("a:tailEnd")))
        self.assertTrue(any(s.name == "Step 1" for s in slide.shapes))
        picture = next(s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE)
        self.assertEqual(picture._element.nvPicPr.cNvPr.get("descr"), "Application")
        self.assertTrue(any(s.has_text_frame and s.text == "Application" for s in slide.shapes))

    def test_repeated_save_replaces_slides_and_diagnostics(self):
        self.sheet.node("a", "missing", 3, 3, "Service")
        self.save()
        missing = list(self.sheet.missing)
        problems, prs = self.save(name="again.pptx")
        self.assertEqual(len(prs.slides), 1)
        self.assertEqual(self.sheet.missing, missing)
        self.assertEqual(problems, [])
        self.sheet.node("b", "missing", 3, 3, "Other")
        problems, prs = self.save()
        self.assertIn("slide 1: a overlaps b", problems)
        self.assertEqual(len(prs.slides), 1)

    def test_routing_is_orthogonal_for_independent_shifts(self):
        self.sheet.node("a", "x", 3, 3, "A")
        self.sheet.node("b", "x", 9, 3, "B")
        for kwargs in ({}, {"shift": (0.1, -0.1)}, {"turn_y": 5},
                       {"turn_x": 6}, {"via": [(5, 3), (5, 5), (9, 5)]}):
            with self.subTest(kwargs=kwargs):
                self.sheet.flow("a", "b", **kwargs)
                pts = self.sheet.route(self.sheet.flows[-1])
                self.assertTrue(all(abs(p[0] - q[0]) < 1e-8 or abs(p[1] - q[1]) < 1e-8
                                    for p, q in zip(pts, pts[1:])))

    def test_vertical_port_clears_multiline_label(self):
        self.sheet.node("a", "x", 3, 2, ["Long", "Name"], caption="Caption")
        self.sheet.node("b", "x", 3, 5, "B")
        self.sheet.flow("a", "b")
        start, end = self.sheet.route(self.sheet.flows[0])
        self.assertGreater(start[1], self.sheet.bounds("a")[3])
        self.assertLess(end[1], self.sheet.bounds("b")[1])

    def test_optional_flow_and_optional_container_have_distinct_legend_symbols(self):
        self.sheet.node("a", "x", 3, 3, "A")
        self.sheet.node("b", "x", 9, 3, "B", optional=True)
        self.sheet.flow("a", "b", kind="optional")
        problems, prs = self.save()
        self.assertEqual(problems, [])
        slide = prs.slides[0]
        captions = [s.text for s in slide.shapes if s.has_text_frame]
        self.assertEqual(captions.count("Optional"), 1)
        self.assertEqual(captions.count("Optional, control or diagnostic"), 1)
        # The optional enclosure and its legend symbol must both be shapes,
        # rather than accidentally rendering the container legend as an arrow.
        boxes = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE]
        self.assertTrue(any(s.width == Inches(0.2) and s.height == Inches(0.13) for s in boxes))

    def test_multiple_sheets_keep_their_order_across_saves(self):
        self.deck.sheet("Azure", "Second", "Other view", "Second notes")
        for name in ("first.pptx", "second.pptx"):
            problems, prs = self.save(name=name)
            self.assertEqual(problems, [])
            self.assertEqual([s.shapes.title.text for s in prs.slides], ["Title", "Second"])
            self.assertIn("Second notes", prs.slides[1].notes_slide.notes_text_frame.text)

    def test_invalid_input_is_explicit(self):
        self.sheet.node("a", "x", 3, 3, "A")
        with self.assertRaisesRegex(ValueError, "Duplicate"):
            self.sheet.box("a", "zone", 1, 1, 5, 5)
        for kwargs in ({"style": "unknown", "w": 1}, {"style": "zone", "w": 0},
                       {"style": "zone", "w": float("nan")}):
            with self.subTest(kwargs=kwargs), self.assertRaises(ValueError):
                self.sheet.box("bad", x=1, y=1, h=1, **kwargs)
        for kwargs in ({"shift": 0.13}, {"via": []}, {"turn_x": 4, "turn_y": 5},
                       {"via": [(4, 3)], "shift": 0.1}):
            with self.subTest(kwargs=kwargs), self.assertRaises(ValueError):
                self.sheet.flow("a", "b", **kwargs)
        self.sheet.flow("a", "unknown")
        with self.assertRaisesRegex(ValueError, "Unknown flow endpoint"):
            self.save()
        self.assertFalse((self.root / "test.pptx").exists())

    def test_layout_reports_obstruction_out_of_bounds_and_small_text(self):
        self.sheet.node("a", "x", 2, 3, "A")
        self.sheet.node("b", "x", 10, 3, "B")
        self.sheet.node("blocker", "x", 6, 3, "Blocker")
        self.sheet.node("outside", "x", 0, 0, "Outside")
        self.sheet.flow("a", "b")
        self.sheet.step(4, 20, 20)
        problems, _ = self.save()
        self.assertTrue(any("runs through blocker" in p for p in problems))
        self.assertTrue(any("outside leaves" in p for p in problems))
        self.assertTrue(any("step 4 leaves" in p for p in problems))
        self.sheet.fs = 7
        problems, _ = self.save()
        self.assertTrue(any("text below 8 pt" in p for p in problems))

    def test_azure_example_has_clean_geometry_and_reports_missing_icons(self):
        deck = build_deck(self.root)
        problems, prs = self.save(deck)
        self.assertEqual(problems, [])
        self.assertEqual(deck.sheets[0].crossed, [])
        self.assertEqual(len(deck.sheets[0].missing), 6)
        self.assertEqual(len(prs.slides), 1)
        self.assertTrue(any(s.name == "ICON NEEDED: Users" for s in prs.slides[0].shapes))


if __name__ == "__main__":
    unittest.main()
