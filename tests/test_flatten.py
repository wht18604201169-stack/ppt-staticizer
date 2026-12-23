import tempfile
import unittest
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

from flatten_ppt import convert

class FlattenTests(unittest.TestCase):
    def test_pdf_and_protection(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            source = root / "sample.pdf"
            pages = [Image.new("RGB", (720, 405), "white") for _ in range(3)]
            for n, page in enumerate(pages):
                ImageDraw.Draw(page).text((50, 50), f"Example slide {n+1}", fill="black")
            pages[0].save(source, save_all=True, append_images=pages[1:], resolution=72)
            before = source.read_bytes()
            out = root / "static.pptx"
            convert(source, out, dpi=144)
            deck = Presentation(out)
            self.assertEqual(len(deck.slides), 3)
            self.assertEqual((deck.slide_width, deck.slide_height), (Inches(10), Inches(5.625)))
            for slide in deck.slides:
                self.assertEqual(len(slide.shapes), 1)
                self.assertEqual(slide.shapes[0].shape_type, MSO_SHAPE_TYPE.PICTURE)
            self.assertEqual(before, source.read_bytes())
            with self.assertRaises(FileExistsError):
                convert(source, out)
            with self.assertRaises(ValueError):
                convert(out, out, overwrite=True)

if __name__ == "__main__":
    unittest.main()
