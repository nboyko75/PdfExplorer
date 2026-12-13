import tempfile
import unittest
from pathlib import Path

import fitz
from PIL import Image

from file_operations.pdf_utils import export_image_to_pdf


class ImagePdfExportTests(unittest.TestCase):
    def test_image_formats_export_without_changing_source(self):
        with tempfile.TemporaryDirectory() as folder:
            for extension in ('png', 'jpg', 'bmp', 'webp', 'ico'):
                with self.subTest(extension=extension):
                    source = Path(folder, 'image.' + extension)
                    target = Path(folder, 'export.pdf')
                    with Image.new('RGB', (64, 64), 'red') as image:
                        image.save(source)
                    original = source.read_bytes()
                    export_image_to_pdf(str(source), str(target))
                    with fitz.open(target) as document:
                        self.assertEqual(len(document), 1)
                        self.assertEqual(document[0].get_images()[0][2:4], (64, 64))
                    self.assertEqual(source.read_bytes(), original)

    def test_all_tiff_pages_keep_dimensions(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder, 'image.tiff')
            target = Path(folder, 'export.pdf')
            with Image.new('RGB', (600, 900), 'red') as first, Image.new('RGB', (900, 600), 'blue') as second:
                first.save(source, save_all=True, append_images=[second], dpi=(300, 300))
            export_image_to_pdf(str(source), str(target))
            with fitz.open(target) as document:
                self.assertEqual(len(document), 2)
                self.assertAlmostEqual(document[0].rect.width, 144, delta=1)
                self.assertAlmostEqual(document[1].rect.width, 216, delta=1)

    def test_rejects_overwriting_source(self):
        with tempfile.TemporaryDirectory() as folder:
            source = str(Path(folder, 'image.png'))
            with Image.new('RGB', (10, 10)) as image:
                image.save(source)
            with self.assertRaises(ValueError):
                export_image_to_pdf(source, source)
