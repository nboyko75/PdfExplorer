"""Verify files produced by the Scan dialog's format and page options."""
from contextlib import ExitStack
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import fitz
from PIL import Image
import wx

from controls import scan_form


class ScanOutputTests(unittest.TestCase):
    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        self.folder = Path(self.stack.enter_context(tempfile.TemporaryDirectory()))
        self.sources = []
        for number, size in enumerate(((20, 30), (40, 50)), start=1):
            source = self.folder / f"source_{number}.png"
            with Image.new("RGB", size, "white") as image:
                image.save(source)
            self.sources.append(str(source))
        self.stack.enter_context(patch.object(scan_form, "update_settings"))
        self.stack.enter_context(patch.object(wx, "MessageBox"))
        self.refresh = self.stack.enter_context(patch.object(scan_form, "_refresh_after_scan"))

    def scan(self, multiple_pages=True, file_type_index=1, sources=None):
        config = dict(output_path=str(self.folder / "result.jpg"),
                      multiple_pages=multiple_pages, file_type_index=file_type_index,
                      open_after=False)
        with patch.object(scan_form, "_show_scan_dialog", return_value=config), \
                patch.object(scan_form, "_acquire_scanned_image_files",
                             return_value=self.sources if sources is None else sources):
            scan_form.on_scan_form(None)

    def test_multiple_jpegs_preserve_every_page_in_order(self):
        self.scan()
        for number, size in enumerate(((20, 30), (40, 50)), start=1):
            with Image.open(self.folder / f"result_{number}.jpg") as image:
                self.assertEqual(image.format, "JPEG")
                self.assertEqual(image.size, size)
        self.assertFalse((self.folder / "result.jpg").exists())
        self.refresh.assert_called_once_with(None, str(self.folder / "result_1.jpg"))

    def test_one_page_is_numbered_when_several_pages_is_checked(self):
        self.scan(sources=self.sources[:1])
        self.assertTrue((self.folder / "result_1.jpg").is_file())
        self.assertFalse((self.folder / "result.jpg").exists())

    def test_single_page_option_keeps_original_filename(self):
        self.scan(multiple_pages=False, sources=self.sources[:1])
        self.assertTrue((self.folder / "result.jpg").is_file())
        self.assertFalse((self.folder / "result_1.jpg").exists())

    def test_pdf_keeps_all_pages_in_one_file(self):
        self.scan(file_type_index=0)
        with fitz.open(self.folder / "result.pdf") as document:
            self.assertEqual(len(document), 2)

    def test_cancelling_later_conflict_saves_no_pages(self):
        existing = self.folder / "result_2.jpg"
        existing.write_bytes(b"existing output")
        with patch.object(wx, "MessageDialog") as dialog:
            dialog.return_value.ShowModal.return_value = wx.ID_CANCEL
            self.scan()
        self.assertFalse((self.folder / "result_1.jpg").exists())
        self.assertEqual(existing.read_bytes(), b"existing output")
        self.refresh.assert_not_called()


if __name__ == "__main__":
    unittest.main()
