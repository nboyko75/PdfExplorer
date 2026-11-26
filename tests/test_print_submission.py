"""Verify submission and failures without sending anything to a physical printer."""
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

import fitz
from PIL import ImageWin

from controls import print_form


class PrintSubmissionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "document.pdf"
        with fitz.open() as document:
            for color in ((1, 0, 0), (0, 0, 1)):
                page = document.new_page(width=72, height=144)
                page.draw_rect(page.rect, color=color, fill=color)
            document.save(self.path)
        self.printer = Mock()
        self.mode = SimpleNamespace(Copies=7, Fields=0, Orientation=2, PaperSize=9, Duplex=1)
        self.printer.GetPrinter.return_value = {"pDevMode": self.mode}
        constants = print_form.win32con
        self.printer.DocumentProperties.return_value = constants.IDOK
        self.printer.GetDeviceCaps.side_effect = lambda dc, cap: {
            constants.HORZRES: 600, constants.VERTRES: 900,
            constants.LOGPIXELSX: 300, constants.LOGPIXELSY: 300,
        }[cap]
        self.gui = Mock()
        self.gui.CreateDC.return_value = 123
        self.colors = []
        self.dib = Mock()

        def capture_bitmap(bitmap):
            self.colors.append(bitmap.getpixel((bitmap.width // 2, bitmap.height // 2)))
            return self.dib

        self.addCleanup(patch.stopall)
        patch.object(print_form, "win32print", self.printer).start()
        patch.object(print_form, "win32gui", self.gui).start()
        patch.object(ImageWin, "Dib", side_effect=capture_bitmap).start()
        self.shell = patch.object(print_form.os, "startfile").start()

    def test_pdf_submits_collated_copies_to_selected_printer(self):
        result = print_form._print_with_selected_printer(str(self.path), "Selected printer", copies=2)
        self.assertEqual(result, "Selected printer")
        self.gui.CreateDC.assert_called_once_with("WINSPOOL", "Selected printer", self.mode)
        self.assertEqual(self.mode.Copies, 1)
        self.assertEqual(self.mode.Orientation, print_form.win32con.DMORIENT_PORTRAIT)
        self.gui.ResetDC.assert_not_called()
        self.assertEqual(self.colors, [(255, 0, 0), (0, 0, 255)] * 2)
        self.printer.StartDoc.assert_called_once_with(123, ("document.pdf", None, None, 0))
        self.assertEqual(self.printer.StartPage.call_count, 4)
        self.assertEqual(self.printer.EndPage.call_count, 4)
        self.dib.draw.assert_called_with(123, (150, 150, 450, 750))
        self.printer.EndDoc.assert_called_once_with(123)
        self.printer.AbortDoc.assert_not_called()
        self.gui.DeleteDC.assert_called_once_with(123)
        self.printer.SetDefaultPrinter.assert_not_called()
        self.printer.SetPrinter.assert_not_called()
        self.shell.assert_not_called()

    def create_orientation_pdf(self, pages):
        with fitz.open() as document:
            for width, height, rotation, crop in pages:
                page = document.new_page(width=width, height=height)
                if crop is not None:
                    page.set_cropbox(fitz.Rect(crop))
                page.set_rotation(rotation)
            document.save(self.path)

    def track_print_layout(self):
        constants = print_form.win32con
        self.active_orientation = None
        self.page_orientations = []

        def configure_dc(*args):
            # A reset must occur outside StartPage/EndPage, even across copies.
            self.assertEqual(self.printer.StartPage.call_count, self.printer.EndPage.call_count)
            self.active_orientation = self.mode.Orientation
            return 123

        def device_caps(dc, cap):
            self.assertEqual(dc, 123)
            landscape = self.active_orientation == constants.DMORIENT_LANDSCAPE
            return {
                constants.HORZRES: 900 if landscape else 600,
                constants.VERTRES: 600 if landscape else 900,
                constants.LOGPIXELSX: 300, constants.LOGPIXELSY: 300,
            }[cap]

        self.gui.CreateDC.side_effect = configure_dc
        self.gui.ResetDC.side_effect = configure_dc
        self.printer.GetDeviceCaps.side_effect = device_caps
        self.printer.StartPage.side_effect = lambda dc: self.page_orientations.append(self.active_orientation)

    def test_orientation_matches_visible_pdf_page(self):
        cases = [
            ((72, 144, 0, None), 1),
            ((144, 72, 0, None), 2),
            ((72, 144, 90, None), 2),
            ((72, 144, 180, None), 1),
            ((72, 144, 270, None), 2),
            ((144, 72, 90, None), 1),
            ((144, 72, 270, None), 1),
            ((144, 144, 0, None), 1),
            ((144, 72, 0, (0, 0, 36, 72)), 1),
            ((144, 72, 90, (0, 0, 36, 72)), 2),
        ]
        for page, expected in cases:
            with self.subTest(page=page):
                self.create_orientation_pdf([page])
                self.track_print_layout()
                print_form._print_pdf_document(str(self.path), "Selected printer")
                self.assertEqual(self.page_orientations, [expected])
                self.assertEqual(self.mode.PaperSize, 9)
                self.assertEqual(self.mode.Duplex, 1)
                self.assertTrue(self.mode.Fields & print_form.win32con.DM_ORIENTATION)
        self.gui.ResetDC.assert_not_called()
        self.printer.SetPrinter.assert_not_called()

    def test_mixed_orientations_refresh_printable_area_and_preserve_copies(self):
        self.create_orientation_pdf([(72, 144, 0, None), (72, 144, 90, None), (144, 72, 0, None)])
        self.track_print_layout()
        print_form._print_pdf_document(str(self.path), "Selected printer", copies=2)
        self.assertEqual(self.page_orientations, [1, 2, 2, 1, 2, 2])
        self.assertEqual(self.gui.ResetDC.call_count, 3)
        self.assertEqual([call.args[1] for call in self.dib.draw.call_args_list],
                         [(150, 150, 450, 750), (150, 150, 750, 450), (150, 150, 750, 450)] * 2)
        self.printer.StartDoc.assert_called_once()
        self.printer.EndDoc.assert_called_once_with(123)
        self.gui.DeleteDC.assert_called_once_with(123)
        self.printer.SetPrinter.assert_not_called()

    def test_selected_pages_determine_initial_orientation_and_order(self):
        self.create_orientation_pdf([(72, 144, 0, None), (144, 72, 0, None)])
        self.track_print_layout()
        with patch.object(print_form, "_get_print_temp_directory", return_value=self.temp.name):
            print_form._print_with_selected_printer(str(self.path), "Selected printer", page_numbers=[1, 0])
        self.assertEqual(self.page_orientations, [2, 1])
        self.gui.ResetDC.assert_called_once_with(123, self.mode)

    def test_orientation_rejected_by_driver_does_not_submit(self):
        def reject_orientation(*args):
            self.mode.Orientation = print_form.win32con.DMORIENT_LANDSCAPE
            return print_form.win32con.IDOK

        self.printer.DocumentProperties.side_effect = reject_orientation
        with self.assertRaises(RuntimeError):
            print_form._print_pdf_document(str(self.path), "Selected printer")
        self.printer.StartDoc.assert_not_called()
        self.gui.CreateDC.assert_not_called()
        self.printer.ClosePrinter.assert_called_once()

    def test_orientation_change_failure_aborts_job_and_releases_handles(self):
        self.create_orientation_pdf([(72, 144, 0, None), (144, 72, 0, None)])
        self.track_print_layout()
        self.gui.ResetDC.side_effect = OSError("orientation change failed")
        with self.assertRaisesRegex(OSError, "orientation change failed"):
            print_form._print_pdf_document(str(self.path), "Selected printer")
        self.assertEqual(self.page_orientations, [1])
        self.printer.AbortDoc.assert_called_once_with(123)
        self.printer.EndDoc.assert_not_called()
        self.gui.DeleteDC.assert_called_once_with(123)
        self.printer.ClosePrinter.assert_called_once()

    def test_failed_submission_or_rendering_never_reports_success(self):
        for method in ("StartDoc", "StartPage", "EndPage", "EndDoc"):
            with self.subTest(method=method):
                self.printer.reset_mock(side_effect=False)
                self.gui.reset_mock()
                failing = getattr(self.printer, method)
                failing.side_effect = OSError("spooler failed")
                try:
                    with self.assertRaisesRegex(OSError, "spooler failed"):
                        print_form._print_with_selected_printer(str(self.path), "Selected printer")
                    self.gui.DeleteDC.assert_called_once_with(123)
                    if method == "StartDoc":
                        self.printer.AbortDoc.assert_not_called()
                    else:
                        self.printer.AbortDoc.assert_called_once_with(123)
                    self.shell.assert_not_called()
                finally:
                    failing.side_effect = None

    def test_drawing_failure_aborts_job(self):
        self.dib.draw.side_effect = OSError("render failed")
        with self.assertRaisesRegex(OSError, "render failed"):
            print_form._print_pdf_document(str(self.path), "Selected printer")
        self.printer.AbortDoc.assert_called_once_with(123)
        self.printer.EndDoc.assert_not_called()
        self.gui.DeleteDC.assert_called_once_with(123)

    def test_driver_failure_closes_printer_without_submitting(self):
        self.gui.CreateDC.side_effect = OSError("driver unavailable")
        with self.assertRaisesRegex(OSError, "driver unavailable"):
            print_form._print_pdf_document(str(self.path), "Selected printer")
        self.printer.ClosePrinter.assert_called_once_with(self.printer.OpenPrinter.return_value)
        self.printer.StartDoc.assert_not_called()

    def test_other_file_types_pass_selected_printer_to_shell(self):
        from win32com.shell import shell, shellcon

        path = self.path.with_suffix(".txt")
        path.touch()
        with patch.object(shell, "ShellExecuteEx") as execute:
            print_form._print_with_selected_printer(str(path), "Selected printer")
            execute.assert_called_once_with(
                fMask=shellcon.SEE_MASK_FLAG_DDEWAIT | 0x02000000,
                lpVerb="printto", lpFile=str(path), lpParameters='"Selected printer"',
                lpDirectory=".", nShow=print_form.win32con.SW_HIDE,
            )
        self.printer.SetDefaultPrinter.assert_not_called()

    def test_office_all_pages_and_selected_pages_use_complete_pdf_export(self):
        for suffix in (".docx", ".pptx"):
            path = self.path.with_suffix(suffix)
            path.touch()
            for selection, expected in ((None, [(255, 0, 0), (0, 0, 255)]),
                                        ([1, 0], [(0, 0, 255), (255, 0, 0)])):
                with self.subTest(suffix=suffix, selection=selection), \
                        patch.object(print_form.office_preview, "get_office_document_page_count", return_value=2), \
                        patch.object(print_form.office_preview, "convert_office_to_preview_pdf", return_value=str(self.path)) as office, \
                        patch.object(print_form, "_get_print_temp_directory", return_value=self.temp.name):
                    self.colors.clear()
                    print_form._print_with_selected_printer(str(path), "Selected printer", copies=2,
                                                            page_numbers=selection)
                    office.assert_called_once_with(str(path), max_pages=2)
                    self.assertEqual(self.colors, expected * 2)
        self.shell.assert_not_called()
        self.printer.SetDefaultPrinter.assert_not_called()

    def test_empty_selection_never_submits_a_job(self):
        with patch.object(print_form, "_get_print_temp_directory", return_value=self.temp.name):
            with self.assertRaises(ValueError):
                print_form._print_with_selected_printer(str(self.path), "Selected printer", page_numbers=[])
        self.printer.StartDoc.assert_not_called()


if __name__ == "__main__":
    unittest.main()
