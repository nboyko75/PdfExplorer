"""PDFs, images, and pinned previews remember their own visible positions."""
import importlib
import json
import os
import tempfile
import threading
import types
import unittest
from contextlib import ExitStack, nullcontext
from unittest import mock

import fitz
import wx
from preview_test_utils import wait_for_preview


class PinnedPreviewPositionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = wx.App.Get() or wx.App(False)

    def setUp(self):
        self.preview = importlib.import_module("controls.file_preview")
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        self.stack.enter_context(mock.patch.object(self.preview, "wx", wx))
        self.frame = wx.Frame(None, size=(300, 300))
        self.addCleanup(self.frame.Destroy)
        panel = wx.ScrolledWindow(self.frame, size=(240, 240))
        panel.SetScrollRate(10, 10)
        sizer = wx.BoxSizer(wx.HORIZONTAL)
        panel.SetSizer(sizer)
        self.frame.Layout()
        self.directory = self.stack.enter_context(tempfile.TemporaryDirectory())
        self.paths = [os.path.join(self.directory, name) for name in ("first.pdf", "second.pdf")]
        for path in self.paths:
            with fitz.open() as document:
                for _ in range(5):
                    document.new_page(width=200, height=300)
                document.save(path)
        self.owner = types.SimpleNamespace(
            filePreview=self.frame, pdf_pages_panel=panel, pdf_pages_sizer=sizer,
            pdf_page_panels={}, pdf_page_gaps=[], busy_cursor=nullcontext,
            preview_tabs=[{"path": path, "pinned": True} for path in self.paths],
            preview_active_tab_index=0, current_preview_path=None,
            preview_load_all_btn=mock.Mock(),
        )
        for name in ("update_preview_toolbar_visibility", "sync_pdf_page_view_mode_controls",
                     "update_page_buttons_state", "update_pdf_save_button_state", "_render_preview_tab_bar"):
            self.stack.enter_context(mock.patch.object(self.preview, name))

    def scroll_to_page(self, index):
        panel = self.owner.pdf_page_panels[index]
        scroller = self.owner.pdf_pages_panel
        point = scroller.CalcUnscrolledPosition(panel.GetPosition())
        scroller.Scroll(point.x // 10, point.y // 10)

    def test_main_event_loop_remains_available_during_slow_pdf_load(self):
        started, release = threading.Event(), threading.Event()
        render = self.preview.get_pdf_page_previews
        events = []

        def slow_render(*args, **kwargs):
            started.set()
            if not release.wait(5):
                raise RuntimeError("Test did not release PDF rendering")
            return render(*args, **kwargs)

        with mock.patch.object(self.preview, "get_pdf_page_previews", side_effect=slow_render):
            try:
                self.preview.show_file_preview(self.owner, self.paths[0])
                self.assertTrue(started.wait(5))
                self.assertFalse(self.frame.IsFrozen())
                wx.CallAfter(events.append, "main form operation")
                self.app.ProcessPendingEvents()
                self.assertEqual(events, ["main form operation"])
                self.preview.show_file_preview(self.owner, self.paths[1])
            finally:
                release.set()
                wait_for_preview(self.owner)
        self.assertEqual(self.owner.current_pdf_path, self.paths[1])
        self.assertEqual(len(self.owner.pdf_page_panels), 5)

    def test_file_switch_freezes_ui_updates_but_not_background_rendering(self):
        self.owner.preview_content_panel = self.frame
        render = self.preview.get_pdf_page_previews
        stages = []

        def check_tabs(owner):
            self.assertTrue(owner.preview_content_panel.IsFrozen())
            stages.append("tabs")

        def check_render(*args, **kwargs):
            self.assertFalse(wx.IsMainThread())
            stages.append("pages")
            return render(*args, **kwargs)

        with mock.patch.object(self.preview, "_render_preview_tab_bar", side_effect=check_tabs), \
             mock.patch.object(self.preview, "get_pdf_page_previews", side_effect=check_render):
            for path in self.paths:
                self.preview.show_file_preview(self.owner, path)
                wait_for_preview(self.owner)
                self.assertFalse(self.frame.IsFrozen())
                self.assertFalse(self.owner.pdf_pages_panel.IsFrozen())
                self.assertEqual(self.owner.current_preview_mode, "pages")
                self.assertEqual(len(self.owner.pdf_page_panels), 5)
        self.assertIn("tabs", stages)
        self.assertEqual(stages.count("pages"), 2)

    def test_round_trip_restores_each_documents_visible_page_in_both_orientations(self):
        for vertical in (False, True):
            with self.subTest(vertical=vertical):
                self.preview.show_file_preview(self.owner, None)
                wait_for_preview(self.owner)
                self.owner.preview_vertical_view = vertical
                self.preview.show_file_preview(self.owner, self.paths[0])
                wait_for_preview(self.owner)
                self.scroll_to_page(2)
                first_scroll = tuple(self.owner.pdf_pages_panel.GetViewStart())
                self.assertNotEqual(first_scroll, (0, 0))
                # Selecting the destination tab updates the index before saving.
                self.preview._select_preview_tab(self.owner, 1)
                wait_for_preview(self.owner)
                self.scroll_to_page(3)
                second_scroll = tuple(self.owner.pdf_pages_panel.GetViewStart())
                self.preview._select_preview_tab(self.owner, 0)
                wait_for_preview(self.owner)
                axis = int(vertical)
                # Fit-to-window rendering can resize pages when scrollbars
                # appear; the same page must remain at the viewport edge.
                self.assertLessEqual(abs(self.owner.pdf_page_panels[2].GetPosition()[axis]), 10)
                self.preview._select_preview_tab(self.owner, 1)
                wait_for_preview(self.owner)
                self.assertNotEqual(second_scroll, (0, 0))
                self.assertLessEqual(abs(self.owner.pdf_page_panels[3].GetPosition()[axis]), 10)

    def test_remove_defaults_to_selection_or_scrolled_page_in_both_orientations(self):
        self.owner._pdf_session_bytes = {}
        for vertical in (False, True):
            with self.subTest(vertical=vertical):
                self.preview.show_file_preview(self.owner, None)
                wait_for_preview(self.owner)
                self.owner.preview_vertical_view = vertical
                self.preview.show_file_preview(self.owner, self.paths[0])
                wait_for_preview(self.owner)
                self.scroll_to_page(2)
                for selection, expected in ((set(), [2]), ({0}, [0]), ({1, 4}, [1, 4])):
                    self.owner.selected_pdf_page_indices = selection
                    with mock.patch.object(self.preview, "_get_preview_owner_from_event", return_value=self.owner), \
                         mock.patch.object(self.preview, "_show_remove_page_dialog", return_value=None) as dialog, \
                         mock.patch.object(self.preview.wx, "MessageBox") as error:
                        self.preview.on_preview_remove_page(None, owner=self.owner)
                    error.assert_not_called()
                    dialog.assert_called_once_with(self.owner, 5, expected)

    def test_move_defaults_to_scrolled_page_regardless_of_selection(self):
        self.owner._pdf_session_bytes = {}
        for vertical in (False, True):
            with self.subTest(vertical=vertical):
                self.preview.show_file_preview(self.owner, None)
                wait_for_preview(self.owner)
                self.owner.preview_vertical_view = vertical
                self.preview.show_file_preview(self.owner, self.paths[0])
                wait_for_preview(self.owner)
                self.scroll_to_page(2)
                for selection in (set(), {0}, {1, 4}):
                    self.owner.selected_pdf_page_indices = selection
                    with mock.patch.object(self.preview, "_get_preview_owner_from_event", return_value=self.owner), \
                         mock.patch.object(self.preview, "_show_move_page_dialog", return_value=None) as dialog, \
                         mock.patch.object(self.preview.wx, "MessageBox") as error:
                        self.preview.on_preview_move_page(None)
                    error.assert_not_called()
                    dialog.assert_called_once_with(self.owner, 5, 3)

    def test_folder_selection_and_unpin_preserve_pdf_position(self):
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.scroll_to_page(2)
        self.preview.show_file_preview(self.owner, self.directory)
        wait_for_preview(self.owner)
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.assertLessEqual(abs(self.owner.pdf_page_panels[2].GetPosition().x), 10)
        self.preview._toggle_preview_tab_pin(self.owner, 0)
        self.preview.show_file_preview(self.owner, self.paths[1])
        wait_for_preview(self.owner)
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.assertLessEqual(abs(self.owner.pdf_page_panels[2].GetPosition().x), 10)

    def test_return_to_page_beyond_preview_limit_loads_that_page(self):
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.scroll_to_page(3)
        self.preview.show_file_preview(self.owner, self.paths[1])
        wait_for_preview(self.owner)
        with mock.patch.object(self.preview.pdf_utils, "_get_show_pages_limit_for_path", return_value=2):
            self.preview.show_file_preview(self.owner, self.paths[0])
            wait_for_preview(self.owner)
        self.assertEqual(len(self.owner.pdf_page_panels), 5)
        self.assertLessEqual(abs(self.owner.pdf_page_panels[3].GetPosition().x), 10)

    def test_changed_orientation_restores_saved_page(self):
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.scroll_to_page(2)
        self.preview.show_file_preview(self.owner, self.paths[1])
        wait_for_preview(self.owner)
        self.owner.preview_vertical_view = True
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.assertLessEqual(abs(self.owner.pdf_page_panels[2].GetPosition().y), 10)

    def test_refresh_saves_latest_position_instead_of_reusing_previous_visit(self):
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.scroll_to_page(1)
        self.preview.show_file_preview(self.owner, self.paths[1])
        wait_for_preview(self.owner)
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.scroll_to_page(3)
        self.preview.show_pdf_feed(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.assertLessEqual(abs(self.owner.pdf_page_panels[3].GetPosition().x), 10)

    def test_unpinned_pdfs_restore_their_own_positions_in_both_orientations(self):
        for vertical in (False, True):
            with self.subTest(vertical=vertical):
                self.preview.show_file_preview(self.owner, None)
                wait_for_preview(self.owner)
                self.owner.preview_tabs = []
                self.owner._pdf_preview_positions = {}
                self.owner.preview_vertical_view = vertical
                self.preview.show_file_preview(self.owner, self.paths[0])
                wait_for_preview(self.owner)
                self.scroll_to_page(2)
                self.preview.show_file_preview(self.owner, self.paths[1])
                wait_for_preview(self.owner)
                self.assertEqual(tuple(self.owner.pdf_pages_panel.GetViewStart()), (0, 0))
                self.scroll_to_page(3)
                self.preview.show_file_preview(self.owner, self.paths[0])
                wait_for_preview(self.owner)
                self.assertEqual(len(self.owner.preview_tabs), 1)
                self.assertLessEqual(abs(self.owner.pdf_page_panels[2].GetPosition()[int(vertical)]), 10)
                with mock.patch.object(self.preview.pdf_utils, "_get_show_pages_limit_for_path", return_value=2):
                    self.preview.show_file_preview(self.owner, self.paths[1])
                    wait_for_preview(self.owner)
                self.assertEqual(len(self.owner.pdf_page_panels), 5)
                self.assertLessEqual(abs(self.owner.pdf_page_panels[3].GetPosition()[int(vertical)]), 10)

    def test_closed_pdf_preview_restores_position_when_reopened(self):
        self.owner.preview_tabs = []
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.scroll_to_page(2)
        self.preview._close_preview_tab(self.owner, 0)
        self.preview.show_file_preview(self.owner, self.paths[0])
        wait_for_preview(self.owner)
        self.assertLessEqual(abs(self.owner.pdf_page_panels[2].GetPosition().x), 10)

    def prepare_image_previews(self):
        self.owner.preview_tabs = []
        container = wx.ScrolledWindow(self.frame, size=(240, 240))
        container.SetScrollRate(10, 10)
        self.owner.pdf_preview_container = container
        self.owner.pdf_preview = wx.StaticBitmap(container)
        self.owner.preview_text = wx.TextCtrl(self.frame)
        paths = [os.path.join(self.directory, name) for name in ("first.png", "second.png")]
        for path in paths:
            self.assertTrue(wx.Image(600, 600).SaveFile(path, wx.BITMAP_TYPE_PNG))
        return paths

    def zoom_image(self, steps):
        with mock.patch.object(self.preview, "_get_preview_owner_from_event", return_value=self.owner):
            for _ in range(steps):
                self.preview.on_preview_zoom_in(None)

    def test_unpinned_images_restore_independent_zoom_and_scroll(self):
        first, second = self.prepare_image_previews()
        self.preview.show_file_preview(self.owner, first)
        wait_for_preview(self.owner)
        self.zoom_image(4)
        self.owner.pdf_preview_container.Scroll(7, 9)
        first_scroll = tuple(self.owner.pdf_preview_container.GetViewStart())
        self.assertNotEqual(first_scroll, (0, 0))

        self.preview.show_file_preview(self.owner, second)
        wait_for_preview(self.owner)
        self.assertEqual(self.owner.current_image_zoom, 1.0)
        self.zoom_image(2)
        self.owner.pdf_preview_container.Scroll(3, 4)
        second_scroll = tuple(self.owner.pdf_preview_container.GetViewStart())

        self.preview.show_file_preview(self.owner, first)
        wait_for_preview(self.owner)
        self.assertEqual(len(self.owner.preview_tabs), 1)
        self.assertEqual(self.owner.current_image_zoom, 1.25 ** 4)
        self.assertEqual(tuple(self.owner.pdf_preview_container.GetViewStart()), first_scroll)
        self.preview.show_file_preview(self.owner, second)
        wait_for_preview(self.owner)
        self.assertEqual(self.owner.current_image_zoom, 1.25 ** 2)
        self.assertEqual(tuple(self.owner.pdf_preview_container.GetViewStart()), second_scroll)

    def test_image_zoom_survives_refresh_folder_selection_unpin_and_close(self):
        first, second = self.prepare_image_previews()
        self.preview.show_file_preview(self.owner, first)
        wait_for_preview(self.owner)
        self.preview._toggle_preview_tab_pin(self.owner, 0)
        self.zoom_image(3)
        self.preview.show_file_preview(self.owner, first, force_refresh=True)
        wait_for_preview(self.owner)
        self.assertEqual(self.owner.current_image_zoom, 1.25 ** 3)
        self.preview.show_file_preview(self.owner, self.directory)
        wait_for_preview(self.owner)
        self.preview.show_file_preview(self.owner, first)
        wait_for_preview(self.owner)
        self.assertEqual(self.owner.current_image_zoom, 1.25 ** 3)
        self.preview._toggle_preview_tab_pin(self.owner, 0)
        self.preview.show_file_preview(self.owner, second)
        wait_for_preview(self.owner)
        self.preview.show_file_preview(self.owner, first)
        wait_for_preview(self.owner)
        self.assertEqual(self.owner.current_image_zoom, 1.25 ** 3)
        self.preview._close_preview_tab(self.owner, 0)
        self.preview.show_file_preview(self.owner, first)
        wait_for_preview(self.owner)
        self.assertEqual(self.owner.current_image_zoom, 1.25 ** 3)
        self.assertEqual(self.owner.current_preview_mode, "single")

    def test_text_preview_restores_scroll_without_moving_caret(self):
        owner = self.owner
        owner.current_preview_path = self.paths[0]
        owner.current_preview_mode = "text"
        owner.preview_text = mock.Mock()
        owner.preview_text.GetScrollPos.return_value = 42
        self.preview._save_preview_position(owner)
        owner.preview_text.GetScrollPos.return_value = 0
        self.preview._restore_preview_position(owner)
        owner.preview_text.ScrollLines.assert_called_once_with(42)
        owner.preview_text.SetInsertionPoint.assert_not_called()

    def test_html_position_restored_after_load_and_stale_callback_ignored(self):
        browser = mock.Mock()
        browser.RunScript.return_value = (True, json.dumps([0, 1350]))
        owner = self.owner
        owner.html_preview = browser
        owner.current_preview_path = self.paths[0]
        owner.current_preview_mode = "office"
        owner._html_preview_request = {"url": "file:///preview.html", "loaded": True}
        self.preview._save_preview_position(owner)
        request = {"url": "file:///preview.html"}
        owner._html_preview_request = request
        # Navigating away before loading must not overwrite the saved scroll.
        self.preview._save_preview_position(owner)
        event = mock.Mock()
        event.GetEventObject.return_value = browser
        event.GetURL.return_value = request["url"]
        with mock.patch.object(self.preview.wx, "CallAfter") as later:
            self.preview._on_html_preview_loaded(owner, event)
        browser.RunScriptAsync.assert_not_called()
        callback, *args = later.call_args.args
        callback(*args)
        self.assertIn("window.scrollTo(0, 1350)", browser.RunScriptAsync.call_args.args[0])
        browser.reset_mock()
        owner._html_preview_request = {"url": "file:///another.html"}
        callback(*args)
        browser.RunScriptAsync.assert_not_called()


if __name__ == "__main__":
    unittest.main()
