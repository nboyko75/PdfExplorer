import importlib
import os
import sys
import tempfile
import types
import unittest
from contextlib import nullcontext
import wx
from unittest import mock


PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PROJECT_ROOT)


def _import_file_preview_with_mocked_wx():
    fake_wx = mock.MagicMock(name="wx")
    with mock.patch.dict(sys.modules, {"wx": fake_wx}):
        sys.modules.pop("controls.file_preview", None)
        return importlib.import_module("controls.file_preview")


class RemovePageDialogTests(unittest.TestCase):
    def setUp(self):
        self.preview = importlib.import_module("controls.file_preview")

    def test_dialog_prefills_selection_and_accepts_edited_ranges(self):
        fake_wx = mock.MagicMock(ID_OK=wx.ID_OK, ID_CANCEL=wx.ID_CANCEL)
        dialog = fake_wx.Dialog.return_value
        field = fake_wx.TextCtrl.return_value
        ok_button = mock.Mock()

        def accept():
            field.GetValue.return_value = "2, 4-5, 4"
            ok_button.Bind.call_args.args[1](mock.Mock())
            return wx.ID_OK

        dialog.ShowModal.side_effect = accept
        with mock.patch.object(self.preview, "wx", fake_wx), \
             mock.patch.object(self.preview, "create_ok_cancel_row", return_value=(mock.Mock(), ok_button, mock.Mock())), \
             mock.patch.object(self.preview, "persistent_dialog", side_effect=lambda dlg, key: nullcontext(dlg)):
            result = self.preview._show_remove_page_dialog(None, 6, [4, 0])
        self.assertEqual(fake_wx.TextCtrl.call_args.kwargs["value"], "1, 5")
        self.assertEqual(result, [1, 3, 4])
        dialog.EndModal.assert_called_once_with(wx.ID_OK)

    def test_invalid_or_all_pages_keep_dialog_open_for_correction(self):
        for value in ("", "0", "7", "abc", "*", "1-6"):
            with self.subTest(value=value):
                fake_wx = mock.MagicMock(ID_OK=wx.ID_OK, ID_CANCEL=wx.ID_CANCEL)
                dialog = fake_wx.Dialog.return_value
                field = fake_wx.TextCtrl.return_value
                ok_button = mock.Mock()

                def reject_then_cancel():
                    field.GetValue.return_value = value
                    ok_button.Bind.call_args.args[1](mock.Mock())
                    dialog.EndModal.assert_not_called()
                    return wx.ID_CANCEL

                dialog.ShowModal.side_effect = reject_then_cancel
                with mock.patch.object(self.preview, "wx", fake_wx), \
                     mock.patch.object(self.preview, "create_ok_cancel_row", return_value=(mock.Mock(), ok_button, mock.Mock())), \
                     mock.patch.object(self.preview, "persistent_dialog", side_effect=lambda dlg, key: nullcontext(dlg)):
                    self.assertIsNone(self.preview._show_remove_page_dialog(None, 6, [0]))
                fake_wx.MessageBox.assert_called_once()

    def test_remove_uses_dialog_pages_and_cancel_leaves_document_unchanged(self):
        owner = types.SimpleNamespace(current_preview_path="report.pdf", busy_cursor=nullcontext)
        for result in ([1, 3], None):
            with self.subTest(result=result), \
                 mock.patch.object(self.preview, "_get_preview_owner_from_event", return_value=owner), \
                 mock.patch.object(self.preview, "is_pdf_file", return_value=True), \
                 mock.patch.object(self.preview, "get_pdf_page_count", return_value=6), \
                 mock.patch.object(self.preview, "get_selected_pdf_page_indices", return_value=[0]), \
                 mock.patch.object(self.preview, "_show_remove_page_dialog", return_value=result) as dialog, \
                 mock.patch.object(self.preview.pdf_utils, "remove_pdf_pages") as remove, \
                 mock.patch.object(self.preview, "show_pdf_feed") as refresh, \
                 mock.patch.object(self.preview, "update_pdf_save_button_state") as update:
                self.preview.on_preview_remove_page(mock.Mock(), owner=owner)
                dialog.assert_called_once_with(owner, 6, [0])
                if result is None:
                    remove.assert_not_called()
                    refresh.assert_not_called()
                    update.assert_not_called()
                else:
                    remove.assert_called_once_with("report.pdf", result)
                    refresh.assert_called_once_with(owner, "report.pdf")
                    update.assert_called_once_with(owner)


class MovePageDialogTests(unittest.TestCase):
    def setUp(self):
        self.preview = importlib.import_module("controls.file_preview")

    def show_dialog(self, selected_indices, default_page, action):
        fake_wx = mock.MagicMock(ID_OK=wx.ID_OK, ID_CANCEL=wx.ID_CANCEL)
        dialog = fake_wx.Dialog.return_value
        field = fake_wx.TextCtrl.return_value
        ok_button = mock.Mock()
        fake_wx.Choice.return_value.GetSelection.return_value = 3
        fake_wx.SpinCtrl.return_value.GetValue.return_value = 4
        dialog.ShowModal.side_effect = lambda: action(
            field, dialog, ok_button.Bind.call_args.args[1], fake_wx,
        )
        with mock.patch.object(self.preview, "wx", fake_wx), \
             mock.patch.object(self.preview, "create_ok_cancel_row", return_value=(mock.Mock(), ok_button, mock.Mock())), \
             mock.patch.object(self.preview, "persistent_dialog", side_effect=lambda dlg, key: nullcontext(dlg)):
            result = self.preview._show_move_page_dialog(None, 6, default_page, selected_indices)
        return result, fake_wx

    def test_mask_is_editable_for_single_and_multiple_selected_pages(self):
        for selection, default_page, initial in ((None, 4, "4"), ([2], 3, "3"), ([4, 0], 1, "1, 5")):
            with self.subTest(selection=selection):
                def accept(field, dialog, on_ok, fake_wx):
                    field.GetValue.return_value = "1-2,3,2"
                    on_ok(mock.Mock())
                    dialog.EndModal.assert_called_once_with(wx.ID_OK)
                    return wx.ID_OK

                result, fake_wx = self.show_dialog(selection, default_page, accept)
                self.assertEqual(fake_wx.TextCtrl.call_args.kwargs["value"], initial)
                self.assertNotIn("style", fake_wx.TextCtrl.call_args.kwargs)
                self.assertEqual(result, {"source_indices": [0, 1, 2], "destination_mode": 3,
                                          "destination_page_no": 4})

    def test_invalid_masks_keep_dialog_open_and_allow_correction(self):
        def correct(field, dialog, on_ok, fake_wx):
            for value in ("", "0", "7", "abc", "1-7", "1-"):
                field.GetValue.return_value = value
                on_ok(mock.Mock())
                dialog.EndModal.assert_not_called()
            self.assertEqual(fake_wx.MessageBox.call_count, 6)
            field.GetValue.return_value = "2,4-5"
            on_ok(mock.Mock())
            dialog.EndModal.assert_called_once_with(wx.ID_OK)
            return wx.ID_OK

        result, _ = self.show_dialog([0], 1, correct)
        self.assertEqual(result["source_indices"], [1, 3, 4])

    def test_cancel_returns_no_move(self):
        result, _ = self.show_dialog([0], 1, lambda *args: wx.ID_CANCEL)
        self.assertIsNone(result)

    def test_move_action_reorders_all_mask_pages_in_pdf(self):
        import fitz

        cases = (
            ("2,4-5", 0, 1, [2, 4, 5, 1, 3, 6]),
            ("2,4-5", 1, 3, [1, 2, 4, 5, 3, 6]),
            ("2,4-5", 2, 3, [1, 3, 2, 4, 5, 6]),
            ("1-2,3", 3, 1, [4, 5, 6, 1, 2, 3]),
        )
        for mask, mode, destination, expected in cases:
            with self.subTest(mask=mask, mode=mode), tempfile.TemporaryDirectory() as temp_dir:
                path = os.path.join(temp_dir, "report.pdf")
                with fitz.open() as doc:
                    for number in range(1, 7):
                        doc.new_page().insert_text((72, 72), str(number))
                    doc.save(path)
                owner = types.SimpleNamespace(current_preview_path=path, busy_cursor=nullcontext)

                def accept(field, dialog, on_ok, fake_wx):
                    field.GetValue.return_value = mask
                    fake_wx.Choice.return_value.GetSelection.return_value = mode
                    fake_wx.SpinCtrl.return_value.GetValue.return_value = destination
                    on_ok(mock.Mock())
                    return wx.ID_OK

                result, _ = self.show_dialog([0], 1, accept)
                with mock.patch.object(self.preview.pdf_utils, "pdf_sessions", return_value={}), \
                     mock.patch.object(self.preview, "_get_preview_owner_from_event", return_value=owner), \
                     mock.patch.object(self.preview, "get_selected_pdf_page_index", return_value=0), \
                     mock.patch.object(self.preview, "get_selected_pdf_page_indices", return_value=[0]), \
                     mock.patch.object(self.preview, "_show_move_page_dialog", return_value=result), \
                     mock.patch.object(self.preview, "show_pdf_feed") as refresh, \
                     mock.patch.object(self.preview, "_paint_pdf_page_selection"), \
                     mock.patch.object(self.preview, "update_pdf_save_button_state"), \
                     mock.patch.object(self.preview.wx, "MessageBox") as error:
                    self.preview.on_preview_move_page(mock.Mock())
                    error.assert_not_called()
                    self.preview.pdf_utils.save_pdf(path)
                refresh.assert_called_once_with(owner, path, force_all_pages=True)
                with fitz.open(path) as doc:
                    self.assertEqual([int(page.get_text().strip()) for page in doc], expected)
                self.assertEqual(owner.selected_pdf_page_indices,
                                 {expected.index(index + 1) for index in result["source_indices"]})


class HtmlPreviewErrorTests(unittest.TestCase):
    def test_async_browser_error_replaces_blank_office_preview_with_message(self):
        file_preview = importlib.import_module("controls.file_preview")
        browser = object()
        owner = types.SimpleNamespace(html_preview=browser, current_preview_mode="office",
                                      preview_text=mock.Mock(),
                                      _html_preview_request={"url": "file:///cache/document.html", "source": "report.docx"})
        event = mock.Mock()
        event.GetEventObject.return_value = browser
        event.GetString.return_value = "Navigation failed"
        event.GetURL.return_value = "file:///cache/document.html"
        with mock.patch.object(file_preview, "set_preview_mode") as set_mode:
            file_preview._on_html_preview_error(owner, event)
        self.assertIn("Navigation failed", owner.preview_text.SetValue.call_args.args[0])
        set_mode.assert_called_once_with(owner, "text")
        event.Skip.assert_called_once()

    def test_late_browser_error_does_not_replace_another_preview(self):
        file_preview = importlib.import_module("controls.file_preview")
        browser = object()
        owner = types.SimpleNamespace(html_preview=browser, current_preview_mode="pages",
                                      preview_text=mock.Mock())
        event = mock.Mock()
        event.GetEventObject.return_value = browser
        with mock.patch.object(file_preview, "set_preview_mode") as set_mode:
            file_preview._on_html_preview_error(owner, event)
        set_mode.assert_not_called()
        owner.preview_text.SetValue.assert_not_called()

    def _excel_error(self):
        module = importlib.import_module("controls.file_preview")
        request = {"url": "file:///cache/current/document.html", "source": "report.xlsx"}
        owner = types.SimpleNamespace(html_preview=object(), current_preview_mode="office",
                                      current_preview_path="report.xlsx", preview_text=mock.Mock(),
                                      _html_preview_request=request, busy_cursor=nullcontext)
        event = mock.Mock()
        event.GetEventObject.return_value = owner.html_preview
        event.GetString.return_value = "COREWEBVIEW2_WEB_ERROR_STATUS_CONNECTION_ABORTED"
        event.GetURL.return_value = request["url"]
        return module, owner, event

    def test_aborted_excel_load_recovers_as_pdf_once_outside_browser_callback(self):
        module, owner, event = self._excel_error()
        with mock.patch.object(module.wx, "CallAfter") as later, \
             mock.patch.object(module.office_preview, "convert_office_to_preview_pdf", return_value="preview.pdf") as convert, \
             mock.patch.object(module, "show_pdf_feed") as show, \
             mock.patch.object(module, "_load_preview") as load:
            module._on_html_preview_error(owner, event)
            module._on_html_preview_error(owner, event)
            convert.assert_not_called()
            later.assert_called_once()
            callback, *args = later.call_args.args
            callback(*args)
            prepare, apply = load.call_args.args[1:]
            convert.assert_not_called()
            apply(prepare())
            convert.assert_called_once_with("report.xlsx")
            show.assert_called_once_with(owner, "preview.pdf")
        owner.preview_text.SetValue.assert_not_called()

    def test_old_document_and_blank_errors_do_not_trigger_recovery(self):
        for url in ("about:blank", "file:///cache/previous/document.html"):
            module, owner, event = self._excel_error()
            event.GetURL.return_value = url
            with mock.patch.object(module.wx, "CallAfter") as later:
                module._on_html_preview_error(owner, event)
            later.assert_not_called()
            owner.preview_text.SetValue.assert_not_called()

    def test_sheet_frame_abort_also_recovers(self):
        module, owner, event = self._excel_error()
        event.GetURL.return_value = "file:///cache/current/document.files/sheet001.html"
        with mock.patch.object(module.wx, "CallAfter") as later:
            module._on_html_preview_error(owner, event)
        later.assert_called_once()

    def test_pending_recovery_does_not_replace_new_selection(self):
        module, owner, event = self._excel_error()
        with mock.patch.object(module.wx, "CallAfter") as later, \
             mock.patch.object(module.office_preview, "convert_office_to_preview_pdf") as convert:
            module._on_html_preview_error(owner, event)
            callback, *args = later.call_args.args
            owner._html_preview_request = None
            callback(*args)
        convert.assert_not_called()

    def test_selection_changed_during_com_export_is_not_overwritten(self):
        module, owner, event = self._excel_error()
        def export(_path):
            owner._html_preview_request = None
            return "preview.pdf"
        with mock.patch.object(module.wx, "CallAfter") as later, \
             mock.patch.object(module.office_preview, "convert_office_to_preview_pdf", side_effect=export), \
             mock.patch.object(module, "show_pdf_feed") as show:
            module._on_html_preview_error(owner, event)
            callback, *args = later.call_args.args
            callback(*args)
        show.assert_not_called()

    def test_successful_html_load_cancels_queued_pdf_recovery(self):
        module, owner, event = self._excel_error()
        with mock.patch.object(module.wx, "CallAfter") as later, \
             mock.patch.object(module.office_preview, "convert_office_to_preview_pdf") as convert:
            module._on_html_preview_error(owner, event)
            callback, *args = later.call_args.args
            module._on_html_preview_loaded(owner, event)
            callback(*args)
        convert.assert_not_called()

    def test_failed_pdf_recovery_displays_error(self):
        import queue
        from controls.preview_loader import PreviewLoader
        module, owner, event = self._excel_error()
        callbacks = queue.Queue()
        owner.preview_loader = PreviewLoader(lambda *args: callbacks.put(args))
        owner.filePreview = mock.Mock()
        owner.filePreview.IsBeingDeleted.return_value = False
        with mock.patch.object(module.wx, "CallAfter") as later, \
             mock.patch.object(module.office_preview, "convert_office_to_preview_pdf", side_effect=RuntimeError("Export failed")), \
             mock.patch.object(module, "set_preview_mode") as mode:
            module._on_html_preview_error(owner, event)
            callback, *args = later.call_args.args
            callback(*args)
            callback, *args = callbacks.get(timeout=5)
            callback(*args)
        self.assertIn("Export failed", owner.preview_text.SetValue.call_args.args[0])
        mode.assert_called_once_with(owner, "text")

    def test_recovered_excel_zoom_uses_pdf_preview(self):
        for handler, expected in (("on_preview_zoom_in", 1.25), ("on_preview_zoom_out", 0.8)):
            module, owner, _ = self._excel_error()
            owner.current_preview_mode = "pages"
            owner.current_pdf_path = "preview.pdf"
            owner.pdf_preview_zoom = 1.0
            with mock.patch.object(module, "_get_preview_owner_from_event", return_value=owner), \
                 mock.patch.object(module.os.path, "isfile", return_value=True), \
                 mock.patch.object(module, "show_pdf_feed") as show, \
                 mock.patch.object(module, "_apply_html_zoom") as html_zoom:
                getattr(module, handler)(mock.Mock())
            show.assert_called_once_with(owner, "preview.pdf")
            self.assertEqual(owner.pdf_preview_zoom, expected)
            html_zoom.assert_not_called()


class PreviewToolbarLayoutTests(unittest.TestCase):
    def test_build_file_preview_pane_does_not_create_office_find_controls(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            icon_manager=mock.Mock(),
            current_preview_path=None,
        )

        with mock.patch.object(file_preview, "wx") as mock_wx:
            mock_wx.Panel.side_effect = lambda *args, **kwargs: mock.Mock()
            mock_wx.BoxSizer.side_effect = lambda *args, **kwargs: mock.Mock()
            mock_wx.CheckBox.side_effect = lambda *args, **kwargs: mock.Mock()
            mock_wx.TextCtrl.side_effect = lambda *args, **kwargs: mock.Mock()
            mock_wx.Button.side_effect = lambda *args, **kwargs: mock.Mock()
            mock_wx.ScrolledWindow.side_effect = lambda *args, **kwargs: mock.Mock()
            mock_wx.StaticBitmap.side_effect = lambda *args, **kwargs: mock.Mock()
            mock_wx.ART_FILE_OPEN = "file_open"
            mock_wx.ART_FILE_SAVE_AS = "file_save_as"
            mock_wx.ART_FILE_SAVE = "file_save"
            mock_wx.ART_MINUS = "minus"
            mock_wx.ART_PLUS = "plus"
            mock_wx.ART_LIST_VIEW = "list_view"
            mock_wx.ART_GO_FORWARD = "go_forward"
            mock_wx.ART_REPORT_VIEW = "report_view"
            mock_wx.BORDER_SUNKEN = 1
            mock_wx.ALIGN_CENTER_VERTICAL = 1
            mock_wx.LEFT = 2
            mock_wx.RIGHT = 4
            mock_wx.ALL = 8
            mock_wx.EXPAND = 16
            mock_wx.HSCROLL = 32
            mock_wx.VSCROLL = 64
            mock_wx.TE_MULTILINE = 128
            mock_wx.TE_READONLY = 256
            mock_wx.TE_PROCESS_ENTER = 512
            mock_wx.HORIZONTAL = 1024
            mock_wx.VERTICAL = 2048
            file_preview.image_utils.create_bitmap_button.side_effect = lambda *args, **kwargs: mock.Mock()
            file_preview.image_utils.create_bitmap_button2.side_effect = lambda *args, **kwargs: mock.Mock()

            file_preview.build_file_preview_pane(owner, mock.Mock())

        self.assertEqual(mock_wx.TextCtrl.call_count, 1)
        self.assertEqual(mock_wx.Button.call_count, 0)
        self.assertFalse(hasattr(owner, "office_find_text"))
        self.assertFalse(hasattr(owner, "office_find_btn"))


class PreviewDialogHelpersTests(unittest.TestCase):
    def test_create_ok_cancel_row_builds_standard_button_row(self):
        file_preview = _import_file_preview_with_mocked_wx()
        parent = object()

        with mock.patch.object(file_preview, "wx") as mock_wx:
            mock_wx.Button.side_effect = lambda *args, **kwargs: mock.MagicMock()
            mock_wx.ArtProvider.GetBitmap.return_value = mock.MagicMock(IsOk=mock.MagicMock(return_value=False))
            sizer, ok_btn, cancel_btn = file_preview.create_ok_cancel_row(parent)

        self.assertIsNotNone(sizer)
        self.assertIsNotNone(ok_btn)
        self.assertIsNotNone(cancel_btn)
        self.assertEqual(mock_wx.Button.call_count, 2)

    def test_show_persistent_dialog_restores_and_destroys_dialog(self):
        file_preview = _import_file_preview_with_mocked_wx()
        dialog = mock.MagicMock()
        dialog.ShowModal.return_value = 1
        dialog.GetSize.return_value = types.SimpleNamespace(x=600, y=400)
        dialog.GetPosition.return_value = types.SimpleNamespace(x=10, y=20)

        with mock.patch.object(file_preview, "_restore_dialog_geometry") as restore, \
             mock.patch.object(file_preview, "_save_dialog_geometry") as save:
            result = file_preview.show_persistent_dialog(dialog, "test_key")

        self.assertEqual(result, 1)
        restore.assert_called_once_with(dialog, "test_key")
        save.assert_called_once_with(dialog, "test_key")
        dialog.Destroy.assert_called_once_with()


class PreviewModeHelpersTests(unittest.TestCase):
    def test_set_preview_mode_shows_only_requested_panel(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_text=types.SimpleNamespace(Show=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Show=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Show=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
            current_preview_mode="single",
        )

        with mock.patch.object(file_preview.image_utils, "stop_image_animation") as stop_animation:
            file_preview.set_preview_mode(owner, "text")

        owner.preview_text.Show.assert_called_once_with(True)
        owner.pdf_pages_panel.Show.assert_called_once_with(False)
        owner.pdf_preview_container.Show.assert_called_once_with(False)
        stop_animation.assert_called_once_with(owner)
        self.assertEqual(owner.current_preview_mode, "text")

    def test_set_preview_mode_stops_gif_when_leaving_image_mode(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_text=types.SimpleNamespace(Show=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Show=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Show=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
            current_preview_mode="single",
        )

        with mock.patch.object(file_preview.image_utils, "stop_image_animation") as stop_animation:
            file_preview.set_preview_mode(owner, "text")

        stop_animation.assert_called_once_with(owner)
        self.assertEqual(owner.current_preview_mode, "text")


class PreviewDispatchTests(unittest.TestCase):
    def test_show_file_preview_uses_preview_handlers_dispatch(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            preview_tabs=[],
            preview_active_tab_index=None,
            current_preview_path=None,
            selected_pdf_page_panel=None,
            current_image_preview=None,
            current_image_zoom=1.0,
            current_html_zoom=1.0,
            preview_text=types.SimpleNamespace(SetValue=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
        )
        called = []

        with mock.patch.object(file_preview, "set_preview_mode") as mocked_set_mode, \
             mock.patch.object(file_preview, "_prune_deleted_preview_tabs"), \
             mock.patch.object(file_preview, "_sync_preview_tab_for_path"), \
             mock.patch.object(file_preview, "_reset_pdf_view_mode_for_new_file"), \
             mock.patch.object(file_preview, "update_page_buttons_state"), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"), \
             mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
             mock.patch.object(file_preview, "show_pdf_preview") as mocked_show_pdf_preview, \
             mock.patch.object(file_preview.os.path, "exists", return_value=True), \
             mock.patch.object(file_preview.os.path, "isfile", return_value=True), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False):
            file_preview.PREVIEW_HANDLERS = [(lambda owner, path: path.endswith(".pdf"), lambda owner, path: called.append(path))]
            file_preview.show_file_preview(owner, "sample.pdf")

        self.assertEqual(called, ["sample.pdf"])
        mocked_set_mode.assert_called_with(owner, "empty")
        mocked_show_pdf_preview.assert_not_called()


class FilePreviewManualZoomTests(unittest.TestCase):
    def test_manual_zoom_scales_target_width_in_wide_layout(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            pdf_page_view_mode=file_preview.PAGE_VIEW_MODE_MANUAL,
            pdf_page_view_selected_mode=file_preview.PAGE_VIEW_MODE_1_WIDE,
            pdf_preview_zoom=2.0,
        )

        with mock.patch.object(file_preview, "_get_average_pdf_page_dimensions", return_value=(600.0, 800.0)):
            target_width, target_height, _target_zoom, _avg_width, _avg_height = file_preview._get_preview_target_size_for_mode(
                owner,
                "ignored.pdf",
                300,
                1000,
            )

        self.assertEqual(target_width, 600)
        self.assertEqual(target_height, 800)

    def test_switching_to_different_pdf_resets_manual_zoom_to_selected_wide_mode(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="first.pdf",
            selected_pdf_page_panel=None,
            current_image_preview=None,
            current_image_zoom=1.0,
            pdf_page_view_mode=file_preview.PAGE_VIEW_MODE_MANUAL,
            pdf_page_view_selected_mode=file_preview.PAGE_VIEW_MODE_1_WIDE,
            pdf_preview_zoom=0.6,
            preview_text=types.SimpleNamespace(Show=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Hide=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
        )

        with mock.patch.object(file_preview, "update_page_buttons_state"), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"), \
             mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
             mock.patch.object(file_preview, "show_pdf_feed") as mocked_show_pdf_feed, \
             mock.patch.object(file_preview.office_preview, "can_preview_office", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
             mock.patch("controls.file_preview.os.path.isdir", return_value=False), \
             mock.patch("controls.file_preview.os.path.isfile", return_value=True):
            file_preview.show_file_preview(owner, "second.pdf")

        self.assertEqual(owner.pdf_page_view_mode, file_preview.PAGE_VIEW_MODE_1_WIDE)
        self.assertEqual(owner.pdf_preview_zoom, 1.0)
        mocked_show_pdf_feed.assert_called_once_with(owner, "second.pdf")

    def test_show_file_preview_ignores_duplicate_active_pdf(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="duplicate.pdf",
            preview_enabled=True,
            preview_text=types.SimpleNamespace(Show=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Hide=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
            selected_pdf_page_panel=None,
            current_image_preview=None,
            current_image_zoom=1.0,
            current_html_zoom=1.0,
            preview_tabs=[{"path": "duplicate.pdf", "pinned": False, "caption": "duplicate.pdf", "hint": "duplicate.pdf"}],
            preview_active_tab_index=0,
        )

        with mock.patch("controls.file_preview.os.path.exists", return_value=True), \
             mock.patch.object(file_preview, "_reset_pdf_view_mode_for_new_file"), \
             mock.patch.object(file_preview, "update_page_buttons_state"), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"), \
             mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
             mock.patch.object(file_preview, "show_pdf_feed") as mocked_show_pdf_feed, \
             mock.patch.object(file_preview, "is_pdf_file", return_value=True), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
             mock.patch.object(file_preview, "can_preview_html", return_value=False), \
             mock.patch.object(file_preview, "can_preview_text_file", return_value=False):
            file_preview.show_file_preview(owner, "duplicate.pdf")

        mocked_show_pdf_feed.assert_not_called()
        self.assertEqual(owner.current_preview_path, "duplicate.pdf")

    def test_page_view_button_visible_for_image_preview(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="sample.png",
            preview_save_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_cancel_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_rotate_menu_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_optimize_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_adjust_page_width_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_import_from_file_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_export_pages_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_move_page_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_remove_page_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_page_view_mode_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_toolbar=types.SimpleNamespace(Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
        )

        with mock.patch("controls.file_preview.os.path.isfile", return_value=True), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=True), \
             mock.patch.object(file_preview.office_preview, "can_preview_office", return_value=False), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"):
            file_preview.update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False)

        owner.preview_page_view_mode_btn.Show.assert_called_once_with(True)

    def test_office_preview_hides_toolbar_actions_but_keeps_checkboxes(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="sample.docx",
            preview_save_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_cancel_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_rotate_menu_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_optimize_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_adjust_page_width_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_import_from_file_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_export_pages_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_move_page_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_remove_page_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_page_view_mode_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_zoom_in_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_zoom_out_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_load_all_btn=types.SimpleNamespace(Show=mock.MagicMock()),
            preview_toolbar=types.SimpleNamespace(Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
        )

        with mock.patch("controls.file_preview.os.path.isfile", return_value=True), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=True), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"):
            file_preview.update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False)

        for name in (
            "preview_save_btn",
            "preview_cancel_btn",
            "preview_rotate_menu_btn",
            "preview_optimize_btn",
            "preview_adjust_page_width_btn",
            "preview_import_from_file_btn",
            "preview_export_pages_btn",
            "preview_move_page_btn",
            "preview_remove_page_btn",
            "preview_page_view_mode_btn",
            "preview_zoom_in_btn",
            "preview_zoom_out_btn",
            "preview_load_all_btn",
        ):
            getattr(owner, name).Show.assert_called_once_with(False)

    def test_refresh_preview_for_page_view_mode_reloads_image_preview(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(current_preview_path="sample.png")

        with mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=True), \
             mock.patch.object(file_preview.image_utils, "show_image_preview") as mocked_show_image_preview:
            file_preview.refresh_preview_for_page_view_mode(owner, "sample.png")

        mocked_show_image_preview.assert_called_once_with(owner, "sample.png", file_preview.tr)

    def test_update_page_buttons_state_restricts_adjust_and_optimize_to_pdf(self):
        file_preview = importlib.import_module("controls.file_preview")
        owner = types.SimpleNamespace(
            current_preview_path="sample.pdf",
            selected_pdf_page_panel=None,
            preview_rotate_menu_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_import_from_file_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_export_pages_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_move_page_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_remove_page_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_adjust_page_width_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_optimize_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
        )

        with mock.patch.object(file_preview, "is_pdf_file", return_value=True), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False):
            file_preview.update_page_buttons_state(owner)

        owner.preview_adjust_page_width_btn.Enable.assert_called_once_with(True)
        owner.preview_optimize_btn.Enable.assert_called_once_with(True)
        owner.preview_remove_page_btn.Enable.assert_called_once_with(True)
        owner.preview_move_page_btn.Enable.assert_called_once_with(True)

        owner.current_preview_path = "sample.png"
        owner.preview_adjust_page_width_btn.Enable.reset_mock()
        owner.preview_optimize_btn.Enable.reset_mock()
        owner.preview_remove_page_btn.Enable.reset_mock()
        owner.preview_move_page_btn.Enable.reset_mock()

        with mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False):
            file_preview.update_page_buttons_state(owner)

        owner.preview_adjust_page_width_btn.Enable.assert_called_once_with(False)
        owner.preview_optimize_btn.Enable.assert_called_once_with(False)
        owner.preview_remove_page_btn.Enable.assert_called_once_with(False)
        owner.preview_move_page_btn.Enable.assert_called_once_with(False)

    def test_office_preview_zoom_actions_are_disabled(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="sample.docx",
            pdf_preview_zoom=1.0,
            pdf_page_view_mode=file_preview.PAGE_VIEW_MODE_1_WIDE,
            busy_cursor=lambda: file_preview.nullcontext(),
            preview_zoom_in_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_zoom_out_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
        )

        with mock.patch.object(file_preview, "_get_preview_owner_from_event", return_value=owner), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=True), \
             mock.patch.object(file_preview.office_preview, "convert_office_to_preview_pdf", return_value="converted.pdf") as mocked_convert, \
             mock.patch.object(file_preview, "show_pdf_feed") as mocked_show_pdf_feed:
            file_preview.on_preview_zoom_in(types.SimpleNamespace())
            file_preview.on_preview_zoom_out(types.SimpleNamespace())

        self.assertEqual(owner.pdf_preview_zoom, 1.0)
        self.assertEqual(owner.pdf_page_view_mode, file_preview.PAGE_VIEW_MODE_1_WIDE)
        mocked_convert.assert_not_called()
        mocked_show_pdf_feed.assert_not_called()
        owner.preview_zoom_in_btn.Enable.assert_called_once_with(False)
        owner.preview_zoom_out_btn.Enable.assert_called_once_with(False)

    def test_show_file_preview_refreshes_same_office_file_when_enabled(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=True,
            current_preview_path="report.docx",
            preview_tabs=[{"path": "report.docx", "pinned": False, "caption": "report.docx", "hint": "report.docx"}],
            preview_active_tab_index=0,
            selected_pdf_page_panel=None,
            current_image_preview=None,
            current_image_zoom=1.0,
            current_html_zoom=1.0,
            busy_cursor=lambda: file_preview.nullcontext(),
            preview_text=types.SimpleNamespace(Show=mock.MagicMock(), Hide=mock.MagicMock(), SetValue=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Show=mock.MagicMock(), Hide=mock.MagicMock(), Layout=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Show=mock.MagicMock(), Hide=mock.MagicMock(), Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
        )

        with mock.patch("controls.file_preview.os.path.exists", return_value=True), \
             mock.patch("controls.file_preview.os.path.isfile", return_value=True), \
             mock.patch.object(file_preview, "_reset_pdf_view_mode_for_new_file"), \
             mock.patch.object(file_preview, "update_page_buttons_state"), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"), \
             mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
             mock.patch.object(file_preview, "_sync_preview_tab_for_path"), \
             mock.patch.object(file_preview, "_resolve_preview_pdf_path", return_value="converted.pdf"), \
             mock.patch.object(file_preview, "show_pdf_feed") as mocked_show_pdf_feed, \
             mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
             mock.patch.object(file_preview, "can_preview_html", return_value=False), \
             mock.patch.object(file_preview, "can_preview_text_file", return_value=False), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=True):
            file_preview.show_file_preview(owner, "report.docx")

        mocked_show_pdf_feed.assert_called_once_with(owner, "converted.pdf")
        self.assertEqual(owner.current_preview_path, "report.docx")

    def test_manual_zoom_works_for_html_preview(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="sample.html",
            current_html_zoom=1.0,
            busy_cursor=lambda: file_preview.nullcontext(),
            pdf_preview_container=types.SimpleNamespace(Show=mock.MagicMock(), Hide=mock.MagicMock(), Layout=mock.MagicMock()),
            preview_text=types.SimpleNamespace(Show=mock.MagicMock(), SetValue=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Show=mock.MagicMock(), Hide=mock.MagicMock(), Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
            html_preview=types.SimpleNamespace(SetZoom=mock.MagicMock(), SetPage=mock.MagicMock()),
        )

        with mock.patch.object(file_preview, "_get_preview_owner_from_event", return_value=owner), \
             mock.patch.object(file_preview, "can_preview_html", return_value=True), \
             mock.patch.object(file_preview, "show_html_preview") as mocked_show_html_preview:
            file_preview.on_preview_zoom_in(types.SimpleNamespace())

        self.assertEqual(owner.current_html_zoom, 1.25)
        mocked_show_html_preview.assert_called_once_with(owner, "sample.html")

    def test_show_file_preview_for_plain_text_file(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path=None,
            preview_enabled=True,
            preview_text=types.SimpleNamespace(Show=mock.MagicMock(), SetValue=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
        )

        with tempfile.NamedTemporaryFile("w", suffix=".txt", delete=False) as temp_file:
            temp_file.write("hello from text preview")
            temp_path = temp_file.name

        try:
            with mock.patch("controls.file_preview.os.path.isdir", return_value=False), \
                 mock.patch("controls.file_preview.os.path.isfile", return_value=True), \
                 mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
                 mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
                 mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False), \
                 mock.patch.object(file_preview, "can_preview_html", return_value=False), \
                 mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
                 mock.patch.object(file_preview, "update_page_buttons_state"), \
                 mock.patch.object(file_preview, "update_pdf_save_button_state"):
                file_preview.show_file_preview(owner, temp_path)

            owner.preview_text.SetValue.assert_called_once_with("hello from text preview")
            owner.preview_text.Show.assert_any_call(True)
        finally:
            os.unlink(temp_path)

    def test_update_page_buttons_disables_zoom_when_preview_not_supported(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="unsupported.txt",
            selected_pdf_page_panel=None,
            preview_rotate_menu_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_import_from_file_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_export_pages_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_move_page_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_remove_page_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_adjust_page_width_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_optimize_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_zoom_in_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_zoom_out_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
        )

        with mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False), \
             mock.patch.object(file_preview, "can_preview_html", return_value=False), \
             mock.patch.object(file_preview, "can_preview_text_file", return_value=False):
            file_preview.update_page_buttons_state(owner)

        owner.preview_zoom_in_btn.Enable.assert_called_once_with(False)
        owner.preview_zoom_out_btn.Enable.assert_called_once_with(False)

    def test_render_preview_tab_bar_keeps_close_button_for_first_tab(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_tabs=[
                {"path": "first.pdf", "pinned": False},
                {"path": "second.pdf", "pinned": False},
            ],
            preview_active_tab_index=0,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        row = mock.MagicMock()
        file_preview.wx.BoxSizer.return_value = row

        file_preview._render_preview_tab_bar(owner)

        self.assertEqual(row.Add.call_count, 6)

    def test_toggle_preview_tab_pin_keeps_active_tab_and_moves_single_unpinned_to_right(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_tabs=[
                {"path": "left.pdf", "pinned": True},
                {"path": "mid.pdf", "pinned": True},
                {"path": "right.pdf", "pinned": False},
            ],
            preview_active_tab_index=0,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        file_preview._toggle_preview_tab_pin(owner, 0)

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["mid.pdf", "right.pdf", "left.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 2)
        self.assertFalse(owner.preview_tabs[2]["pinned"])

    def test_normalize_preview_tabs_allows_multiple_unpinned_tabs_and_keeps_active_unpinned_last(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_tabs=[
                {"path": "first.pdf", "pinned": True},
                {"path": "second.pdf", "pinned": False},
                {"path": "third.pdf", "pinned": False},
                {"path": "fourth.pdf", "pinned": True},
            ],
            preview_active_tab_index=1,
        )

        file_preview._normalize_preview_tabs(owner)

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["first.pdf", "fourth.pdf", "third.pdf", "second.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 3)
        self.assertFalse(owner.preview_tabs[-1]["pinned"])
        self.assertEqual(sum(1 for tab in owner.preview_tabs if not tab.get("pinned", False)), 2)

    def test_sync_preview_tab_for_path_reuses_first_unpinned_tab_or_creates_new_one(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_tabs=[
                {"path": "pinned.pdf", "pinned": True, "caption": "pinned.pdf", "hint": "pinned.pdf"},
                {"path": "old-right.pdf", "pinned": False, "caption": "old-right.pdf", "hint": "old-right.pdf"},
                {"path": "other-right.pdf", "pinned": False, "caption": "other-right.pdf", "hint": "other-right.pdf"},
            ],
            preview_active_tab_index=0,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        file_preview._sync_preview_tab_for_path(owner, "new-file.pdf")

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["pinned.pdf", "old-right.pdf", "new-file.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 2)

        owner = types.SimpleNamespace(
            preview_tabs=[
                {"path": "pinned.pdf", "pinned": True, "caption": "pinned.pdf", "hint": "pinned.pdf"},
            ],
            preview_active_tab_index=0,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        file_preview._sync_preview_tab_for_path(owner, "fresh.pdf")

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["pinned.pdf", "fresh.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 1)

    def test_sync_preview_tab_for_path_respects_preview_settings(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=False,
            office_preview_enabled=False,
            preview_tabs=[],
            preview_active_tab_index=None,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        file_preview._sync_preview_tab_for_path(owner, "report.docx")

        self.assertEqual(owner.preview_tabs, [])
        self.assertIsNone(owner.preview_active_tab_index)

        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            preview_tabs=[],
            preview_active_tab_index=None,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        with mock.patch.object(file_preview.office_preview, "can_preview_office", return_value=True), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False):
            file_preview._sync_preview_tab_for_path(owner, "report.docx")

        self.assertEqual(owner.preview_tabs, [])
        self.assertIsNone(owner.preview_active_tab_index)

    def test_sync_preview_tab_for_path_ignores_folder_paths(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            preview_tabs=[
                {"path": "folder", "pinned": False, "caption": "folder", "hint": "folder"},
                {"path": "keep.pdf", "pinned": False, "caption": "keep.pdf", "hint": "keep.pdf"},
            ],
            preview_active_tab_index=1,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        with mock.patch("controls.file_preview.os.path.isdir", side_effect=lambda path: path == "folder"):
            file_preview._sync_preview_tab_for_path(owner, "folder")

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["keep.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 0)

    def test_sync_preview_tab_for_folder_keeps_only_pinned_tabs(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            preview_tabs=[
                {"path": "pinned.pdf", "pinned": True, "caption": "pinned.pdf", "hint": "pinned.pdf"},
                {"path": "stale.pdf", "pinned": False, "caption": "stale.pdf", "hint": "stale.pdf"},
                {"path": "other.pdf", "pinned": False, "caption": "other.pdf", "hint": "other.pdf"},
            ],
            preview_active_tab_index=2,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        with mock.patch("controls.file_preview.os.path.isdir", return_value=True):
            file_preview._sync_preview_tab_for_path(owner, "folder")

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["pinned.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 0)

    def test_sync_preview_tab_for_path_removes_unpinned_tabs_for_unpreviewable_file(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            preview_tabs=[
                {"path": "pinned.pdf", "pinned": True, "caption": "pinned.pdf", "hint": "pinned.pdf"},
                {"path": "stale.pdf", "pinned": False, "caption": "stale.pdf", "hint": "stale.pdf"},
                {"path": "other.pdf", "pinned": False, "caption": "other.pdf", "hint": "other.pdf"},
            ],
            preview_active_tab_index=2,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        with mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False), \
             mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
             mock.patch.object(file_preview, "can_preview_html", return_value=False), \
             mock.patch.object(file_preview, "can_preview_text_file", return_value=False), \
             mock.patch("controls.file_preview.os.path.isfile", return_value=True):
            file_preview._sync_preview_tab_for_path(owner, "report.docx")

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["pinned.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 0)

    def test_show_file_preview_keeps_existing_preview_when_folder_is_selected(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            current_preview_path="current.pdf",
            preview_tabs=[
                {"path": "current.pdf", "pinned": False, "caption": "current.pdf", "hint": "current.pdf"},
                {"path": "other.pdf", "pinned": False, "caption": "other.pdf", "hint": "other.pdf"},
            ],
            preview_active_tab_index=0,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
            preview_text=types.SimpleNamespace(Show=mock.MagicMock(), SetValue=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/folder"),
            load_folder=mock.MagicMock(),
            busy_cursor=lambda: file_preview.nullcontext(),
        )

        with mock.patch("controls.file_preview.os.path.exists", side_effect=lambda path: path in {"C:/folder", "current.pdf", "other.pdf"}), \
             mock.patch("controls.file_preview.os.path.isdir", side_effect=lambda path: path == "C:/folder"), \
             mock.patch("controls.file_preview.os.path.isfile", side_effect=lambda path: path in {"current.pdf", "other.pdf"}), \
             mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
             mock.patch.object(file_preview, "update_page_buttons_state"), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"), \
             mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False), \
             mock.patch.object(file_preview, "can_preview_html", return_value=False), \
             mock.patch.object(file_preview, "can_preview_text_file", return_value=False):
            file_preview.show_file_preview(owner, "C:/folder")

        self.assertEqual(owner.current_preview_path, "current.pdf")
        self.assertEqual(set(tab["path"] for tab in owner.preview_tabs), {"current.pdf", "other.pdf"})

    def test_show_file_preview_keeps_previous_preview_for_nonpreviewable_file(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            current_preview_path="current.pdf",
            preview_tabs=[
                {"path": "current.pdf", "pinned": False, "caption": "current.pdf", "hint": "current.pdf"},
                {"path": "other.pdf", "pinned": False, "caption": "other.pdf", "hint": "other.pdf"},
            ],
            preview_active_tab_index=0,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
            preview_text=types.SimpleNamespace(Show=mock.MagicMock(), SetValue=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/folder"),
            load_folder=mock.MagicMock(),
            busy_cursor=lambda: file_preview.nullcontext(),
        )

        with mock.patch("controls.file_preview.os.path.exists", side_effect=lambda path: path in {"current.pdf", "other.pdf", "unsupported.bin"}), \
             mock.patch("controls.file_preview.os.path.isdir", return_value=False), \
             mock.patch("controls.file_preview.os.path.isfile", side_effect=lambda path: path in {"current.pdf", "other.pdf", "unsupported.bin"}), \
             mock.patch.object(file_preview, "_is_previewable_path", return_value=False), \
             mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
             mock.patch.object(file_preview, "update_page_buttons_state"), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"):
            file_preview.show_file_preview(owner, "unsupported.bin")

        self.assertEqual(owner.current_preview_path, "current.pdf")
        self.assertEqual(set(tab["path"] for tab in owner.preview_tabs), {"current.pdf", "other.pdf"})

    def test_show_file_preview_removes_tabs_for_deleted_files(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            current_preview_path="deleted.pdf",
            preview_tabs=[
                {"path": "keep.pdf", "pinned": False, "caption": "keep.pdf", "hint": "keep.pdf"},
                {"path": "deleted.pdf", "pinned": False, "caption": "deleted.pdf", "hint": "deleted.pdf"},
            ],
            preview_active_tab_index=1,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
            preview_text=types.SimpleNamespace(Show=mock.MagicMock(), SetValue=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/folder"),
            load_folder=mock.MagicMock(),
            busy_cursor=lambda: file_preview.nullcontext(),
        )

        with mock.patch("controls.file_preview.os.path.exists", side_effect=lambda path: path == "keep.pdf"), \
             mock.patch("controls.file_preview.os.path.isfile", side_effect=lambda path: path == "keep.pdf"), \
             mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
             mock.patch.object(file_preview, "update_page_buttons_state"), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"), \
             mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False), \
             mock.patch.object(file_preview, "can_preview_html", return_value=False), \
             mock.patch.object(file_preview, "can_preview_text_file", return_value=False):
            file_preview.show_file_preview(owner, None)

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["keep.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 0)
        self.assertIsNone(owner.current_preview_path)

    def test_show_file_preview_removes_first_deleted_tab_and_keeps_next_one(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            current_preview_path="deleted.pdf",
            preview_tabs=[
                {"path": "deleted.pdf", "pinned": False, "caption": "deleted.pdf", "hint": "deleted.pdf"},
                {"path": "keep.pdf", "pinned": False, "caption": "keep.pdf", "hint": "keep.pdf"},
            ],
            preview_active_tab_index=0,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
            preview_text=types.SimpleNamespace(Show=mock.MagicMock(), SetValue=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/folder"),
            load_folder=mock.MagicMock(),
            busy_cursor=lambda: file_preview.nullcontext(),
        )

        with mock.patch("controls.file_preview.os.path.exists", side_effect=lambda path: path == "keep.pdf"), \
             mock.patch("controls.file_preview.os.path.isfile", side_effect=lambda path: path == "keep.pdf"), \
             mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
             mock.patch.object(file_preview, "update_page_buttons_state"), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"), \
             mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False), \
             mock.patch.object(file_preview, "can_preview_html", return_value=False), \
             mock.patch.object(file_preview, "can_preview_text_file", return_value=False):
            file_preview.show_file_preview(owner, "deleted.pdf")

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["keep.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 0)
        self.assertIsNone(owner.current_preview_path)

    def test_prune_deleted_preview_tabs_removes_stale_paths_with_missing_parent_folder(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="C:/folder/deleted/file.pdf",
            preview_tabs=[
                {"path": "C:/folder/deleted/file.pdf", "pinned": False},
                {"path": "keep.pdf", "pinned": False},
            ],
            preview_active_tab_index=1,
            preview_tab_pane=types.SimpleNamespace(
                Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock(),
                FitInside=mock.MagicMock(), _cancel_drag=mock.MagicMock()),
            preview_tab_sizer=types.SimpleNamespace(Clear=mock.MagicMock(), Add=mock.MagicMock()),
            preview_content_panel=types.SimpleNamespace(Layout=mock.MagicMock(), Refresh=mock.MagicMock()),
        )

        with mock.patch("controls.file_preview.os.path.exists", side_effect=lambda path: path == "keep.pdf"), \
             mock.patch.object(file_preview, "_normalize_preview_tabs") as mocked_normalize, \
             mock.patch.object(file_preview, "_render_preview_tab_bar") as mocked_render:
            file_preview._prune_deleted_preview_tabs(owner)

        self.assertEqual([tab["path"] for tab in owner.preview_tabs], ["keep.pdf"])
        self.assertEqual(owner.preview_active_tab_index, 0)
        self.assertIsNone(owner.current_preview_path)
        mocked_normalize.assert_called_once_with(owner)
        mocked_render.assert_called_once_with(owner)

    def test_refresh_after_fs_change_prunes_deleted_preview_tabs(self):
        filelist = __import__("controls.filelist", fromlist=["_refresh_after_fs_change"])
        owner = types.SimpleNamespace(
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/folder"),
            tree=mock.MagicMock(),
            current_preview_path="deleted.pdf",
            preview_tabs=[
                {"path": "keep.pdf", "pinned": False},
                {"path": "deleted.pdf", "pinned": False},
            ],
            preview_active_tab_index=1,
        )

        with mock.patch.object(filelist.file_preview, "_prune_deleted_preview_tabs") as mocked_prune, \
             mock.patch.object(filelist.file_preview, "show_file_preview") as mocked_show, \
             mock.patch.object(filelist, "_refresh_tree_node"), \
             mock.patch.object(filelist.os.path, "exists", side_effect=lambda path: path == "keep.pdf"), \
             mock.patch.object(filelist.os.path, "isdir", side_effect=lambda path: path == "C:/folder"):
            filelist._refresh_after_fs_change(owner)

        mocked_prune.assert_called_once_with(owner)
        mocked_show.assert_called_once_with(owner, None)

    def test_unavailable_zoom_action_does_not_show_message_box(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="unsupported.txt",
            preview_zoom_in_btn=types.SimpleNamespace(),
            preview_zoom_out_btn=types.SimpleNamespace(),
        )

        with mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.image_utils, "can_preview_image", return_value=False), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False), \
             mock.patch.object(file_preview, "can_preview_html", return_value=False), \
             mock.patch.object(file_preview, "can_preview_text_file", return_value=False), \
             mock.patch.object(file_preview.wx, "MessageBox") as mocked_message_box:
            file_preview.on_preview_zoom_in(types.SimpleNamespace())

        mocked_message_box.assert_not_called()

    def test_show_html_preview_uses_integer_zoom_percent_for_webview(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_html_zoom=1.25,
            preview_text=types.SimpleNamespace(Show=mock.MagicMock(), SetValue=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock(), Show=mock.MagicMock(), Layout=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(
                Show=mock.MagicMock(),
                Hide=mock.MagicMock(),
                Layout=mock.MagicMock(),
                GetClientSize=lambda: (800, 600),
                GetSizer=lambda: None,
                SetSizer=mock.MagicMock(),
            ),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
        )
        html_preview = types.SimpleNamespace(
            SetZoom=mock.MagicMock(),
            LoadURL=mock.MagicMock(),
            SetPage=mock.MagicMock(),
            SetMinSize=mock.MagicMock(),
            SetSize=mock.MagicMock(),
        )

        with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False) as temp_file:
            temp_file.write("<html><body>test</body></html>")
            temp_path = temp_file.name

        try:
            with mock.patch.object(file_preview, "_ensure_html_preview_widget", return_value=html_preview):
                file_preview.show_html_preview(owner, temp_path)
        finally:
            os.unlink(temp_path)

        html_preview.SetZoom.assert_called_once_with(125)

    def test_tree_file_selection_loads_parent_folder_and_previews_file(self):
        tree_utils = __import__("controls.tree_utils", fromlist=["on_tree_select"])
        owner = types.SimpleNamespace(
            updating_tree=False,
            tree=types.SimpleNamespace(GetItemData=lambda _item: "C:/project/sample.html"),
            path_box=types.SimpleNamespace(SetValue=mock.MagicMock()),
            load_folder=mock.MagicMock(),
            show_file_preview=mock.MagicMock(),
            open_path=mock.MagicMock(),
            confirm_preview_change=lambda path: True,
        )
        event = types.SimpleNamespace(GetItem=lambda: object(), Veto=mock.MagicMock())

        with mock.patch("controls.tree_utils.os.path.isdir", return_value=False), \
             mock.patch("controls.tree_utils.os.path.isfile", return_value=True):
            tree_utils.on_tree_select(owner, event)

        owner.path_box.SetValue.assert_called_once_with("C:\\project")
        owner.load_folder.assert_called_once_with("C:\\project")
        owner.show_file_preview.assert_called_once_with("C:\\project\\sample.html")
        owner.open_path.assert_not_called()

    def test_shared_open_path_or_file_opens_folders_and_files(self):
        filelist = __import__("controls.filelist", fromlist=["open_path_or_file"])
        folder_owner = types.SimpleNamespace(open_path=mock.MagicMock())
        file_owner = types.SimpleNamespace()

        with mock.patch("controls.filelist.os.path.isdir", return_value=True), \
             mock.patch("controls.filelist.os.path.isfile", return_value=False):
            result = filelist.open_path_or_file(folder_owner, "folder")

        self.assertTrue(result)
        folder_owner.open_path.assert_called_once_with("folder")

        with mock.patch("controls.filelist.os.path.isdir", return_value=False), \
             mock.patch("controls.filelist.os.path.isfile", return_value=True), \
             mock.patch("controls.filelist.os.startfile") as mocked_startfile:
            result = filelist.open_path_or_file(file_owner, "file.pdf")

        self.assertTrue(result)
        mocked_startfile.assert_called_once_with("file.pdf")

    def test_shared_open_path_or_file_does_nothing_for_already_open_office_file(self):
        filelist = __import__("controls.filelist", fromlist=["open_path_or_file"])
        file_owner = types.SimpleNamespace()

        with mock.patch("controls.filelist.os.path.isdir", return_value=False), \
             mock.patch("controls.filelist.os.path.isfile", return_value=True), \
             mock.patch("controls.filelist.is_office_file_open", return_value=True), \
             mock.patch("controls.filelist.os.startfile") as mocked_startfile:
            result = filelist.open_path_or_file(file_owner, "file.docx")

        self.assertTrue(result)
        mocked_startfile.assert_not_called()

    def test_preview_checkbox_toggle_does_not_restore_last_preview_when_reenabled(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="last_selected.pdf",
            preview_enabled=False,
            preview_text=types.SimpleNamespace(Show=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Hide=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
        )

        with mock.patch.object(file_preview, "show_file_preview") as mocked_show_file_preview:
            event = types.SimpleNamespace(GetEventObject=lambda: types.SimpleNamespace(GetValue=lambda: True))
            with mock.patch.object(file_preview, "_get_preview_owner_from_event", return_value=owner):
                file_preview.on_preview_checkbox_toggle(event)

        self.assertTrue(owner.preview_enabled)
        mocked_show_file_preview.assert_called_once_with(owner, None)

    def test_preview_checkbox_toggle_disables_office_preview_when_global_preview_is_off(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=True,
            preview_checkbox=types.SimpleNamespace(GetValue=lambda: False),
            office_preview_checkbox=types.SimpleNamespace(Enable=mock.MagicMock(), SetValue=mock.MagicMock(), GetValue=lambda: True),
            preview_text=types.SimpleNamespace(Show=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Hide=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Hide=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
        )

        with mock.patch.object(file_preview, "show_file_preview") as mocked_show_file_preview:
            event = types.SimpleNamespace(GetEventObject=lambda: owner.preview_checkbox)
            with mock.patch.object(file_preview, "_get_preview_owner_from_event", return_value=owner):
                file_preview.on_preview_checkbox_toggle(event)

        self.assertFalse(owner.preview_enabled)
        owner.office_preview_checkbox.Enable.assert_called_once_with(False)
        mocked_show_file_preview.assert_called_once_with(owner, None)

    def test_office_preview_toggle_reloads_selected_file_when_enabled(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            current_preview_path="report.docx",
            preview_checkbox=types.SimpleNamespace(GetValue=lambda: True),
            office_preview_checkbox=types.SimpleNamespace(GetValue=lambda: True),
        )

        with mock.patch.object(file_preview, "show_file_preview") as mocked_show_file_preview:
            event = types.SimpleNamespace(GetEventObject=lambda: owner.office_preview_checkbox)
            with mock.patch.object(file_preview, "_get_preview_owner_from_event", return_value=owner):
                file_preview.on_office_preview_checkbox_toggle(event)

        self.assertTrue(owner.office_preview_enabled)
        self.assertEqual(mocked_show_file_preview.call_count, 2)
        mocked_show_file_preview.assert_any_call(owner, None)
        mocked_show_file_preview.assert_any_call(owner, "report.docx")

    def test_office_file_keeps_selected_path_until_preview_is_enabled(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            preview_enabled=True,
            office_preview_enabled=False,
            current_preview_path=None,
            preview_tabs=[],
            preview_active_tab_index=None,
            preview_text=types.SimpleNamespace(SetValue=mock.MagicMock()),
            pdf_pages_panel=types.SimpleNamespace(Show=mock.MagicMock(), Hide=mock.MagicMock(), Layout=mock.MagicMock()),
            pdf_preview_container=types.SimpleNamespace(Show=mock.MagicMock(), Hide=mock.MagicMock(), Layout=mock.MagicMock()),
            filePreview=types.SimpleNamespace(Layout=mock.MagicMock()),
            office_preview_checkbox=types.SimpleNamespace(Enable=mock.MagicMock(), GetValue=lambda: True),
            selected_pdf_page_panel=None,
            current_image_preview=None,
        )

        with mock.patch.object(file_preview, "confirm_preview_change", return_value=True), \
             mock.patch.object(file_preview, "close_office_editor"), \
             mock.patch.object(file_preview, "_prune_deleted_preview_tabs"), \
             mock.patch.object(file_preview, "_sync_preview_tab_for_path"), \
             mock.patch.object(file_preview, "_reset_pdf_view_mode_for_new_file"), \
             mock.patch.object(file_preview, "update_page_buttons_state"), \
             mock.patch.object(file_preview, "update_pdf_save_button_state"), \
             mock.patch.object(file_preview, "update_preview_toolbar_visibility"), \
             mock.patch.object(file_preview, "is_office_preview_allowed", return_value=False), \
             mock.patch.object(file_preview.os.path, "isdir", return_value=False), \
             mock.patch.object(file_preview.os.path, "isfile", return_value=True), \
             mock.patch.object(file_preview, "_is_previewable_path", return_value=False):
            file_preview.show_file_preview(owner, "report.docx")

        self.assertEqual(owner.current_preview_path, "report.docx")

    def test_preview_toggle_checkbox_defaults_to_checked(self):
        file_preview = _import_file_preview_with_mocked_wx()

        class _FakePanel:
            def __init__(self, *args, **kwargs):
                self.SetSizer = mock.MagicMock()
                self.Hide = mock.MagicMock()
                self.Show = mock.MagicMock()
                self.Layout = mock.MagicMock()
                self.SetScrollRate = mock.MagicMock()
                self.Bind = mock.MagicMock()
                self.SetMinSize = mock.MagicMock()
                self.SetValue = mock.MagicMock()

        class _FakeButton:
            def __init__(self, *args, **kwargs):
                self.Enable = mock.MagicMock()
                self.Bind = mock.MagicMock()

        class _FakeCheckBox:
            def __init__(self, *args, **kwargs):
                self.SetValue = mock.MagicMock()
                self.GetValue = mock.MagicMock(return_value=True)
                self.Bind = mock.MagicMock()

        class _FakeSplitter:
            def __init__(self):
                self.SplitHorizontally = mock.MagicMock()

        owner = types.SimpleNamespace(
            icon_manager=mock.MagicMock(),
            filePreview=None,
            list_host_panel=mock.MagicMock(),
            list=mock.MagicMock(),
        )

        with mock.patch.object(file_preview.image_utils, "create_bitmap_button2", return_value=_FakeButton()), \
             mock.patch.object(file_preview.image_utils, "create_bitmap_button", return_value=_FakeButton()), \
             mock.patch.object(file_preview, "tr", side_effect=lambda key, **kwargs: key), \
             mock.patch.object(file_preview.wx, "Panel", side_effect=_FakePanel), \
             mock.patch.object(file_preview.wx, "ScrolledWindow", side_effect=_FakePanel), \
             mock.patch.object(file_preview.wx, "StaticBitmap", side_effect=_FakePanel), \
             mock.patch.object(file_preview.wx, "TextCtrl", return_value=_FakePanel()), \
             mock.patch.object(file_preview.wx, "CheckBox", return_value=_FakeCheckBox()), \
             mock.patch.object(file_preview.wx, "BoxSizer", return_value=mock.MagicMock(Add=mock.MagicMock())), \
             mock.patch.object(file_preview.wx, "HSCROLL", 0), \
             mock.patch.object(file_preview.wx, "VSCROLL", 0), \
             mock.patch.object(file_preview.wx, "BORDER_SUNKEN", 0), \
             mock.patch.object(file_preview.wx, "ART_FILE_OPEN", 0), \
             mock.patch.object(file_preview.wx, "ART_FILE_SAVE", 0), \
             mock.patch.object(file_preview.wx, "ART_MINUS", 0), \
             mock.patch.object(file_preview.wx, "ART_PLUS", 0), \
             mock.patch.object(file_preview.wx, "ART_LIST_VIEW", 0), \
             mock.patch.object(file_preview.wx, "ART_GO_FORWARD", 0), \
             mock.patch.object(file_preview.wx, "ART_REPORT_VIEW", 0):
            file_preview.build_file_preview_pane(owner, _FakeSplitter())

        self.assertTrue(owner.preview_checkbox.GetValue())

    def test_file_list_drag_out_adds_selected_files_to_drag_data(self):
        filelist = __import__("controls.filelist", fromlist=["on_list_begin_drag", "get_selected_list_paths"])
        owner = types.SimpleNamespace(list=object())
        selected_paths = ["C:/first.txt", "C:/second.txt"]

        with mock.patch.object(filelist, "get_selected_list_paths", return_value=selected_paths), \
             mock.patch.object(filelist.os.path, "exists", side_effect=lambda path: path in selected_paths), \
             mock.patch.object(filelist.wx, "FileDataObject") as mocked_file_data, \
             mock.patch.object(filelist.wx, "TextDataObject") as mocked_text_data, \
             mock.patch.object(filelist.wx, "DataObjectComposite") as mocked_composite, \
             mock.patch.object(filelist.wx, "DropSource") as mocked_drop_source, \
             mock.patch.object(filelist.wx, "Drag_AllowMove", create=True, new=object()) as drag_allow_move:
            data = mock.MagicMock()
            marker_data = mock.MagicMock()
            composite_data = mock.MagicMock()
            mocked_file_data.return_value = data
            mocked_text_data.return_value = marker_data
            mocked_composite.return_value = composite_data
            src = mock.MagicMock()
            mocked_drop_source.return_value = src

            filelist.on_list_begin_drag(owner, None)

        data.AddFile.assert_has_calls([mock.call("C:/first.txt"), mock.call("C:/second.txt")])
        composite_data.Add.assert_any_call(data, filelist.wx.DATADOBJECT_PREFERRED)
        composite_data.Add.assert_any_call(marker_data)
        mocked_drop_source.assert_called_once_with(owner.list)
        src.SetData.assert_called_once_with(composite_data)
        src.DoDragDrop.assert_called_once_with(drag_allow_move)

    def test_file_list_drag_out_marks_internal_moves_for_folder_drops(self):
        filelist = __import__("controls.filelist", fromlist=["on_list_begin_drag", "get_selected_list_paths"])
        owner = types.SimpleNamespace(list=object())
        selected_paths = ["C:/first.txt"]

        with mock.patch.object(filelist, "get_selected_list_paths", return_value=selected_paths), \
             mock.patch.object(filelist.os.path, "exists", side_effect=lambda path: path in selected_paths), \
             mock.patch.object(filelist.wx, "FileDataObject") as mocked_file_data, \
             mock.patch.object(filelist.wx, "TextDataObject") as mocked_text_data, \
             mock.patch.object(filelist.wx, "DataObjectComposite") as mocked_composite, \
             mock.patch.object(filelist.wx, "DropSource") as mocked_drop_source, \
             mock.patch.object(filelist.wx, "Drag_AllowMove", create=True, new=object()) as drag_allow_move:
            file_data = mock.MagicMock()
            marker_data = mock.MagicMock()
            composite_data = mock.MagicMock()
            mocked_file_data.return_value = file_data
            mocked_text_data.return_value = marker_data
            mocked_composite.return_value = composite_data
            src = mock.MagicMock()
            mocked_drop_source.return_value = src

            filelist.on_list_begin_drag(owner, None)

        composite_data.Add.assert_any_call(file_data, filelist.wx.DATADOBJECT_PREFERRED)
        composite_data.Add.assert_any_call(marker_data)
        mocked_drop_source.assert_called_once_with(owner.list)
        src.SetData.assert_called_once_with(composite_data)
        src.DoDragDrop.assert_called_once_with(drag_allow_move)
        marker_data.SetText.assert_called_once_with(filelist.drag_and_drop.INTERNAL_DRAG_MARKER)

    def test_list_pane_accepts_files_dropped_from_explorer(self):
        filelist = __import__("controls.filelist", fromlist=["FileListDropTarget"])
        owner = types.SimpleNamespace(path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"), list=mock.MagicMock())

        with mock.patch.object(filelist, "_build_non_conflicting_path", side_effect=lambda path: path), \
             mock.patch.object(filelist.shutil, "copy2") as mocked_copy, \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(filelist.os.path, "isdir", side_effect=lambda path: path == "C:/current"), \
             mock.patch.object(filelist.os.path, "exists", side_effect=lambda path: path in {"C:/current", "C:/drop.txt"}):
            drop_target = filelist.FileListDropTarget(owner)
            result = drop_target.OnDropFiles(0, 0, ["C:/drop.txt"])

        expected_destination = os.path.join("C:/current", "drop.txt")
        self.assertTrue(result)
        mocked_copy.assert_called_once_with("C:/drop.txt", expected_destination)
        mocked_refresh.assert_called_once_with(owner, affected_dirs=["C:/current"])

    def test_list_pane_drops_into_folder_row_target(self):
        filelist = __import__("controls.filelist", fromlist=["FileListDropTarget"])
        owner = types.SimpleNamespace(path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"), list=mock.MagicMock())
        owner.list.HitTest.return_value = (0, 0)
        owner.list.GetItemText.return_value = "folder"

        with mock.patch.object(filelist, "_build_non_conflicting_path", side_effect=lambda path: path), \
             mock.patch.object(filelist.shutil, "copy2") as mocked_copy, \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(filelist.os.path, "isdir", side_effect=lambda path: path == os.path.join("C:/current", "folder")), \
             mock.patch.object(filelist.os.path, "exists", side_effect=lambda path: path in {os.path.join("C:/current", "folder"), "C:/drop.txt"}):
            drop_target = filelist.FileListDropTarget(owner)
            result = drop_target.OnDropFiles(10, 20, ["C:/drop.txt"])

        expected_destination = os.path.join("C:/current", "folder", "drop.txt")
        self.assertTrue(result)
        mocked_copy.assert_called_once_with("C:/drop.txt", expected_destination)
        mocked_refresh.assert_called_once_with(owner, affected_dirs=[os.path.join("C:/current", "folder")])

    def test_tree_pane_drops_into_folder_node_target(self):
        filelist = __import__("controls.filelist", fromlist=["_refresh_after_fs_change"])
        drag_and_drop = __import__("controls.drag_and_drop", fromlist=["TreeDropTarget"])
        owner = types.SimpleNamespace(path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"), tree=mock.MagicMock())
        target_item = mock.MagicMock()
        target_item.IsOk.return_value = True
        owner.tree.HitTest.return_value = (target_item, 0)
        owner.tree.GetItemData.return_value = os.path.join("C:/current", "folder")

        with mock.patch.object(drag_and_drop, "_build_non_conflicting_path", side_effect=lambda path: path), \
             mock.patch.object(drag_and_drop.shutil, "copy2") as mocked_copy, \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(drag_and_drop.os.path, "isdir", side_effect=lambda path: path == os.path.join("C:/current", "folder")), \
             mock.patch.object(drag_and_drop.os.path, "exists", side_effect=lambda path: path in {os.path.join("C:/current", "folder"), "C:/drop.txt"}):
            drop_target = drag_and_drop.TreeDropTarget(owner)
            result = drop_target.OnDropFiles(10, 20, ["C:/drop.txt"])

        expected_destination = os.path.join("C:/current", "folder", "drop.txt")
        self.assertTrue(result)
        mocked_copy.assert_called_once_with("C:/drop.txt", expected_destination)
        mocked_refresh.assert_called_once_with(owner, affected_dirs=[os.path.join("C:/current", "folder")])

    def test_drop_targets_prompt_before_overwriting_existing_file(self):
        drag_and_drop = __import__("controls.drag_and_drop", fromlist=["FileListDropTarget"])
        owner = types.SimpleNamespace(path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"), list=mock.MagicMock())
        owner.list.HitTest.return_value = (wx.NOT_FOUND, 0)

        with mock.patch.object(drag_and_drop.copy_and_paste, "_confirm_overwrite_existing_path", return_value=True) as mocked_confirm, \
             mock.patch.object(drag_and_drop, "_build_non_conflicting_path", side_effect=lambda path: path), \
             mock.patch.object(drag_and_drop.shutil, "copy2") as mocked_copy, \
             mock.patch.object(drag_and_drop, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(drag_and_drop.os.path, "isdir", side_effect=lambda path: os.path.normpath(path) == os.path.normpath("C:/current")), \
             mock.patch.object(drag_and_drop.os.path, "exists", side_effect=lambda path: os.path.normpath(path) in {os.path.normpath("C:/current"), os.path.normpath("C:/drop.txt"), os.path.normpath(os.path.join("C:/current", "drop.txt"))}):
            drop_target = drag_and_drop.FileListDropTarget(owner)
            result = drop_target.OnDropFiles(10, 20, ["C:/drop.txt"])

        expected_destination = os.path.join("C:/current", "drop.txt")
        self.assertTrue(result)
        mocked_confirm.assert_called_once_with(owner, expected_destination)
        mocked_copy.assert_called_once_with("C:/drop.txt", expected_destination)
        mocked_refresh.assert_called_once_with(owner, affected_dirs=["C:/current"])

    def test_tree_pane_drag_move_refreshes_source_and_target_folders(self):
        filelist = __import__("controls.filelist", fromlist=["_refresh_after_fs_change"])
        drag_and_drop = __import__("controls.drag_and_drop", fromlist=["TreeDropTarget"])
        owner = types.SimpleNamespace(path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"), tree=mock.MagicMock())
        target_item = mock.MagicMock()
        target_item.IsOk.return_value = True
        owner.tree.HitTest.return_value = (target_item, 0)
        owner.tree.GetItemData.return_value = os.path.join("C:/current", "folder")

        with mock.patch.object(drag_and_drop, "_build_non_conflicting_path", side_effect=lambda path: path), \
             mock.patch.object(drag_and_drop.shutil, "move") as mocked_move, \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(drag_and_drop.os.path, "isdir", side_effect=lambda path: path in {"C:/source", os.path.join("C:/current", "folder")}), \
             mock.patch.object(drag_and_drop.os.path, "exists", side_effect=lambda path: path == "C:/source/old.txt"):
            drop_target = drag_and_drop.TreeDropTarget(owner)
            drop_target.text_data.GetText = mock.MagicMock(return_value=drag_and_drop.INTERNAL_DRAG_MARKER + "\nC:/source/old.txt")
            with mock.patch.object(drop_target, "GetData", return_value=True):
                result = drop_target.OnDrop(10, 20)

        expected_destination = os.path.join("C:/current", "folder", "old.txt")
        self.assertTrue(result)
        mocked_move.assert_called_once_with("C:/source/old.txt", expected_destination)
        mocked_refresh.assert_called_once_with(owner, affected_dirs=[os.path.join("C:/current", "folder"), "C:/source"])

    def test_drop_targets_implement_ondata_for_wx_drag_transfer(self):
        filelist = __import__("controls.filelist", fromlist=["FileListDropTarget"])
        drag_and_drop = __import__("controls.drag_and_drop", fromlist=["TreeDropTarget", "FileListDropTarget"])
        owner = types.SimpleNamespace(path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"), list=mock.MagicMock())
        owner.list.HitTest.return_value = (wx.NOT_FOUND, 0)

        drop_target = filelist.FileListDropTarget(owner)
        drop_target.file_data.GetFilenames = mock.MagicMock(return_value=["C:/drop.txt"])
        drop_target.text_data.GetText = mock.MagicMock(return_value=drag_and_drop.INTERNAL_DRAG_MARKER + "\nC:/drop.txt")
        with mock.patch.object(drop_target, "GetData", return_value=True), \
             mock.patch.object(filelist, "_build_non_conflicting_path", side_effect=lambda path: path), \
             mock.patch.object(filelist.shutil, "move") as mocked_move, \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(filelist.os.path, "isdir", side_effect=lambda path: path == "C:/current"), \
             mock.patch.object(filelist.os.path, "exists", side_effect=lambda path: path in {"C:/current", "C:/drop.txt"}):
            result = drop_target.OnData(0, 0, wx.DragCopy)

        self.assertEqual(result, wx.DragMove)
        mocked_move.assert_called_once_with("C:/drop.txt", os.path.join("C:/current", "drop.txt"))
        mocked_refresh.assert_called_once_with(owner, affected_dirs=["C:/current"])

    def test_handle_file_ops_shortcut_supports_delete_key(self):
        filelist = __import__("controls.filelist", fromlist=["handle_file_ops_shortcut", "on_list_delete", "on_tree_delete"])
        owner = types.SimpleNamespace(
            list=object(),
            tree=object(),
        )
        focus = types.SimpleNamespace(GetParent=lambda: owner.list)
        event = types.SimpleNamespace(ControlDown=mock.MagicMock(return_value=False), GetKeyCode=mock.MagicMock(return_value=filelist.wx.WXK_DELETE))

        with mock.patch.object(filelist.wx.Window, "FindFocus", return_value=focus), \
             mock.patch.object(filelist, "on_list_delete") as mocked_list_delete, \
             mock.patch.object(filelist, "on_tree_delete") as mocked_tree_delete:
            result = filelist.handle_file_ops_shortcut(owner, event)

        self.assertTrue(result)
        mocked_list_delete.assert_called_once_with(owner, None)
        mocked_tree_delete.assert_not_called()

    def test_handle_file_ops_shortcut_supports_shift_delete_key(self):
        filelist = __import__("controls.filelist", fromlist=["handle_file_ops_shortcut", "on_list_delete_permanent", "on_tree_delete_permanent"])
        owner = types.SimpleNamespace(
            list=object(),
            tree=object(),
        )
        focus = types.SimpleNamespace(GetParent=lambda: owner.list)
        event = types.SimpleNamespace(ControlDown=mock.MagicMock(return_value=False), ShiftDown=mock.MagicMock(return_value=True), GetKeyCode=mock.MagicMock(return_value=ord("D")))

        with mock.patch.object(filelist.wx.Window, "FindFocus", return_value=focus), \
             mock.patch.object(filelist, "on_list_delete_permanent") as mocked_delete_permanent, \
             mock.patch.object(filelist, "on_tree_delete_permanent") as mocked_tree_delete_permanent:
            result = filelist.handle_file_ops_shortcut(owner, event)

        self.assertTrue(result)
        mocked_delete_permanent.assert_called_once_with(owner, None)
        mocked_tree_delete_permanent.assert_not_called()

    def test_handle_file_ops_shortcut_supports_print_key(self):
        filelist = __import__("controls.filelist", fromlist=["handle_file_ops_shortcut", "on_list_print", "on_tree_delete"])
        owner = types.SimpleNamespace(
            list=object(),
            tree=object(),
        )
        focus = types.SimpleNamespace(GetParent=lambda: owner.list)
        event = types.SimpleNamespace(ControlDown=mock.MagicMock(return_value=True), GetKeyCode=mock.MagicMock(return_value=ord("P")))

        with mock.patch.object(filelist.wx.Window, "FindFocus", return_value=focus), \
             mock.patch.object(filelist, "on_list_print") as mocked_list_print, \
             mock.patch.object(filelist, "on_tree_delete") as mocked_tree_delete:
            result = filelist.handle_file_ops_shortcut(owner, event)

        self.assertTrue(result)
        mocked_list_print.assert_called_once_with(owner, None)
        mocked_tree_delete.assert_not_called()

    def test_remove_tree_item_for_path_selects_immediate_parent_folder(self):
        filelist = __import__("controls.filelist", fromlist=["_remove_tree_item_for_path"])
        owner = types.SimpleNamespace(tree=mock.MagicMock())
        root = mock.MagicMock()
        root.IsOk.return_value = True
        parent = mock.MagicMock()
        parent.IsOk.return_value = True
        deleted_item = mock.MagicMock()
        deleted_item.IsOk.return_value = True
        owner.tree.GetRootItem.return_value = root
        owner.tree.GetItemParent.return_value = parent
        owner.tree.GetChildrenCount.return_value = 1

        with mock.patch.object(filelist, "_find_tree_item_without_expanding", return_value=deleted_item):
            filelist._remove_tree_item_for_path(owner, "C:/folder/file.txt")

        owner.tree.SelectItem.assert_called_once_with(parent)

    def test_copy_and_paste_reads_native_explorer_clipboard(self):
        copy_and_paste = __import__("file_operations.copy_and_paste", fromlist=["_get_clipboard_paths", "_get_clipboard_mode", "CLIPBOARD_MODE_COPY"])
        owner = types.SimpleNamespace(file_clipboard_paths=[], file_clipboard_mode=None)
        fake_clipboard = mock.MagicMock()
        fake_clipboard.Open.return_value = True
        fake_data = mock.MagicMock()
        fake_data.GetFilenames.return_value = ["C:/explorer/source.txt"]
        fake_clipboard.GetData.return_value = True

        with mock.patch.object(copy_and_paste.wx, "TheClipboard", fake_clipboard), \
             mock.patch.object(copy_and_paste.wx, "FileDataObject", return_value=fake_data):
            self.assertEqual(copy_and_paste._get_clipboard_paths(owner), [os.path.normpath("C:/explorer/source.txt")])
            self.assertEqual(copy_and_paste._get_clipboard_mode(owner), copy_and_paste.CLIPBOARD_MODE_COPY)

    def test_copy_and_paste_writes_native_explorer_clipboard(self):
        copy_and_paste = __import__("file_operations.copy_and_paste", fromlist=["_set_clipboard", "CLIPBOARD_MODE_COPY"])
        owner = types.SimpleNamespace(file_clipboard_paths=[], file_clipboard_mode=None)
        fake_clipboard = mock.MagicMock()
        fake_clipboard.Open.return_value = True
        fake_data = mock.MagicMock()

        with mock.patch.object(copy_and_paste.wx, "TheClipboard", fake_clipboard), \
             mock.patch.object(copy_and_paste.wx, "FileDataObject", return_value=fake_data):
            copy_and_paste._set_clipboard(owner, ["C:/source.txt"], copy_and_paste.CLIPBOARD_MODE_COPY)

        fake_clipboard.SetData.assert_called_once_with(fake_data)
        fake_clipboard.Flush.assert_called_once()

    def test_paste_prompts_before_overwriting_existing_file(self):
        filelist = __import__("controls.filelist", fromlist=["paste_into_path", "_confirm_overwrite_existing_path"])
        owner = types.SimpleNamespace(
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"),
            file_clipboard_paths=["C:/source.txt"],
            file_clipboard_mode=filelist.CLIPBOARD_MODE_COPY,
            current_preview_path=None,
        )

        expected_destination = os.path.normpath(os.path.join("C:/current", "source.txt"))
        with mock.patch.object(filelist, "_can_paste_into_directory", return_value=True), \
             mock.patch.object(filelist, "_get_clipboard_mode", return_value=filelist.CLIPBOARD_MODE_COPY), \
             mock.patch.object(filelist, "_get_clipboard_paths", return_value=["C:/source.txt"]), \
             mock.patch.object(filelist.os.path, "isdir", side_effect=lambda path: os.path.normpath(path) == os.path.normpath("C:/current")), \
             mock.patch.object(filelist.os.path, "exists", side_effect=lambda path: os.path.normpath(path) in {os.path.normpath("C:/source.txt"), expected_destination}), \
             mock.patch.object(filelist, "_confirm_overwrite_existing_path", return_value=True) as mocked_confirm, \
             mock.patch.object(filelist.os, "remove") as mocked_remove, \
             mock.patch.object(filelist.shutil, "copy2") as mocked_copy, \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(filelist, "update_list_toolbar_buttons"), \
             mock.patch.object(filelist.wx, "MessageBox"):
            filelist.paste_into_path(owner, "C:/current")

        mocked_confirm.assert_called_once_with(owner, expected_destination)
        mocked_remove.assert_called_once_with(expected_destination)
        mocked_copy.assert_called_once_with(os.path.normpath("C:/source.txt"), expected_destination)
        mocked_refresh.assert_called_once_with(owner, affected_dirs=[os.path.normpath("C:/current")], preferred_preview_path=None)

    def test_paste_cut_refreshes_source_folder_tree(self):
        filelist = __import__("controls.filelist", fromlist=["paste_into_path", "CLIPBOARD_MODE_CUT"])
        owner = types.SimpleNamespace(
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"),
            file_clipboard_paths=["C:/source/old.txt"],
            file_clipboard_mode=filelist.CLIPBOARD_MODE_CUT,
            current_preview_path=None,
        )

        with mock.patch.object(filelist, "_can_paste_into_directory", return_value=True), \
             mock.patch.object(filelist, "_get_clipboard_mode", return_value=filelist.CLIPBOARD_MODE_CUT), \
             mock.patch.object(filelist, "_get_clipboard_paths", return_value=["C:/source/old.txt"]), \
             mock.patch.object(filelist.os.path, "exists", side_effect=lambda path: os.path.normpath(path) in {os.path.normpath("C:/source/old.txt")}), \
             mock.patch.object(filelist.os.path, "isdir", side_effect=lambda path: os.path.normpath(path) in {os.path.normpath("C:/current"), os.path.normpath("C:/source")}), \
             mock.patch.object(filelist.shutil, "move") as mocked_move, \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(filelist, "update_list_toolbar_buttons"), \
             mock.patch.object(filelist.wx, "MessageBox"):
            filelist.paste_into_path(owner, "C:/current")

        mocked_move.assert_called_once_with(os.path.normpath("C:/source/old.txt"), os.path.normpath(os.path.join("C:/current", "old.txt")))
        mocked_refresh.assert_called_once_with(owner, affected_dirs=[os.path.normpath("C:/current"), os.path.normpath("C:/source")], preferred_preview_path=None)

    def test_list_rename_refreshes_only_renamed_item(self):
        filelist = __import__("controls.filelist", fromlist=["on_list_rename", "_refresh_after_fs_change", "select_list_item_by_path"])
        owner = types.SimpleNamespace(
            list=mock.MagicMock(),
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"),
            load_folder=mock.MagicMock(),
            tree=mock.MagicMock(),
            current_preview_path=None,
        )
        owner.list.GetFirstSelected.return_value = 0
        owner.list.GetItemText.return_value = "old.txt"
        owner.list.GetNextSelected.return_value = filelist.wx.NOT_FOUND
        owner.tree.GetSelection.return_value = None

        dialog = mock.MagicMock()
        dialog.ShowModal.return_value = filelist.wx.ID_OK
        dialog.GetValue.return_value = "new.txt"

        with mock.patch.object(filelist.os, "rename") as mocked_rename, \
             mock.patch.object(filelist.wx, "TextEntryDialog", return_value=dialog), \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(filelist, "select_list_item_by_path") as mocked_select_list:
            filelist.on_list_rename(owner, None)

        expected_old = os.path.join("C:/current", "old.txt")
        expected_new = os.path.join("C:/current", "new.txt")
        mocked_rename.assert_called_once_with(expected_old, expected_new)
        mocked_refresh.assert_not_called()
        mocked_select_list.assert_called_once_with(owner, expected_new)

    def test_list_rename_updates_item_path_mapping(self):
        filelist = __import__("controls.filelist", fromlist=["on_list_rename", "_refresh_after_fs_change", "select_list_item_by_path"])
        owner = types.SimpleNamespace(
            list=mock.MagicMock(),
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"),
            _list_item_paths={0: os.path.join("C:/current", "old.txt"), 1: os.path.join("C:/current", "other.txt")},
            load_folder=mock.MagicMock(),
            tree=mock.MagicMock(),
            current_preview_path=None,
        )
        owner.list.GetFirstSelected.return_value = 0
        owner.list.GetNextSelected.return_value = filelist.wx.NOT_FOUND
        owner.list.GetItemCount.return_value = 1
        owner.list.GetItemText.side_effect = ["old.txt", "old.txt"]

        dialog = mock.MagicMock()
        dialog.ShowModal.return_value = filelist.wx.ID_OK
        dialog.GetValue.return_value = "new.txt"

        with mock.patch.object(filelist.os, "rename") as mocked_rename, \
             mock.patch.object(filelist.wx, "TextEntryDialog", return_value=dialog), \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(filelist, "select_list_item_by_path") as mocked_select_list:
            filelist.on_list_rename(owner, None)

        self.assertEqual(owner._list_item_paths[0], os.path.join("C:/current", "new.txt"))
        mocked_rename.assert_called_once_with(os.path.join("C:/current", "old.txt"), os.path.join("C:/current", "new.txt"))
        mocked_refresh.assert_not_called()
        mocked_select_list.assert_called_once_with(owner, os.path.join("C:/current", "new.txt"))

    def test_handle_rename_refresh_updates_path_box_when_current_folder_is_renamed(self):
        filelist = __import__("controls.filelist", fromlist=["_handle_rename_refresh", "select_list_item_by_path"])
        old_path = os.path.join("C:/current", "old_folder")
        new_path = os.path.join("C:/current", "new_folder")
        path_box = types.SimpleNamespace(GetValue=lambda: old_path, SetValue=mock.MagicMock())
        owner = types.SimpleNamespace(
            path_box=path_box,
            tree=mock.MagicMock(),
            list=mock.MagicMock(),
            current_preview_path=None,
            load_folder=mock.MagicMock(),
        )

        with mock.patch.object(filelist, "_refresh_renamed_list_item"), \
             mock.patch.object(filelist, "_refresh_renamed_tree_item"), \
             mock.patch.object(filelist, "select_list_item_by_path"):
            filelist._handle_rename_refresh(owner, old_path, new_path)

        path_box.SetValue.assert_called_once_with(new_path)
        owner.load_folder.assert_called_once_with(new_path)

    def test_rename_dialog_uses_localized_ok_and_cancel_labels(self):
        filelist = __import__("controls.filelist", fromlist=["_prompt_rename_name", "create_new_folder"])
        owner = types.SimpleNamespace()

        dialog = mock.MagicMock()
        dialog.ShowModal.return_value = filelist.wx.ID_OK
        dialog.GetValue.return_value = "new_name"

        with mock.patch.object(filelist.wx, "TextEntryDialog", return_value=dialog) as mocked_dialog:
            filelist._prompt_rename_name(owner, "old_name")

        mocked_dialog.assert_called_once()
        dialog.SetOKCancelLabels.assert_called_once_with(filelist.tr("ok_button"), filelist.tr("cancel_button"))

        dialog2 = mock.MagicMock()
        dialog2.ShowModal.return_value = filelist.wx.ID_OK
        dialog2.GetValue.return_value = "new_folder"
        owner.path_box = types.SimpleNamespace(GetValue=lambda: "C:/current")

        with mock.patch.object(filelist.wx, "TextEntryDialog", return_value=dialog2) as mocked_dialog2:
            filelist.create_new_folder(owner)

        mocked_dialog2.assert_called_once()
        dialog2.SetOKCancelLabels.assert_called_once_with(filelist.tr("ok_button"), filelist.tr("cancel_button"))

    def test_create_new_folder_refreshes_parent_folder_in_tree(self):
        filelist = __import__("controls.filelist", fromlist=["create_new_folder", "_refresh_after_fs_change"])
        owner = types.SimpleNamespace(path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"))

        dialog = mock.MagicMock()
        dialog.ShowModal.return_value = filelist.wx.ID_OK
        dialog.GetValue.return_value = "new_folder"
        target_dir = os.path.normpath("C:/current")
        parent_dir = os.path.normpath(os.path.dirname(target_dir))

        with mock.patch.object(filelist.os, "makedirs") as mocked_makedirs, \
             mock.patch.object(filelist.os.path, "isdir", side_effect=lambda path: os.path.normpath(path) in {target_dir, parent_dir}), \
             mock.patch.object(filelist.wx, "TextEntryDialog", return_value=dialog), \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh:
            filelist.create_new_folder(owner)

        expected_folder = os.path.join("C:/current", "new_folder")
        mocked_makedirs.assert_called_once_with(expected_folder, exist_ok=False)
        affected_dirs = mocked_refresh.call_args.kwargs["affected_dirs"]
        self.assertEqual(len(affected_dirs), 2)
        self.assertEqual(os.path.normpath(affected_dirs[0]), os.path.normpath(target_dir))
        self.assertEqual(os.path.normpath(affected_dirs[1]), os.path.normpath(parent_dir))

    def test_create_new_folder_selects_new_folder_in_tree_and_list(self):
        filelist = __import__("controls.filelist", fromlist=["create_new_folder", "_refresh_after_fs_change"])
        owner = types.SimpleNamespace(
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"),
            select_tree_item_by_path=mock.Mock(),
            select_list_item_by_path=mock.Mock(),
        )

        dialog = mock.MagicMock()
        dialog.ShowModal.return_value = filelist.wx.ID_OK
        dialog.GetValue.return_value = "new_folder"
        current_dir = "C:/current"
        target_dir = os.path.normpath(current_dir)
        parent_dir = os.path.normpath(os.path.dirname(target_dir))
        expected_folder = os.path.join(current_dir, "new_folder")

        with mock.patch.object(filelist.os, "makedirs") as mocked_makedirs, \
             mock.patch.object(filelist.os.path, "isdir", side_effect=lambda path: os.path.normpath(path) in {target_dir, parent_dir}), \
             mock.patch.object(filelist.wx, "TextEntryDialog", return_value=dialog), \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh:
            filelist.create_new_folder(owner)

        mocked_makedirs.assert_called_once_with(expected_folder, exist_ok=False)
        mocked_refresh.assert_called_once_with(owner, affected_dirs=[current_dir, parent_dir], preferred_preview_path=expected_folder)

    def test_tree_rename_uses_selected_tree_path_without_parent_refresh(self):
        filelist = __import__("controls.filelist", fromlist=["on_tree_rename", "_refresh_after_fs_change"])
        owner = types.SimpleNamespace(tree=mock.MagicMock())
        tree_path = os.path.join("C:/current", "old.txt")

        dialog = mock.MagicMock()
        dialog.ShowModal.return_value = filelist.wx.ID_OK
        dialog.GetValue.return_value = "new.txt"

        with mock.patch.object(filelist.os, "rename") as mocked_rename, \
             mock.patch.object(filelist.wx, "TextEntryDialog", return_value=dialog), \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(filelist, "_resolve_tree_selection_path", return_value=tree_path), \
             mock.patch.object(filelist, "_find_tree_item_without_expanding", return_value=None):
            filelist.on_tree_rename(owner, None)

        expected_old = tree_path
        expected_new = os.path.join("C:/current", "new.txt")
        mocked_rename.assert_called_once_with(expected_old, expected_new)
        mocked_refresh.assert_not_called()

    def test_tree_rename_refreshes_folder_subtree_after_renaming(self):
        filelist = __import__("controls.filelist", fromlist=["_refresh_renamed_tree_item"])
        item = mock.MagicMock()
        item.IsOk.return_value = True
        owner = types.SimpleNamespace(tree=mock.MagicMock())
        old_path = os.path.join("C:/current", "old_folder")
        new_path = os.path.join("C:/current", "new_folder")

        with mock.patch.object(filelist, "_find_tree_item_without_expanding", return_value=item), \
             mock.patch.object(filelist.tree_utils, "refresh_tree_subtree") as mocked_refresh_subtree, \
             mock.patch.object(filelist.os.path, "isdir", side_effect=lambda path: os.path.normpath(path) == os.path.normpath(new_path)):
            result = filelist._refresh_renamed_tree_item(owner, old_path, new_path)

        self.assertTrue(result)
        owner.tree.SetItemText.assert_called_once_with(item, "new_folder")
        owner.tree.SetItemData.assert_called_once_with(item, new_path)
        mocked_refresh_subtree.assert_called_once_with(owner, item, new_path)

    def test_list_rename_keeps_renamed_item_selected(self):
        filelist = __import__("controls.filelist", fromlist=["on_list_rename", "_refresh_after_fs_change", "select_list_item_by_path"])
        owner = types.SimpleNamespace(
            list=mock.MagicMock(),
            path_box=types.SimpleNamespace(GetValue=lambda: "C:/current"),
            load_folder=mock.MagicMock(),
            tree=mock.MagicMock(),
            current_preview_path=None,
        )
        owner.list.GetFirstSelected.return_value = 0
        owner.list.GetItemText.return_value = "old.txt"
        owner.list.GetNextSelected.return_value = filelist.wx.NOT_FOUND

        dialog = mock.MagicMock()
        dialog.ShowModal.return_value = filelist.wx.ID_OK
        dialog.GetValue.return_value = "new.txt"

        with mock.patch.object(filelist.os, "rename") as mocked_rename, \
             mock.patch.object(filelist.wx, "TextEntryDialog", return_value=dialog), \
             mock.patch.object(filelist, "_refresh_after_fs_change") as mocked_refresh, \
             mock.patch.object(filelist, "select_list_item_by_path") as mocked_select_list:
            filelist.on_list_rename(owner, None)

        expected_old = os.path.join("C:/current", "old.txt")
        expected_new = os.path.join("C:/current", "new.txt")
        mocked_rename.assert_called_once_with(expected_old, expected_new)
        mocked_refresh.assert_not_called()
        mocked_select_list.assert_called_once_with(owner, expected_new)

    def test_delete_tree_item_keeps_parent_selected_instead_of_root(self):
        filelist = __import__("controls.filelist", fromlist=["_remove_tree_item_for_path"])

        class FakeItem:
            def __init__(self, ok=True):
                self._ok = ok
                self.parent = None

            def IsOk(self):
                return self._ok

        class FakeTree:
            def __init__(self):
                self.selected = None
                self.deleted = None
                self.root = FakeItem()
                self.parent = FakeItem()
                self.item = FakeItem()
                self.item.parent = self.parent

            def GetRootItem(self):
                return self.root

            def GetItemParent(self, item):
                return item.parent if item.parent is not None else FakeItem(ok=False)

            def GetChildrenCount(self, item):
                return 0

            def AppendItem(self, parent, label):
                return FakeItem()

            def Delete(self, item):
                self.deleted = item

            def SelectItem(self, item):
                self.selected = item

        tree = FakeTree()
        owner = types.SimpleNamespace(tree=tree)

        with mock.patch.object(filelist, "_find_tree_item_without_expanding", return_value=tree.item):
            filelist._remove_tree_item_for_path(owner, "C:/current/old.txt")

        self.assertIs(tree.selected, tree.parent)
        self.assertIs(tree.deleted, tree.item)

    def test_list_panel_allows_multiple_selection_style(self):
        filelist = __import__("controls.filelist", fromlist=["build_list_panel"])

        class _FakePanel:
            def __init__(self, *args, **kwargs):
                self.SetSizer = mock.MagicMock()

        class _FakeIconManager:
            def get_bitmap(self, _name, size=(16, 16)):
                return mock.MagicMock(IsOk=mock.MagicMock(return_value=True))

        owner = types.SimpleNamespace(
            icon_manager=_FakeIconManager(),
            list_host_panel=None,
            list_toolbar=None,
            list_scan_btn=None,
            list_open_btn=None,
            list_rename_btn=None,
            list_new_folder_btn=None,
            list_copy_btn=None,
            list_cut_btn=None,
            list_paste_btn=None,
            list_delete_btn=None,
            filter_label=None,
            search_box=None,
        )

        with mock.patch.object(filelist, "update_list_toolbar_buttons"), \
             mock.patch.object(filelist.image_utils, "create_bitmap_button2", return_value=mock.MagicMock()), \
             mock.patch.object(filelist.image_utils, "create_bitmap_button", return_value=mock.MagicMock()), \
             mock.patch.object(filelist.image_utils, "init_list_images"), \
             mock.patch.object(filelist, "tr", side_effect=lambda key, **kwargs: key), \
             mock.patch.object(filelist.wx, "Panel", side_effect=_FakePanel), \
             mock.patch.object(filelist.wx, "BoxSizer", return_value=mock.MagicMock(Add=mock.MagicMock())), \
             mock.patch.object(filelist.wx, "StaticText", return_value=mock.MagicMock()), \
             mock.patch.object(filelist.wx, "TextCtrl", return_value=mock.MagicMock(SetHint=mock.MagicMock())), \
             mock.patch.object(filelist.wx, "ListCtrl") as mocked_list_ctrl:
            filelist.build_list_panel(owner, object())

        style = mocked_list_ctrl.call_args.kwargs["style"]
        self.assertFalse(style & filelist.wx.LC_SINGLE_SEL)

    def test_on_pdf_page_drag_motion_ignores_non_pdf_preview(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="sample.png",
            _pdf_drag_start_panel=object(),
            _pdf_drag_start_pos=types.SimpleNamespace(x=10, y=10),
        )
        event = types.SimpleNamespace(
            Dragging=mock.MagicMock(return_value=True),
            LeftIsDown=mock.MagicMock(return_value=True),
            GetPosition=mock.MagicMock(return_value=types.SimpleNamespace(x=20, y=20)),
        )
        page_panel = object()

        with mock.patch.object(file_preview.pdf_dragdrop, "start_pdf_page_drag") as mocked_start_drag, \
             mock.patch.object(file_preview, "get_pdf_page_panel_from_event", return_value=page_panel), \
             mock.patch.object(file_preview, "is_pdf_file", return_value=False):
            file_preview.on_pdf_page_drag_motion(owner, event)

        mocked_start_drag.assert_not_called()

    def test_load_all_click_regenerates_full_office_preview(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="sample.docx",
            preview_load_all_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            busy_cursor=lambda: file_preview.nullcontext(),
        )

        with mock.patch.object(file_preview, "_get_preview_owner_from_event", return_value=owner), \
             mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.office_preview, "can_preview_office", return_value=True), \
             mock.patch.object(file_preview.office_preview, "get_office_document_page_count", return_value=18), \
             mock.patch.object(file_preview.office_preview, "convert_office_to_preview_pdf") as mocked_convert, \
             mock.patch.object(file_preview, "show_pdf_feed") as mocked_show_pdf_feed, \
             mock.patch.object(file_preview, "get_pdf_page_count", return_value=18), \
             mock.patch("controls.file_preview.os.path.isfile", return_value=True), \
             mock.patch.object(file_preview.pdf_utils, "_get_show_pages_limit_for_path", return_value=10):
            mocked_convert.return_value = "full_preview.pdf"
            file_preview.on_preview_load_all_pages(types.SimpleNamespace())

        mocked_convert.assert_called_once_with("sample.docx", max_pages=18)
        mocked_show_pdf_feed.assert_called_once_with(owner, "full_preview.pdf", force_all_pages=True)
        owner.preview_load_all_btn.Enable.assert_any_call(False)

    def test_import_from_file_imports_all_selected_files_in_sequence(self):
        file_preview = importlib.import_module("controls.file_preview")
        owner = types.SimpleNamespace(
            current_preview_path="target.pdf",
            busy_cursor=lambda: file_preview.nullcontext(),
        )

        with mock.patch.object(file_preview, "_get_preview_owner_from_event", return_value=owner), \
             mock.patch.object(file_preview, "is_pdf_file", return_value=True), \
             mock.patch.object(file_preview, "_show_import_pdf_dialog", return_value={
                 "source_paths": ["z-first.pdf", "a-second.pdf"],
                 "insert_at_index": 2,
             }), \
             mock.patch.object(file_preview, "get_pdf_page_count", side_effect=[10, 13, 18]) as mocked_count, \
             mock.patch.object(file_preview, "show_pdf_feed") as mocked_show_pdf_feed, \
             mock.patch.object(file_preview, "update_pdf_save_button_state") as mocked_update_save, \
             mock.patch.object(file_preview, "import_pdf_pages") as mocked_import:
            file_preview.on_preview_import_from_file(types.SimpleNamespace())

        self.assertEqual(mocked_import.call_args_list, [
            mock.call("target.pdf", "z-first.pdf", 2),
            mock.call("target.pdf", "a-second.pdf", 5),
        ])
        self.assertEqual(mocked_count.call_args_list, [mock.call("target.pdf")] * 3)
        mocked_show_pdf_feed.assert_called_once_with(owner, "target.pdf")
        mocked_update_save.assert_called_once_with(owner)

    def test_import_dialog_preserves_picker_order_and_reads_controls_before_destroy(self):
        file_preview = importlib.import_module("controls.file_preview")
        picker = mock.MagicMock()
        picker.ShowModal.return_value = wx.ID_OK
        paths = [r"C:\scans\z first.pdf", r"C:\scans\a; second.tiff"]
        picker.GetPaths.return_value = paths
        dialog = mock.MagicMock()
        source = mock.MagicMock()
        browse = mock.MagicMock()
        destroyed = False

        def show_dialog():
            browse.Bind.call_args.args[1](None)
            return wx.ID_OK

        def read_source():
            self.assertFalse(destroyed)
            return source.SetValue.call_args.args[0]

        def destroy_dialog():
            nonlocal destroyed
            destroyed = True

        dialog.ShowModal.side_effect = show_dialog
        dialog.Destroy.side_effect = destroy_dialog
        source.GetValue.side_effect = read_source

        with mock.patch.object(file_preview.wx, "ID_OK", wx.ID_OK), \
             mock.patch.object(file_preview.wx, "FD_OPEN", wx.FD_OPEN), \
             mock.patch.object(file_preview.wx, "FD_FILE_MUST_EXIST", wx.FD_FILE_MUST_EXIST), \
             mock.patch.object(file_preview.wx, "FD_MULTIPLE", wx.FD_MULTIPLE), \
             mock.patch.object(file_preview.wx, "FileDialog", return_value=picker) as create_picker, \
             mock.patch.object(file_preview, "_build_pdf_import_destination_controls", return_value={
                 "sizer": mock.MagicMock(),
                 "at_begin": mock.MagicMock(GetValue=lambda: True),
                 "after_page": mock.MagicMock(GetValue=lambda: False),
                 "at_end": mock.MagicMock(GetValue=lambda: False),
                 "page_number": mock.MagicMock(GetValue=lambda: 1),
             }), \
             mock.patch.object(file_preview.wx, "Dialog", return_value=dialog), \
             mock.patch.object(file_preview.wx, "Panel", return_value=mock.MagicMock()), \
             mock.patch.object(file_preview.wx, "StaticText", return_value=mock.MagicMock()), \
             mock.patch.object(file_preview.wx, "TextCtrl", return_value=source), \
             mock.patch.object(file_preview.wx, "Button", return_value=browse), \
             mock.patch.object(file_preview.wx, "BoxSizer", return_value=mock.MagicMock()), \
             mock.patch.object(file_preview, "_restore_dialog_geometry"), \
             mock.patch.object(file_preview, "_save_dialog_geometry"), \
             mock.patch.object(file_preview, "create_ok_cancel_row", return_value=(mock.MagicMock(), mock.MagicMock(), mock.MagicMock())):
            result = file_preview._show_import_pdf_dialog(types.SimpleNamespace(), 1)

        self.assertEqual(result, {"source_paths": paths, "insert_at_index": 0})
        self.assertTrue(destroyed)
        picker.Destroy.assert_called_once()
        self.assertTrue(create_picker.call_args.kwargs["style"] & wx.FD_MULTIPLE)
        wildcard = create_picker.call_args.kwargs["wildcard"]
        self.assertIn("*.png", wildcard)
        self.assertIn("*.jpg", wildcard)
        self.assertIn("*.pdf", wildcard)

    def test_import_pdf_pages_accepts_images_by_converting_them_to_pdf_pages(self):
        temp_dir = tempfile.mkdtemp(prefix="pdf-import-image-")
        self.addCleanup(lambda: shutil.rmtree(temp_dir, ignore_errors=True))
        target_path = os.path.join(temp_dir, "target.pdf")
        source_path = os.path.join(temp_dir, "source.png")

        target_doc = fitz.open()
        target_doc.new_page(width=200, height=200)
        target_doc.save(target_path)
        target_doc.close()

        pix = fitz.Pixmap(fitz.csRGB, 80, 90, b"\x00" * (80 * 90 * 3), 0)
        pix.save(source_path)

        pdf_utils.import_pdf_pages(target_path, source_path, 0)

        with fitz.open(target_path) as doc:
            self.assertEqual(len(doc), 2)

    def test_load_all_button_enabled_for_office_preview_when_limit_active(self):
        file_preview = _import_file_preview_with_mocked_wx()
        owner = types.SimpleNamespace(
            current_preview_path="sample.docx",
            selected_pdf_page_panel=None,
            preview_rotate_menu_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_import_from_file_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_export_pages_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_move_page_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_remove_page_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_adjust_page_width_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_optimize_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
            preview_load_all_btn=types.SimpleNamespace(Enable=mock.MagicMock()),
        )

        with mock.patch.object(file_preview, "is_pdf_file", return_value=False), \
             mock.patch.object(file_preview.office_preview, "can_preview_office", return_value=True), \
             mock.patch.object(file_preview.office_preview, "get_office_document_page_count", return_value=3), \
             mock.patch.object(file_preview.pdf_utils, "_get_show_pages_limit_for_path", return_value=2):
            file_preview.update_page_buttons_state(owner)

        owner.preview_load_all_btn.Enable.assert_called_once_with(True)

    def test_office_document_page_count_uses_power_shell_before_export(self):
        office_preview = __import__("file_operations.office_preview", fromlist=["get_office_document_page_count"])

        with mock.patch.object(office_preview, "can_preview_office", return_value=True), \
             mock.patch.object(office_preview.subprocess, "run") as mocked_run, \
             mock.patch.object(office_preview, "_safe_remove_file"):
            mocked_run.return_value.returncode = 0
            mocked_run.return_value.stdout = "12\n"
            self.assertEqual(office_preview.get_office_document_page_count("sample.docx"), 12)

        mocked_run.assert_called_once()

    def test_is_office_file_open_uses_timeout_guard_for_hung_office_check(self):
        office_preview = __import__("file_operations.office_preview", fromlist=["is_office_file_open"])

        with mock.patch.object(office_preview.sys, "platform", "win32"), \
             mock.patch.object(office_preview, "win32_client", mock.Mock()), \
             mock.patch.object(office_preview.threading, "Thread") as mocked_thread:
            worker = mock.Mock()
            worker.is_alive.return_value = True
            mocked_thread.return_value = worker
            with mock.patch("controls.file_preview.os.path.isfile", return_value=True):
                self.assertFalse(office_preview.is_office_file_open("sample.docx"))

        mocked_thread.assert_called_once()
        worker.start.assert_called_once()
        worker.join.assert_called_once_with(timeout=office_preview._OFFICE_OPEN_CHECK_TIMEOUT)

    def test_office_exports_create_private_instances_instead_of_reusing_running_app(self):
        office_preview = __import__("file_operations.office_preview", fromlist=["_export_word_to_pdf", "_export_excel_to_pdf", "_export_powerpoint_to_pdf"])

        cases = [
            ("Word.Application", ".docx", "_export_word_to_pdf", "ExportAsFixedFormat", True),
            ("Excel.Application", ".xlsx", "_export_excel_to_pdf", "ExportAsFixedFormat", True),
            ("PowerPoint.Application", ".pptx", "_export_powerpoint_to_pdf", "SaveAs", False),
        ]

        for app_name, ext, export_name, export_method, expect_workbook_window_hiding in cases:
            with self.subTest(app_name=app_name):
                target_path = f"C:/temp/report{ext}"
                fake_app = mock.Mock()
                fake_document = mock.Mock()
                fake_app.Documents.Open.return_value = fake_document
                fake_app.Workbooks.Open.return_value = mock.Mock()
                fake_app.Presentations.Open.return_value = mock.Mock()

                with mock.patch.object(office_preview, "win32_client", mock.Mock()), \
                     mock.patch.object(office_preview, "pythoncom", mock.Mock()), \
                     mock.patch.object(office_preview.win32_client, "GetActiveObject") as mocked_get_active_object, \
                     mock.patch.object(office_preview.win32_client, "DispatchEx", return_value=fake_app):
                    getattr(office_preview, export_name)(target_path, "preview.pdf")

                mocked_get_active_object.assert_not_called()
                office_preview.win32_client.DispatchEx.assert_called_once_with(app_name)
                getattr(fake_app, export_method.split("As")[0] if False else "Documents" if app_name.startswith("Word") else "Workbooks" if app_name.startswith("Excel") else "Presentations").Open.assert_called_once()
                if expect_workbook_window_hiding:
                    fake_app.Workbooks.Open.return_value.Windows.assert_called_once_with(1)
                    fake_app.Workbooks.Open.return_value.Windows.return_value.Visible = False


class OfficePreviewLimitTests(unittest.TestCase):
    def test_export_word_to_pdf_limits_page_range(self):
        office_preview = __import__("file_operations.office_preview", fromlist=["_export_word_to_pdf"])

        fake_app = mock.Mock()
        fake_doc = mock.Mock()
        fake_app.Documents.Open.return_value = fake_doc

        with mock.patch.object(office_preview, "win32_client", mock.Mock()), \
             mock.patch.object(office_preview, "_get_show_pages_limit_for_path", return_value=3):
            office_preview.win32_client.DispatchEx.return_value = fake_app
            office_preview._export_word_to_pdf("report.docx", "preview.pdf")

        fake_doc.ExportAsFixedFormat.assert_called_once_with("preview.pdf", 17, False, 0, 3, 1, 3)

    def test_convert_office_to_preview_pdf_limits_pages_after_export(self):
        office_preview = __import__("file_operations.office_preview", fromlist=["convert_office_to_preview_pdf"])

        calls = {"isfile": 0}

        def fake_isfile(path):
            calls["isfile"] += 1
            return calls["isfile"] >= 2

        with mock.patch.object(office_preview, "can_preview_office", return_value=True), \
             mock.patch.object(office_preview, "_build_cached_preview_pdf_path", return_value="preview.pdf"), \
             mock.patch.object(office_preview.os.path, "isfile", side_effect=fake_isfile), \
             mock.patch.object(office_preview.os.path, "exists", return_value=True), \
             mock.patch.object(office_preview, "_export_word_to_pdf"), \
             mock.patch.object(office_preview, "_limit_preview_pdf_pages") as mocked_limit, \
             mock.patch.object(office_preview.os, "replace"), \
             mock.patch.object(office_preview, "pythoncom", None), \
             mock.patch.object(office_preview.sys, "platform", "win32"):
            result = office_preview.convert_office_to_preview_pdf("report.docx")

        self.assertEqual(result, "preview.pdf")
        mocked_limit.assert_called_once_with("preview.pdf", __import__("file_operations.pdf_utils", fromlist=["DEFAULT_SHOW_PAGES_LIMIT"]).DEFAULT_SHOW_PAGES_LIMIT)

    def test_powerpoint_export_ignores_visibility_toggle_rejection(self):
        office_preview = __import__("file_operations.office_preview", fromlist=["_export_powerpoint_to_pdf"])

        fake_app = mock.Mock()
        fake_presentation = mock.Mock()
        fake_app.Presentations.Open.return_value = fake_presentation
        type(fake_app).Visible = mock.PropertyMock(side_effect=RuntimeError("Application.Visible : Invalid request. Hiding the application window is not allowed."))

        with mock.patch.object(office_preview, "win32_client", mock.Mock()), \
             mock.patch.object(office_preview, "pythoncom", mock.Mock()):
            office_preview.win32_client.DispatchEx.return_value = fake_app
            office_preview._export_powerpoint_to_pdf("report.pptx", "preview.pdf")

        fake_app.Presentations.Open.assert_called_once_with("report.pptx", ReadOnly=True, WithWindow=False)
        fake_presentation.SaveAs.assert_called_once_with("preview.pdf", 32)
        fake_presentation.Close.assert_called_once_with()
        fake_app.Quit.assert_called_once()

    def test_office_ps_scripts_open_files_read_only(self):
        office_preview = __import__("file_operations.office_preview", fromlist=["_build_office_ps_script"])

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as word_file, \
             tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as excel_file, \
             tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as ppt_file:
            word_script = office_preview._build_office_ps_script(word_file.name, output_pdf="preview.pdf")
            excel_script = office_preview._build_office_ps_script(excel_file.name, output_pdf="preview.pdf")
            ppt_script = office_preview._build_office_ps_script(ppt_file.name, output_pdf="preview.pdf")

        self.assertIn("Documents.Open($src, $false, $true)", word_script)
        self.assertIn("Workbooks.Open($src, $false, $true)", excel_script)
        self.assertIn("Presentations.Open($src, $true, $false, $false)", ppt_script)

        for path in (word_file.name, excel_file.name, ppt_file.name):
            if os.path.exists(path):
                os.remove(path)

    def test_export_word_to_pdf_releases_com_objects_on_exit(self):
        office_preview = __import__("file_operations.office_preview", fromlist=["_export_word_to_pdf"])

        fake_app = mock.Mock()
        fake_doc = mock.Mock()
        fake_app.Documents.Open.return_value = fake_doc

        with mock.patch.object(office_preview, "win32_client", mock.Mock()), \
             mock.patch.object(office_preview, "pythoncom", mock.Mock()), \
             mock.patch.object(office_preview, "_get_show_pages_limit_for_path", return_value=3):
            office_preview.win32_client.DispatchEx.return_value = fake_app
            office_preview._export_word_to_pdf("report.docx", "preview.pdf")

            fake_doc.Close.assert_called_once_with(False)
            fake_app.Quit.assert_called_once()
            office_preview.pythoncom.CoUninitialize.assert_called_once()


if __name__ == "__main__":
    unittest.main()
