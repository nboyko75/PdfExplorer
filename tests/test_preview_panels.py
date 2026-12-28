"""Native two-panel previews: ownership, commands, hiding and saved layout."""
import importlib
import os
from pathlib import Path
import tempfile
import unittest
from unittest import mock

import fitz
import wx
from preview_test_utils import wait_for_preview

from common import window_tools
from common.workspace_context import set_active_workspace
from controls.preview_panels import PreviewActivationFilter


class PreviewPanelTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = wx.App.Get() or wx.App(False)

    def setUp(self):
        self.main = importlib.import_module("main")
        self.preview = importlib.import_module("controls.file_preview")
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.saved = {}
        for target, name, replacement in (
            (self.main, "load_settings", lambda: dict(self.saved)),
            (window_tools, "load_settings", lambda: dict(self.saved)),
            (window_tools, "save_settings", self.saved.update),
        ):
            patcher = mock.patch.object(target, name, replacement)
            patcher.start()
            self.addCleanup(patcher.stop)
        self.frame = self.main.FileExplorer(initial_path=self.temp.name)
        self.workspace = self.frame.active_workspace
        self.controller = self.workspace.dual_preview
        self.left, self.right = self.controller.panes
        self.frame.Layout()
        self.paths = []
        for index in range(3):
            path = Path(self.temp.name) / f"document-{index}.pdf"
            with fitz.open() as doc:
                for page in range(3):
                    doc.new_page(width=200, height=300).insert_text((30, 40), f"File {index}, page {page}")
                doc.save(path)
            self.paths.append(str(path))

    def tearDown(self):
        for workspace in self.frame.workspaces:
            workspace._closing_workspace = True
            workspace.dual_preview.dispose()
        wait_for_preview(self.left, self.right)
        if self.frame._geometry_save_timer:
            self.frame._geometry_save_timer.Stop()
        self.frame.Destroy()
        self.app.ProcessPendingEvents()
        set_active_workspace(None)

    def open_both(self):
        self.workspace.show_file_preview(self.paths[0])
        wait_for_preview(self.left, self.right)
        self.controller.set_count(2)
        self.controller.activate(self.right)
        self.workspace.show_file_preview(self.paths[1])
        wait_for_preview(self.left, self.right)

    def test_list_refresh_reloads_changed_files_in_both_preview_panes(self):
        from controls import filelist

        paths = [Path(self.temp.name) / f"preview-{index}.txt" for index in range(2)]
        self.controller.set_count(2)
        for pane, path in zip((self.left, self.right), paths):
            path.write_text("original", encoding="utf-8")
            self.preview.show_file_preview(pane, str(path))
        wait_for_preview(self.left, self.right)
        active = self.workspace.active_preview_panel

        with mock.patch.object(self.preview, "show_file_preview", wraps=self.preview.show_file_preview) as show:
            filelist.refresh_current_list_folder(self.workspace)
            self.assertFalse(any(call.kwargs.get("force_refresh") for call in show.call_args_list))

        for path in paths:
            timestamp = path.stat().st_mtime_ns
            path.write_text("modified", encoding="utf-8")
            os.utime(path, ns=(timestamp, timestamp + 2_000_000_000))
        filelist.refresh_current_list_folder(self.workspace)
        wait_for_preview(self.left, self.right)
        for pane in (self.left, self.right):
            self.assertEqual(pane.preview_text.GetValue(), "modified")
        self.assertIs(self.workspace.active_preview_panel, active)

        with mock.patch.object(self.preview, "show_file_preview", wraps=self.preview.show_file_preview) as show:
            filelist.refresh_current_list_folder(self.workspace)
            self.assertFalse(any(call.kwargs.get("force_refresh") for call in show.call_args_list))

    def test_list_refresh_reexports_changed_excel_preview(self):
        from file_operations import office_html_preview

        source = Path(self.temp.name) / "workbook.xlsx"
        source.write_bytes(b"original")
        self.left.office_preview_enabled = True
        browser = mock.Mock()

        def export(path, html):
            Path(html).write_bytes(Path(path).read_bytes())

        with mock.patch.object(office_html_preview, "_CACHE_ROOT", str(Path(self.temp.name) / "cache")), \
                mock.patch.object(office_html_preview, "_require_office_com"), \
                mock.patch.object(office_html_preview, "_export_excel_to_html", side_effect=export) as render, \
                mock.patch.object(self.preview, "_ensure_html_preview_widget", return_value=browser):
            self.preview.show_file_preview(self.left, str(source))
            wait_for_preview(self.left)
            first_url = browser.LoadURL.call_args.args[0]
            timestamp = source.stat().st_mtime_ns
            source.write_bytes(b"modified")
            # A saved replacement can retain both size and modification time.
            os.utime(source, ns=(timestamp, timestamp))
            self.workspace.on_refresh_menu(None)
            wait_for_preview(self.left)
            self.assertEqual(render.call_count, 2)
            self.assertNotEqual(browser.LoadURL.call_args.args[0], first_url)
            html = office_html_preview.render_to_html(str(source))
            self.assertEqual(Path(html).read_bytes(), b"modified")
            self.workspace.on_refresh_menu(None)
            wait_for_preview(self.left)
            self.assertEqual(render.call_count, 2)

    def test_enabling_two_panels_keeps_document_left_and_activates_empty_right(self):
        self.workspace.show_file_preview(self.paths[0])
        wait_for_preview(self.left, self.right)
        button = self.left.preview_split_view_btn
        button.SetValue(True)
        event = wx.CommandEvent(wx.wxEVT_COMMAND_TOGGLEBUTTON_CLICKED)
        event.SetEventObject(button)
        button.GetEventHandler().ProcessEvent(event)
        self.assertIs(self.workspace.active_preview_panel, self.right)
        self.assertEqual(self.left.current_preview_path, self.paths[0])
        self.assertIsNone(self.right.current_preview_path)
        self.assertEqual(self.right.preview_tabs, [])
        self.assertTrue(self.right.preview_toolbar_panel.IsShown())
        self.assertEqual(self.right.GetBackgroundColour(), wx.SystemSettings.GetColour(wx.SYS_COLOUR_HIGHLIGHT))
        self.workspace.show_file_preview(self.paths[1])
        wait_for_preview(self.left, self.right)
        self.assertEqual(self.left.current_preview_path, self.paths[0])
        self.assertEqual(self.right.current_preview_path, self.paths[1])

    def test_layout_buttons_stay_inside_shared_toolbar_at_narrow_width(self):
        self.workspace.show_file_preview(self.paths[0])
        wait_for_preview(self.left, self.right)
        self.controller.container.SetSize((500, 400))
        self.controller.container.Layout()
        self.controller.set_count(2)
        for pane in (self.left, self.right):
            self.controller.activate(pane)
            bounds = pane.preview_toolbar_panel.GetClientRect()
            for name in ("horizontal_view", "vertical_view", "split_view"):
                button = getattr(pane, f"preview_{name}_btn")
                rect = wx.Rect(pane.preview_toolbar_panel.ScreenToClient(button.GetScreenPosition()), button.GetSize())
                self.assertTrue(button.IsShown(), name)
                self.assertGreaterEqual(rect.width, 24, name)
                self.assertGreaterEqual(rect.height, 24, name)
                self.assertTrue(bounds.Contains(rect), (name, bounds, rect))

    def test_split_recenters_image_after_child_layout_and_activation_change(self):
        path = Path(self.temp.name) / "image.png"
        wx.Bitmap(80, 100).SaveFile(str(path), wx.BITMAP_TYPE_PNG)
        self.workspace.show_file_preview(str(path))
        wait_for_preview(self.left, self.right)
        original_width = self.left.pdf_preview_container.GetClientSize().width
        callbacks = []
        self.left._last_preview_size = None
        with mock.patch.object(type(self.left), "IsShownOnScreen", return_value=True), \
                mock.patch.object(self.main.wx, "CallAfter", side_effect=callbacks.append):
            # wx sends the parent's size event before laying out its children.
            self.left.on_preview_resize(mock.Mock())
            self.controller.set_count(2)
            for callback in callbacks:
                callback()
        viewport = self.left.pdf_preview_container.GetClientSize()
        bitmap = self.left.pdf_preview.GetRect()
        self.assertLess(viewport.width, original_width)
        self.assertEqual(bitmap.x, (viewport.width - bitmap.width) // 2)
        self.assertEqual(bitmap.y, (viewport.height - bitmap.height) // 2)
        self.assertEqual(self.left.current_preview_path, str(path))

    def test_close_all_in_single_mode_resets_next_document_to_left(self):
        for close_order in ((self.left, self.right), (self.right, self.left)):
            with self.subTest(first_closed=close_order[0] is self.left):
                self.open_both()
                self.controller.set_count(1)
                for pane in close_order:
                    self.preview._close_preview_tab(pane, 0)
                self.assertIs(self.workspace.active_preview_panel, self.left)
                self.assertIs(self.controller.splitter.GetWindow1(), self.left)
                self.workspace.show_file_preview(self.paths[2])
                wait_for_preview(self.left, self.right)
                self.controller.set_count(2)
                self.assertEqual(self.left.current_preview_path, self.paths[2])
                self.assertIsNone(self.right.current_preview_path)
                self.assertEqual(self.right.preview_tabs, [])
                self.assertIs(self.workspace.active_preview_panel, self.right)
                self.controller.set_count(1)
                self.preview._close_preview_tab(self.left, 0)

    def test_default_vertical_and_independent_documents_and_tabs(self):
        self.assertEqual(self.controller.count, 1)
        self.assertTrue(self.workspace.preview_vertical_view)
        self.assertEqual(self.left.GetBackgroundColour(), wx.SystemSettings.GetColour(wx.SYS_COLOUR_BTNFACE))
        self.open_both()
        self.assertEqual(self.left.current_preview_path, self.paths[0])
        self.assertEqual(self.right.current_preview_path, self.paths[1])
        self.assertIs(self.workspace.preview_tabs, self.right.preview_tabs)
        self.assertIsNot(self.left.preview_tabs, self.right.preview_tabs)
        for pane in self.controller.panes:
            self.assertEqual(pane.pdf_pages_sizer.GetOrientation(), wx.VERTICAL)
            self.assertEqual(len(pane.pdf_page_panels), 3)
        self.workspace.show_file_preview(self.paths[2])
        wait_for_preview(self.left, self.right)
        self.assertEqual(self.left.current_preview_path, self.paths[0])
        self.assertEqual(self.right.current_preview_path, self.paths[2])

    def test_focus_and_mouse_on_descendants_activate_exactly_one_panel(self):
        self.open_both()
        for kind in (wx.wxEVT_LEFT_DOWN, wx.wxEVT_SET_FOCUS):
            self.controller.activate(self.right)
            event = wx.FocusEvent(kind) if kind == wx.wxEVT_SET_FOCUS else wx.MouseEvent(kind)
            event.SetEventObject(self.left.pdf_page_panels[0].GetChildren()[0])
            self.assertEqual(self.controller.filter.FilterEvent(event), PreviewActivationFilter.Event_Skip)
            self.assertIs(self.workspace.active_preview_panel, self.left)
            self.assertEqual(self.left.GetBackgroundColour(), wx.SystemSettings.GetColour(wx.SYS_COLOUR_HIGHLIGHT))
            self.assertNotEqual(self.right.GetBackgroundColour(), self.left.GetBackgroundColour())
            self.assertTrue(self.left.preview_toolbar_panel.IsShown())
            self.assertFalse(self.right.preview_toolbar_panel.IsShown())

    def test_first_office_browser_click_activates_its_panel_without_consuming_click(self):
        self.controller.set_count(2)
        self.controller.activate(self.right)
        self.left.current_preview_mode = "office"
        browser = mock.Mock()
        self.left.html_preview = browser
        event = mock.Mock()
        event.GetEventObject.return_value = browser
        event.GetString.return_value = "activate"
        with mock.patch.object(type(self.left), "IsShownOnScreen", return_value=True):
            self.left.on_browser_activation(event)
        self.assertIs(self.workspace.active_preview_panel, self.left)
        self.assertEqual(self.left.GetBackgroundColour(), wx.SystemSettings.GetColour(wx.SYS_COLOUR_HIGHLIGHT))
        self.assertTrue(self.left.preview_toolbar_panel.IsShown())
        self.assertFalse(self.right.preview_toolbar_panel.IsShown())
        event.Skip.assert_called_once()
        browser.LoadURL.assert_not_called()

    def test_browser_activation_ignores_hidden_single_and_unrelated_events(self):
        self.controller.set_count(2)
        self.controller.activate(self.right)
        browser = mock.Mock()
        self.left.html_preview = browser
        for visible, count, source, message in (
            (False, 2, browser, "activate"),
            (True, 1, browser, "activate"),
            (True, 2, object(), "activate"),
            (True, 2, browser, "other-message"),
        ):
            with self.subTest(visible=visible, count=count, message=message):
                self.controller.set_count(count)
                event = mock.Mock()
                event.GetEventObject.return_value = source
                event.GetString.return_value = message
                with mock.patch.object(type(self.left), "IsShownOnScreen", return_value=visible):
                    self.left.on_browser_activation(event)
                self.assertIs(self.workspace.active_preview_panel, self.right)

    def test_office_browser_installs_activation_bridge_when_created(self):
        import wx.html2 as html2
        browser = mock.Mock()
        with mock.patch.object(self.preview, "create_webview", return_value=browser), \
                mock.patch.object(self.preview, "wx_html2", html2), \
                mock.patch.object(self.left.pdf_preview_container, "GetSizer", return_value=mock.Mock()):
            self.assertIs(self.preview._ensure_html_preview_widget(self.left), browser)
        browser.AddScriptMessageHandler.assert_called_once_with("previewActivation")
        browser.Bind.assert_any_call(html2.EVT_WEBVIEW_SCRIPT_MESSAGE_RECEIVED, self.left.on_browser_activation)
        script, injection = browser.AddUserScript.call_args.args
        self.assertIn("'pointerdown'", script)
        self.assertNotIn("preventDefault", script)
        self.assertEqual(injection, html2.WEBVIEW_INJECT_AT_DOCUMENT_START)

    def test_toolbar_and_menu_commands_target_active_panel(self):
        self.open_both()
        left_zoom = self.left.pdf_preview_zoom
        event = wx.CommandEvent(wx.wxEVT_COMMAND_BUTTON_CLICKED)
        event.SetEventObject(self.right.preview_zoom_in_btn)
        self.right.preview_zoom_in_btn.GetEventHandler().ProcessEvent(event)
        self.assertGreater(self.right.pdf_preview_zoom, left_zoom)
        self.assertEqual(self.left.pdf_preview_zoom, left_zoom)
        self.controller.activate(self.left)
        menu_event = wx.CommandEvent(wx.wxEVT_MENU)
        menu_event.SetEventObject(self.workspace)
        self.preview.on_preview_show_2_pages_wide(menu_event)
        self.assertEqual(self.left.pdf_page_view_mode, self.preview.PAGE_VIEW_MODE_2_WIDE)
        self.assertNotEqual(self.right.pdf_page_view_mode, self.left.pdf_page_view_mode)

    def test_toolbar_rotation_popup_changes_pdf_and_rendered_page(self):
        from common.workspace_context import workspace_scope
        from file_operations import pdf_utils
        self.open_both()
        pane = self.right
        self.preview.select_pdf_page(pane, pane.pdf_page_panels[0])
        menu = wx.Menu()
        items = self.preview.build_rotation_menu(pane, menu)
        try:
            for key, rotations in (
                ("rotate_right_item", [90, 0, 0]),
                ("rotate_left_item", [0, 0, 0]),
                ("rotate_all_right_item", [90, 90, 90]),
                ("rotate_all_left_item", [0, 0, 0]),
            ):
                with self.subTest(action=key):
                    event = wx.CommandEvent(wx.wxEVT_MENU, items[key].GetId())
                    event.SetEventObject(menu)
                    # Match native PopupMenu dispatch through the toolbar button,
                    # rather than sending directly to the pane's bound handler.
                    pane.preview_rotate_menu_btn.GetEventHandler().ProcessEvent(event)
                    wait_for_preview(self.left, self.right)
                    with workspace_scope(self.workspace):
                        with pdf_utils._open_pdf_document(self.paths[1]) as doc:
                            self.assertEqual([page.rotation for page in doc], rotations)
                        with pdf_utils._open_pdf_document(self.paths[0]) as doc:
                            self.assertEqual([page.rotation for page in doc], [0, 0, 0])
                    bitmap = pane.pdf_page_panels[0].GetChildren()[1].GetBitmap()
                    self.assertEqual(bitmap.GetWidth() > bitmap.GetHeight(), rotations[0] == 90)
                    self.assertIs(event.GetEventObject(), menu)
            with workspace_scope(self.workspace):
                self.assertTrue(pdf_utils.has_unsaved_pdf_changes(self.paths[1]))
            with fitz.open(self.paths[1]) as doc:
                self.assertEqual([page.rotation for page in doc], [0, 0, 0])
        finally:
            menu.Destroy()

    def test_toolbar_popup_keeps_its_owner_when_another_panel_is_active(self):
        self.open_both()
        menu = wx.Menu()
        items = self.preview.build_rotation_menu(self.left, menu)
        self.preview.select_pdf_page(self.left, self.left.pdf_page_panels[0])
        try:
            event = wx.CommandEvent(wx.wxEVT_MENU, items["rotate_right_item"].GetId())
            event.SetEventObject(menu)
            with mock.patch.object(self.preview, "_rotate_selected_pdf_pages") as rotate:
                self.left.preview_rotate_menu_btn.GetEventHandler().ProcessEvent(event)
                wait_for_preview(self.left, self.right)
            rotate.assert_called_once_with(self.left, 90)
            self.assertIs(self.workspace.active_preview_panel, self.right)
        finally:
            menu.Destroy()

    def test_toggle_keeps_tabs_in_their_panels_and_restores_sash(self):
        self.open_both()
        self.controller.splitter.SetSashPosition(350)
        self.controller.on_sash(mock.Mock())
        self.left.pdf_pages_panel.Scroll(0, 12)
        scroll = self.left.pdf_pages_panel.GetViewStart()
        left_tabs, right_tabs = self.left.preview_tabs, self.right.preview_tabs
        self.controller.set_count(1)
        self.assertIs(self.controller.splitter.GetWindow1(), self.right)
        self.assertIs(self.workspace.active_preview_panel, self.right)
        self.assertFalse(self.left.IsShown())
        self.assertEqual(self.right.GetBackgroundColour(), wx.SystemSettings.GetColour(wx.SYS_COLOUR_BTNFACE))
        self.assertEqual([tab["path"] for tab in self.right.preview_tabs], [self.paths[1]])
        self.assertEqual(self.right.preview_active_tab_index, 0)
        self.assertEqual(len(self.right.preview_tab_pane.headings), 2)
        self.assertEqual([tab["path"] for _, _, tab in self.right.preview_tab_pane.entries], self.paths[:2])
        self.assertIs(self.left.preview_tabs, left_tabs)
        self.assertIs(self.right.preview_tabs, right_tabs)
        self.assertNotIn("preview_panel_count", self.saved)
        self.assertEqual(self.saved["preview_panels_sash"], 350)
        self.controller.set_count(2)
        self.assertIs(self.controller.splitter.GetWindow1(), self.left)
        self.assertIs(self.controller.splitter.GetWindow2(), self.right)
        self.assertEqual(self.controller.splitter.GetSashPosition(), 350)
        self.assertEqual(self.left.current_preview_path, self.paths[0])
        self.assertEqual(self.left.pdf_pages_panel.GetViewStart(), scroll)
        self.assertEqual(self.right.current_preview_path, self.paths[1])
        self.assertEqual(self.right.GetBackgroundColour(), wx.SystemSettings.GetColour(wx.SYS_COLOUR_HIGHLIGHT))
        self.assertEqual(len(self.left.preview_tab_pane.headings), 1)
        self.assertEqual(len(self.right.preview_tab_pane.headings), 1)

    def click_combined_tab(self, tab):
        tabs = self.workspace.active_preview_panel.preview_tab_pane
        label = tabs.headings[id(tab)].GetChildren()[0]
        event = wx.MouseEvent(wx.wxEVT_LEFT_DOWN)
        event.SetEventObject(label)
        event.SetPosition(wx.Point(5, 5))
        event.SetLeftDown(True)
        label.GetEventHandler().ProcessEvent(event)
        # A click also prepares heading dragging. Release its native capture.
        self.workspace.active_preview_panel.preview_tab_pane._cancel_drag()

    def test_combined_tabs_select_both_documents_without_transferring_ownership(self):
        self.open_both()
        self.left.pdf_pages_panel.Scroll(0, 10)
        scroll = self.left.pdf_pages_panel.GetViewStart()
        left_tabs, right_tabs = self.left.preview_tabs, self.right.preview_tabs
        self.controller.set_count(1)
        for pane in (self.left, self.right, self.left):
            self.click_combined_tab(pane.preview_tabs[0])
            self.assertIs(self.workspace.active_preview_panel, pane)
            self.assertIs(self.controller.splitter.GetWindow1(), pane)
            self.assertTrue(pane.IsShown())
            self.assertFalse(self.controller.splitter.IsSplit())
            self.assertEqual(pane.GetBackgroundColour(), wx.SystemSettings.GetColour(wx.SYS_COLOUR_BTNFACE))
            self.assertEqual(len(pane.preview_tab_pane.headings), 2)
            self.assertTrue(pane.preview_toolbar_panel.IsShown())
        self.assertEqual(self.left.preview_tabs, left_tabs)
        self.assertEqual(self.right.preview_tabs, right_tabs)
        self.assertIs(self.left.preview_tabs[0], left_tabs[0])
        self.assertIs(self.right.preview_tabs[0], right_tabs[0])
        self.assertEqual(self.left.pdf_pages_panel.GetViewStart(), scroll)
        self.controller.set_count(2)
        self.assertIs(self.controller.splitter.GetWindow1(), self.left)
        self.assertIs(self.controller.splitter.GetWindow2(), self.right)
        self.assertEqual(self.left.current_preview_path, self.paths[0])
        self.assertEqual(self.right.current_preview_path, self.paths[1])
        self.assertEqual(len(self.left.preview_tab_pane.headings), 1)
        self.assertEqual(len(self.right.preview_tab_pane.headings), 1)

    def test_activating_split_panel_does_not_destroy_clicked_tab_before_dispatch(self):
        self.open_both()
        tab = self.left.preview_tabs[0]
        label = self.left.preview_tab_pane.headings[id(tab)].GetChildren()[0]
        event = wx.MouseEvent(wx.wxEVT_LEFT_DOWN)
        event.SetEventObject(label)
        event.SetPosition(wx.Point(5, 5))
        event.SetLeftDown(True)
        self.controller.filter.FilterEvent(event)
        self.assertIs(self.workspace.active_preview_panel, self.left)
        self.assertFalse(label.IsBeingDeleted())
        label.GetEventHandler().ProcessEvent(event)
        self.left.preview_tab_pane._cancel_drag()
        self.assertEqual(self.left.current_preview_path, self.paths[0])

    def test_rotation_from_foreign_tab_in_single_mode_updates_its_own_panel(self):
        from common.workspace_context import workspace_scope
        from file_operations import pdf_utils
        self.open_both()
        self.controller.set_count(1)
        self.click_combined_tab(self.left.preview_tabs[0])
        self.preview.select_pdf_page(self.left, self.left.pdf_page_panels[0])
        menu = wx.Menu()
        try:
            items = self.preview.build_rotation_menu(self.left, menu)
            event = wx.CommandEvent(wx.wxEVT_MENU, items["rotate_right_item"].GetId())
            event.SetEventObject(menu)
            self.left.preview_rotate_menu_btn.GetEventHandler().ProcessEvent(event)
            wait_for_preview(self.left, self.right)
        finally:
            menu.Destroy()
        with workspace_scope(self.workspace), pdf_utils._open_pdf_document(self.paths[0]) as doc:
            self.assertEqual([page.rotation for page in doc], [90, 0, 0])
        bitmap = self.left.pdf_page_panels[0].GetChildren()[1].GetBitmap()
        self.assertGreater(bitmap.GetWidth(), bitmap.GetHeight())
        self.assertEqual(len(self.left.preview_tab_pane.headings), 2)
        self.controller.set_count(2)
        self.assertEqual(len(self.left.preview_tabs), 1)
        self.assertEqual(len(self.right.preview_tabs), 1)
        self.assertEqual(self.right.current_preview_path, self.paths[1])

    def test_combined_pin_and_close_act_on_original_panel(self):
        self.open_both()
        self.controller.set_count(1)
        tab = self.left.preview_tabs[0]

        def click_button(child_index):
            button = self.right.preview_tab_pane.headings[id(tab)].GetChildren()[child_index]
            event = wx.CommandEvent(wx.wxEVT_COMMAND_BUTTON_CLICKED, button.GetId())
            event.SetEventObject(button)
            button.GetEventHandler().ProcessEvent(event)

        click_button(1)
        self.assertTrue(tab["pinned"])
        self.assertFalse(self.right.preview_tabs[0]["pinned"])
        self.assertIs(self.workspace.active_preview_panel, self.right)
        with mock.patch.object(self.preview, "confirm_preview_change", return_value=False):
            click_button(2)
        self.assertEqual(len(self.right.preview_tab_pane.headings), 2)
        click_button(2)
        self.assertEqual(self.left.preview_tabs, [])
        self.assertIsNone(self.left.current_preview_path)
        self.assertEqual(self.right.current_preview_path, self.paths[1])
        self.assertEqual(len(self.right.preview_tab_pane.headings), 1)
        for _ in range(2):
            self.controller.set_count(2)
            self.controller.set_count(1)
        self.assertEqual(self.left.preview_tabs, [])
        self.assertEqual(len(self.right.preview_tab_pane.headings), 1)

    def test_combined_drag_changes_order_only_within_original_panel(self):
        self.open_both()
        first = self.left.preview_tabs[0]
        first["pinned"] = True
        self.left.show_file_preview(self.paths[2])
        wait_for_preview(self.left, self.right)
        second = self.left.preview_tabs[1]
        second["pinned"] = True
        self.controller.set_count(1)
        tabs = self.right.preview_tab_pane
        self.assertEqual(tabs._drag_tabs(), [first, second, self.right.preview_tabs[0]])
        tabs._move_drag_tab(first, 2)
        self.assertEqual(self.left.preview_tabs, [second, first])
        self.assertEqual([tab["path"] for tab in self.right.preview_tabs], [self.paths[1]])
        self.controller.set_count(2)
        self.assertEqual(self.left.preview_tabs, [second, first])
        self.assertEqual(self.left.current_preview_path, self.paths[2])
        self.assertEqual(len(self.left.preview_tab_pane.headings), 2)

    def test_combined_tabs_remain_accessible_when_visible_panel_has_no_tabs(self):
        self.open_both()
        self.controller.set_count(1)
        self.preview._close_preview_tab(self.right, 0)
        self.assertTrue(self.right.preview_tab_pane.IsShown())
        self.assertEqual(len(self.right.preview_tab_pane.headings), 1)
        self.click_combined_tab(self.left.preview_tabs[0])
        self.assertIs(self.workspace.active_preview_panel, self.left)
        self.assertEqual(self.workspace.current_preview_path, self.paths[0])
        self.assertEqual(self.right.preview_tabs, [])

    def test_combined_tab_selection_respects_cancelled_document_change(self):
        self.open_both()
        first = self.left.preview_tabs[0]
        first["pinned"] = True
        self.left.show_file_preview(self.paths[2])
        wait_for_preview(self.left, self.right)
        self.controller.set_count(1)
        with mock.patch.object(self.preview, "confirm_preview_change", return_value=False):
            self.click_combined_tab(first)
        self.assertIs(self.workspace.active_preview_panel, self.right)
        self.assertIs(self.controller.splitter.GetWindow1(), self.right)
        self.assertEqual(self.left.current_preview_path, self.paths[2])
        self.assertEqual(len(self.right.preview_tab_pane.headings), 3)

    def test_repeated_toggle_preserves_each_panels_order_pins_and_selected_tab(self):
        self.open_both()
        self.right.preview_tabs[0]["pinned"] = True
        self.right.show_file_preview(self.paths[2])
        wait_for_preview(self.left, self.right)
        self.right.preview_tabs[1]["pinned"] = True
        self.preview._move_preview_tab(self.right, self.right.preview_tabs[1], 0)
        self.right.pdf_pages_panel.Scroll(0, 20)
        right_tabs = list(self.right.preview_tabs)
        scroll = self.right.pdf_pages_panel.GetViewStart()
        self.controller.activate(self.left)
        self.workspace._pdf_session_bytes["unsaved-document"] = b"unchanged edit buffer"
        with mock.patch.object(self.preview, "confirm_preview_change") as confirm:
            for _ in range(3):
                self.controller.set_count(1)
                self.controller.set_count(2)
        confirm.assert_not_called()
        self.assertEqual([tab["path"] for tab in self.left.preview_tabs], [self.paths[0]])
        self.assertEqual(self.right.preview_tabs, right_tabs)
        self.assertEqual([tab["path"] for tab in self.right.preview_tabs], [self.paths[2], self.paths[1]])
        self.assertEqual([tab["pinned"] for tab in self.right.preview_tabs], [True, True])
        self.assertEqual(self.right.preview_active_tab_index, 0)
        self.assertEqual(self.right.pdf_pages_panel.GetViewStart(), scroll)
        self.assertEqual(self.left.current_preview_path, self.paths[0])
        self.assertEqual(self.workspace._pdf_session_bytes["unsaved-document"], b"unchanged edit buffer")
        self.assertEqual(len(self.left.preview_tab_pane.headings), 1)
        self.assertEqual(len(self.right.preview_tab_pane.headings), 2)
        self.assertEqual(self.right.current_preview_path, self.paths[2])

    def test_changes_in_single_mode_do_not_change_hidden_panel_tabs(self):
        self.open_both()
        self.controller.set_count(1)
        self.preview._close_preview_tab(self.right, 0)
        self.right.show_file_preview(self.paths[2])
        wait_for_preview(self.left, self.right)
        for _ in range(2):
            self.controller.set_count(2)
            self.controller.set_count(1)
        self.assertEqual([tab["path"] for tab in self.right.preview_tabs], [self.paths[2]])
        self.assertEqual([tab["path"] for tab in self.left.preview_tabs], [self.paths[0]])
        self.assertEqual(self.left.current_preview_path, self.paths[0])

    def test_same_document_keeps_independent_tabs_and_pins_after_toggle(self):
        self.open_both()
        self.right.show_file_preview(self.paths[0])
        wait_for_preview(self.left, self.right)
        self.left.preview_tabs[0]["pinned"] = True
        self.controller.set_count(1)
        self.controller.set_count(2)
        self.assertEqual(len(self.left.preview_tabs), 1)
        self.assertEqual(len(self.right.preview_tabs), 1)
        self.assertTrue(self.left.preview_tabs[0]["pinned"])
        self.assertFalse(self.right.preview_tabs[0]["pinned"])
        self.assertIsNot(self.left.preview_tabs[0], self.right.preview_tabs[0])
        self.assertEqual(self.right.current_preview_path, self.paths[0])

    def test_ukrainian_tooltip_is_unicode_on_creation_and_locale_refresh(self):
        from localization import load_locale, tr, available_locales
        expected = "Дві панелі попереднього перегляду"
        self.saved["ui_locale"] = "uk"
        second = self.main.FileExplorer(initial_path=self.temp.name)
        try:
            for pane in second.active_workspace.dual_preview.panes:
                self.assertEqual(pane.preview_split_view_btn.GetToolTipText(), expected)
            self.controller.refresh_locale()
            for pane in self.controller.panes:
                self.assertEqual(pane.preview_split_view_btn.GetToolTipText(), expected)
                self.assertEqual(pane.preview_split_view_btn.GetName(), expected)
            for locale in available_locales():
                load_locale(locale)
                self.assertNotIn("?", tr("preview_two_panels"), locale)
        finally:
            second.active_workspace._closing_workspace = True
            second.active_workspace.dual_preview.dispose()
            second.Destroy()
            set_active_workspace(self.workspace)
            load_locale("en")

    def test_new_workspace_starts_single_and_retains_saved_splitter(self):
        self.controller.set_count(2)
        self.controller.splitter.SetSashPosition(375)
        self.controller.on_sash(mock.Mock())
        self.frame.add_tab(self.temp.name)
        restored = self.frame.active_workspace.dual_preview
        self.assertEqual(restored.count, 1)
        restored.set_count(2)
        self.assertEqual(restored.splitter.GetSashPosition(), 375)
        restored.set_count(1)
        self.assertNotIn("preview_panel_count", self.saved)
        self.assertEqual(self.saved["preview_panels_sash"], 375)

    def test_new_window_ignores_legacy_two_panel_setting_and_keeps_splitter(self):
        self.controller.set_count(2)
        self.controller.splitter.SetSashPosition(325)
        self.workspace.save_splitter_positions()
        self.assertNotIn("preview_panel_count", self.saved)
        self.saved["preview_panel_count"] = 2
        second = self.main.FileExplorer(initial_path=self.temp.name)
        try:
            restored = second.active_workspace.dual_preview
            self.assertEqual(restored.count, 1)
            self.assertFalse(restored.splitter.IsSplit())
            self.assertFalse(second.active_workspace.preview_split_view_btn.GetValue())
            restored.set_count(2)
            self.assertEqual(restored.splitter.GetSashPosition(), 325)
        finally:
            second.active_workspace._closing_workspace = True
            second.active_workspace.dual_preview.dispose()
            second.Destroy()
            set_active_workspace(self.workspace)

    def test_toggle_button_and_non_pdf_previews(self):
        text_path = Path(self.temp.name) / "notes.txt"
        text_path.write_text("Keep this text in the left panel.")
        image_path = Path(self.temp.name) / "image.png"
        wx.Bitmap(40, 60).SaveFile(str(image_path), wx.BITMAP_TYPE_PNG)
        button = self.left.preview_split_view_btn
        button.SetValue(True)
        event = wx.CommandEvent(wx.wxEVT_COMMAND_TOGGLEBUTTON_CLICKED)
        event.SetEventObject(button)
        button.GetEventHandler().ProcessEvent(event)
        self.assertEqual(self.controller.count, 2)
        self.controller.activate(self.left)
        self.workspace.show_file_preview(str(text_path))
        wait_for_preview(self.left, self.right)
        self.controller.activate(self.right)
        self.workspace.show_file_preview(str(image_path))
        wait_for_preview(self.left, self.right)
        self.assertEqual(self.left.preview_text.GetValue(), text_path.read_text())
        self.assertEqual(self.left.current_preview_mode, "text")
        self.assertEqual(self.right.current_preview_mode, "single")
        self.assertEqual(self.right.current_image_preview.GetSize(), (40, 60))
        self.assertTrue(self.right.preview_split_view_btn.IsEnabled())

    def test_page_drop_feedback_has_panel_local_state(self):
        from common.drag_and_drop import create_drag_overlay, hide_drag_overlay
        self.open_both()
        overlay = create_drag_overlay(self.left)
        self.assertIs(self.left.drag_overlay, overlay)
        self.assertIsNone(self.right.drag_overlay)
        hide_drag_overlay(self.left)
        self.assertFalse(overlay.IsShown())

    def test_deferred_resize_keeps_original_owner_after_activation_changes(self):
        self.open_both()
        self.left._last_preview_size = None
        self.left.preview_resize_refresh_pending = False
        callbacks = []
        with mock.patch.object(type(self.left), "IsShownOnScreen", return_value=True), \
                mock.patch.object(self.main.wx, "CallAfter", side_effect=callbacks.append), \
                mock.patch.object(self.preview, "show_pdf_feed") as render:
            self.left.on_preview_resize(mock.Mock())
            self.controller.activate(self.right)
            for callback in callbacks:
                callback()
        render.assert_called_once_with(self.left, self.paths[0])

    def test_prune_deleted_file_in_hidden_panel(self):
        from file_operations.copy_and_paste import _prune_moved_file_previews
        self.open_both()
        self.controller.set_count(1)
        Path(self.paths[0]).unlink()
        _prune_moved_file_previews(self.workspace)
        self.assertIsNone(self.left.current_preview_path)
        self.assertEqual(self.left.preview_tabs, [])
        self.assertEqual(self.right.current_preview_path, self.paths[1])


if __name__ == "__main__":
    unittest.main()
