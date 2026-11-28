"""Native preview heading dragging and document-state regressions."""
import importlib
import types
import unittest
from unittest import mock

import wx

from controls.preview_tabs import PreviewTabs


class PreviewTabDragTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = wx.App.Get() or wx.App(False)

    def setUp(self):
        self.preview = importlib.import_module('controls.file_preview')
        patcher = mock.patch.object(self.preview, 'wx', wx)
        patcher.start()
        self.addCleanup(patcher.stop)
        self.frame = wx.Frame(None, size=(1000, 300))
        self.owner = types.SimpleNamespace(
            preview_tabs=[{'path': name + '.pdf', 'pinned': name != 'D',
                           'preview_position': {'scroll': (12, 34)}} for name in 'ABCD'],
            preview_active_tab_index=0, current_preview_path='A.pdf')
        self.tabs = PreviewTabs(self.frame, self.owner, self.preview._select_preview_tab,
                                self.preview._move_preview_tab)
        self.owner.preview_tab_pane = self.tabs
        self.owner.preview_tab_sizer = wx.BoxSizer(wx.HORIZONTAL)
        self.tabs.SetSizer(self.owner.preview_tab_sizer)
        sizer = wx.BoxSizer(wx.VERTICAL)
        sizer.Add(self.tabs, 0, wx.EXPAND)
        self.frame.SetSizer(sizer)
        self.frame.Layout()
        self.preview._render_preview_tab_bar(self.owner)
        patcher = mock.patch.object(self.preview, 'confirm_preview_change', return_value=True)
        self.confirm = patcher.start()
        self.addCleanup(patcher.stop)
        # Selection rebuilds headings just as loading a document does.
        patcher = mock.patch.object(self.preview, 'show_file_preview', side_effect=self.select)
        self.show = patcher.start()
        self.addCleanup(patcher.stop)

    def tearDown(self):
        self.tabs._cancel_drag()
        self.frame.Destroy()
        self.app.ProcessPendingEvents()

    def select(self, owner, path):
        owner.current_preview_path = path
        self.preview._sync_preview_tab_for_path(owner, path)

    def mouse_event(self, kind, position, source=None):
        event = wx.MouseEvent(kind)
        event.SetEventObject(source or self.tabs)
        event.SetPosition(wx.Point(*position))
        event.SetLeftDown(kind != wx.wxEVT_LEFT_UP)
        return event

    def press(self, tab, label=True):
        heading = self.tabs.headings[id(tab)]
        source = heading.GetChildren()[0] if label else heading
        source.GetEventHandler().ProcessEvent(
            self.mouse_event(wx.wxEVT_LEFT_DOWN, (10, 10), source))

    def drag_to(self, position):
        self.tabs._on_drag_motion(self.mouse_event(wx.wxEVT_MOTION, position))

    def release(self, position):
        self.tabs._on_drag_end(self.mouse_event(wx.wxEVT_LEFT_UP, position))

    def test_move_first_to_end_preserves_document_state_and_order_on_refresh(self):
        first, *others = self.owner.preview_tabs
        self.press(first)
        self.show.reset_mock()
        end = (self.tabs._drag_end_x() + 5, 10)
        self.drag_to(end)
        self.assertTrue(self.tabs._drop_marker.IsShown())
        self.assertEqual(self.owner.preview_tabs, [first] + others)
        self.release(end)
        self.assertEqual(self.owner.preview_tabs, others + [first])
        self.assertIs(self.owner.preview_tabs[self.owner.preview_active_tab_index], first)
        self.assertEqual(first['preview_position'], {'scroll': (12, 34)})
        self.assertEqual(self.owner.current_preview_path, first['path'])
        self.assertTrue(first['pinned'])
        self.show.assert_not_called()
        self.assertFalse(self.tabs.HasCapture())
        with mock.patch.object(self.preview, '_is_existing_path_with_valid_parents', return_value=True):
            self.preview._prune_deleted_preview_tabs(self.owner)
        self.preview._sync_preview_tab_for_path(self.owner, first['path'])
        self.assertEqual(self.owner.preview_tabs, others + [first])

    def test_move_unpinned_to_front_and_replace_it_in_place(self):
        *others, last = self.owner.preview_tabs
        self.press(last, label=False)
        self.drag_to((1, 10))
        self.release((1, 10))
        self.assertEqual(self.owner.preview_tabs, [last] + others)
        self.assertEqual(self.owner.preview_active_tab_index, 0)
        self.assertFalse(last['pinned'])
        self.preview._sync_preview_tab_for_path(self.owner, 'replacement.pdf')
        self.assertEqual([tab['path'] for tab in self.owner.preview_tabs],
                         ['replacement.pdf'] + [tab['path'] for tab in others])

    def test_small_movement_only_selects(self):
        before = list(self.owner.preview_tabs)
        self.press(before[1])
        point = self.tabs.ScreenToClient(self.tabs._drag_start)
        self.drag_to((point.x + 1, point.y))
        self.release((point.x + 1, point.y))
        self.assertEqual(self.owner.preview_tabs, before)
        self.assertEqual(self.owner.preview_active_tab_index, 1)
        self.assertFalse(self.tabs.HasCapture())

    def test_cancelled_selection_does_not_capture_or_move(self):
        before = list(self.owner.preview_tabs)
        self.confirm.return_value = False
        self.press(before[1])
        self.drag_to((1, 10))
        self.release((1, 10))
        self.assertEqual(self.owner.preview_tabs, before)
        self.assertEqual(self.owner.preview_active_tab_index, 0)
        self.show.assert_not_called()
        self.assertFalse(self.tabs.HasCapture())

    def test_drop_outside_and_escape_cancel(self):
        before = list(self.owner.preview_tabs)
        self.press(before[0])
        self.drag_to((400, 10))
        self.release((400, 100))
        self.assertEqual(self.owner.preview_tabs, before)
        self.press(before[0])
        self.drag_to((400, 10))
        with mock.patch.object(wx, 'GetKeyState', return_value=True):
            self.tabs._on_drag_timer(None)
        self.release((400, 10))
        self.assertEqual(self.owner.preview_tabs, before)
        self.assertFalse(self.tabs.HasCapture())
        self.assertFalse(self.tabs._drag_timer.IsRunning())

    def test_rebuild_cancels_drag(self):
        self.press(self.owner.preview_tabs[0])
        self.drag_to((400, 10))
        self.preview._render_preview_tab_bar(self.owner)
        self.assertFalse(self.tabs.HasCapture())
        self.assertFalse(self.tabs._drop_marker.IsShown())
        self.assertFalse(self.tabs._drag_timer.IsRunning())

    def test_edge_scroll_reaches_hidden_headings(self):
        first = self.owner.preview_tabs[0]
        self.frame.SetSize((400, 300))
        self.frame.Layout()
        self.press(first)
        position = (self.tabs.GetClientSize().width - 2, 10)
        self.drag_to(position)
        with mock.patch.object(wx, 'GetKeyState', return_value=False), \
                mock.patch.object(wx, 'GetMousePosition',
                                  return_value=self.tabs.ClientToScreen(wx.Point(*position))):
            for _ in range(60):
                self.tabs._on_drag_timer(None)
        self.assertGreater(self.tabs.GetViewStart()[0], 0)
        self.release(position)
        self.assertIs(self.owner.preview_tabs[-1], first)

    def test_buttons_address_reordered_tab_without_starting_drag(self):
        last = self.owner.preview_tabs[-1]
        self.preview._move_preview_tab(self.owner, last, 0)
        with mock.patch.object(self.preview, '_toggle_preview_tab_pin') as pin, \
                mock.patch.object(self.preview, '_close_preview_tab') as close:
            heading = self.tabs.headings[id(last)]
            for button in list(heading.GetChildren())[1:]:
                event = wx.CommandEvent(wx.wxEVT_BUTTON, button.GetId())
                event.SetEventObject(button)
                button.GetEventHandler().ProcessEvent(event)
            pin.assert_called_once_with(self.owner, 0)
            close.assert_called_once_with(self.owner, 0)
        self.assertFalse(self.tabs.HasCapture())
        self.assertEqual(self.owner.preview_active_tab_index, 1)


if __name__ == '__main__':
    unittest.main()
