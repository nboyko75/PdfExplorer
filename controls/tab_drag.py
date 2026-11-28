"""Shared mouse dragging for horizontal, scrollable tab headings."""
import wx


class TabDragMixin:
    def _init_tab_drag(self):
        self._drag_item = None
        self._dragging = False
        self._drop_index = None
        self._drag_timer = wx.Timer(self)
        self._drop_marker = wx.Panel(self)
        self._drop_marker.SetBackgroundColour(wx.SystemSettings.GetColour(wx.SYS_COLOUR_HIGHLIGHT))
        self._drop_marker.Hide()
        self.Bind(wx.EVT_MOTION, self._on_drag_motion)
        self.Bind(wx.EVT_LEFT_UP, self._on_drag_end)
        self.Bind(wx.EVT_MOUSE_CAPTURE_LOST, self._cancel_drag)
        self.Bind(wx.EVT_TIMER, self._on_drag_timer, self._drag_timer)
        self.Bind(wx.EVT_WINDOW_DESTROY, self._on_destroy)

    def begin_drag(self, item, position):
        self._cancel_drag()
        if len(self._drag_tabs()) < 2:
            return
        self._drag_item = item
        self._drag_start = position
        self.CaptureMouse()

    def _on_drag_motion(self, event):
        if self._drag_item is None:
            event.Skip()
            return
        if not event.LeftIsDown():
            self._cancel_drag()
            return
        position = self.ClientToScreen(event.GetPosition())
        if not self._dragging:
            delta = position - self._drag_start
            if (abs(delta.x) < max(1, wx.SystemSettings.GetMetric(wx.SYS_DRAG_X))
                    and abs(delta.y) < max(1, wx.SystemSettings.GetMetric(wx.SYS_DRAG_Y))):
                return
            self._dragging = True
            self.SetCursor(wx.Cursor(wx.CURSOR_SIZEWE))
            self._drag_timer.Start(75)
        self._update_drop_position(position)

    def _update_drop_position(self, position):
        point = self.ScreenToClient(position)
        self._drop_index = None
        self._drop_marker.Hide()
        if not self.GetClientRect().Contains(point):
            return
        # Compare against the other headings so the result is an index after
        # removing the dragged item from the order.
        others = [page for page in self._drag_tabs() if page is not self._drag_item]
        index = len(others)
        marker_x = self._drag_end_x()
        for i, page in enumerate(others):
            rect = self._drag_heading(page).GetRect()
            if point.x < rect.x + rect.width // 2:
                index, marker_x = i, rect.x
                break
        self._drop_index = index
        width = self.FromDIP(3)
        marker_x = max(0, min(marker_x, self.GetClientSize().width - width))
        self._drop_marker.SetSize(marker_x, 0, width, self.GetClientSize().height)
        self._drop_marker.Show()
        self._drop_marker.Raise()

    def _on_drag_timer(self, event):
        if wx.GetKeyState(wx.WXK_ESCAPE):
            self._cancel_drag()
            return
        position = wx.GetMousePosition()
        point = self.ScreenToClient(position)
        if self.GetClientRect().Contains(point):
            margin = self.FromDIP(24)
            x, _ = self.GetViewStart()
            if point.x < margin:
                self.Scroll(max(0, x - 1), 0)
            elif point.x >= self.GetClientSize().width - margin:
                self.Scroll(x + 1, 0)
        self._update_drop_position(position)

    def _on_drag_end(self, event):
        item = self._drag_item
        if self._dragging:
            self._update_drop_position(self.ClientToScreen(event.GetPosition()))
        index = self._drop_index
        self._cancel_drag()
        if item is not None and index is not None:
            self._move_drag_tab(item, index)

    def _cancel_drag(self, event=None):
        self._drag_timer.Stop()
        self._drag_item = None
        self._dragging = False
        self._drop_index = None
        self._drop_marker.Hide()
        self.SetCursor(wx.NullCursor)
        if self.HasCapture():
            self.ReleaseMouse()

    def _on_destroy(self, event):
        if event.GetEventObject() is self:
            self._cancel_drag()
        event.Skip()

