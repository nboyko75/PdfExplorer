"""Scrollable preview headings with the same dragging behavior as explorer tabs."""
import wx

from controls.tab_drag import TabDragMixin


class PreviewTabs(TabDragMixin, wx.ScrolledWindow):
    def __init__(self, parent, owner, select_tab, move_tab):
        super().__init__(parent, style=wx.HSCROLL | wx.BORDER_NONE)
        self.owner = owner
        self.select_tab = select_tab
        self.move_tab = move_tab
        self.headings = {}
        self.SetScrollRate(20, 0)
        self.ShowScrollbars(wx.SHOW_SB_NEVER, wx.SHOW_SB_NEVER)
        self.SetMinSize((-1, self.FromDIP(28)))
        self.Bind(wx.EVT_MOUSEWHEEL, self._on_wheel)
        self._init_tab_drag()

    def select_and_drag(self, event, tab):
        position = event.GetEventObject().ClientToScreen(event.GetPosition())
        index = next((i for i, item in enumerate(self.owner.preview_tabs) if item is tab), None)
        if index is None or not self.select_tab(self.owner, index):
            return
        # Selection rebuilds the headings, so capture on their persistent parent.
        if any(item is tab for item in self.owner.preview_tabs):
            self.begin_drag(tab, position)

    def _drag_tabs(self):
        return self.owner.preview_tabs

    def _drag_heading(self, tab):
        return self.headings[id(tab)]

    def _drag_end_x(self):
        rect = self._drag_heading(self.owner.preview_tabs[-1]).GetRect()
        return rect.x + rect.width

    def _move_drag_tab(self, tab, index):
        self.move_tab(self.owner, tab, index)

    def _on_wheel(self, event):
        x, _ = self.GetViewStart()
        delta = event.GetWheelDelta() or 120
        self.Scroll(max(0, x - int(event.GetWheelRotation() / delta) * 3), 0)
