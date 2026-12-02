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
        self.entries = []
        self.SetScrollRate(20, 0)
        self.ShowScrollbars(wx.SHOW_SB_NEVER, wx.SHOW_SB_NEVER)
        self.SetMinSize((-1, self.FromDIP(28)))
        self.Bind(wx.EVT_MOUSEWHEEL, self._on_wheel)
        self._init_tab_drag()

    def select_and_drag(self, event, tab):
        position = event.GetEventObject().ClientToScreen(event.GetPosition())
        entry = next((entry for entry in self.entries if entry[2] is tab), None)
        if entry is None:
            return
        owner, index, _ = entry
        if not self.select_tab(owner, index):
            return
        # Selection rebuilds the headings, so capture on their persistent parent.
        if any(item is tab for item in owner.preview_tabs):
            owner.preview_tab_pane.begin_drag(tab, position)

    def _drag_tabs(self):
        return [tab for _, _, tab in self.entries]

    def _drag_heading(self, tab):
        return self.headings[id(tab)]

    def _drag_end_x(self):
        rect = self._drag_heading(self._drag_tabs()[-1]).GetRect()
        return rect.x + rect.width

    def _move_drag_tab(self, tab, index):
        owner = next(pane for pane, _, item in self.entries if item is tab)
        others = [entry for entry in self.entries if entry[2] is not tab]
        # A drop in the combined row changes order within the original panel.
        local_index = sum(pane is owner for pane, _, _ in others[:index])
        self.move_tab(owner, tab, local_index)

    def _on_wheel(self, event):
        x, _ = self.GetViewStart()
        delta = event.GetWheelDelta() or 120
        self.Scroll(max(0, x - int(event.GetWheelRotation() / delta) * 3), 0)
