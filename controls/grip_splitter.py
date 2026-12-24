"""Native splitter with a small three-dot grip on its sash."""
import wx


class GripSplitter(wx.SplitterWindow):
    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.Bind(wx.EVT_PAINT, self.on_paint)

    def on_paint(self, event):
        # Let the native splitter paint first, retaining its drag/hit handling.
        event.Skip()
        wx.CallAfter(self.draw_grip)

    def draw_grip(self):
        if not self or self.IsBeingDeleted() or not self.IsShownOnScreen() or not self.IsSplit():
            return
        size = self.GetClientSize()
        sash = self.GetSashSize()
        radius = min(max(1, self.FromDIP(1)), max(1, (sash - 1) // 2))
        spacing = self.FromDIP(6)
        center = self.GetSashPosition() + sash // 2
        dc = wx.ClientDC(self)
        dc.SetPen(wx.TRANSPARENT_PEN)
        dc.SetBrush(wx.Brush(wx.SystemSettings.GetColour(wx.SYS_COLOUR_BTNSHADOW)))
        for offset in (-spacing, 0, spacing):
            if self.GetSplitMode() == wx.SPLIT_VERTICAL:
                dc.DrawCircle(center, size.height // 2 + offset, radius)
            else:
                dc.DrawCircle(size.width // 2 + offset, center, radius)
