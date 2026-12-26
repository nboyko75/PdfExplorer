"""Native splitters with three recessed circular grips."""
import wx


class _Grip(wx.Window):
    def __init__(self, parent):
        super().__init__(parent)
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)
        self.Bind(wx.EVT_PAINT, self.on_paint)
        self.Bind(wx.EVT_LEFT_DOWN, self.forward_mouse)
        self.Bind(wx.EVT_LEFT_DCLICK, self.forward_mouse)
        self.Hide()

    def forward_mouse(self, event):
        splitter = self.GetParent()
        point = splitter.ScreenToClient(self.ClientToScreen(event.GetPosition()))
        center = splitter.GetSashPosition() + splitter.GetSashSize() // 2
        if splitter.GetSplitMode() == wx.SPLIT_VERTICAL:
            point.x = center
        else:
            point.y = center
        forwarded = wx.MouseEvent(event)
        forwarded.SetPosition(point)
        forwarded.SetEventObject(splitter)
        splitter.GetEventHandler().ProcessEvent(forwarded)

    def on_paint(self, event):
        dc = wx.AutoBufferedPaintDC(self)
        self.draw(dc)

    def draw(self, dc):
        win = self
        size = self.GetClientSize()
        vertical = self.GetParent().GetSplitMode() == wx.SPLIT_VERTICAL
        rect = self.GetClientRect()
        background = wx.SystemSettings.GetColour(wx.SYS_COLOUR_3DFACE)
        dc.SetPen(wx.TRANSPARENT_PEN)
        dc.SetBrush(wx.Brush(background))
        dc.DrawRectangle(rect)
        gc = wx.GraphicsContext.Create(dc)
        if gc is None:
            return
        gc.Clip(rect.x, rect.y, rect.width, rect.height)
        gc.SetPen(wx.TRANSPARENT_PEN)
        cross = size.width if vertical else size.height
        length = size.height if vertical else size.width
        diameter = min(win.FromDIP(4), max(0, cross - 1), length / 5)
        if diameter <= 0:
            return
        spacing = min(win.FromDIP(6), (length - diameter) / 2)
        center = size.width / 2 if vertical else size.height / 2
        for offset in (-spacing, 0, spacing):
            cx = center if vertical else size.width / 2 + offset
            cy = size.height / 2 + offset if vertical else center
            x, y = cx - diameter / 2, cy - diameter / 2
            # A dark upper rim and light lower rim give a recessed appearance.
            gc.SetBrush(gc.CreateLinearGradientBrush(
                x, y, x, y + diameter,
                background.ChangeLightness(35), background.ChangeLightness(110)))
            gc.DrawEllipse(x, y, diameter, diameter)
            inset = min(win.FromDIP(1), diameter / 4)
            gc.SetBrush(gc.CreateLinearGradientBrush(
                x, y, x + diameter, y + diameter,
                background.ChangeLightness(45), background.ChangeLightness(65)))
            gc.DrawEllipse(x + inset, y + inset,
                           diameter - 2 * inset, diameter - 2 * inset)


class GripSplitter(wx.SplitterWindow):
    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self._grip = _Grip(self)
        self.Bind(wx.EVT_IDLE, self.update_grip)

    def update_grip(self, event):
        event.Skip()
        if not self.IsSplit():
            self._grip.Hide()
            return
        vertical = self.GetSplitMode() == wx.SPLIT_VERTICAL
        size = self.GetClientSize()
        sash = self.GetSashSize()
        short = min(self.FromDIP(6), sash)
        long = min(self.FromDIP(24), size.height if vertical else size.width)
        if short <= 0 or long <= 0 or self.IsSashInvisible():
            self._grip.Hide()
            return
        start = self.GetSashPosition() + (sash - short) // 2
        rect = (wx.Rect(start, (size.height - long) // 2, short, long)
                if vertical else
                wx.Rect((size.width - long) // 2, start, long, short))
        if self._grip.GetRect() != rect or not self._grip.IsShown():
            self._grip.SetSize(rect)
            self._grip.SetCursor(wx.Cursor(wx.CURSOR_SIZEWE if vertical else wx.CURSOR_SIZENS))
            self._grip.Show()
            self._grip.Raise()
            self._grip.Refresh()
