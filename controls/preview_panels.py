"""Independent preview owners with a shared toolbar and a persistent splitter."""
from functools import wraps

import wx

from localization import tr


def is_preview_attribute(name):
    return (name.startswith(("preview_", "pdf_", "current_preview_", "current_image_",
                             "selected_pdf_", "html_", "office_preview_", "_html_",
                             "_image_animation_", "_image_preview_", "_pdf_preview_",
                             "_pdf_drag_", "_last_preview_"))
            or name in {"filePreview", "current_pdf_path", "video_preview_panel",
                        "_office_session", "_office_preview_path", "_highlighted_panel",
                        "drag_overlay", "drag_overlay_text", "drop_frame", "current_html_zoom"})


class PreviewWorkspaceMixin:
    """Keep existing explorer commands pointed at the active preview's state."""

    def __getattr__(self, name):
        pane = self.__dict__.get("active_preview_panel")
        if pane is not None and is_preview_attribute(name):
            return getattr(pane, name)
        raise AttributeError(name)

    def __setattr__(self, name, value):
        pane = self.__dict__.get("active_preview_panel")
        if pane is not None and is_preview_attribute(name):
            setattr(pane, name, value)
        else:
            super().__setattr__(name, value)


def resolve_preview_owner(owner):
    return getattr(owner, "__dict__", {}).get("active_preview_panel") or owner


def route_preview_callbacks(namespace, names):
    # Resolve before entering workspace_scope, so deferred rendering captures a
    # stable pane even if the user activates the other pane before it runs.
    def route(function):
        @wraps(function)
        def call(owner, *args, **kwargs):
            return function(resolve_preview_owner(owner), *args, **kwargs)
        return call
    for name in names:
        namespace[name] = route(namespace[name])


class PreviewPanel(wx.Panel):
    def __init__(self, parent, workspace, toolbar_host, settings):
        super().__init__(parent)
        self.workspace = workspace
        self._preview_panel_owner = self
        self.current_preview_path = None
        self.current_pdf_path = None
        self.current_image_preview = None
        self.current_image_zoom = 1.0
        self.pdf_preview_zoom = 1.0
        self.selected_pdf_page_panel = None
        self.drag_overlay = None
        self.drag_overlay_text = None
        self._highlighted_panel = None
        self.preview_vertical_view = settings.get("preview_vertical_view", True)
        self.preview_enabled = settings.get("preview_enabled", True)
        self.office_preview_enabled = settings.get("office_preview_enabled", False)
        self.pdf_page_view_mode = settings.get("pdf_page_view_mode", "1_page_wide")
        self.pdf_page_view_selected_mode = settings.get("pdf_page_view_selected_mode", "1_page_tall")
        from controls import file_preview
        file_preview.build_file_preview_pane(self, self, split=False, toolbar_parent=toolbar_host)
        # Children otherwise inherit the active colour, filling the document
        # background as well as the intended two-pixel border.
        background = wx.SystemSettings.GetColour(wx.SYS_COLOUR_BTNFACE)
        self.preview_content_panel.SetBackgroundColour(background)
        self.filePreview.SetBackgroundColour(background)
        self.preview_toolbar_panel._preview_panel_owner = self
        self.preview_toolbar_panel.Bind(wx.EVT_MENU, self.on_toolbar_menu)
        sizer = wx.BoxSizer(wx.VERTICAL)
        sizer.Add(self.preview_content_panel, 1, wx.EXPAND | wx.ALL, self.FromDIP(2))
        self.SetSizer(sizer)
        self.SetMinSize((100, 80))
        file_preview.bind_preview_events(self)
        self.filePreview.Bind(wx.EVT_SIZE, self.on_preview_resize)

    def __getattr__(self, name):
        workspace = self.__dict__.get("workspace")
        if workspace is not None and not is_preview_attribute(name) and name != "active_preview_panel":
            return getattr(workspace, name)
        raise AttributeError(name)

    def on_preview_resize(self, event):
        type(self.workspace).on_preview_resize(self, event)

    def on_toolbar_menu(self, event):
        # The shared toolbar host is outside this pane's window ancestry.
        # Forward popup commands to the pane where their handlers are bound.
        source = event.GetEventObject()
        try:
            event.SetEventObject(self)
            self.GetEventHandler().ProcessEvent(event)
        finally:
            event.SetEventObject(source)

    def set_pdf_page_view_mode(self, mode, refresh_preview=True):
        type(self.workspace).set_pdf_page_view_mode(self, mode, refresh_preview)

    def show_file_preview(self, path):
        from controls.file_preview import show_file_preview
        show_file_preview(self, path)

    def show_pdf_feed(self, path):
        from controls.file_preview import show_pdf_feed
        show_pdf_feed(self, path)

    def confirm_preview_change(self, path):
        from controls.file_preview import confirm_preview_change
        return confirm_preview_change(self, path)


class PreviewActivationFilter(wx.EventFilter):
    def __init__(self, controller):
        super().__init__()
        self.controller = controller

    def FilterEvent(self, event):
        if event.GetEventType() in (wx.wxEVT_LEFT_DOWN, wx.wxEVT_RIGHT_DOWN,
                                    wx.wxEVT_MIDDLE_DOWN, wx.wxEVT_SET_FOCUS):
            window = event.GetEventObject()
            while isinstance(window, wx.Window):
                pane = window.__dict__.get("_preview_panel_owner")
                if pane in self.controller.panes:
                    if pane.IsShown():
                        self.controller.activate(pane)
                    break
                window = window.GetParent()
        return self.Event_Skip


class PreviewPanels:
    def __init__(self, workspace, parent, settings):
        self.workspace = workspace
        self.container = wx.Panel(parent)
        self.toolbar_host = wx.Panel(self.container)
        self.toolbar_sizer = wx.BoxSizer(wx.VERTICAL)
        self.toolbar_host.SetSizer(self.toolbar_sizer)
        self.splitter = wx.SplitterWindow(self.container, style=wx.SP_LIVE_UPDATE)
        self.splitter.SetMinimumPaneSize(100)
        self.splitter.SetSashGravity(0.5)
        self.sash = settings.get("preview_panels_sash", 0)
        if not isinstance(self.sash, int) or self.sash < 0:
            self.sash = 0
        self.panes = [PreviewPanel(self.splitter, workspace, self.toolbar_host, settings)
                      for _ in range(2)]
        for pane in self.panes:
            self.toolbar_sizer.Add(pane.preview_toolbar_panel, 0, wx.EXPAND)
            pane.preview_split_view_btn.Bind(wx.EVT_TOGGLEBUTTON, self.on_toggle)
        self.splitter.Initialize(self.panes[0])
        self.panes[1].Hide()
        sizer = wx.BoxSizer(wx.VERTICAL)
        sizer.Add(self.toolbar_host, 0, wx.EXPAND)
        sizer.Add(self.splitter, 1, wx.EXPAND)
        self.container.SetSizer(sizer)
        self.count = 1
        self.activate(self.panes[0])
        self.splitter.Bind(wx.EVT_SPLITTER_SASH_POS_CHANGED, self.on_sash)
        self.splitter.Bind(wx.EVT_SPLITTER_DCLICK, lambda event: event.Veto())
        self.filter = PreviewActivationFilter(self)
        wx.EvtHandler.AddFilter(self.filter)

    def activate(self, pane):
        if self.workspace.__dict__.get("active_preview_panel") is pane:
            return
        self.workspace.active_preview_panel = pane
        for candidate in self.panes:
            candidate.preview_toolbar_panel.Show(candidate is pane)
        self.update_borders()
        self.toolbar_host.Layout()
        self.container.Layout()
        if hasattr(self.workspace, "doc_save_item"):
            self.workspace._update_main_menu_state()

    def update_borders(self):
        for candidate in self.panes:
            highlighted = self.count == 2 and candidate is self.workspace.active_preview_panel
            candidate.SetBackgroundColour(wx.SystemSettings.GetColour(
                wx.SYS_COLOUR_HIGHLIGHT if highlighted else wx.SYS_COLOUR_BTNFACE))
            candidate.Refresh()

    def merge_tabs(self, active, other):
        """Move documents into the remaining pane without closing their edit buffers."""
        from controls import file_preview
        for pane in (active, other):
            file_preview._save_preview_position(pane)
        by_path = {file_preview._normalize_preview_path(tab.get("path")): tab
                   for tab in active.preview_tabs}
        moved_paths = set()
        for tab in other.preview_tabs:
            path = file_preview._normalize_preview_path(tab.get("path"))
            if path in by_path:
                # One heading per document; keep either pane's pin and prefer
                # the visible pane's reading position when both show it.
                by_path[path]["pinned"] = bool(by_path[path].get("pinned") or tab.get("pinned"))
            else:
                active.preview_tabs.append(tab)
                by_path[path] = tab
                moved_paths.add(path)
        for name in ("_pdf_preview_positions", "_image_preview_positions"):
            positions = getattr(active, name, {})
            for path, position in getattr(other, name, {}).items():
                if path in moved_paths or path not in positions:
                    positions[path] = position
            setattr(active, name, positions)
            setattr(other, name, {})
        other.preview_tabs = []
        other.preview_active_tab_index = None
        # This is a transfer, not a document close: no save/discard prompt and
        # the workspace's unsaved PDF buffers remain available to the moved tabs.
        other.current_preview_path = None
        other.current_pdf_path = None
        file_preview.close_office_preview(other, save_changes=False)
        file_preview._clear_preview_content_state(other)
        file_preview.clear_pdf_feed(other)
        file_preview.update_preview_toolbar_visibility(other)
        file_preview._render_preview_tab_bar(other)
        file_preview._render_preview_tab_bar(active)

    def set_count(self, count, persist=True):
        count = 2 if count == 2 else 1
        if count != self.count:
            if count == 2:
                self.splitter.Unsplit(self.splitter.GetWindow1())
                for pane in self.panes:
                    pane.Show()
                self.splitter.SplitVertically(*self.panes, self.sash)
            else:
                self.sash = self.splitter.GetSashPosition()
                active = self.workspace.active_preview_panel
                other = next(pane for pane in self.panes if pane is not active)
                self.merge_tabs(active, other)
                self.splitter.Unsplit(other)
            self.count = count
        for pane in self.panes:
            pane.preview_split_view_btn.SetValue(count == 2)
        self.update_borders()
        self.container.Layout()
        if persist:
            self.workspace.save_splitter_positions()

    def on_toggle(self, event):
        self.set_count(2 if event.GetEventObject().GetValue() else 1)

    def on_sash(self, event):
        if self.splitter.IsSplit():
            self.sash = self.splitter.GetSashPosition()
        event.Skip()
        self.workspace.save_splitter_positions()

    def restore(self, settings):
        saved_sash = settings.get("preview_panels_sash")
        if isinstance(saved_sash, int) and saved_sash > 0:
            self.sash = saved_sash
        # Always open with one pane, including installations with an old saved count.
        self.set_count(1, persist=False)
        if self.splitter.IsSplit() and self.sash > 0:
            self.splitter.SetSashPosition(self.sash)

    def refresh_locale(self):
        from controls import file_preview
        tooltips = {
            "save": "preview_save_button", "cancel": "preview_cancel_button",
            "zoom_in": "preview_zoom_in_button", "zoom_out": "preview_zoom_out_button",
            "rotate_menu": "preview_rotate_button", "optimize": "preview_optimize_button",
            "adjust_page_width": "preview_adjust_page_width_button",
            "import_from_file": "preview_import_button", "export_pages": "preview_export_pages_button",
            "remove_page": "preview_remove_page_button", "move_page": "preview_move_page_button",
            "load_all": "preview_load_all_button", "horizontal_view": "preview_horizontal_view",
            "vertical_view": "preview_vertical_view", "split_view": "preview_two_panels",
        }
        for pane in self.panes:
            pane.preview_checkbox.SetLabel(tr("preview_checkbox_label"))
            pane.office_preview_checkbox.SetLabel(tr("preview_ms_office_checkbox_label"))
            for name, key in tooltips.items():
                button = getattr(pane, f"preview_{name}_btn")
                button.SetToolTip(tr(key))
                button.SetName(tr(key))
            file_preview.sync_pdf_page_view_mode_controls(pane)
            file_preview._render_preview_tab_bar(pane)
            pane.preview_toolbar_panel.Layout()
        self.container.Layout()

    def dispose(self):
        wx.EvtHandler.RemoveFilter(self.filter)
        from controls import file_preview
        for pane in self.panes:
            file_preview.video_preview.close_video_preview(pane)
            file_preview.close_office_preview(pane, save_changes=False)
            file_preview.image_utils.stop_image_animation(pane)


def build_preview_panels(workspace, parent):
    # Move initial defaults off the workspace; all subsequent access is routed
    # through PreviewWorkspaceMixin to the active pane.
    settings = dict(workspace._pending_layout_settings)
    for name in list(workspace.__dict__):
        if is_preview_attribute(name):
            settings[name] = workspace.__dict__.pop(name)
    workspace.dual_preview = PreviewPanels(workspace, parent, settings)
    top = getattr(workspace, "list_host_panel", workspace.list)
    parent.SplitHorizontally(top, workspace.dual_preview.container, 400)
