import os
import json
import sys
from types import SimpleNamespace
from controls.preview_loader import PreviewLoader
from common.workspace_context import pdf_sessions, workspace_scope
from pathlib import Path
from urllib.parse import unquote, urlsplit
from contextlib import contextmanager, nullcontext
import wx
from wx.lib.statbmp import GenStaticBitmap

from common.consts import FIXED_PAGE_VIEW_MODES, HTML_EXTENSIONS, PAGE_VIEW_MODE_1_TALL, PAGE_VIEW_MODE_1_WIDE, PAGE_VIEW_MODE_2_WIDE, PAGE_VIEW_MODE_MANUAL, TEXT_FILE_EXTENSIONS, VALID_PAGE_VIEW_MODES
from common.system import move_to_recycle_bin
from common.webview import create_webview

try:
    import wx.html2 as wx_html2
except ImportError:  # pragma: no cover - optional runtime dependency
    wx_html2 = None

from localization import tr
import common.drag_and_drop as drag_and_drop
from common.drag_and_drop import PdfPageDropTarget
import common.drag_and_drop as pdf_dragdrop
from common.window_tools import load_settings, update_settings
from file_operations.image_utils import IMAGE_EXTENSIONS
from file_operations.pdf_utils import adjust_page_width, discard_pdf_changes, export_pdf_pages, export_page_images, get_pdf_page_count, get_pdf_page_previews, has_unsaved_pdf_changes, import_pdf_pages, is_pdf_file, move_pdf_page, optimize_pdf, remove_pdf_page, rotate_pdf, rotate_pdf_page, save_pdf, save_pdf_as
import file_operations.image_utils as image_utils
import file_operations.office_preview as office_preview
import file_operations.office_html_preview as office_html_preview
import file_operations.pdf_utils as pdf_utils
import controls.video_preview as video_preview
from controls.text_preview_search import TextPreviewSearch


from file_operations.document_types import OFFICE_EXTENSIONS, POWERPOINT_EXTENSIONS


class _PreviewBitmap(GenStaticBitmap):
    """Clear each frame so transparent pixels cannot retain old preview content."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)

    def OnPaint(self, event):
        # GenStaticBitmap suppresses background erasure and only draws the bitmap.
        # Clear in the same buffered paint to avoid trails and repeated alpha blending.
        dc = wx.AutoBufferedPaintDC(self)
        dc.SetBackground(wx.Brush(self.GetBackgroundColour()))
        dc.Clear()
        bitmap = self.GetBitmap()
        if bitmap and bitmap.IsOk():
            dc.DrawBitmap(bitmap, 0, 0, True)


@contextmanager
def _preview_update(owner):
    """Paint a preview change only after its children and layout are ready."""
    panel = getattr(owner, "preview_content_panel", None)
    if panel is None:
        panel = getattr(owner, "filePreview", None)
    freeze = getattr(panel, "Freeze", None)
    thaw = getattr(panel, "Thaw", None)
    if not callable(freeze) or not callable(thaw):
        yield
        return

    # Freeze/Thaw are nestable: PDF redraws also use this scope directly for
    # zoom and resize, or inside the larger file/tab transition below.
    freeze()
    try:
        yield
    finally:
        thaw()


def _set_preview_loading_cursor(owner, loading):
    """Change only this pane's cursors, on the UI thread."""
    saved = getattr(owner, "preview_loading_cursors", [])
    if loading:
        if saved:
            return
        panel = getattr(owner, "filePreview", None)
        if not isinstance(panel, wx.Window) or not panel or panel.IsBeingDeleted():
            return
        pending = [panel]
        cursor = wx.Cursor(wx.CURSOR_WAIT)
        while pending:
            window = pending.pop()
            saved.append((window, window.GetCursor()))
            window.SetCursor(cursor)
            pending.extend(window.GetChildren())
        owner.preview_loading_cursors = saved
    else:
        owner.preview_loading_cursors = []
        for window, cursor in saved:
            if window and not window.IsBeingDeleted():
                window.SetCursor(cursor)


def cancel_preview_loading(owner):
    loader = getattr(owner, "preview_loader", None)
    if loader is not None:
        loader.cancel()
    _set_preview_loading_cursor(owner, False)


def _load_preview(owner, prepare, apply):
    loader = getattr(owner, "preview_loader", None)
    if loader is None:
        loader = owner.preview_loader = PreviewLoader(wx.CallAfter)
    path = getattr(owner, "current_preview_path", None)
    # Copy edit buffers on the UI thread. Workers never follow the active tab
    # or mutate its PDF session dictionary.
    snapshot = SimpleNamespace(_pdf_session_bytes=dict(pdf_sessions()))

    def work():
        with workspace_scope(snapshot):
            return prepare()

    def complete(result, error):
        panel = getattr(owner, "filePreview", None)
        if panel is None or not panel or panel.IsBeingDeleted():
            return
        if getattr(owner, "current_preview_path", None) != path:
            return
        with _preview_update(owner):
            try:
                if error is not None:
                    raise error
                apply(result)
                _restore_preview_position(owner)
            except Exception as exc:
                owner.preview_text.SetValue(tr("unable_preview_file", exc=exc))
                set_preview_mode(owner, "text")
                owner.filePreview.Layout()

    def finish(result, error):
        try:
            complete(result, error)
        finally:
            _set_preview_loading_cursor(owner, False)

    _set_preview_loading_cursor(owner, True)
    try:
        loader.submit(work, finish)
    except Exception:
        _set_preview_loading_cursor(owner, False)
        raise


def set_preview_mode(owner, mode):
    """Show the requested panel and release inactive animation/video resources."""
    if owner is None:
        return

    if mode == "empty":
        cancel_preview_loading(owner)
    mode_name = mode if isinstance(mode, str) else "empty"
    if mode_name not in {"text", "pages", "single", "html", "office", "video", "empty"}:
        mode_name = "empty"
    if mode_name not in {"html", "office"}:
        owner._html_preview_request = None

    video_panel = getattr(owner, "video_preview_panel", None)
    if video_panel is not None:
        if mode_name != "video":
            video_preview.close_video_preview(owner)
        video_panel.Show(mode_name == "video")

    # Native WebView visibility must be updated explicitly, not just its parent.
    html_preview = getattr(owner, "html_preview", None)
    if html_preview is not None:
        html_preview.Show(mode_name in {"html", "office"})
    image_preview = getattr(owner, "pdf_preview", None)
    if image_preview is not None:
        image_preview.Show(mode_name == "single")

    if hasattr(owner, "preview_text"):
        owner.preview_text.Show(mode_name == "text")
    text_search = getattr(owner, "preview_text_search", None)
    if text_search is not None:
        text_search.set_active(False)
    if hasattr(owner, "pdf_pages_panel"):
        owner.pdf_pages_panel.Show(mode_name == "pages")
    if hasattr(owner, "pdf_preview_container"):
        # Images use virtual coordinates; only HTML is managed by the sizer.
        owner.pdf_preview_container.SetAutoLayout(mode_name in {"html", "office"})
        owner.pdf_preview_container.Show(mode_name in {"single", "html", "office"})
    if hasattr(owner, "filePreview"):
        owner.filePreview.Layout()

    if mode_name != "single":
        try:
            image_utils.stop_image_animation(owner)
        except Exception:
            pass

    owner.current_preview_mode = mode_name
    for name in ("preview_horizontal_view_btn", "preview_vertical_view_btn"):
        button = getattr(owner, name, None)
        if button is not None:
            button.Enable(mode_name == "pages")


def _get_preview_tab_label(path):
    if not path:
        return ""
    name = os.path.basename(path)
    return name[:20]


def _normalize_preview_path(path):
    if not isinstance(path, str) or not path:
        return None
    return os.path.normcase(os.path.normpath(os.path.abspath(path)))


def _is_powerpoint_path(path):
    return bool(path) and os.path.splitext(path)[1].lower() in POWERPOINT_EXTENSIONS


def _is_html_office_path(path):
    return office_html_preview.is_html_office_document(path)


def _get_preview_tab_hint(path):
    if not path:
        return ""
    return os.path.basename(path)


def _ensure_preview_tab_state(owner):
    if not hasattr(owner, "preview_tabs"):
        owner.preview_tabs = []
    if not hasattr(owner, "preview_active_tab_index"):
        owner.preview_active_tab_index = None


def _get_preview_position_state(owner):
    # The active tab index can already point at the destination while switching.
    current_path = getattr(owner, "current_preview_path", None)
    path = _normalize_preview_path(current_path)
    if path and is_pdf_file(current_path):
        # PDF positions survive replacing or closing their preview tabs.
        if not hasattr(owner, "_pdf_preview_positions"):
            owner._pdf_preview_positions = {}
        return owner._pdf_preview_positions.setdefault(path, {})
    if path and (
        getattr(owner, "current_preview_mode", None) == "single"
        or path in getattr(owner, "_image_preview_positions", {})
    ):
        # Keep image zoom and scroll even after an unpinned tab is replaced.
        # Use the rendered mode so every supported image format is included.
        if not hasattr(owner, "_image_preview_positions"):
            owner._image_preview_positions = {}
        return owner._image_preview_positions.setdefault(path, {})
    if path:
        for tab in getattr(owner, "preview_tabs", []):
            if tab.get("pinned") and _normalize_preview_path(tab.get("path")) == path:
                return tab
    return None


def _save_preview_position(owner):
    tab = _get_preview_position_state(owner)
    if tab is None:
        return
    mode = getattr(owner, "current_preview_mode", None)
    if mode == "pages":
        panels = getattr(owner, "pdf_page_panels", {})
        if not panels:
            return
        axis = 1 if getattr(owner, "preview_vertical_view", True) else 0
        # Child positions are in scrolled client coordinates. Anchor to the
        # first page crossing the viewport edge, not the selected page.
        page_index, panel = next(
            ((index, panel) for index, panel in sorted(panels.items())
             if panel.GetPosition()[axis] + panel.GetSize()[axis] > 0),
            max(panels.items()),
        )
        tab["preview_position"] = {
            "mode": mode,
            "page": page_index,
            "offset": tuple(-panel.GetPosition()[i] / max(1, panel.GetSize()[i]) for i in (0, 1)),
            "vertical": bool(axis),
        }
    elif mode in {"html", "office"}:
        request = getattr(owner, "_html_preview_request", None)
        if not request or not request.get("loaded"):
            return
        try:
            success, result = owner.html_preview.RunScript("JSON.stringify([window.scrollX, window.scrollY])")
            if success:
                position = json.loads(result)
                if len(position) == 2 and all(isinstance(value, (int, float)) for value in position):
                    tab["preview_position"] = {
                        "mode": "html", "scroll": position,
                        "zoom": getattr(owner, "current_html_zoom", 1.0),
                    }
        except Exception:
            pass
    elif mode == "text":
        tab["preview_position"] = {"mode": mode, "line": owner.preview_text.GetScrollPos(wx.VERTICAL)}
    elif mode == "single":
        tab["preview_position"] = {
            "mode": mode, "scroll": tuple(owner.pdf_preview_container.GetViewStart()),
            "zoom": getattr(owner, "current_image_zoom", 1.0),
        }


def _restore_preview_position(owner):
    tab = _get_preview_position_state(owner)
    position = tab.get("preview_position") if tab else None
    if not position:
        return
    mode = getattr(owner, "current_preview_mode", None)
    if mode == "pages" and position["mode"] == "pages":
        panels = getattr(owner, "pdf_page_panels", {})
        if not panels:
            return
        panel = panels[min(position["page"], max(panels))]
        scroller = owner.pdf_pages_panel
        origin = scroller.CalcUnscrolledPosition(panel.GetPosition())
        offsets = position["offset"]
        vertical = getattr(owner, "preview_vertical_view", True)
        if vertical != position["vertical"]:
            # A different reading direction should still return to this page.
            offsets = (0, 0)
        units = scroller.GetScrollPixelsPerUnit()
        scroller.Scroll(*(max(0, round((origin[i] + offsets[i] * panel.GetSize()[i]) / max(1, units[i])))
                          for i in (0, 1)))
    elif mode == "text" and position["mode"] == "text":
        owner.preview_text.ScrollLines(position["line"] - owner.preview_text.GetScrollPos(wx.VERTICAL))
    elif mode == "single" and position["mode"] == "single":
        owner.pdf_preview_container.Scroll(*position["scroll"])


def _restore_html_preview_position(owner, html_preview, request):
    if getattr(owner, "_html_preview_request", None) is not request or not request.get("loaded"):
        return
    _apply_html_zoom(owner, html_preview)
    tab = _get_preview_position_state(owner)
    position = tab.get("preview_position") if tab else None
    if position and position["mode"] == "html":
        x, y = position["scroll"]
        script = f"window.scrollTo({json.dumps(x)}, {json.dumps(y)});"
        if hasattr(html_preview, "RunScriptAsync"):
            html_preview.RunScriptAsync(script)
        else:
            html_preview.RunScript(script)


def _clear_preview_content_state(owner):
    owner.selected_pdf_page_panel = None
    owner.selected_pdf_page_indices = set()
    owner.pdf_selection_anchor = None
    owner.pdf_selection_active = None
    owner.current_image_preview = None
    owner.current_image_zoom = 1.0
    owner.current_html_zoom = 1.0
    set_preview_mode(owner, "empty")


def close_office_preview(owner, save_changes=False):
    """Clear transient state used by the read-only HTML Office preview."""
    owner._html_preview_request = None
    if getattr(owner, "current_preview_mode", None) != "office":
        return
    html_preview = getattr(owner, "html_preview", None)
    if html_preview is not None:
        try:
            html_preview.LoadURL("about:blank")
        except Exception:
            pass


def _normalize_preview_tabs(owner, *, preserve_order=False):
    _ensure_preview_tab_state(owner)
    if not owner.preview_tabs:
        owner.preview_active_tab_index = None
        return

    if preserve_order:
        # Refreshing or replacing a preview must not undo a manual reorder.
        index = owner.preview_active_tab_index
        if index is not None:
            owner.preview_active_tab_index = max(0, min(index, len(owner.preview_tabs) - 1))
        return

    active_index = owner.preview_active_tab_index
    active_path = None
    if active_index is not None and 0 <= active_index < len(owner.preview_tabs):
        active_path = owner.preview_tabs[active_index].get("path")

    pinned_tabs = [tab for tab in owner.preview_tabs if tab.get("pinned", False)]
    unpinned_tabs = [tab for tab in owner.preview_tabs if not tab.get("pinned", False)]

    if active_path is not None:
        for index, tab in enumerate(unpinned_tabs):
            if tab.get("path") == active_path:
                unpinned_tabs = unpinned_tabs[:index] + unpinned_tabs[index + 1:] + [tab]
                break

    owner.preview_tabs = pinned_tabs + unpinned_tabs

    if active_path is not None:
        for index, tab in enumerate(owner.preview_tabs):
            if tab.get("path") == active_path:
                owner.preview_active_tab_index = index
                break
        else:
            owner.preview_active_tab_index = max(0, len(owner.preview_tabs) - 1)
    else:
        owner.preview_active_tab_index = max(0, len(owner.preview_tabs) - 1)


def _render_preview_tab_bar(owner):
    _ensure_preview_tab_state(owner)
    entries = [(owner, index, tab) for index, tab in enumerate(owner.preview_tabs)]
    controller = getattr(owner, "dual_preview", None)
    if controller is not None and controller.count == 1 and owner in controller.panes:
        # Display both panels' tabs without transferring their document state.
        entries = [(pane, index, tab) for pane in controller.panes
                   for index, tab in enumerate(pane.preview_tabs)]
        owner = controller.workspace.active_preview_panel
    tab_pane = getattr(owner, "preview_tab_pane", None)
    tab_sizer = getattr(owner, "preview_tab_sizer", None)
    if tab_pane is None or tab_sizer is None:
        return

    tab_pane._cancel_drag()
    tab_pane.entries = entries
    tab_pane.headings = {}
    try:
        tab_sizer.Clear(True)
    except Exception:
        pass

    if not entries:
        tab_pane.Hide()
        tab_pane.Layout()
        tab_pane.FitInside()
        return

    active_index = owner.preview_active_tab_index
    if (
        active_index is not None
        and (active_index < 0 or active_index >= len(owner.preview_tabs))
    ):
        active_index = None
        owner.preview_active_tab_index = None

    for tab_owner, index, tab in entries:
        caption = _get_preview_tab_label(tab.get("path"))
        hint = _get_preview_tab_hint(tab.get("path"))
        tab_panel = wx.Panel(tab_pane, style=wx.BORDER_SIMPLE)
        tab_pane.headings[id(tab)] = tab_panel
        tab_panel.SetMinSize((200, 28))
        if tab_owner is owner and index == active_index:
            tab_panel.SetBackgroundColour(wx.Colour(230, 240, 255))
        else:
            tab_panel.SetBackgroundColour(wx.NullColour)

        tab_label = wx.StaticText(tab_panel, label=caption)
        tab_label.SetToolTip(hint)
        tab_label.Bind(wx.EVT_LEFT_DOWN, lambda event, item=tab: tab_pane.select_and_drag(event, item))

        pin_label = "📍" if tab.get("pinned") else "📌"
        pin_btn = wx.Button(tab_panel, label=pin_label, size=(28, 22))
        pin_btn.SetToolTip(tr("preview_pin_button") if not tab.get("pinned") else tr("preview_unpin_button"))
        pin_btn.Bind(wx.EVT_BUTTON, lambda event, pane=tab_owner, tab_index=index: _toggle_preview_tab_pin(pane, tab_index))

        close_btn = wx.Button(tab_panel, label="✕", size=(28, 22))
        close_btn.SetToolTip(tr("preview_close_tab_button"))
        close_btn.Bind(wx.EVT_BUTTON, lambda event, pane=tab_owner, tab_index=index: _close_preview_tab(pane, tab_index))

        row = wx.BoxSizer(wx.HORIZONTAL)
        row.Add(tab_label, 1, wx.ALIGN_CENTER_VERTICAL | wx.LEFT | wx.RIGHT, 6)
        row.Add(pin_btn, 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, 2)
        row.Add(close_btn, 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, 2)
        tab_panel.SetSizer(row)
        tab_panel.Bind(wx.EVT_LEFT_DOWN, lambda event, item=tab: tab_pane.select_and_drag(event, item))
        tab_sizer.Add(tab_panel, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT | wx.RIGHT, 2)

    tab_pane.Show(True)
    tab_pane.Layout()
    tab_pane.FitInside()
    if hasattr(owner, "preview_content_panel"):
        owner.preview_content_panel.Layout()
        owner.preview_content_panel.Refresh()


def _select_preview_tab(owner, tab_index):
    _ensure_preview_tab_state(owner)
    if tab_index < 0 or tab_index >= len(owner.preview_tabs):
        return False

    path = owner.preview_tabs[tab_index].get("path")
    if not confirm_preview_change(owner, path):
        return False
    controller = getattr(owner, "dual_preview", None)
    if controller is not None and controller.count == 1 and owner in controller.panes:
        controller.activate(owner)
    owner.preview_active_tab_index = tab_index
    if path:
        show_file_preview(owner, path)
    else:
        _render_preview_tab_bar(owner)
    return True


def _move_preview_tab(owner, tab, index):
    """Move a heading without reloading its document or discarding view state."""
    _ensure_preview_tab_state(owner)
    old_index = next((i for i, item in enumerate(owner.preview_tabs) if item is tab), None)
    if old_index is None:
        return
    index = max(0, min(index, len(owner.preview_tabs) - 1))
    if index == old_index:
        return
    active_index = owner.preview_active_tab_index
    active_tab = (owner.preview_tabs[active_index]
                  if active_index is not None and 0 <= active_index < len(owner.preview_tabs)
                  else None)
    owner.preview_tabs.pop(old_index)
    owner.preview_tabs.insert(index, tab)
    owner.preview_active_tab_index = next(
        (i for i, item in enumerate(owner.preview_tabs) if item is active_tab), None)
    _render_preview_tab_bar(owner)


def _toggle_preview_tab_pin(owner, tab_index):
    _ensure_preview_tab_state(owner)
    if tab_index < 0 or tab_index >= len(owner.preview_tabs):
        return

    active_path = owner.preview_tabs[tab_index].get("path")
    owner.preview_tabs[tab_index]["pinned"] = not bool(owner.preview_tabs[tab_index].get("pinned", False))
    if not owner.preview_tabs[tab_index]["pinned"]:
        owner.preview_tabs[tab_index].pop("preview_position", None)
    _normalize_preview_tabs(owner)

    if active_path is not None:
        for index, tab in enumerate(owner.preview_tabs):
            if tab.get("path") == active_path:
                owner.preview_active_tab_index = index
                break
    if owner.preview_active_tab_index is None or owner.preview_active_tab_index >= len(owner.preview_tabs):
        owner.preview_active_tab_index = len(owner.preview_tabs) - 1 if owner.preview_tabs else None
    _render_preview_tab_bar(owner)


def _close_preview_tab(owner, tab_index):
    _ensure_preview_tab_state(owner)
    if tab_index < 0 or tab_index >= len(owner.preview_tabs):
        return

    closed_tab = owner.preview_tabs[tab_index]
    closed_path = closed_tab.get("path")
    current_preview_path = getattr(owner, "current_preview_path", None)
    is_closing_active_tab = False

    if closed_path and current_preview_path:
        is_closing_active_tab = (
            os.path.normcase(os.path.normpath(closed_path))
            == os.path.normcase(os.path.normpath(current_preview_path))
        )
    elif owner.preview_active_tab_index == tab_index:
        is_closing_active_tab = True

    if is_closing_active_tab and not confirm_preview_change(owner, None):
        return

    if is_closing_active_tab:
        _save_preview_position(owner)

    active_index = owner.preview_active_tab_index
    del owner.preview_tabs[tab_index]

    if not owner.preview_tabs or is_closing_active_tab:
        close_office_preview(owner, save_changes=False)
        owner.preview_active_tab_index = None
        owner.current_preview_path = None
        _clear_preview_content_state(owner)
        controller = getattr(owner, "dual_preview", None)
        if (controller is not None and controller.count == 1
                and not any(pane.preview_tabs for pane in controller.panes)):
            # A fresh single-panel preview always starts on the left.
            controller.activate(controller.panes[0])
        _render_preview_tab_bar(owner)
        update_page_buttons_state(owner)
        update_pdf_save_button_state(owner)
        update_menu = getattr(owner, "_update_main_menu_state", None)
        if callable(update_menu):
            update_menu()
        return

    if active_index is None:
        active_index = 0
    elif tab_index < active_index:
        active_index -= 1
    elif tab_index == active_index and tab_index >= len(owner.preview_tabs):
        active_index = len(owner.preview_tabs) - 1
    owner.preview_active_tab_index = max(0, min(active_index, len(owner.preview_tabs) - 1))
    _render_preview_tab_bar(owner)
    show_file_preview(owner, owner.preview_tabs[owner.preview_active_tab_index].get("path"))


def _path_has_missing_parent(path):
    if not isinstance(path, str) or not path:
        return False

    normalized_path = os.path.normpath(path)
    parent_path = os.path.dirname(normalized_path)
    while parent_path and os.path.normpath(parent_path) != os.path.normpath(os.path.dirname(parent_path)):
        if not os.path.exists(parent_path):
            return True
        parent_path = os.path.dirname(parent_path)

    return False


def _is_existing_path_with_valid_parents(path):
    if not isinstance(path, str) or not path:
        return False
    if not os.path.exists(path):
        return False
    return not _path_has_missing_parent(path)


def _is_office_preview_path(path):
    if not isinstance(path, str):
        return False
    _, ext = os.path.splitext(path)
    return ext.lower() in OFFICE_EXTENSIONS


def _is_previewable_path(owner, path):
    if not isinstance(path, str) or not path:
        return False

    if is_pdf_file(path) or video_preview.is_video_file(path):
        return True

    _, ext = os.path.splitext(path)
    if ext.lower() in IMAGE_EXTENSIONS:
        return True
    if ext.lower() in HTML_EXTENSIONS:
        return True
    if ext.lower() in TEXT_FILE_EXTENSIONS:
        return True
    if _is_office_preview_path(path):
        return is_office_preview_allowed(owner, path)
    return False


def _prune_deleted_preview_tabs(owner):
    _ensure_preview_tab_state(owner)

    old_tabs = list(owner.preview_tabs)
    old_active_index = owner.preview_active_tab_index
    active_tab = (old_tabs[old_active_index]
                  if old_active_index is not None and 0 <= old_active_index < len(old_tabs)
                  else None)
    valid_tabs = []
    removed_displayed_tab = False

    current_preview_path = getattr(owner, "current_preview_path", None)
    normalized_current_path = (
        os.path.normcase(os.path.normpath(current_preview_path))
        if isinstance(current_preview_path, str) and current_preview_path
        else None
    )

    for tab in old_tabs:
        tab_path = tab.get("path")
        if not tab_path:
            continue
        if _is_existing_path_with_valid_parents(tab_path):
            valid_tabs.append(tab)
            continue
        if (
            normalized_current_path is not None
            and os.path.normcase(os.path.normpath(tab_path)) == normalized_current_path
        ):
            removed_displayed_tab = True

    tabs_changed = len(valid_tabs) != len(old_tabs)
    owner.preview_tabs = valid_tabs

    if (
        isinstance(current_preview_path, str)
        and current_preview_path
        and not _is_existing_path_with_valid_parents(current_preview_path)
    ):
        owner.current_preview_path = None
        removed_displayed_tab = True

    if removed_displayed_tab:
        _clear_preview_content_state(owner)
        update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False)
        owner.current_preview_path = None

    if not owner.preview_tabs:
        owner.preview_active_tab_index = None
    else:
        active_index = next((index for index, tab in enumerate(valid_tabs) if tab is active_tab),
                            old_active_index)
        if active_index is None or active_index < 0:
            active_index = 0

        owner.preview_active_tab_index = min(
            active_index,
            len(owner.preview_tabs) - 1,
        )
        _normalize_preview_tabs(owner, preserve_order=True)

    if tabs_changed or removed_displayed_tab:
        _render_preview_tab_bar(owner)


def _sync_preview_tab_for_path(owner, path):
    _ensure_preview_tab_state(owner)
    if not path:
        return

    if os.path.isdir(path):
        owner.preview_tabs = [
            tab for tab in owner.preview_tabs
            if tab.get("pinned", False)
        ]
        owner.preview_active_tab_index = None
        _render_preview_tab_bar(owner)
        return

    if not getattr(owner, "preview_enabled", True):
        return

    if not _is_previewable_path(owner, path):
        owner.preview_tabs = [tab for tab in owner.preview_tabs if tab.get("pinned", False)]
        if owner.preview_tabs:
            owner.preview_active_tab_index = max(0, len(owner.preview_tabs) - 1)
        else:
            owner.preview_active_tab_index = None
        _render_preview_tab_bar(owner)
        return

    normalized_path = _normalize_preview_path(path)
    active_index = owner.preview_active_tab_index
    if active_index is not None and 0 <= active_index < len(owner.preview_tabs):
        active_tab = owner.preview_tabs[active_index]
        active_path = active_tab.get("path")
        if _normalize_preview_path(active_path) == normalized_path:
            active_tab["caption"] = _get_preview_tab_label(path)
            active_tab["hint"] = _get_preview_tab_hint(path)
            _render_preview_tab_bar(owner)
            return

    for index, tab in enumerate(owner.preview_tabs):
        if _normalize_preview_path(tab.get("path")) == normalized_path:
            owner.preview_active_tab_index = index
            tab["caption"] = _get_preview_tab_label(path)
            tab["hint"] = _get_preview_tab_hint(path)
            _render_preview_tab_bar(owner)
            return

    unpinned_tabs = [tab for tab in owner.preview_tabs if not tab.get("pinned", False)]
    if unpinned_tabs:
        # === COPILOT PROTECTED: BEGIN ===
        reuse_tab = unpinned_tabs[-1]
        # === COPILOT PROTECTED: END ===
        reuse_index = owner.preview_tabs.index(reuse_tab)
        owner.preview_tabs[reuse_index] = {
            "path": path,
            "pinned": False,
            "caption": _get_preview_tab_label(path),
            "hint": _get_preview_tab_hint(path),
        }
        owner.preview_active_tab_index = reuse_index
    else:
        owner.preview_tabs.append({
            "path": path,
            "pinned": False,
            "caption": _get_preview_tab_label(path),
            "hint": _get_preview_tab_hint(path),
        })
        owner.preview_active_tab_index = len(owner.preview_tabs) - 1

    _normalize_preview_tabs(owner, preserve_order=True)
    _render_preview_tab_bar(owner)


def _create_preview_orientation_button(parent, vertical=False):
    """Draw PDF pages and a bidirectional arrow along the paging axis."""
    bitmap = wx.Bitmap(16, 16)
    dc = wx.MemoryDC(bitmap)
    dc.SetBackground(wx.Brush(wx.SystemSettings.GetColour(wx.SYS_COLOUR_BTNFACE)))
    dc.Clear()
    dc.SetPen(wx.Pen(wx.SystemSettings.GetColour(wx.SYS_COLOUR_BTNTEXT)))
    dc.SetBrush(wx.Brush(wx.SystemSettings.GetColour(wx.SYS_COLOUR_WINDOW)))
    sheets = ((1, 0, 7, 7), (1, 9, 7, 7)) if vertical else ((0, 0, 7, 10), (9, 0, 7, 10))
    for x, y, width, height in sheets:
        dc.DrawRectangle(x, y, width, height)
        dc.DrawLine(x + width - 3, y, x + width - 3, y + 2)
        dc.DrawLine(x + width - 3, y + 2, x + width - 1, y + 2)
    if vertical:
        dc.DrawLine(12, 1, 12, 15)
        for y, tip in ((4, 1), (12, 15)):
            dc.DrawLine(9, y, 12, tip)
            dc.DrawLine(15, y, 12, tip)
    else:
        dc.DrawLine(1, 13, 15, 13)
        for x, tip in ((4, 1), (12, 15)):
            dc.DrawLine(x, 10, tip, 13)
            dc.DrawLine(x, 15, tip, 13)
    dc.SelectObject(wx.NullBitmap)
    button = wx.BitmapToggleButton(parent, wx.ID_ANY, bitmap, size=(24, 24))
    label = tr("preview_vertical_view" if vertical else "preview_horizontal_view")
    button.SetToolTip(label)
    button.SetName(label)
    button.SetValue(vertical)
    button.Enable(False)
    return button


def _layout_pdf_pages(owner):
    """Reflow existing pages and insertion gaps without rebuilding the preview."""
    vertical = getattr(owner, "preview_vertical_view", True)
    owner.pdf_pages_sizer.SetOrientation(wx.VERTICAL if vertical else wx.HORIZONTAL)
    page_sizes = [panel.GetBestSize() for panel in getattr(owner, "pdf_page_panels", {}).values()]
    cross_size = max((size.x if vertical else size.y for size in page_sizes), default=180)
    gap_size = (cross_size, 22) if vertical else (22, cross_size)
    for gap in getattr(owner, "pdf_page_gaps", []):
        gap.SetMinSize(gap_size)
    owner.pdf_pages_panel.Layout()
    owner.pdf_pages_panel.FitInside()


def _set_preview_orientation(owner, vertical):
    owner.preview_vertical_view = vertical
    owner.preview_horizontal_view_btn.SetValue(not vertical)
    owner.preview_vertical_view_btn.SetValue(vertical)
    _layout_pdf_pages(owner)
    owner.pdf_pages_panel.Scroll(0, 0)


def build_file_preview_pane(owner, file_splitter, *, split=True, toolbar_parent=None):
    """Create and configure the file preview pane UI."""
    owner.preview_content_panel = wx.Panel(file_splitter)
    owner.filePreview = wx.Panel(owner.preview_content_panel, style=wx.BORDER_SUNKEN)
    owner.preview_toolbar_panel = wx.Panel(toolbar_parent or owner.filePreview)
    # Reserve space for the layout buttons even when document tools overflow.
    toolbar_panel = wx.Panel(owner.preview_toolbar_panel)
    toolbar_panel.SetMinSize((1, 24))
    owner.preview_toolbar = wx.BoxSizer(wx.HORIZONTAL)
    owner.preview_enabled = getattr(owner, "preview_enabled", True)
    owner.office_preview_enabled = getattr(owner, "office_preview_enabled", False)

    owner.preview_checkbox = wx.CheckBox(toolbar_panel, label=tr("preview_checkbox_label"))
    owner.preview_checkbox.SetValue(owner.preview_enabled)
    owner.preview_toolbar.Add(owner.preview_checkbox, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT | wx.RIGHT, 5)

    owner.office_preview_checkbox = wx.CheckBox(toolbar_panel, label=tr("preview_ms_office_checkbox_label"))
    owner.office_preview_checkbox.SetValue(owner.office_preview_enabled)
    if hasattr(owner.office_preview_checkbox, "Enable"):
        owner.office_preview_checkbox.Enable(owner.preview_enabled)
    owner.preview_toolbar.Add(owner.office_preview_checkbox, 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, 5)

    preview_icon_size = (16, 16)
    preview_button_size = (24, 24)
    icon_manager = owner.icon_manager
    owner.filePreview.icon_manager = icon_manager

    owner.preview_import_from_file_btn = image_utils.create_bitmap_button(toolbar_panel, wx.ART_FILE_OPEN, tr("preview_import_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    export_art_id = getattr(wx, "ART_FILE_SAVE_AS", wx.ART_FILE_SAVE)
    owner.preview_export_pages_btn = image_utils.create_bitmap_button(toolbar_panel, export_art_id, tr("preview_export_pages_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_save_btn = image_utils.create_bitmap_button2(toolbar_panel, icon_manager, "save", tr("preview_save_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_save_btn.SetBitmapMargins(0, 0)
    owner.preview_save_btn.SetMinSize(preview_button_size)
    owner.preview_save_menu_btn = wx.Button(toolbar_panel, label="\u25bc", size=(16, preview_button_size[1]), style=wx.BU_EXACTFIT)
    arrow_font = owner.preview_save_menu_btn.GetFont()
    arrow_font.SetPointSize(7)
    owner.preview_save_menu_btn.SetFont(arrow_font)
    owner.preview_save_menu_btn.SetMinSize((16, preview_button_size[1]))
    owner.preview_save_menu_btn.SetToolTip(tr("preview_save_button") + " / " + tr("preview_save_as_button"))
    owner.preview_save_menu_btn.SetName(tr("preview_save_button") + " / " + tr("preview_save_as_button"))
    owner.preview_cancel_btn = image_utils.create_bitmap_button2(toolbar_panel, icon_manager, "cancel", tr("preview_cancel_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_zoom_out_btn = image_utils.create_bitmap_button(toolbar_panel, wx.ART_MINUS, tr("preview_zoom_out_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_zoom_in_btn = image_utils.create_bitmap_button(toolbar_panel, wx.ART_PLUS, tr("preview_zoom_in_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_page_view_mode_btn = image_utils.create_bitmap_button(toolbar_panel, wx.ART_LIST_VIEW, tr("preview_show_mode"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_rotate_menu_btn = image_utils.create_bitmap_button2(toolbar_panel, icon_manager, "rotation", tr("preview_rotate_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_move_page_btn = image_utils.create_bitmap_button(toolbar_panel, wx.ART_GO_FORWARD, tr("preview_move_page_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_remove_page_btn = image_utils.create_bitmap_button2(toolbar_panel, icon_manager, "delete", tr("preview_remove_page_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_adjust_page_width_btn = image_utils.create_bitmap_button(toolbar_panel, wx.ART_REPORT_VIEW, tr("preview_adjust_page_width_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_optimize_btn = image_utils.create_bitmap_button2(toolbar_panel, icon_manager, "ok", tr("preview_optimize_button"), icon_size=preview_icon_size, button_size=preview_button_size)
    owner.preview_load_all_btn = image_utils.create_bitmap_button2(toolbar_panel, icon_manager, "load_all", tr("preview_load_all_button"), icon_size=preview_icon_size, button_size=preview_button_size)

    owner.preview_toolbar.Add(owner.preview_import_from_file_btn, 0, wx.RIGHT, 3)
    owner.preview_toolbar.Add(owner.preview_export_pages_btn, 0, wx.RIGHT, 3)
    owner.preview_toolbar.Add(owner.preview_save_btn, 0)
    owner.preview_toolbar.Add(owner.preview_save_menu_btn, 0)
    owner.preview_toolbar.AddSpacer(3)
    owner.preview_toolbar.Add(owner.preview_cancel_btn, 0, wx.RIGHT, 10)
    owner.preview_toolbar.Add(owner.preview_zoom_out_btn, 0, wx.RIGHT, 3)
    owner.preview_toolbar.Add(owner.preview_zoom_in_btn, 0, wx.RIGHT, 3)
    owner.preview_toolbar.Add(owner.preview_page_view_mode_btn, 0, wx.RIGHT, 10)
    owner.preview_toolbar.Add(owner.preview_rotate_menu_btn, 0, wx.RIGHT, 3)
    owner.preview_toolbar.Add(owner.preview_move_page_btn, 0, wx.RIGHT, 3)
    owner.preview_toolbar.Add(owner.preview_remove_page_btn, 0, wx.RIGHT, 3)
    owner.preview_toolbar.Add(owner.preview_optimize_btn, 0, wx.RIGHT, 3)
    owner.preview_toolbar.Add(owner.preview_adjust_page_width_btn, 0, wx.RIGHT, 3)
    owner.preview_toolbar.Add(owner.preview_load_all_btn, 0, wx.RIGHT, 3)
    toolbar_panel.SetSizer(owner.preview_toolbar)
    toolbar_row = wx.BoxSizer(wx.HORIZONTAL)
    toolbar_row.Add(toolbar_panel, 1, wx.EXPAND)
    layout_panel = owner.preview_toolbar_panel
    owner.preview_vertical_view = getattr(owner, "preview_vertical_view", True)
    owner.preview_horizontal_view_btn = _create_preview_orientation_button(layout_panel)
    owner.preview_vertical_view_btn = _create_preview_orientation_button(layout_panel, vertical=True)
    owner.preview_horizontal_view_btn.SetValue(not owner.preview_vertical_view)
    owner.preview_vertical_view_btn.SetValue(owner.preview_vertical_view)
    toolbar_row.Add(owner.preview_horizontal_view_btn, 0, wx.RIGHT, 3)
    toolbar_row.Add(owner.preview_vertical_view_btn, 0, wx.RIGHT, 3)
    bitmap = wx.Bitmap(16, 16)
    dc = wx.MemoryDC(bitmap)
    dc.SetBackground(wx.Brush(wx.SystemSettings.GetColour(wx.SYS_COLOUR_BTNFACE)))
    dc.Clear()
    dc.SetPen(wx.Pen(wx.SystemSettings.GetColour(wx.SYS_COLOUR_BTNTEXT)))
    dc.SetBrush(wx.Brush(wx.SystemSettings.GetColour(wx.SYS_COLOUR_WINDOW)))
    dc.DrawRectangle(0, 1, 7, 14)
    dc.DrawRectangle(9, 1, 7, 14)
    dc.SelectObject(wx.NullBitmap)
    owner.preview_split_view_btn = wx.BitmapToggleButton(layout_panel, wx.ID_ANY, bitmap, size=(24, 24))
    owner.preview_split_view_btn.SetToolTip(tr("preview_two_panels"))
    owner.preview_split_view_btn.SetName(tr("preview_two_panels"))
    toolbar_row.Add(owner.preview_split_view_btn, 0, wx.RIGHT, 3)
    toolbar_sizer = wx.BoxSizer(wx.VERTICAL)
    toolbar_sizer.Add(toolbar_row, 0, wx.EXPAND | wx.ALL, 5)
    owner.preview_toolbar_panel.SetSizer(toolbar_sizer)

    owner.preview_save_btn.Enable(False)
    owner.preview_save_menu_btn.Enable(False)
    owner.preview_cancel_btn.Enable(False)
    owner.preview_rotate_menu_btn.Enable(False)
    owner.preview_import_from_file_btn.Enable(False)
    owner.preview_export_pages_btn.Enable(False)
    owner.preview_remove_page_btn.Enable(False)
    owner.preview_move_page_btn.Enable(False)
    owner.preview_adjust_page_width_btn.Enable(False)
    owner.preview_optimize_btn.Enable(False)
    owner.preview_load_all_btn.Enable(False)

    owner.preview_text = wx.TextCtrl(
        owner.filePreview,
        style=wx.TE_MULTILINE | wx.TE_READONLY | wx.TE_RICH2 | wx.HSCROLL | wx.VSCROLL,
    )
    owner.preview_text.SetValue("")
    owner.preview_text.Hide()
    owner.preview_text.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)
    owner.preview_text_search = TextPreviewSearch(owner.filePreview, owner.preview_text)

    owner.pdf_pages_panel = wx.ScrolledWindow(owner.filePreview, style=wx.HSCROLL | wx.VSCROLL)
    owner.pdf_pages_panel.SetScrollRate(10, 10)
    owner.pdf_pages_panel.Hide()
    owner.pdf_pages_panel.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)
    owner.pdf_pages_sizer = wx.BoxSizer(wx.VERTICAL if owner.preview_vertical_view else wx.HORIZONTAL)
    owner.pdf_pages_panel.SetSizer(owner.pdf_pages_sizer)

    owner.pdf_preview_container = wx.ScrolledWindow(owner.filePreview, style=wx.HSCROLL | wx.VSCROLL)
    owner.pdf_preview_container.Hide()
    owner.pdf_preview_container.SetScrollRate(10, 10)
    owner.pdf_preview_container.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)

    owner.pdf_preview = _PreviewBitmap(owner.pdf_preview_container, wx.ID_ANY, wx.Bitmap(1, 1))
    owner.pdf_preview.SetMinSize((250, 250))
    owner.pdf_preview.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)
    owner.filePreview.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)

    from controls.preview_tabs import PreviewTabs
    owner.preview_tab_pane = PreviewTabs(
        owner.preview_content_panel, owner, _select_preview_tab, _move_preview_tab)
    owner.preview_tab_pane.Hide()
    owner.preview_tab_sizer = wx.BoxSizer(wx.HORIZONTAL)
    owner.preview_tab_pane.SetSizer(owner.preview_tab_sizer)

    preview_sizer = wx.BoxSizer(wx.VERTICAL)
    if toolbar_parent is None:
        preview_sizer.Add(owner.preview_toolbar_panel, 0, wx.EXPAND)
    preview_sizer.Add(owner.preview_text_search, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 5)
    preview_sizer.Add(owner.preview_text, 1, wx.EXPAND | wx.ALL, 5)
    preview_sizer.Add(owner.pdf_pages_panel, 1, wx.EXPAND | wx.ALL, 5)
    preview_sizer.Add(owner.pdf_preview_container, 1, wx.EXPAND | wx.ALL, 5)
    owner.filePreview.SetSizer(preview_sizer)

    content_sizer = wx.BoxSizer(wx.VERTICAL)
    content_sizer.Add(owner.filePreview, 1, wx.EXPAND)
    content_sizer.Add(owner.preview_tab_pane, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.BOTTOM, 5)
    owner.preview_content_panel.SetSizer(content_sizer)
    owner.preview_content_panel.Layout()

    _ensure_preview_tab_state(owner)
    if split:
        top_pane = getattr(owner, "list_host_panel", owner.list)
        file_splitter.SplitHorizontally(top_pane, owner.preview_content_panel, 400)


def bind_preview_events(owner):
    """Bind preview pane event handlers."""
    owner.preview_checkbox.Bind(wx.EVT_CHECKBOX, on_preview_checkbox_toggle)
    owner.office_preview_checkbox.Bind(wx.EVT_CHECKBOX, on_office_preview_checkbox_toggle)
    owner.preview_import_from_file_btn.Bind(wx.EVT_BUTTON, on_preview_import_menu)
    owner.preview_export_pages_btn.Bind(wx.EVT_BUTTON, on_preview_export_pages)
    owner.preview_save_btn.Bind(wx.EVT_BUTTON, on_preview_save)
    owner.preview_save_menu_btn.Bind(wx.EVT_BUTTON, on_preview_save_menu)
    owner.preview_cancel_btn.Bind(wx.EVT_BUTTON, on_preview_cancel)
    owner.preview_zoom_in_btn.Bind(wx.EVT_BUTTON, on_preview_zoom_in)
    owner.preview_zoom_out_btn.Bind(wx.EVT_BUTTON, on_preview_zoom_out)
    owner.preview_rotate_menu_btn.Bind(wx.EVT_BUTTON, on_preview_rotate_menu)
    owner.filePreview.Bind(wx.EVT_MOUSEWHEEL, on_preview_rotate_buttons_wheel)
    owner.preview_text.Bind(wx.EVT_MOUSEWHEEL, on_preview_rotate_buttons_wheel)
    owner.pdf_pages_panel.Bind(wx.EVT_MOUSEWHEEL, on_preview_rotate_buttons_wheel)
    owner.pdf_preview_container.Bind(wx.EVT_MOUSEWHEEL, on_preview_rotate_buttons_wheel)
    owner.pdf_preview.Bind(wx.EVT_MOUSEWHEEL, on_preview_rotate_buttons_wheel)
    owner.preview_page_view_mode_btn.Bind(wx.EVT_BUTTON, on_preview_page_view_mode_menu)
    owner.preview_move_page_btn.Bind(wx.EVT_BUTTON, on_preview_move_page)
    owner.preview_optimize_btn.Bind(wx.EVT_BUTTON, on_preview_optimize)
    owner.preview_adjust_page_width_btn.Bind(wx.EVT_BUTTON, on_preview_adjust_page_width)
    owner.preview_remove_page_btn.Bind(wx.EVT_BUTTON, on_preview_remove_page)
    owner.preview_load_all_btn.Bind(wx.EVT_BUTTON, on_preview_load_all_pages)
    owner.preview_horizontal_view_btn.Bind(wx.EVT_TOGGLEBUTTON, lambda event: _set_preview_orientation(owner, False))
    owner.preview_vertical_view_btn.Bind(wx.EVT_TOGGLEBUTTON, lambda event: _set_preview_orientation(owner, True))


def confirm_preview_change(owner, next_path):
    current_path = getattr(owner, "current_preview_path", None)
    pdf_dirty = bool(is_pdf_file(current_path) and has_unsaved_pdf_changes(current_path))
    if not pdf_dirty:
        return True

    # Keep edits when the user selects the PDF that is already displayed.
    if (
        next_path is not None
        and current_path is not None
        and os.path.normpath(next_path) == os.path.normpath(current_path)
    ):
        return True

    dialog = wx.MessageDialog(
        owner,
        tr("confirm_save_selected_file"),
        tr("app_title"),
        wx.YES_NO | wx.CANCEL | wx.CANCEL_DEFAULT | wx.ICON_WARNING,
    )
    dialog.SetYesNoCancelLabels(tr("confirm_yes"), tr("confirm_no"), tr("cancel_button"))
    result = dialog.ShowModal()
    dialog.Destroy()

    if result == wx.ID_CANCEL:
        return False

    try:
        if result == wx.ID_YES:
            save_pdf(current_path)
        else:
            if pdf_dirty:
                discard_pdf_changes(current_path)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
        return False

    return True


def restore_list_selection(owner, path):
    owner._restoring_list_selection = True
    try:
        for index in range(owner.list.GetItemCount()):
            owner.list.SetItemState(index, 0, wx.LIST_STATE_SELECTED | wx.LIST_STATE_FOCUSED)

        if not path or os.path.dirname(path) != owner.path_box.GetValue():
            return

        target_name = os.path.basename(path)
        for index in range(owner.list.GetItemCount()):
            if owner.list.GetItemText(index) != target_name:
                continue
            owner.list.SetItemState(
                index,
                wx.LIST_STATE_SELECTED | wx.LIST_STATE_FOCUSED,
                wx.LIST_STATE_SELECTED | wx.LIST_STATE_FOCUSED,
            )
            owner.list.EnsureVisible(index)
            break
    finally:
        wx.CallAfter(_clear_list_selection_restore_flag, owner)


def _clear_list_selection_restore_flag(owner):
    owner._restoring_list_selection = False


def get_pdf_page_panel_from_event(owner, event):
    obj = event.GetEventObject()
    while obj is not None and not hasattr(obj, "page_index"):
        obj = obj.GetParent()
    return obj


def get_selected_pdf_page_index(owner):
    if owner.selected_pdf_page_panel is None:
        return None
    return getattr(owner.selected_pdf_page_panel, "page_index", None)


def get_scrolled_pdf_page_index(owner):
    """Return the first page crossing the viewport edge in reading order."""
    panels = getattr(owner, "pdf_page_panels", {})
    if not panels:
        return 0
    axis = 1 if getattr(owner, "preview_vertical_view", True) else 0
    return next(
        (index for index, panel in sorted(panels.items())
         if panel.GetPosition()[axis] + panel.GetSize()[axis] > 0),
        max(panels),
    )


def can_preview_html(path):
    if not isinstance(path, str) or not os.path.isfile(path):
        return False
    _, ext = os.path.splitext(path)
    return ext.lower() in {".html", ".htm"}


def can_preview_text_file(path):
    if not isinstance(path, str) or not os.path.isfile(path):
        return False
    _, ext = os.path.splitext(path)
    return ext.lower() in TEXT_FILE_EXTENSIONS


def _is_preview_page_limit_active(path, owner=None):
    if not path:
        return False

    try:
        if is_pdf_file(path):
            if owner is not None:
                counts = getattr(owner, "preview_page_counts", {})
                page_count = counts.get(_normalize_preview_path(path), 0)
            else:
                page_count = get_pdf_page_count(path)
            return page_count > pdf_utils._get_show_pages_limit_for_path(path)

        if owner is not None:
            office_allowed = is_office_preview_allowed(owner, path)
        else:
            office_allowed = office_preview.can_preview_office(path)
        if office_allowed:
            page_count = office_preview.get_office_document_page_count(path)
            return page_count > pdf_utils._get_show_pages_limit_for_path(path)
    except Exception:
        return False

    return False


def update_page_buttons_state(owner):
    current_path = getattr(owner, "current_preview_path", None)
    is_current_path = bool(current_path)
    is_pdf_preview = is_pdf_file(current_path)
    can_rotate_image = is_current_path and image_utils.can_preview_image(current_path)
    can_preview_html_file = is_current_path and can_preview_html(current_path)
    ## can_preview_text = is_current_path and can_preview_text_file(current_path)
    can_preview_office = is_current_path and is_office_preview_allowed(owner, current_path)
    can_zoom_preview = is_pdf_preview or can_rotate_image or can_preview_html_file or can_preview_office
    can_act_on_pdf = is_pdf_preview

    owner.preview_rotate_menu_btn.Enable(is_pdf_preview or can_rotate_image)
    owner.preview_import_from_file_btn.Enable(can_act_on_pdf)
    owner.preview_export_pages_btn.Enable(is_pdf_preview or can_rotate_image)
    owner.preview_move_page_btn.Enable(is_pdf_preview)
    owner.preview_remove_page_btn.Enable(is_pdf_preview)
    owner.preview_adjust_page_width_btn.Enable(is_pdf_preview)
    owner.preview_optimize_btn.Enable(is_pdf_preview)
    if hasattr(owner, "preview_zoom_in_btn"):
        owner.preview_zoom_in_btn.Enable(can_zoom_preview)
    if hasattr(owner, "preview_zoom_out_btn"):
        owner.preview_zoom_out_btn.Enable(can_zoom_preview)

    load_all_btn = getattr(owner, "preview_load_all_btn", None)
    if load_all_btn is not None:
        load_all_btn.Enable(
            not can_preview_office
            and _is_preview_page_limit_active(current_path, owner=owner)
            and (is_pdf_preview or can_preview_html(current_path))
        )
    # === COPILOT PROTECTED: BEGIN ===
    ## don't remove these lines, they prevent superfluous office doc calls at update_load_all_btn_state
    ## update_load_all_btn_state is called on file select only to avoid duplicate calls
    ## update_load_all_btn_state(owner)
    # === COPILOT PROTECTED: END ===


def update_load_all_btn_state(owner):
    is_pdf_preview = is_pdf_file(owner.current_preview_path)
    is_previewable_non_pdf = bool(owner.current_preview_path) and (
        can_preview_html(owner.current_preview_path)
    )
    page_limit_active = _is_preview_page_limit_active(owner.current_preview_path, owner=owner)
    load_all_btn = getattr(owner, "preview_load_all_btn", None)
    if load_all_btn is not None:
        load_all_btn_enable = page_limit_active and (is_pdf_preview or is_previewable_non_pdf)
        load_all_btn.Enable(load_all_btn_enable)


def update_pdf_save_button_state(owner):
    is_office_preview = bool(getattr(owner, "current_preview_path", None) and is_office_preview_allowed(owner, owner.current_preview_path))
    save_menu_btn = getattr(owner, "preview_save_menu_btn", None)
    if save_menu_btn is not None:
        save_menu_btn.Enable(is_pdf_file(owner.current_preview_path) and not is_office_preview)
    if is_office_preview:
        owner.preview_save_btn.Enable(False)
        owner.preview_cancel_btn.Enable(False)
        return
    can_save = is_pdf_file(owner.current_preview_path) and has_unsaved_pdf_changes(owner.current_preview_path)
    can_cancel = can_save
    owner.preview_save_btn.Enable(can_save)
    owner.preview_cancel_btn.Enable(can_cancel)


def update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False):
    current_path = getattr(owner, "current_preview_path", None)
    previewable_by_path = bool(
        current_path
        and os.path.isfile(current_path)
        and (
            is_pdf_file(current_path)
            or image_utils.can_preview_image(current_path)
            or is_office_preview_allowed(owner, current_path)
            or can_preview_html(current_path)
            or can_preview_text_file(current_path)
        )
    )

    is_office = bool(current_path and is_office_preview_allowed(owner, current_path))
    is_html_office = bool(is_office and _is_html_office_path(current_path))
    show_pdf_only = is_pdf
    show_pdf_or_image = (is_pdf or is_image or previewable_by_path) and not is_office
    show_preview_layout = (is_pdf or is_image or previewable_by_path) and not is_office

    if is_office:
        for attr_name in (
            "preview_save_btn",
            "preview_save_menu_btn",
            "preview_cancel_btn",
            "preview_rotate_menu_btn",
            "preview_optimize_btn",
            "preview_adjust_page_width_btn",
            "preview_import_from_file_btn",
            "preview_export_pages_btn",
            "preview_move_page_btn",
            "preview_remove_page_btn",
            "preview_page_view_mode_btn",
            "preview_load_all_btn",
        ):
            control = getattr(owner, attr_name, None)
            if control is not None and hasattr(control, "Show"):
                control.Show(False)
        owner.preview_zoom_in_btn.Show(True)
        owner.preview_zoom_out_btn.Show(True)
        owner.preview_zoom_in_btn.Enable(True)
        owner.preview_zoom_out_btn.Enable(True)
        owner.preview_toolbar.Layout()
        owner.filePreview.Layout()
        update_pdf_save_button_state(owner)
        return

    owner.preview_save_btn.Show(show_pdf_only)
    save_menu_btn = getattr(owner, "preview_save_menu_btn", None)
    if save_menu_btn is not None:
        save_menu_btn.Show(show_pdf_only)
    owner.preview_cancel_btn.Show(show_pdf_only)
    owner.preview_rotate_menu_btn.Show(show_pdf_or_image)
    owner.preview_optimize_btn.Show(show_pdf_only)
    owner.preview_adjust_page_width_btn.Show(show_pdf_only)
    owner.preview_import_from_file_btn.Show(show_pdf_only)
    owner.preview_export_pages_btn.Show(is_pdf or is_image or image_utils.can_preview_image(current_path))
    owner.preview_move_page_btn.Show(show_pdf_only)
    owner.preview_remove_page_btn.Show(show_pdf_only)
    owner.preview_page_view_mode_btn.Show(show_preview_layout)

    owner.preview_toolbar.Layout()
    owner.filePreview.Layout()
    update_pdf_save_button_state(owner)


def _get_preview_layout_mode(owner):
    selected_mode = getattr(owner, "pdf_page_view_selected_mode", None)
    if selected_mode in FIXED_PAGE_VIEW_MODES:
        return selected_mode

    return PAGE_VIEW_MODE_1_TALL


def refresh_preview_for_page_view_mode(owner, path=None):
    if owner is None:
        return

    current_path = path if path is not None else getattr(owner, "current_preview_path", None)
    if not current_path:
        return

    if is_pdf_file(current_path):
        show_pdf_feed(owner, current_path)
        return

    if image_utils.can_preview_image(current_path):
        if getattr(owner, "current_image_preview", None) is not None and getattr(owner.current_image_preview, "IsOk", lambda: False)():
            image_utils.refresh_image_preview_bitmap(owner)
        else:
            show_image_preview(owner, current_path)
        return

    if is_office_preview_allowed(owner, current_path):
        _load_preview(owner, lambda: _resolve_preview_pdf_path(current_path),
                      lambda result: show_pdf_feed(owner, result))
        return

    if can_preview_html(current_path):
        show_html_preview(owner, current_path)
        return


def show_pdf_preview(owner, path):
    update_preview_toolbar_visibility(owner, is_pdf=True, is_image=False)
    show_pdf_feed(owner, path)


def show_image_preview(owner, path):
    update_preview_toolbar_visibility(owner, is_pdf=False, is_image=True)
    _load_preview(owner, lambda: image_utils.load_image_preview(path),
                  lambda data: image_utils.show_image_preview(owner, path, tr, prepared=data))


def show_video_preview(owner, path):
    update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False)
    panel = getattr(owner, "video_preview_panel", None)
    if panel is None:
        panel = video_preview.VideoPreviewPanel(owner.filePreview)
        owner.video_preview_panel = panel
        owner.filePreview.GetSizer().Add(panel, 1, wx.EXPAND | wx.ALL, 5)
    set_preview_mode(owner, "video")
    panel.load(path)
    owner.filePreview.Layout()


def _read_preview_text(path):
    with open(path, "r", encoding="utf-8", errors="replace") as handle:
        return handle.read()


def show_text_preview(owner, path):
    def apply(text):
        owner.preview_text.SetValue(text)
        set_preview_mode(owner, "text")
        text_search = getattr(owner, "preview_text_search", None)
        if text_search is not None:
            text_search.set_active(True)
        update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False)
        owner.filePreview.Layout()
    _load_preview(owner, lambda: _read_preview_text(path), apply)


def show_office_preview(owner, path):
    powerpoint = _is_powerpoint_path(path)

    def prepare():
        if powerpoint:
            return office_preview.convert_office_to_preview_pdf(path)
        return office_html_preview.render_to_html(path)

    def apply(result):
        if powerpoint:
            show_pdf_feed(owner, result)
        else:
            show_html_preview(owner, result)
            set_preview_mode(owner, "office")
            update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False)
            update_pdf_save_button_state(owner)
    _load_preview(owner, prepare, apply)


def sync_pdf_page_view_mode_controls(owner):
    current_mode = getattr(owner, "pdf_page_view_mode", PAGE_VIEW_MODE_1_TALL)
    if current_mode in FIXED_PAGE_VIEW_MODES:
        owner.pdf_page_view_selected_mode = current_mode

    selected_mode = getattr(owner, "pdf_page_view_selected_mode", PAGE_VIEW_MODE_1_TALL)
    if selected_mode not in FIXED_PAGE_VIEW_MODES:
        selected_mode = PAGE_VIEW_MODE_1_WIDE

    if current_mode == PAGE_VIEW_MODE_MANUAL:
        tooltip_text = tr("preview_show_manual_scale")
    elif selected_mode == PAGE_VIEW_MODE_1_WIDE:
        tooltip_text = tr("preview_show_1_page_wide")
    elif selected_mode == PAGE_VIEW_MODE_2_WIDE:
        tooltip_text = tr("preview_show_2_pages_wide")
    elif selected_mode == PAGE_VIEW_MODE_1_TALL:
        tooltip_text = tr("preview_show_1_page_tall")
    else:
        tooltip_text = tr("preview_show_1_page_wide")

    owner.preview_page_view_mode_btn.SetToolTip(tooltip_text)

def _set_pdf_page_view_mode(owner, mode):
    if owner is None or not hasattr(owner, "set_pdf_page_view_mode"):
        return
    owner.pdf_page_view_selected_mode = mode
    owner.set_pdf_page_view_mode(mode, refresh_preview=True)


def on_preview_show_1_page_wide(event):
    owner = _get_preview_owner_from_event(event)
    _set_pdf_page_view_mode(owner, PAGE_VIEW_MODE_1_WIDE)


def on_preview_show_2_pages_wide(event):
    owner = _get_preview_owner_from_event(event)
    _set_pdf_page_view_mode(owner, PAGE_VIEW_MODE_2_WIDE)


def on_preview_show_1_page_tall(event):
    owner = _get_preview_owner_from_event(event)
    _set_pdf_page_view_mode(owner, PAGE_VIEW_MODE_1_TALL)


def on_preview_show_manual_scale(event):
    owner = _get_preview_owner_from_event(event)
    _set_pdf_page_view_mode(owner, PAGE_VIEW_MODE_MANUAL)


def build_page_view_mode_menu(owner, menu):
    show_1_page_wide_item = menu.AppendRadioItem(-1, tr("preview_show_1_page_wide"))
    show_2_pages_wide_item = menu.AppendRadioItem(-1, tr("preview_show_2_pages_wide"))
    show_1_page_tall_item = menu.AppendRadioItem(-1, tr("preview_show_1_page_tall"))
    show_manual_scale_item = menu.AppendRadioItem(-1, tr("preview_show_manual_scale"))

    current_mode = getattr(owner, "pdf_page_view_mode", PAGE_VIEW_MODE_1_TALL)
    selected_mode = getattr(owner, "pdf_page_view_selected_mode", PAGE_VIEW_MODE_1_TALL)
    if selected_mode not in FIXED_PAGE_VIEW_MODES:
        selected_mode = PAGE_VIEW_MODE_1_TALL

    show_1_page_wide_item.Check(current_mode != PAGE_VIEW_MODE_MANUAL and selected_mode == PAGE_VIEW_MODE_1_WIDE)
    show_2_pages_wide_item.Check(current_mode != PAGE_VIEW_MODE_MANUAL and selected_mode == PAGE_VIEW_MODE_2_WIDE)
    show_1_page_tall_item.Check(current_mode != PAGE_VIEW_MODE_MANUAL and selected_mode == PAGE_VIEW_MODE_1_TALL)
    show_manual_scale_item.Check(current_mode == PAGE_VIEW_MODE_MANUAL)

    is_pdf_preview = is_pdf_file(owner.current_preview_path)
    can_preview_layout = (
        is_pdf_preview
        or image_utils.can_preview_image(owner.current_preview_path)
        or is_office_preview_allowed(owner, owner.current_preview_path)
        or can_preview_html(owner.current_preview_path)
    )
    show_1_page_wide_item.Enable(can_preview_layout)
    show_2_pages_wide_item.Enable(can_preview_layout)
    show_1_page_tall_item.Enable(can_preview_layout)
    show_manual_scale_item.Enable(can_preview_layout)

    owner.Bind(wx.EVT_MENU, on_preview_show_1_page_wide, show_1_page_wide_item)
    owner.Bind(wx.EVT_MENU, on_preview_show_2_pages_wide, show_2_pages_wide_item)
    owner.Bind(wx.EVT_MENU, on_preview_show_1_page_tall, show_1_page_tall_item)
    owner.Bind(wx.EVT_MENU, on_preview_show_manual_scale, show_manual_scale_item)


def on_preview_page_view_mode_menu(event):
    owner = _get_preview_owner_from_event(event)
    if owner is None:
        return

    menu = wx.Menu()
    build_page_view_mode_menu(owner, menu)
    sync_pdf_page_view_mode_controls(owner)
    anchor = (0, owner.preview_page_view_mode_btn.GetSize().GetHeight())
    owner.preview_page_view_mode_btn.PopupMenu(menu, anchor)
    menu.Destroy()


def build_save_menu(owner, menu):
    icon_manager = image_utils.ensure_owner_icon_manager(owner)

    save_item = menu.Append(-1, tr("preview_save_button"))
    save_as_item = menu.Append(-1, tr("preview_save_as_button"))

    if icon_manager is not None:
        icon_manager.set_menu_icon2(save_item, "save")

    save_as_art_id = getattr(wx, "ART_FILE_SAVE_AS", wx.ART_FILE_SAVE)
    save_as_bitmap = wx.ArtProvider.GetBitmap(save_as_art_id, wx.ART_MENU, (16, 16))
    if save_as_bitmap.IsOk():
        save_as_item.SetBitmap(save_as_bitmap)

    is_pdf_preview = is_pdf_file(owner.current_preview_path)
    is_office_preview = bool(owner.current_preview_path and is_office_preview_allowed(owner, owner.current_preview_path))
    save_item.Enable(is_pdf_preview and has_unsaved_pdf_changes(owner.current_preview_path) and not is_office_preview)
    save_as_item.Enable(is_pdf_preview and not is_office_preview)

    owner.Bind(wx.EVT_MENU, on_preview_save, save_item)
    owner.Bind(wx.EVT_MENU, on_preview_save_as, save_as_item)

    return {
        "save_item": save_item,
        "save_as_item": save_as_item,
    }


def on_preview_save_menu(event):
    owner = _get_preview_owner_from_event(event)
    if owner is None:
        return

    menu = wx.Menu()
    build_save_menu(owner, menu)
    anchor = (0, owner.preview_save_menu_btn.GetSize().GetHeight())
    owner.preview_save_menu_btn.PopupMenu(menu, anchor)
    menu.Destroy()


def build_rotation_menu(owner, menu):
    rotate_all_left_item = menu.Append(-1, tr("preview_rotate_all_left_button"))
    joined_menu_undo = image_utils.create_joined_art_bitmap(wx.ART_UNDO, client=wx.ART_MENU, size=(16, 16))
    if joined_menu_undo.IsOk():
        rotate_all_left_item.SetBitmap(joined_menu_undo)

    rotate_left_item = menu.Append(-1, f"{tr('preview_rotate_left_button')}\tCtrl+G")
    left_bitmap = wx.ArtProvider.GetBitmap(wx.ART_UNDO, wx.ART_MENU, (16, 16))
    if left_bitmap.IsOk():
        rotate_left_item.SetBitmap(left_bitmap)

    rotate_right_item = menu.Append(-1, f"{tr('preview_rotate_right_button')}\tCtrl+H")
    right_bitmap = wx.ArtProvider.GetBitmap(wx.ART_REDO, wx.ART_MENU, (16, 16))
    if right_bitmap.IsOk():
        rotate_right_item.SetBitmap(right_bitmap)

    rotate_all_right_item = menu.Append(-1, tr("preview_rotate_all_right_button"))
    joined_menu_redo = image_utils.create_joined_art_bitmap(wx.ART_REDO, client=wx.ART_MENU, size=(16, 16))
    if joined_menu_redo.IsOk():
        rotate_all_right_item.SetBitmap(joined_menu_redo)

    is_pdf_preview = is_pdf_file(owner.current_preview_path)
    can_rotate_image = image_utils.can_preview_image(owner.current_preview_path)
    can_rotate_single = (is_pdf_preview and get_selected_pdf_page_index(owner) is not None) or can_rotate_image

    rotate_all_left_item.Enable(is_pdf_preview)
    rotate_all_right_item.Enable(is_pdf_preview)
    rotate_left_item.Enable(can_rotate_single)
    rotate_right_item.Enable(can_rotate_single)

    owner.Bind(wx.EVT_MENU, on_preview_rotate_all_left, rotate_all_left_item)
    owner.Bind(wx.EVT_MENU, on_preview_rotate_left, rotate_left_item)
    owner.Bind(wx.EVT_MENU, on_preview_rotate_right, rotate_right_item)
    owner.Bind(wx.EVT_MENU, on_preview_rotate_all_right, rotate_all_right_item)

    return {
        "rotate_all_left_item": rotate_all_left_item,
        "rotate_left_item": rotate_left_item,
        "rotate_right_item": rotate_right_item,
        "rotate_all_right_item": rotate_all_right_item,
    }


def build_import_menu(owner, menu):
    icon_manager = image_utils.ensure_owner_icon_manager(owner)

    import_item = menu.Append(-1, tr("preview_import_from_file_button"))
    import_bitmap = wx.ArtProvider.GetBitmap(wx.ART_FILE_OPEN, wx.ART_MENU, (16, 16))
    if import_bitmap.IsOk():
        import_item.SetBitmap(import_bitmap)

    import_scanner_item = menu.Append(-1, tr("preview_import_from_scanner_button"))
    if icon_manager:
        icon_manager.set_menu_icon2(import_scanner_item, "scan")

    is_pdf_preview = is_pdf_file(owner.current_preview_path)
    import_item.Enable(is_pdf_preview)
    import_scanner_item.Enable(is_pdf_preview)

    owner.Bind(wx.EVT_MENU, on_preview_import_from_file, import_item)
    owner.Bind(wx.EVT_MENU, on_preview_import_from_scanner, import_scanner_item)

    return {
        "import_item": import_item,
        "import_scanner_item": import_scanner_item,
    }


def _build_import_export_menu(owner, menu):
    build_import_menu(owner, menu)

    export_art_id = getattr(wx, "ART_FILE_SAVE_AS", wx.ART_FILE_SAVE)
    export_item = menu.Append(-1, tr("preview_export_pages_button"))
    export_bitmap = wx.ArtProvider.GetBitmap(export_art_id, wx.ART_MENU, (16, 16))
    if export_bitmap.IsOk():
        export_item.SetBitmap(export_bitmap)

    is_pdf_preview = is_pdf_file(owner.current_preview_path)
    export_item.Enable(is_pdf_preview or image_utils.can_preview_image(owner.current_preview_path))

    owner.Bind(wx.EVT_MENU, on_preview_export_pages, export_item)

    return {
        "export_item": export_item,
    }


def on_preview_rotate_menu(event):
    owner = _get_preview_owner_from_event(event)
    if owner is None:
        return

    menu = wx.Menu()
    build_rotation_menu(owner, menu)
    anchor = (0, owner.preview_rotate_menu_btn.GetSize().GetHeight())
    owner.preview_rotate_menu_btn.PopupMenu(menu, anchor)
    menu.Destroy()


def _compute_pdf_preview_max_height(owner):
    max_bitmap_width, max_bitmap_height = _compute_pdf_page_fit_constraints(owner)
    mode = _get_preview_layout_mode(owner)
    portrait_width_ratio = 0.707
    current_mode = getattr(owner, "pdf_page_view_mode", PAGE_VIEW_MODE_1_TALL)
    zoom_scale = max(0.2, float(getattr(owner, "pdf_preview_zoom", 1.0))) if current_mode == PAGE_VIEW_MODE_MANUAL else 1.0

    if mode == PAGE_VIEW_MODE_1_TALL:
        base_height = max_bitmap_height
    else:
        page_width = max_bitmap_width
        base_height = int(page_width / portrait_width_ratio)
    max_height = int(base_height * zoom_scale)

    return max(80, min(6000, max_height))


def _get_average_pdf_page_dimensions(path):
    if not isinstance(path, str) or not os.path.isfile(path):
        return None, None

    doc = None
    try:
        doc = pdf_utils._open_pdf_document(path)
        widths = []
        heights = []
        for page in doc:
            rect = page.rect
            if rect.width <= 0 or rect.height <= 0:
                continue
            widths.append(float(rect.width))
            heights.append(float(rect.height))
        if not widths:
            return None, None
        return sum(widths) / len(widths), sum(heights) / len(heights)
    except Exception:
        return None, None
    finally:
        if doc is not None and not getattr(doc, "is_closed", False):
            doc.close()


def _get_preview_target_size_for_mode(owner, path, max_bitmap_width, max_bitmap_height):
    current_mode = getattr(owner, "pdf_page_view_mode", PAGE_VIEW_MODE_1_TALL)
    layout_mode = _get_preview_layout_mode(owner)
    is_manual_mode = current_mode == PAGE_VIEW_MODE_MANUAL
    zoom_scale = max(0.2, float(getattr(owner, "pdf_preview_zoom", 1.0))) if is_manual_mode else 1.0
    average_width, average_height = _get_average_pdf_page_dimensions(path)
    target_zoom = 1.0

    if layout_mode == PAGE_VIEW_MODE_1_TALL and average_width and average_height:
        target_height = max(80, int(round(max_bitmap_height * zoom_scale)))
        target_width = int(round(target_height * average_width / average_height))
        target_zoom = average_height / average_width
        if not is_manual_mode and target_width > max_bitmap_width:
            target_width = max_bitmap_width
            target_height = int(round(target_width * target_zoom))
        return target_width, target_height, target_zoom, None, average_height

    if layout_mode in {PAGE_VIEW_MODE_1_WIDE, PAGE_VIEW_MODE_2_WIDE} and average_width and average_height:
        target_width = max(80, int(round(max_bitmap_width * zoom_scale)))
        target_height = int(round(target_width * average_height / average_width))
        target_zoom = average_width / average_height
        if not is_manual_mode and target_height > max_bitmap_height:
            target_height = max_bitmap_height
            target_width = int(round(target_height * target_zoom))
        return target_width, target_height, target_zoom, average_width, None

    target_width = max_bitmap_width
    target_height = max_bitmap_height
    if is_manual_mode:
        target_width = max(80, int(round(target_width * zoom_scale)))
        target_height = max(80, min(6000, int(round(target_height * zoom_scale))))

    return target_width, target_height, target_zoom, average_width, average_height


def _compute_pdf_page_fit_constraints(owner):
    panel_size = owner.pdf_pages_panel.GetClientSize()
    preview_size = owner.filePreview.GetClientSize()

    client_width = max(panel_size.x, preview_size.x - 24, 320)
    client_height = max(panel_size.y, preview_size.y - 24, 220)
    mode = _get_preview_layout_mode(owner)

    # Keep in sync with show_pdf_feed layout chrome.
    gap_width = 22
    page_panel_outer_margin = 6  # wx.ALL, 3 on page panel in parent sizer.
    page_panel_inner_margin = 6  # wx.ALL, 3 on bitmap in page panel sizer.
    page_panel_border = 4        # wx.BORDER_SIMPLE around page panel.
    label_height = max(20, int(owner.pdf_pages_panel.GetCharHeight()) + 8)
    fit_safety_margin = 24

    vscroll_width = wx.SystemSettings.GetMetric(wx.SYS_VSCROLL_X)
    if vscroll_width < 0:
        vscroll_width = 16
    hscroll_height = wx.SystemSettings.GetMetric(wx.SYS_HSCROLL_Y)
    if hscroll_height < 0:
        hscroll_height = 16

    per_page_horizontal = page_panel_outer_margin + page_panel_inner_margin + page_panel_border
    per_page_vertical = page_panel_inner_margin + page_panel_border + label_height + hscroll_height

    if mode == PAGE_VIEW_MODE_2_WIDE:
        available_width = client_width - (gap_width * 3) - (per_page_horizontal * 2) - vscroll_width + fit_safety_margin
        max_bitmap_width = max(80, available_width // 2)
    else:
        available_width = client_width - gap_width - per_page_horizontal - vscroll_width
        max_bitmap_width = max(80, available_width)

    available_height = client_height - per_page_vertical - fit_safety_margin
    if mode == PAGE_VIEW_MODE_1_TALL:
        max_bitmap_height = max(80, available_height)
    else:
        max_bitmap_height = available_height * 10

    return max_bitmap_width, max_bitmap_height


def get_selected_pdf_page_indices(owner):
    return sorted(getattr(owner, "selected_pdf_page_indices", set()))


def _paint_pdf_page_selection(owner):
    selected = set(get_selected_pdf_page_indices(owner))
    panels = getattr(owner, "pdf_page_panels", {})
    active = getattr(owner, "pdf_selection_active", None)
    if active not in selected:
        active = min(selected) if selected else None
    owner.pdf_selection_active = active
    owner.selected_pdf_page_panel = panels.get(active)
    for index, panel in panels.items():
        panel.SetBackgroundColour(wx.Colour(200, 230, 255) if index in selected else wx.NullColour)
        panel.Refresh()
    update_page_buttons_state(owner)
    update_load_all_btn_state(owner)


def select_pdf_page(owner, page_panel, ctrl=False, shift=False):
    index = page_panel.page_index
    selected = set(get_selected_pdf_page_indices(owner))
    anchor = getattr(owner, "pdf_selection_anchor", None)
    if shift and anchor is not None:
        selected.update(range(min(anchor, index), max(anchor, index) + 1))
    elif ctrl:
        if index in selected:
            selected.remove(index)
        else:
            selected.add(index)
        owner.pdf_selection_anchor = index
    else:
        selected = {index}
        owner.pdf_selection_anchor = index
    owner.selected_pdf_page_indices = selected
    owner.pdf_selection_active = index
    _paint_pdf_page_selection(owner)


def on_pdf_page_select(owner, event):
    page_panel = get_pdf_page_panel_from_event(owner, event)
    if page_panel is None:
        return

    select_pdf_page(owner, page_panel, ctrl=event.ControlDown(), shift=event.ShiftDown())
    owner._pdf_drag_start_panel = page_panel if not (event.ControlDown() or event.ShiftDown()) else None
    owner._pdf_drag_start_pos = event.GetPosition()
    event.Skip()


def on_pdf_page_drag_motion(owner, event):
    if not is_pdf_file(getattr(owner, "current_preview_path", None)):
        return
    drag_and_drop.on_pdf_page_drag_motion(owner, event)


def _start_pdf_page_drag(owner, page_panel):
    drag_and_drop.start_pdf_page_drag(owner, page_panel)


def handle_pdf_page_drop(owner, target_index, payload, insert_before=True):
    drag_and_drop.handle_pdf_page_drop(owner, target_index, payload, insert_before=insert_before)


def clear_pdf_feed(owner):
    """Clear the PDF feed display."""
    owner.pdf_pages_sizer.Clear(True)
    owner.pdf_page_panels = {}
    owner.pdf_page_gaps = []
    owner.selected_pdf_page_panel = None
    owner.selected_pdf_page_indices = set()
    owner.pdf_selection_anchor = None
    owner.pdf_selection_active = None
    update_page_buttons_state(owner)


def _ensure_html_preview_widget(owner):
    if getattr(owner, "html_preview", None) is not None:
        return owner.html_preview

    if not hasattr(owner, "pdf_preview_container") or owner.pdf_preview_container is None:
        return None

    if wx_html2 is not None:
        edge_backend = getattr(wx_html2, "WebViewBackendEdge", None)
        if sys.platform == "win32" and not edge_backend:
            owner._html_preview_error = (
                "This wxPython build does not provide the Microsoft Edge WebView2 backend."
            )
            return None
        try:
            if edge_backend:
                html_preview = create_webview(
                    wx_html2,
                    owner.pdf_preview_container,
                    backend=edge_backend,
                )
            else:
                html_preview = create_webview(wx_html2, owner.pdf_preview_container)
        except Exception as exc:
            if sys.platform == "win32":
                owner._html_preview_error = (
                    "Microsoft Edge WebView2 could not be created: " + str(exc)
                )
                return None
            html_preview = create_webview(wx_html2, owner.pdf_preview_container)
        html_preview.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)
        bind_activation = getattr(owner, "bind_browser_activation", None)
        if callable(bind_activation):
            bind_activation(html_preview, wx_html2)
        if hasattr(wx_html2, "EVT_WEBVIEW_LOADED"):
            html_preview.Bind(
                wx_html2.EVT_WEBVIEW_LOADED,
                lambda event: _on_html_preview_loaded(owner, event),
            )
        if hasattr(wx_html2, "EVT_WEBVIEW_ERROR"):
            html_preview.Bind(
                wx_html2.EVT_WEBVIEW_ERROR,
                lambda event: _on_html_preview_error(owner, event),
            )

        if hasattr(owner.pdf_preview_container, "GetSizer"):
            container_sizer = owner.pdf_preview_container.GetSizer()
            if container_sizer is None:
                container_sizer = wx.BoxSizer(wx.VERTICAL)
                owner.pdf_preview_container.SetSizer(container_sizer)
            # Keep the image widget alive for later preview switches.
            # set_preview_mode selects which child participates in the layout.
            html_preview.Hide()
            container_sizer.Add(html_preview, 1, wx.EXPAND)

        if hasattr(owner, "pdf_preview") and owner.pdf_preview is not None:
            owner.pdf_preview.Hide()

        owner.html_preview = html_preview
        return html_preview

    owner.html_preview = None
    return None


def _on_html_preview_loaded(owner, event):
    html_preview = event.GetEventObject() if event is not None else None
    if html_preview is not None and html_preview is getattr(owner, "html_preview", None):
        request = getattr(owner, "_html_preview_request", None)
        if request and unquote(event.GetURL()) == unquote(request["url"]):
            # A successful load may arrive after an aborted earlier navigation.
            if request.get("recovering"):
                cancel_preview_loading(owner)
            request["recovering"] = False
            request["loaded"] = True
            wx.CallAfter(_restore_html_preview_position, owner, html_preview, request)
        else:
            wx.CallAfter(_apply_html_zoom, owner, html_preview)
    if event is not None:
        event.Skip()


def _on_html_preview_error(owner, event):
    # Navigation errors are asynchronous and cannot be caught around LoadURL.
    event.Skip()
    if (event.GetEventObject() is not getattr(owner, "html_preview", None)
            or getattr(owner, "current_preview_mode", None) not in {"html", "office"}):
        return
    request = getattr(owner, "_html_preview_request", None)
    if request is None:
        return
    failed_url = event.GetURL()
    # A queued error from about:blank or a replaced document must not hide the
    # new preview. Include Excel's sheet/tab frames in the active export folder.
    failed = urlsplit(failed_url)
    expected = urlsplit(request["url"])
    failed_path = unquote(failed.path)
    expected_path = unquote(expected.path)
    resources = os.path.splitext(expected_path)[0] + ".files/"
    if ((failed.scheme, failed.netloc) != (expected.scheme, expected.netloc)
            or (failed_path != expected_path and not failed_path.startswith(resources))):
        return
    if request.get("recovering"):
        return
    error = event.GetString()
    source = request["source"]
    if (error == "COREWEBVIEW2_WEB_ERROR_STATUS_CONNECTION_ABORTED"
            and source and os.path.splitext(source)[1].lower() in office_html_preview.EXCEL_EXTENSIONS):
        # Some Excel HTML exports cannot be loaded by Chromium. Recover through
        # Office's PDF exporter, outside the native WebView event callback.
        request["recovering"] = True
        wx.CallAfter(_recover_excel_preview, owner, request, error)
        return
    owner.preview_text.SetValue(tr("unable_preview_file", exc=error))
    set_preview_mode(owner, "text")


def _recover_excel_preview(owner, request, browser_error):
    if (getattr(owner, "_html_preview_request", None) is not request
            or not request.get("recovering")):
        return
    _load_preview(owner,
                  lambda: office_preview.convert_office_to_preview_pdf(request["source"]),
                  lambda path: show_pdf_feed(owner, path))


def _apply_html_zoom(owner, html_preview):
    if html_preview is None:
        return

    try:
        owner.current_html_zoom = max(0.2, min(float(getattr(owner, "current_html_zoom", 1.0)), 4.0))
        # WebView2 can terminate the process when SetZoomFactor() is called
        # before its native controller has finished initializing.  CSS zoom is
        # applied only after EVT_WEBVIEW_LOADED and is also safe for later
        # toolbar zoom commands.
        zoom_percent = int(round(owner.current_html_zoom * 100))
        script = (
            "document.documentElement.style.zoom='"
            + str(zoom_percent)
            + "%';"
        )
        if hasattr(html_preview, "RunScriptAsync"):
            html_preview.RunScriptAsync(script)
        elif hasattr(html_preview, "RunScript"):
            html_preview.RunScript(script)
    except Exception:
        pass


def show_html_preview(owner, path):
    set_preview_mode(owner, "empty")

    if hasattr(owner, "pdf_preview") and owner.pdf_preview is not None:
        owner.pdf_preview.Hide()

    html_preview = _ensure_html_preview_widget(owner)
    if html_preview is None:
        if is_office_preview_allowed(owner, getattr(owner, "current_preview_path", None)):
            raise RuntimeError(
                getattr(owner, "_html_preview_error", "Microsoft Edge WebView2 is unavailable.")
            )
        show_text_preview(owner, path)
        return

    try:
        owner.current_html_zoom = max(0.2, min(float(getattr(owner, "current_html_zoom", 1.0)), 4.0))
        try:
            container_size = owner.pdf_preview_container.GetClientSize()
            if hasattr(container_size, "x") and hasattr(container_size, "y"):
                if container_size.x > 0 and container_size.y > 0:
                    html_preview.SetMinSize((container_size.x, container_size.y))
                    html_preview.SetSize((container_size.x, container_size.y))
            elif isinstance(container_size, (tuple, list)) and len(container_size) >= 2:
                width, height = container_size[:2]
                if width > 0 and height > 0:
                    html_preview.SetMinSize((width, height))
                    html_preview.SetSize((width, height))
        except Exception:
            pass

        url = Path(path).resolve().as_uri()
        owner._html_preview_request = {
            "url": url,
            "source": getattr(owner, "current_preview_path", None),
        }
        html_preview.LoadURL(url)
    except Exception:
        _load_preview(owner, lambda: _read_preview_text(path),
                      lambda text: html_preview.SetPage(text, ""))
        # SetPage is asynchronous too; its EVT_WEBVIEW_LOADED handler applies
        # the zoom after the native WebView2 document is ready.

    set_preview_mode(owner, "html")
    owner.pdf_preview_container.Layout()
    if hasattr(owner, "filePreview"):
        owner.filePreview.Layout()


def _resolve_preview_pdf_path(path, max_pages=None, owner=None):
    if not path:
        return None

    if is_pdf_file(path):
        return path

    if owner is not None:
        office_allowed = is_office_preview_allowed(owner, path)
    else:
        office_allowed = office_preview.can_preview_office(path)
    if office_allowed:
        try:
            if max_pages is None:
                return office_preview.convert_office_to_preview_pdf(path)
            return office_preview.convert_office_to_preview_pdf(path, max_pages=max_pages)
        except Exception:
            return None

    return None


def on_preview_load_all_pages(event):
    owner = _get_preview_owner_from_event(event)
    if owner is None or not hasattr(owner, "current_preview_path"):
        return

    path = getattr(owner, "current_preview_path", None)
    if not path:
        return

    load_all_btn = getattr(owner, "preview_load_all_btn", None)
    if load_all_btn is not None:
        load_all_btn.Enable(False)

    if is_pdf_file(path):
        show_pdf_feed(owner, path, force_all_pages=True)
    elif is_office_preview_allowed(owner, path):
        def prepare():
            count = office_preview.get_office_document_page_count(path)
            return office_preview.convert_office_to_preview_pdf(path, max_pages=count)
        _load_preview(owner, prepare, lambda result: show_pdf_feed(owner, result, force_all_pages=True))


def show_pdf_feed(owner, path, force_all_pages=False):
    if getattr(owner, "current_preview_mode", None) == "pages":
        _save_preview_position(owner)
    tab = _get_preview_position_state(owner)
    position = tab.get("preview_position") if tab else None
    if position and position["mode"] == "pages":
        force_all_pages = force_all_pages or position["page"] >= pdf_utils._get_show_pages_limit_for_path(path)
    max_height = _compute_pdf_preview_max_height(owner)
    width, height = _compute_pdf_page_fit_constraints(owner)
    settings = SimpleNamespace(**{name: getattr(owner, name, default) for name, default in (
        ("pdf_page_view_mode", PAGE_VIEW_MODE_1_TALL),
        ("pdf_page_view_selected_mode", PAGE_VIEW_MODE_1_TALL),
        ("pdf_preview_zoom", 1.0))})

    def prepare():
        tw, th, zoom, aw, ah = _get_preview_target_size_for_mode(settings, path, width, height)
        return get_pdf_page_previews(path, max_height=max_height, target_width=tw,
                                     target_height=th, target_zoom=zoom, avg_width=aw,
                                     avg_height=ah, force_all_pages=force_all_pages,
                                     raw_pixels=True)

    def apply(data):
        count, shown, pixels = data
        owner.preview_page_counts = {_normalize_preview_path(path): count}
        previews = [(number, wx.Bitmap.FromBuffer(w, h, rgb)) for number, (w, h, rgb) in pixels]
        # Rotation and page moves update the selection after scheduling this
        # render. Preserve that latest selection when replacing the widgets.
        selected = set(get_selected_pdf_page_indices(owner))
        anchor = getattr(owner, "pdf_selection_anchor", None)
        active = getattr(owner, "pdf_selection_active", None)
        _show_pdf_feed(owner, path, prepared=(count, shown, previews))
        owner.selected_pdf_page_indices = selected.intersection(owner.pdf_page_panels)
        owner.pdf_selection_anchor = anchor if anchor in owner.pdf_page_panels else None
        owner.pdf_selection_active = active
        if owner.selected_pdf_page_indices:
            _paint_pdf_page_selection(owner)
        update_page_buttons_state(owner)
        if force_all_pages:
            owner.preview_load_all_btn.Enable(False)
    _load_preview(owner, prepare, apply)


def _show_pdf_feed(owner, path, *, prepared):
    refreshing_current_pdf = (
        getattr(owner, "current_preview_mode", None) == "pages"
        and _normalize_preview_path(getattr(owner, "current_pdf_path", None)) == _normalize_preview_path(path)
    )
    if refreshing_current_pdf:
        _save_preview_position(owner)
    update_preview_toolbar_visibility(owner, is_pdf=True, is_image=False)
    sync_pdf_page_view_mode_controls(owner)
    with owner.busy_cursor():
        try:
            owner.current_pdf_path = path
            clear_pdf_feed(owner)
            page_count, shown_pages, previews = prepared

            gap_width = 22
            page_height = 180
            if previews:
                tallest_preview_height = max(bitmap.GetSize().y for _, bitmap in previews if bitmap and bitmap.IsOk())
                page_height = max(160, tallest_preview_height)

            leading_gap = wx.Panel(owner.pdf_pages_panel, size=(gap_width, page_height), style=wx.BORDER_NONE)
            leading_gap.SetMinSize((gap_width, page_height))
            leading_gap.page_index = 0
            leading_gap.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)
            leading_gap.SetDropTarget(PdfPageDropTarget(owner, 0, leading_gap, insert_before=True))
            owner.pdf_pages_sizer.Add(leading_gap, 0, wx.ALL, 0)
            owner.pdf_page_gaps.append(leading_gap)

            for index, (page_no, bitmap) in enumerate(previews):
                page_panel = wx.Panel(owner.pdf_pages_panel, style=wx.BORDER_SIMPLE)
                page_panel.page_index = index
                owner.pdf_page_panels[index] = page_panel
                page_panel.SetDropTarget(PdfPageDropTarget(owner, index, page_panel))

                def make_select_handler(owner_ref):
                    return lambda evt: on_pdf_page_select_wrapper(owner_ref, evt)

                def make_motion_handler(owner_ref):
                    return lambda evt: on_pdf_page_drag_motion(owner_ref, evt)

                page_panel.Bind(wx.EVT_LEFT_DOWN, make_select_handler(owner))
                page_panel.Bind(wx.EVT_MOTION, make_motion_handler(owner))
                page_panel.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)

                page_sizer = wx.BoxSizer(wx.VERTICAL)
                page_label = wx.StaticText(page_panel, label=tr("page_label", page_no=page_no, page_count=page_count))
                page_bitmap = wx.StaticBitmap(page_panel, bitmap=bitmap)

                page_label.Bind(wx.EVT_LEFT_DOWN, make_select_handler(owner))
                page_label.Bind(wx.EVT_MOTION, make_motion_handler(owner))
                page_label.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)
                page_bitmap.Bind(wx.EVT_LEFT_DOWN, make_select_handler(owner))
                page_bitmap.Bind(wx.EVT_MOTION, make_motion_handler(owner))
                page_bitmap.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)

                page_sizer.Add(page_label, 0, wx.ALIGN_CENTER | wx.ALL, 3)
                page_sizer.Add(page_bitmap, 0, wx.ALIGN_CENTER | wx.ALL, 3)
                page_panel.SetSizer(page_sizer)

                owner.pdf_pages_sizer.Add(page_panel, 0, wx.ALL, 3)

                gap_panel = wx.Panel(owner.pdf_pages_panel, size=(gap_width, page_height), style=wx.BORDER_NONE)
                gap_panel.SetMinSize((gap_width, page_height))
                gap_panel.page_index = index + 1
                gap_panel.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)
                gap_panel.SetDropTarget(PdfPageDropTarget(owner, index + 1, gap_panel, insert_before=True))
                owner.pdf_pages_sizer.Add(gap_panel, 0, wx.ALL, 0)
                owner.pdf_page_gaps.append(gap_panel)

            trailing_gap = wx.Panel(owner.pdf_pages_panel, size=(gap_width, page_height), style=wx.BORDER_NONE)
            trailing_gap.SetMinSize((gap_width, page_height))
            trailing_gap.page_index = page_count
            trailing_gap.Bind(wx.EVT_CONTEXT_MENU, on_preview_right_click)
            trailing_gap.SetDropTarget(PdfPageDropTarget(owner, page_count, trailing_gap, insert_before=False))
            owner.pdf_pages_sizer.Add(trailing_gap, 0, wx.ALL, 0)
            owner.pdf_page_gaps.append(trailing_gap)

            if page_count > shown_pages:
                note = wx.StaticText(
                    owner.pdf_pages_panel,
                    label=tr("showing_first_pages", shown_pages=shown_pages, page_count=page_count),
                )
                owner.pdf_pages_sizer.Add(note, 0, wx.ALIGN_CENTER | wx.ALL, 3)
        except Exception as exc:
            _ = exc
            owner.pdf_pages_panel.Hide()
            owner.filePreview.Layout()
            return

            update_pdf_save_button_state(owner)

    set_preview_mode(owner, "pages")
    _layout_pdf_pages(owner)
    owner.filePreview.Layout()
    if not refreshing_current_pdf:
        # The shared scroller must not carry another document's position.
        owner.pdf_pages_panel.Scroll(0, 0)
    _restore_preview_position(owner)


def on_pdf_page_select_wrapper(owner, event):
    """Wrapper to handle PDF page selection with owner context."""
    on_pdf_page_select(owner, event)


def _reset_pdf_view_mode_for_new_file(owner, previous_path, next_path):
    if not is_pdf_file(previous_path) or not is_pdf_file(next_path):
        return

    if os.path.normpath(previous_path) == os.path.normpath(next_path):
        return

    if getattr(owner, "pdf_page_view_mode", PAGE_VIEW_MODE_1_TALL) != PAGE_VIEW_MODE_MANUAL:
        return

    selected_mode = getattr(owner, "pdf_page_view_selected_mode", PAGE_VIEW_MODE_1_WIDE)
    if selected_mode not in FIXED_PAGE_VIEW_MODES:
        selected_mode = PAGE_VIEW_MODE_1_WIDE

    owner.pdf_preview_zoom = 1.0
    owner.pdf_page_view_mode = selected_mode


def is_office_preview_allowed(owner, path):
    if not office_preview.can_preview_office(path):
        return False
    if not bool(getattr(owner, "preview_enabled", True)):
        return False

    office_preview_value = getattr(owner, "office_preview_enabled", None)
    if office_preview_value is None:
        return True
    return bool(office_preview_value)


PREVIEW_HANDLERS = [
    (lambda owner, path: video_preview.is_video_file(path), show_video_preview),
    (lambda owner, path: is_pdf_file(path), show_pdf_preview),
    (lambda owner, path: image_utils.can_preview_image(path), show_image_preview),
    (lambda owner, path: can_preview_html(path), show_html_preview),
    (lambda owner, path: can_preview_text_file(path), show_text_preview),
    (lambda owner, path: is_office_preview_allowed(owner, path), show_office_preview),
]


def on_preview_checkbox_toggle(event):
    owner = _get_preview_owner_from_event(event)
    if owner is None:
        return

    checkbox = event.GetEventObject()
    if not checkbox.GetValue() and not confirm_preview_change(owner, None):
        checkbox.SetValue(True)
        return
    owner.preview_enabled = bool(getattr(checkbox, "GetValue", lambda: False)())
    if hasattr(owner, "office_preview_checkbox"):
        owner.office_preview_checkbox.Enable(owner.preview_enabled)
    update_settings({"preview_enabled": owner.preview_enabled})
    show_file_preview(owner, None)


def on_office_preview_checkbox_toggle(event):
    owner = _get_preview_owner_from_event(event)
    if owner is None:
        return

    checkbox = event.GetEventObject()
    if not checkbox.GetValue() and not confirm_preview_change(owner, None):
        checkbox.SetValue(True)
        return
    owner.office_preview_enabled = bool(getattr(checkbox, "GetValue", lambda: False)())
    update_settings({"office_preview_enabled": owner.office_preview_enabled})

    current_preview_path = getattr(owner, "current_preview_path", None)
    if not getattr(owner, "preview_enabled", True) or not current_preview_path:
        return

    # Force rebuilding the current preview because the path itself did not
    # change and the normal same-path optimization would otherwise return.
    close_office_preview(owner, save_changes=False)
    owner.current_preview_path = None
    show_file_preview(owner, current_preview_path)


def _preview_file_signature(path):
    try:
        if office_html_preview.is_html_office_document(path):
            return (_normalize_preview_path(path), *office_html_preview.source_signature(path))
        stat = os.stat(path)
        return (_normalize_preview_path(path), stat.st_mtime_ns, stat.st_size)
    except (OSError, TypeError, ValueError):
        return None


def refresh_changed_preview(owner):
    """Reload externally changed content without disturbing unchanged previews."""
    path = getattr(owner, "current_preview_path", None)
    previous = getattr(owner, "current_preview_file_signature", None)
    if not path or previous is None or not getattr(owner, "preview_enabled", True):
        return
    signature = _preview_file_signature(path)
    if signature is None or signature == previous:
        return
    # Session edits take precedence over the file on disk.
    if is_pdf_file(path) and has_unsaved_pdf_changes(path):
        return
    show_file_preview(owner, path, force_refresh=True)


def show_file_preview(owner, path, *, force_refresh=False):
    _ensure_preview_tab_state(owner)

    if path is not None and not _is_existing_path_with_valid_parents(path):
        path = None

    current_path_before_change = getattr(owner, "current_preview_path", None)
    normalized_current = _normalize_preview_path(current_path_before_change)
    normalized_requested = _normalize_preview_path(path)
    if normalized_current != normalized_requested:
        if not confirm_preview_change(owner, path):
            return

    with _preview_update(owner):
        _show_file_preview(owner, path, force_refresh=force_refresh)


def _show_file_preview(owner, path, *, force_refresh=False):
    _save_preview_position(owner)
    _prune_deleted_preview_tabs(owner)

    clear_for_selection = (
        path is not None
        and (
            os.path.isdir(path)
            or (
                os.path.isfile(path)
                and not _is_previewable_path(owner, path)
            )
        )
    )

    if clear_for_selection:
        preview_panel = getattr(owner, "preview_content_panel", None)

        if preview_panel is not None:
            preview_panel.Freeze()

        try:
            close_office_preview(owner, save_changes=False)
            if path is not None and os.path.isfile(path):
                owner.current_preview_path = path
            else:
                owner.current_preview_path = None
            owner.selected_pdf_page_panel = None
            owner.current_image_preview = None

            # Remove every unpinned tab, including the first tab.
            owner.preview_tabs = [
                tab for tab in owner.preview_tabs
                if tab.get("pinned", False)
            ]
            owner.preview_active_tab_index = None

            set_preview_mode(owner, "empty")
            update_preview_toolbar_visibility(
                owner,
                is_pdf=False,
                is_image=False,
            )
            _render_preview_tab_bar(owner)

            if hasattr(owner, "office_preview_checkbox"):
                owner.office_preview_checkbox.Enable(
                    bool(getattr(owner, "preview_enabled", True))
                )

            if preview_panel is not None:
                preview_panel.Layout()
        finally:
            if preview_panel is not None:
                preview_panel.Thaw()

        return

    if path is not None:
        _sync_preview_tab_for_path(owner, path)

    if not getattr(owner, "preview_enabled", True):
        owner.current_preview_path = path
        set_preview_mode(owner, "empty")
        if hasattr(owner, "office_preview_checkbox"):
            owner.office_preview_checkbox.Enable(False)
        owner.filePreview.Layout()
        return

    previous_path = getattr(owner, "current_preview_path", None)
    normalized_previous = _normalize_preview_path(previous_path)
    normalized_path = _normalize_preview_path(path)

    if normalized_path:
        for tab_index, tab in enumerate(owner.preview_tabs):
            tab_path = tab.get("path")
            if not tab_path:
                continue
            normalized_tab_path = _normalize_preview_path(tab_path)
            if normalized_tab_path == normalized_path:
                owner.preview_active_tab_index = tab_index
                if normalized_previous == normalized_path and not force_refresh:
                    return
                break

    if normalized_previous != normalized_path or force_refresh:
        close_office_preview(owner, save_changes=False)
    owner.current_preview_path = path
    _reset_pdf_view_mode_for_new_file(owner, previous_path, path)
    owner.current_preview_file_signature = None
    _clear_preview_content_state(owner)
    tab = _get_preview_position_state(owner)
    position = tab.get("preview_position") if tab else None
    if position and position["mode"] == "html":
        owner.current_html_zoom = position["zoom"]
    elif position and position["mode"] == "single":
        owner.current_image_zoom = position["zoom"]

    can_preview_office = is_office_preview_allowed(owner, path)
    if not can_preview_office:
        update_page_buttons_state(owner)
        update_pdf_save_button_state(owner)

    if not path:
        update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False)
        owner.filePreview.Layout()
        return

    if not os.path.isfile(path):
        update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False)
        owner.filePreview.Layout()
        return

    for predicate, handler in PREVIEW_HANDLERS:
        if not predicate(owner, path):
            continue
        owner.current_preview_file_signature = _preview_file_signature(path)
        try:
            handler(owner, path)
            if getattr(owner, "current_preview_mode", None) in {"text", "single"}:
                _restore_preview_position(owner)
        except Exception as exc:
            owner.preview_text.SetValue(tr("unable_preview_file", exc=exc))
            set_preview_mode(owner, "text")
            owner.filePreview.Layout()
        return

    update_preview_toolbar_visibility(owner, is_pdf=False, is_image=False)
    owner.preview_text.SetValue("")
    set_preview_mode(owner, "empty")
    owner.filePreview.Layout()


# Preview action handlers
def _get_preview_owner_from_event(event, fallback_owner=None):
    if fallback_owner is not None:
        owner = fallback_owner
    elif event is not None and hasattr(event, "GetEventObject"):
        owner = event.GetEventObject()
    else:
        owner = None

    if getattr(owner, "active_workspace", None) is not None:
        owner = owner.active_workspace

    while owner is not None and not hasattr(owner, "current_preview_path"):
        pane = getattr(owner, "_preview_panel_owner", None)
        owner = pane if pane is not None else (owner.GetParent() if hasattr(owner, "GetParent") else None)

    # EVT_MENU events may come from menu/menu-item objects that are not in the window tree.
    if owner is None:
        for top_level in wx.GetTopLevelWindows():
            if getattr(top_level, "active_workspace", None) is not None:
                owner = top_level.active_workspace
                break
            if hasattr(top_level, "current_preview_path"):
                owner = top_level
                break

    return resolve_preview_owner(owner)



def on_preview_edit(event):
    owner = _get_preview_owner_from_event(event)
    if owner and owner.current_preview_path and os.path.isfile(owner.current_preview_path):
        try:
            os.startfile(owner.current_preview_path)
        except Exception as exc:
            wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
    else:
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)


def on_preview_delete(event):
    owner = _get_preview_owner_from_event(event)
    if not owner or not owner.current_preview_path or not os.path.isfile(owner.current_preview_path):
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return
    dialog = wx.MessageDialog(
        owner,
        tr("confirm_delete", path=owner.current_preview_path),
        tr("preview_delete_button"),
        wx.YES_NO | wx.NO_DEFAULT | wx.ICON_WARNING,
    )
    if dialog.ShowModal() == wx.ID_YES:
        try:
            discard_pdf_changes(owner.current_preview_path)
            move_to_recycle_bin([owner.current_preview_path])
            show_file_preview(owner, None)
            owner.load_folder(owner.path_box.GetValue())
        except Exception as exc:
            wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
    dialog.Destroy()


def _refresh_preview_after_pdf_save(owner, saved_path):
    owner.load_folder(owner.path_box.GetValue())
    show_file_preview(owner, saved_path, force_refresh=True)

    current_folder = os.path.normpath(owner.path_box.GetValue())
    saved_folder = os.path.normpath(os.path.dirname(saved_path))
    if current_folder != saved_folder:
        return

    target_name = os.path.basename(saved_path)
    for index in range(owner.list.GetItemCount()):
        state_mask = wx.LIST_STATE_SELECTED | wx.LIST_STATE_FOCUSED
        owner.list.SetItemState(index, 0, state_mask)
        if owner.list.GetItemText(index) != target_name:
            continue
        owner.list.SetItemState(index, state_mask, state_mask)
        owner.list.EnsureVisible(index)
        break


def on_preview_save(event):
    owner = _get_preview_owner_from_event(event)
    if not owner or not is_pdf_file(owner.current_preview_path):
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return
    try:
        with owner.busy_cursor():
            save_pdf(owner.current_preview_path)
            update_pdf_save_button_state(owner)
            _refresh_preview_after_pdf_save(owner, owner.current_preview_path)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def on_preview_cancel(event):
    owner = _get_preview_owner_from_event(event)
    if not owner or not is_pdf_file(owner.current_preview_path):
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return

    if not has_unsaved_pdf_changes(owner.current_preview_path):
        return

    try:
        with owner.busy_cursor():
            discard_pdf_changes(owner.current_preview_path)
            _refresh_preview_after_pdf_save(owner, owner.current_preview_path)
            update_pdf_save_button_state(owner)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def _prompt_preview_save_as_path(owner):
    current_path = getattr(owner, "current_preview_path", None)
    if not is_pdf_file(current_path):
        return None

    current_name = os.path.basename(current_path)
    dialog = wx.TextEntryDialog(owner, "Enter new file name:", tr("preview_save_as_button"), value=current_name)
    ok_button = dialog.FindWindow(wx.ID_OK)
    if ok_button:
        ok_button.SetLabel(tr("ok_button"))
    cancel_button = dialog.FindWindow(wx.ID_CANCEL)
    if cancel_button:
        cancel_button.SetLabel(tr("cancel_button"))
    result = dialog.ShowModal()
    new_name = dialog.GetValue().strip() if result == wx.ID_OK else ""
    dialog.Destroy()

    if result != wx.ID_OK or not new_name:
        return None

    original_ext = os.path.splitext(current_name)[1]
    if original_ext and not os.path.splitext(new_name)[1]:
        new_name += original_ext

    new_path = os.path.join(os.path.dirname(current_path), new_name)
    if os.path.normpath(new_path) == os.path.normpath(current_path):
        return new_path

    if os.path.exists(new_path):
        dialog = wx.MessageDialog(
            owner,
            f"{new_name} already exists. Overwrite it?",
            tr("preview_save_as_button"),
            wx.YES_NO | wx.NO_DEFAULT | wx.ICON_WARNING,
        )
        should_overwrite = dialog.ShowModal() == wx.ID_YES
        dialog.Destroy()
        if not should_overwrite:
            return None

    return new_path


def _get_preview_dialog_initial_dir(owner):
    search_box = getattr(owner, "search_box", None)
    if search_box is not None:
        candidate = str(search_box.GetValue()).strip()
        if candidate:
            normalized_candidate = os.path.abspath(candidate)
            if os.path.isdir(normalized_candidate):
                return normalized_candidate

            candidate_parent = os.path.dirname(normalized_candidate)
            if candidate_parent and os.path.isdir(candidate_parent):
                return candidate_parent

    current_path = getattr(owner, "current_preview_path", None)
    if isinstance(current_path, str) and current_path:
        current_parent = os.path.dirname(os.path.abspath(current_path))
        if current_parent and os.path.isdir(current_parent):
            return current_parent

    return os.getcwd()


def _restore_dialog_geometry(dialog, settings_key):
    settings = load_settings()
    size = settings.get(settings_key)
    if isinstance(size, list) and len(size) == 2:
        try:
            width, height = int(size[0]), int(size[1])
        except (TypeError, ValueError):
            width, height = None, None
        if width is not None and height is not None and width > 100 and height > 100:
            dialog.SetSize((width, height))

    position = settings.get(f"{settings_key}_position")
    if isinstance(position, list) and len(position) == 2:
        try:
            x, y = int(position[0]), int(position[1])
        except (TypeError, ValueError):
            x, y = None, None
        if x is not None and y is not None:
            dialog.SetPosition((x, y))


def _save_dialog_geometry(dialog, settings_key):
    size = dialog.GetSize()
    position = dialog.GetPosition()
    update_settings(
        {
            settings_key: [int(size.x), int(size.y)],
            f"{settings_key}_position": [int(position.x), int(position.y)],
        }
    )


def create_ok_cancel_row(parent):
    ok_btn = wx.Button(parent, wx.ID_OK, tr("ok_button"))
    cancel_btn = wx.Button(parent, wx.ID_CANCEL, tr("cancel_button"))

    ok_bmp = wx.ArtProvider.GetBitmap(getattr(wx, "ART_TICK_MARK", wx.ART_INFORMATION), wx.ART_BUTTON, (16, 16))
    if ok_bmp.IsOk():
        ok_btn.SetBitmap(ok_bmp)
    cancel_bmp = wx.ArtProvider.GetBitmap(getattr(wx, "ART_CROSS_MARK", wx.ART_DELETE), wx.ART_BUTTON, (16, 16))
    if cancel_bmp.IsOk():
        cancel_btn.SetBitmap(cancel_bmp)

    button_sizer = wx.BoxSizer(wx.HORIZONTAL)
    button_sizer.AddStretchSpacer()
    button_sizer.Add(ok_btn, 0, wx.RIGHT, 8)
    button_sizer.Add(cancel_btn, 0)
    return button_sizer, ok_btn, cancel_btn


def show_persistent_dialog(dialog, settings_key):
    _restore_dialog_geometry(dialog, settings_key)
    try:
        return dialog.ShowModal()
    finally:
        _save_dialog_geometry(dialog, settings_key)
        dialog.Destroy()


@contextmanager
def persistent_dialog(dialog, settings_key):
    _restore_dialog_geometry(dialog, settings_key)
    try:
        yield dialog
    finally:
        _save_dialog_geometry(dialog, settings_key)
        dialog.Destroy()


def _build_pdf_import_destination_controls(panel, owner, page_count):
    destination_box = wx.StaticBox(
        panel,
        label=tr("import_pdf_destination_label"),
    )
    destination_sizer = wx.StaticBoxSizer(
        destination_box,
        wx.VERTICAL,
    )

    at_begin_radio = wx.RadioButton(
        panel,
        label=tr("move_page_at_begin"),
        style=wx.RB_GROUP,
    )
    after_page_radio = wx.RadioButton(
        panel,
        label=tr("import_pdf_after_page"),
    )
    at_end_radio = wx.RadioButton(
        panel,
        label=tr("move_page_at_end"),
    )

    selected = get_selected_pdf_page_index(owner) or 0
    page_number_spin = wx.SpinCtrl(
        panel,
        min=1,
        max=max(1, page_count),
        initial=max(1, min(page_count, selected + 1)),
        size=(80, -1),
    )

    def update_state(_event=None):
        page_number_spin.Enable(
            after_page_radio.GetValue() and page_count > 0
        )

    for radio in (
        at_begin_radio,
        after_page_radio,
        at_end_radio,
    ):
        radio.Bind(wx.EVT_RADIOBUTTON, update_state)

    at_end_radio.SetValue(True)
    update_state()

    destination_sizer.Add(at_begin_radio, 0, wx.TOP, 3)
    after_page_sizer = wx.BoxSizer(wx.HORIZONTAL)
    after_page_sizer.Add(after_page_radio, 0, wx.RIGHT, 6)
    after_page_sizer.Add(page_number_spin, 0)
    destination_sizer.Add(after_page_sizer, 0, wx.TOP, 3)
    destination_sizer.Add(at_end_radio, 0)

    return {
        "sizer": destination_sizer,
        "at_begin": at_begin_radio,
        "after_page": after_page_radio,
        "at_end": at_end_radio,
        "page_number": page_number_spin,
    }


def _show_import_pdf_dialog(owner, page_count):
    dialog = wx.Dialog(owner, title=tr("import_pdf_dialog_title"), style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER)
    panel = wx.Panel(dialog)

    source_label = wx.StaticText(panel, label=tr("import_pdf_source_label"))
    source_text = wx.TextCtrl(panel, style=wx.TE_MULTILINE)
    border_height = source_text.GetSize().height - source_text.GetClientSize().height
    source_text.SetMinSize((420, source_text.GetCharHeight() * 3 + border_height))
    browse_btn = wx.Button(panel, label=tr("import_pdf_browse_button"))

    def browse_for_pdf(_):
        image_patterns = sorted(f"*{ext}" for ext in IMAGE_EXTENSIONS)
        image_pattern_text = ";".join(image_patterns)
        file_dialog = wx.FileDialog(
            dialog,
            tr("import_pdf_file_dialog_title"),
            defaultDir=_get_preview_dialog_initial_dir(owner),
            wildcard=(
                f"All supported files ({image_pattern_text};*.pdf)|{image_pattern_text};*.pdf|"
                f"PDF files (*.pdf)|*.pdf|Image files ({image_pattern_text})|{image_pattern_text}"
            ),
            style=wx.FD_OPEN | wx.FD_FILE_MUST_EXIST | wx.FD_MULTIPLE,
        )
        try:
            if file_dialog.ShowModal() == wx.ID_OK:
                # Keep the picker order; one path per line also allows editing it.
                source_text.SetValue("\n".join(file_dialog.GetPaths()))
        finally:
            file_dialog.Destroy()

    browse_btn.Bind(wx.EVT_BUTTON, browse_for_pdf)

    destination_controls = _build_pdf_import_destination_controls(panel, owner, page_count)
    destination_sizer = destination_controls["sizer"]
    at_begin_radio = destination_controls["at_begin"]
    after_page_radio = destination_controls["after_page"]
    at_end_radio = destination_controls["at_end"]
    page_number_spin = destination_controls["page_number"]

    source_row = wx.BoxSizer(wx.HORIZONTAL)
    source_row.Add(source_text, 1, wx.RIGHT, 8)
    source_row.Add(browse_btn, 0)

    button_sizer, ok_btn, cancel_btn = create_ok_cancel_row(panel)

    root_sizer = wx.BoxSizer(wx.VERTICAL)
    root_sizer.Add(source_label, 0, wx.LEFT | wx.RIGHT | wx.TOP, 12)
    root_sizer.Add(source_row, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.TOP, 12)
    root_sizer.Add(destination_sizer, 0, wx.EXPAND | wx.ALL, 12)
    root_sizer.Add(button_sizer, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.BOTTOM, 12)
    panel.SetSizer(root_sizer)

    dialog_sizer = wx.BoxSizer(wx.VERTICAL)
    dialog_sizer.Add(panel, 1, wx.EXPAND)
    dialog.SetSizerAndFit(dialog_sizer)

    with persistent_dialog(dialog, "import_pdf_dialog_size") as modal_dialog:
        if modal_dialog.ShowModal() != wx.ID_OK:
            return None

        # Read controls while the dialog is alive: persistent_dialog destroys it.
        source_paths = [path.strip() for path in source_text.GetValue().splitlines() if path.strip()]
        if not source_paths:
            wx.MessageBox(tr("import_pdf_source_required"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
            return None

        if at_begin_radio.GetValue():
            insert_at_index = 0
        elif after_page_radio.GetValue():
            insert_at_index = page_number_spin.GetValue()
        else:
            insert_at_index = page_count

    result = {
        "source_paths": source_paths,
        "insert_at_index": insert_at_index,
    }
    return result


def _parse_page_numbers_input(text, page_count):
    if str(text).strip() == "*" and page_count > 0:
        return list(range(page_count))
    tokens = [token.strip() for token in str(text).split(",") if token.strip()]
    if not tokens:
        raise ValueError(tr("export_pdf_page_numbers_invalid"))

    page_indices = []
    seen = set()
    for token in tokens:
        if "-" in token:
            parts = [part.strip() for part in token.split("-", 1)]
            if len(parts) != 2 or not parts[0].isdigit() or not parts[1].isdigit():
                raise ValueError(tr("export_pdf_page_numbers_invalid"))
            start_page = int(parts[0])
            end_page = int(parts[1])
            step = 1 if end_page >= start_page else -1
            page_numbers = range(start_page, end_page + step, step)
        else:
            if not token.isdigit():
                raise ValueError(tr("export_pdf_page_numbers_invalid"))
            page_numbers = [int(token)]

        for page_number in page_numbers:
            if not 1 <= page_number <= page_count:
                raise ValueError(tr("export_pdf_page_numbers_invalid"))
            page_index = page_number - 1
            if page_index in seen:
                continue
            seen.add(page_index)
            page_indices.append(page_index)

    if not page_indices:
        raise ValueError(tr("export_pdf_page_numbers_invalid"))
    return page_indices


def _show_export_pages_dialog(owner, page_count, image_source=False):
    dialog = wx.Dialog(owner, title=tr("export_pdf_pages_dialog_title"), style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER)
    panel = wx.Panel(dialog)

    export_initial_dir = _get_preview_dialog_initial_dir(owner)
    search_box = getattr(owner, "search_box", None)
    if search_box is not None:
        search_box_value = str(search_box.GetValue()).strip()
        if search_box_value and os.path.isdir(search_box_value):
            export_initial_dir = os.path.abspath(search_box_value)

    page_numbers_label = wx.StaticText(panel, label=tr("export_pdf_page_numbers_label"))
    page_numbers_text = wx.TextCtrl(panel, value="*")

    current_path = owner.current_preview_path
    base_name, _ = os.path.splitext(os.path.basename(current_path))
    default_filename = f"{base_name}.pdf" if page_count == 1 else f"{base_name}_pages.pdf"
    output_file_label = wx.StaticText(panel, label=tr("export_pdf_file_name_label"))
    output_file_text = wx.TextCtrl(
        panel,
        value=os.path.join(export_initial_dir, default_filename),
    )
    browse_btn = wx.Button(panel, label=tr("import_pdf_browse_button"))

    def browse_for_output(_):
        extensions = ['.pdf'] if image_source else ['.pdf'] + sorted(IMAGE_EXTENSIONS)
        current_output = output_file_text.GetValue().strip()
        current_extension = os.path.splitext(current_output)[1].lower()
        file_dialog = wx.FileDialog(
            dialog,
            tr("export_pdf_save_dialog_title"),
            defaultDir=os.path.dirname(current_output) or export_initial_dir,
            defaultFile=os.path.basename(current_output) or default_filename,
            wildcard='|'.join(f'{ext[1:].upper()} (*{ext})|*{ext}' for ext in extensions),
            style=wx.FD_SAVE,
        )
        file_dialog.SetFilterIndex(extensions.index(current_extension) if current_extension in extensions else 0)
        if file_dialog.ShowModal() == wx.ID_OK:
            chosen = file_dialog.GetPath()
            extension = extensions[file_dialog.GetFilterIndex()]
            if os.path.splitext(chosen)[1].lower() != extension:
                chosen = os.path.splitext(chosen)[0] + extension
            output_file_text.SetValue(chosen)
        file_dialog.Destroy()

    browse_btn.Bind(wx.EVT_BUTTON, browse_for_output)

    resolution_panel = wx.Panel(panel)
    resolution_sizer = wx.BoxSizer(wx.HORIZONTAL)
    resolution_label = wx.StaticText(resolution_panel, label=tr('scan_dpi_label'))
    resolutions = [None, 72, 96, 150, 300, 600, 1200, 2400]
    resolution_combo = wx.ComboBox(
        resolution_panel, choices=[tr('export_resolution_auto')] +
        [tr('export_resolution_value', dpi=value) for value in resolutions[1:]],
        style=wx.CB_READONLY)
    resolution_combo.SetSelection(4)
    resolution_sizer.Add(resolution_label, 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, 8)
    resolution_sizer.Add(resolution_combo, 1)
    resolution_panel.SetSizer(resolution_sizer)

    button_sizer, ok_btn, cancel_btn = create_ok_cancel_row(panel)

    root_sizer = wx.BoxSizer(wx.VERTICAL)
    root_sizer.Add(page_numbers_label, 0, wx.LEFT | wx.RIGHT | wx.TOP, 12)
    root_sizer.Add(page_numbers_text, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.TOP, 12)
    page_numbers_label.Show(not image_source)
    page_numbers_text.Show(not image_source)
    output_file_sizer = wx.BoxSizer(wx.HORIZONTAL)
    output_file_sizer.Add(output_file_text, 1, wx.RIGHT, 8)
    output_file_sizer.Add(browse_btn, 0)
    root_sizer.Add(output_file_label, 0, wx.LEFT | wx.RIGHT | wx.TOP, 12)
    root_sizer.Add(output_file_sizer, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.TOP, 12)
    root_sizer.Add(resolution_panel, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.TOP, 12)
    root_sizer.Add(button_sizer, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.BOTTOM | wx.TOP, 12)
    panel.SetSizer(root_sizer)

    dialog_sizer = wx.BoxSizer(wx.VERTICAL)
    dialog_sizer.Add(panel, 1, wx.EXPAND)
    dialog.SetSizerAndFit(dialog_sizer)

    def update_resolution_visibility(event=None):
        is_image = os.path.splitext(output_file_text.GetValue().strip())[1].lower() in IMAGE_EXTENSIONS
        resolution_panel.Show(is_image and not image_source)
        panel.Layout()
        dialog.Layout()
        minimum = dialog.GetSizer().CalcMin()
        dialog.SetMinSize(minimum)
        current = dialog.GetSize()
        if current.width < minimum.width or current.height < minimum.height:
            dialog.SetSize((max(current.width, minimum.width), max(current.height, minimum.height)))
        if event is not None:
            event.Skip()

    output_file_text.Bind(wx.EVT_TEXT, update_resolution_visibility)
    update_resolution_visibility()

    focus_field = output_file_text if image_source else page_numbers_text

    def select_default_pages(event):
        if event.IsShown():
            focus_field.SetFocus()
            focus_field.SelectAll()
        event.Skip()

    dialog.Bind(wx.EVT_SHOW, select_default_pages)
    focus_field.SetFocus()
    focus_field.SelectAll()
    result = show_persistent_dialog(dialog, "export_pdf_pages_dialog_size")
    if result != wx.ID_OK:
        return None

    page_numbers_value = page_numbers_text.GetValue().strip()
    output_path = output_file_text.GetValue().strip()
    return {
        "page_numbers_value": page_numbers_value,
        "output_path": output_path,
        "dpi": resolutions[resolution_combo.GetSelection()],
    }


def on_preview_save_as(event):
    owner = _get_preview_owner_from_event(event)
    if not owner or not is_pdf_file(owner.current_preview_path):
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return

    new_path = _prompt_preview_save_as_path(owner)
    if not new_path:
        return

    try:
        with owner.busy_cursor():
            saved_path = save_pdf_as(owner.current_preview_path, new_path)
            update_pdf_save_button_state(owner)
            _refresh_preview_after_pdf_save(owner, saved_path)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def on_preview_import_menu(event):
    owner = _get_preview_owner_from_event(event)
    if owner is None:
        return

    menu = wx.Menu()
    build_import_menu(owner, menu)
    anchor = (0, owner.preview_import_from_file_btn.GetSize().GetHeight())
    owner.preview_import_from_file_btn.PopupMenu(menu, anchor)
    menu.Destroy()


def _show_import_from_scanner_dialog(owner, page_count):
    dialog = wx.Dialog(owner, title=tr("preview_import_from_scanner_button"), style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER)
    panel = wx.Panel(dialog)

    destination_controls = _build_pdf_import_destination_controls(panel, owner, page_count)
    destination_sizer = destination_controls["sizer"]
    at_begin_radio = destination_controls["at_begin"]
    after_page_radio = destination_controls["after_page"]
    at_end_radio = destination_controls["at_end"]
    page_number_spin = destination_controls["page_number"]

    multiple_pages = wx.CheckBox(panel, label=tr("scan_multiple_pages_label"))
    multiple_pages.SetValue(True)

    button_sizer, ok_btn, cancel_btn = create_ok_cancel_row(panel)

    root_sizer = wx.BoxSizer(wx.VERTICAL)
    root_sizer.Add(destination_sizer, 0, wx.EXPAND | wx.ALL, 12)
    root_sizer.Add(multiple_pages, 0, wx.LEFT | wx.RIGHT | wx.BOTTOM, 12)
    root_sizer.Add(button_sizer, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.BOTTOM, 12)
    panel.SetSizer(root_sizer)

    dialog_sizer = wx.BoxSizer(wx.VERTICAL)
    dialog_sizer.Add(panel, 1, wx.EXPAND)
    dialog.SetSizerAndFit(dialog_sizer)

    with persistent_dialog(dialog, "import_scanner_dialog_size") as modal_dialog:
        if modal_dialog.ShowModal() != wx.ID_OK:
            return None
        # Read controls while their native windows still exist.
        if at_begin_radio.GetValue():
            insert_at_index = 0
        elif after_page_radio.GetValue():
            insert_at_index = page_number_spin.GetValue()
        else:
            insert_at_index = page_count
        return {
            "insert_at_index": insert_at_index,
            "multiple_pages": multiple_pages.GetValue(),
        }


def on_preview_import_from_file(event):
    owner = _get_preview_owner_from_event(event)
    if not owner or not is_pdf_file(owner.current_preview_path):
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return

    try:
        page_count = get_pdf_page_count(owner.current_preview_path)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
        return

    dialog_result = _show_import_pdf_dialog(owner, page_count)
    if dialog_result is None:
        return

    source_paths = dialog_result.get("source_paths")
    if source_paths is None:
        source_path = dialog_result.get("source_path")
        if source_path is None:
            return
        source_paths = [source_path]

    initial_insert_index = dialog_result.get("insert_at_index", 0)
    try:
        with owner.busy_cursor():
            current_insert_index = initial_insert_index
            previous_page_count = page_count
            for source_path in source_paths:
                import_pdf_pages(owner.current_preview_path, source_path, current_insert_index)
                # Count inserted pages in the target, including multi-page images.
                current_page_count = get_pdf_page_count(owner.current_preview_path)
                current_insert_index += current_page_count - previous_page_count
                previous_page_count = current_page_count
            show_pdf_feed(owner, owner.current_preview_path)
            update_pdf_save_button_state(owner)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def on_preview_import_from_scanner(event):
    owner = _get_preview_owner_from_event(event)
    if not owner or not is_pdf_file(owner.current_preview_path):
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return

    try:
        page_count = get_pdf_page_count(owner.current_preview_path)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
        return

    dialog_result = _show_import_from_scanner_dialog(owner, page_count)
    if dialog_result is None:
        return

    from file_operations.scanner_import import scanned_pdf

    target_path = owner.current_preview_path
    try:
        with scanned_pdf(owner, dialog_result["multiple_pages"]) as source_pdf:
            if source_pdf is None:
                return
            with owner.busy_cursor():
                import_pdf_pages(target_path, source_pdf, dialog_result["insert_at_index"])
                show_pdf_feed(owner, target_path)
                update_pdf_save_button_state(owner)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("preview_import_from_scanner_button"), wx.OK | wx.ICON_ERROR)


def on_preview_export_pages(event):
    owner = _get_preview_owner_from_event(event)
    image_source = bool(owner and image_utils.can_preview_image(owner.current_preview_path))
    if not owner or not (is_pdf_file(owner.current_preview_path) or image_source):
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return

    try:
        page_count = 1 if image_source else get_pdf_page_count(owner.current_preview_path)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
        return

    dialog_result = _show_export_pages_dialog(owner, page_count, image_source=image_source)
    if dialog_result is None:
        return

    try:
        page_indices = [0] if image_source else _parse_page_numbers_input(dialog_result["page_numbers_value"], page_count)
    except ValueError as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return

    output_path = dialog_result["output_path"].strip()
    if not output_path:
        wx.MessageBox(tr("export_pdf_file_name_required"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return

    try:
        extension = os.path.splitext(output_path)[1].lower()
        if not extension:
            output_path += '.pdf'
            extension = '.pdf'
        if image_source and extension != '.pdf':
            raise ValueError(tr('export_unsupported_format'))
        if extension in IMAGE_EXTENSIONS:
            from file_operations.page_image_export import output_paths
            targets = output_paths(output_path, page_indices)
        elif extension == '.pdf':
            targets = [output_path]
        else:
            raise ValueError(tr('export_unsupported_format'))
        existing = [target for target in targets if os.path.exists(target)]
        if existing:
            message = tr('archive_extract_override') + '?\n\n' + '\n'.join(existing)
            if wx.MessageBox(message, tr('app_title'), wx.YES_NO | wx.NO_DEFAULT | wx.ICON_QUESTION) != wx.YES:
                return
        with owner.busy_cursor():
            if image_source:
                pdf_utils.export_image_to_pdf(owner.current_preview_path, output_path)
            elif extension in IMAGE_EXTENSIONS:
                export_page_images(owner.current_preview_path, page_indices, output_path, dpi=dialog_result["dpi"])
            else:
                export_pdf_pages(owner.current_preview_path, page_indices, output_path)
        export_dir = os.path.dirname(os.path.abspath(output_path))
        current_folder = owner.path_box.GetValue() if hasattr(owner, "path_box") else ""
        current_folder_norm = os.path.normpath(current_folder) if current_folder else ""
        export_dir_norm = os.path.normpath(export_dir) if export_dir else ""

        # Use the workspace refresh API to preserve selection and preview state.
        if current_folder_norm and export_dir_norm and os.path.normcase(current_folder_norm) == os.path.normcase(export_dir_norm):
            if os.path.isdir(current_folder):
                owner.refresh_current_folder_preserving_context()
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def on_preview_zoom_in(event):
    owner = _get_preview_owner_from_event(event)
    if not owner or not getattr(owner, "current_preview_path", None):
        return

    if is_pdf_file(owner.current_preview_path):
        with owner.busy_cursor():
            owner.pdf_preview_zoom = min(owner.pdf_preview_zoom * 1.25, 3.0)
            owner.pdf_page_view_mode = PAGE_VIEW_MODE_MANUAL
            show_pdf_feed(owner, owner.current_preview_path)
        return

    if (_is_powerpoint_path(owner.current_preview_path)
            or (getattr(owner, "current_preview_mode", None) == "pages"
                and _is_html_office_path(owner.current_preview_path))):
        preview_pdf_path = getattr(owner, "current_pdf_path", None)
        if preview_pdf_path and os.path.isfile(preview_pdf_path):
            with owner.busy_cursor():
                owner.pdf_preview_zoom = min(owner.pdf_preview_zoom * 1.25, 3.0)
                owner.pdf_page_view_mode = PAGE_VIEW_MODE_MANUAL
                show_pdf_feed(owner, preview_pdf_path)
        return

    if is_office_preview_allowed(owner, owner.current_preview_path) and _is_html_office_path(owner.current_preview_path):
        owner.current_html_zoom = min(
            getattr(owner, "current_html_zoom", 1.0) * 1.25,
            4.0,
        )
        _apply_html_zoom(owner, getattr(owner, "html_preview", None))
        return

    if can_preview_html(owner.current_preview_path):
        with owner.busy_cursor():
            owner.current_html_zoom = min(getattr(owner, "current_html_zoom", 1.0) * 1.25, 4.0)
            show_html_preview(owner, owner.current_preview_path)
        return

    if image_utils.can_preview_image(owner.current_preview_path):
        with owner.busy_cursor():
            owner.current_image_zoom = min(getattr(owner, "current_image_zoom", 1.0) * 1.25, 8.0)
            if owner.current_image_preview is None or not owner.current_image_preview.IsOk():
                show_image_preview(owner, owner.current_preview_path)
            else:
                image_utils.refresh_image_preview_bitmap(owner)
        return

    if hasattr(owner, "preview_zoom_in_btn"):
        owner.preview_zoom_in_btn.Enable(False)


def on_preview_zoom_out(event):
    owner = _get_preview_owner_from_event(event)
    if not owner or not getattr(owner, "current_preview_path", None):
        return

    if is_pdf_file(owner.current_preview_path):
        with owner.busy_cursor():
            owner.pdf_preview_zoom = max(owner.pdf_preview_zoom / 1.25, 0.4)
            owner.pdf_page_view_mode = PAGE_VIEW_MODE_MANUAL
            show_pdf_feed(owner, owner.current_preview_path)
        return

    if (_is_powerpoint_path(owner.current_preview_path)
            or (getattr(owner, "current_preview_mode", None) == "pages"
                and _is_html_office_path(owner.current_preview_path))):
        preview_pdf_path = getattr(owner, "current_pdf_path", None)
        if preview_pdf_path and os.path.isfile(preview_pdf_path):
            with owner.busy_cursor():
                owner.pdf_preview_zoom = max(owner.pdf_preview_zoom / 1.25, 0.4)
                owner.pdf_page_view_mode = PAGE_VIEW_MODE_MANUAL
                show_pdf_feed(owner, preview_pdf_path)
        return

    if is_office_preview_allowed(owner, owner.current_preview_path) and _is_html_office_path(owner.current_preview_path):
        owner.current_html_zoom = max(
            getattr(owner, "current_html_zoom", 1.0) / 1.25,
            0.2,
        )
        _apply_html_zoom(owner, getattr(owner, "html_preview", None))
        return

    if can_preview_html(owner.current_preview_path):
        with owner.busy_cursor():
            owner.current_html_zoom = max(getattr(owner, "current_html_zoom", 1.0) / 1.25, 0.2)
            show_html_preview(owner, owner.current_preview_path)
        return

    if image_utils.can_preview_image(owner.current_preview_path):
        with owner.busy_cursor():
            owner.current_image_zoom = max(getattr(owner, "current_image_zoom", 1.0) / 1.25, 0.1)
            if owner.current_image_preview is None or not owner.current_image_preview.IsOk():
                show_image_preview(owner, owner.current_preview_path)
            else:
                image_utils.refresh_image_preview_bitmap(owner)
        return

    if hasattr(owner, "preview_zoom_out_btn"):
        owner.preview_zoom_out_btn.Enable(False)


def _rotate_entire_pdf(owner, angle):
    if not is_pdf_file(owner.current_preview_path):
        wx.MessageBox(
            tr("no_preview_available"),
            tr("app_title"),
            wx.OK | wx.ICON_INFORMATION,
        )
        return

    try:
        with owner.busy_cursor():
            rotate_pdf(owner.current_preview_path, angle)
            show_pdf_feed(owner, owner.current_preview_path)
    except Exception as exc:
        wx.MessageBox(
            str(exc),
            tr("app_title"),
            wx.OK | wx.ICON_ERROR,
        )


def on_preview_rotate_all_left(event):
    owner = _get_preview_owner_from_event(event)
    if owner:
        _rotate_entire_pdf(owner, -90)


def _rotate_selected_pdf_pages(owner, angle):
    indices = get_selected_pdf_page_indices(owner)
    if not indices:
        wx.MessageBox(tr("select_pdf_page"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return
    anchor = getattr(owner, "pdf_selection_anchor", None)
    active = getattr(owner, "pdf_selection_active", None)
    try:
        with owner.busy_cursor():
            pdf_utils.rotate_pdf_pages(owner.current_preview_path, indices, angle)
            show_pdf_feed(owner, owner.current_preview_path)
            owner.selected_pdf_page_indices = set(indices)
            owner.pdf_selection_anchor = anchor
            owner.pdf_selection_active = active
            _paint_pdf_page_selection(owner)
            update_pdf_save_button_state(owner)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def on_preview_rotate_left(event):
    owner = _get_preview_owner_from_event(event)
    if owner:
        if is_pdf_file(owner.current_preview_path):
            _rotate_selected_pdf_pages(owner, -90)
            return

        if image_utils.can_preview_image(owner.current_preview_path):
            try:
                with owner.busy_cursor():
                    image_utils.rotate_image_file(owner.current_preview_path, clockwise=False)
                    show_image_preview(owner, owner.current_preview_path)
            except Exception as exc:
                wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
            return

        if not is_pdf_file(owner.current_preview_path):
            wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
            return


def _wheel_steps(event):
    delta = event.GetWheelDelta() or 120
    return max(1, abs(event.GetWheelRotation()) // delta)


def _is_mouse_over(window):
    if window is None:
        return False
    try:
        if not window.IsShownOnScreen() or not window.IsEnabled():
            return False
        mouse_screen = wx.GetMousePosition()
        mouse_client = window.ScreenToClient(mouse_screen)
        return window.GetClientRect().Contains(mouse_client)
    except Exception:
        return False


def on_preview_rotate_buttons_wheel(event):
    if event.GetWheelRotation() == 0:
        event.Skip()
        return

    owner = event.GetEventObject()
    while owner is not None and not hasattr(owner, "preview_rotate_menu_btn"):
        owner = owner.GetParent() if hasattr(owner, "GetParent") else None

    if owner is not None:

        # Allow wheel-zoom while cursor is over the preview image area.
        if _is_mouse_over(getattr(owner, "pdf_preview", None)) or _is_mouse_over(getattr(owner, "pdf_preview_container", None)):
            zoom_func = on_preview_zoom_in if event.GetWheelRotation() > 0 else on_preview_zoom_out
            for _ in range(_wheel_steps(event)):
                zoom_func(event)
            return

    event.Skip()


def on_preview_rotate_right(event):
    owner = _get_preview_owner_from_event(event)
    if owner:
        if is_pdf_file(owner.current_preview_path):
            _rotate_selected_pdf_pages(owner, 90)
            return

        if image_utils.can_preview_image(owner.current_preview_path):
            try:
                with owner.busy_cursor():
                    image_utils.rotate_image_file(owner.current_preview_path, clockwise=True)
                    show_image_preview(owner, owner.current_preview_path)
            except Exception as exc:
                wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
            return

        if not is_pdf_file(owner.current_preview_path):
            wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
            return


def on_preview_rotate_all_right(event):
    owner = _get_preview_owner_from_event(event)
    if owner:
        _rotate_entire_pdf(owner, 90)


# def on_preview_auto_rotate(event):
#     owner = _get_preview_owner_from_event(event)
#     if owner:
#         if not is_pdf_file(owner.current_preview_path):
#             wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
#             return
#         try:
#             with owner.busy_cursor():
#                 auto_rotate_pdf(owner.current_preview_path)
#                 show_pdf_feed(owner, owner.current_preview_path)
#         except Exception as exc:
#             wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def _show_remove_page_dialog(owner, page_count, selected_indices=None):
    dialog = wx.Dialog(owner, title=tr("preview_remove_page_button"), style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER)
    panel = wx.Panel(dialog)
    page_numbers_label = wx.StaticText(panel, label=tr("export_pdf_page_numbers_label"))
    page_numbers_text = wx.TextCtrl(
        panel, value=", ".join(str(index + 1) for index in sorted(set(selected_indices or [0]))),
    )
    fields = wx.FlexGridSizer(cols=2, hgap=8, vgap=8)
    fields.Add(page_numbers_label, 0, wx.ALIGN_CENTER_VERTICAL)
    fields.Add(page_numbers_text, 1, wx.EXPAND)
    fields.AddGrowableCol(1, 1)
    button_sizer, ok_btn, cancel_btn = create_ok_cancel_row(panel)

    root_sizer = wx.BoxSizer(wx.VERTICAL)
    root_sizer.Add(fields, 1, wx.EXPAND | wx.ALL, 12)
    root_sizer.Add(button_sizer, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.BOTTOM, 12)
    panel.SetSizer(root_sizer)
    dialog_sizer = wx.BoxSizer(wx.VERTICAL)
    dialog_sizer.Add(panel, 1, wx.EXPAND)
    dialog.SetSizerAndFit(dialog_sizer)

    page_indices = None

    def on_ok(event):
        nonlocal page_indices
        try:
            page_indices = _parse_page_numbers_input(page_numbers_text.GetValue(), page_count)
            if len(page_indices) == page_count:
                raise ValueError(tr("pdf_keep_one_page"))
        except ValueError as exc:
            wx.MessageBox(str(exc), tr("preview_remove_page_button"), wx.OK | wx.ICON_ERROR, parent=dialog)
            page_numbers_text.SetFocus()
            page_numbers_text.SelectAll()
            return
        dialog.EndModal(wx.ID_OK)

    ok_btn.Bind(wx.EVT_BUTTON, on_ok)
    page_numbers_text.SetFocus()
    page_numbers_text.SelectAll()
    with persistent_dialog(dialog, "remove_page_dialog_size") as modal_dialog:
        if modal_dialog.ShowModal() != wx.ID_OK:
            return None
        return page_indices


def on_preview_remove_page(event, owner=None):
    owner = _get_preview_owner_from_event(event, fallback_owner=owner)
    if owner:
        if not is_pdf_file(owner.current_preview_path):
            wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
            return

        try:
            page_count = get_pdf_page_count(owner.current_preview_path)
        except Exception as exc:
            wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
            return
        if page_count <= 0:
            return

        default_indices = get_selected_pdf_page_indices(owner)
        if not default_indices:
            default_indices = [min(get_scrolled_pdf_page_index(owner), page_count - 1)]
        page_indices = _show_remove_page_dialog(owner, page_count, default_indices)
        if page_indices is None:
            return
        try:
            with owner.busy_cursor():
                pdf_utils.remove_pdf_pages(owner.current_preview_path, page_indices)
                owner.selected_pdf_page_indices = set()
                show_pdf_feed(owner, owner.current_preview_path)
                update_pdf_save_button_state(owner)
        except Exception as exc:
            wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def _show_move_page_dialog(owner, page_count, default_source_page_no, selected_indices=None):
    dialog = wx.Dialog(owner, title=tr("move_page_dialog_title"), style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER)
    panel = wx.Panel(dialog)

    source_label = wx.StaticText(panel, label=tr("move_page_source_label"))
    selected_indices = sorted(set(selected_indices or []))
    source_text = wx.TextCtrl(
        panel, value=", ".join(str(index + 1) for index in selected_indices)
        if selected_indices else str(default_source_page_no),
    )
    source_text.SetHint("1-2,3")

    destination_label = wx.StaticText(panel, label=tr("move_page_destination_label"))
    destination_choice = wx.Choice(
        panel,
        choices=[
            tr("move_page_at_begin"),
            tr("move_page_before"),
            tr("move_page_after"),
            tr("move_page_at_end"),
        ],
    )
    destination_choice.SetSelection(3)

    destination_page_label = wx.StaticText(panel, label=tr("move_page_destination_page_label"))
    destination_page_spin = wx.SpinCtrl(panel, min=1, max=page_count, initial=default_source_page_no)

    def update_destination_page_state(_):
        mode = destination_choice.GetSelection()
        needs_page_number = mode in (1, 2)
        destination_page_label.Enable(needs_page_number)
        destination_page_spin.Enable(needs_page_number)

    destination_choice.Bind(wx.EVT_CHOICE, update_destination_page_state)
    update_destination_page_state(None)

    fields = wx.FlexGridSizer(cols=2, hgap=8, vgap=8)
    fields.Add(source_label, 0, wx.ALIGN_CENTER_VERTICAL)
    fields.Add(source_text, 1, wx.EXPAND)
    fields.Add(destination_label, 0, wx.ALIGN_CENTER_VERTICAL)
    fields.Add(destination_choice, 1, wx.EXPAND)
    fields.Add(destination_page_label, 0, wx.ALIGN_CENTER_VERTICAL)
    fields.Add(destination_page_spin, 1, wx.EXPAND)
    fields.AddGrowableCol(1, 1)

    button_sizer, ok_btn, cancel_btn = create_ok_cancel_row(panel)

    root_sizer = wx.BoxSizer(wx.VERTICAL)
    root_sizer.Add(fields, 1, wx.EXPAND | wx.ALL, 12)
    root_sizer.Add(button_sizer, 0, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.BOTTOM, 12)
    panel.SetSizer(root_sizer)

    dialog_sizer = wx.BoxSizer(wx.VERTICAL)
    dialog_sizer.Add(panel, 1, wx.EXPAND)
    dialog.SetSizerAndFit(dialog_sizer)

    source_indices = None

    def on_ok(event):
        nonlocal source_indices
        try:
            source_indices = _parse_page_numbers_input(source_text.GetValue(), page_count)
        except ValueError as exc:
            wx.MessageBox(str(exc), tr("move_page_dialog_title"), wx.OK | wx.ICON_ERROR, parent=dialog)
            source_text.SetFocus()
            source_text.SelectAll()
            return
        dialog.EndModal(wx.ID_OK)

    ok_btn.Bind(wx.EVT_BUTTON, on_ok)
    source_text.SetFocus()
    source_text.SelectAll()
    with persistent_dialog(dialog, "move_page_dialog_size") as modal_dialog:
        if modal_dialog.ShowModal() != wx.ID_OK:
            return None
        # Read controls before persistent_dialog destroys their native windows.
        return {
            "source_indices": source_indices,
            "destination_mode": destination_choice.GetSelection(),
            "destination_page_no": destination_page_spin.GetValue(),
        }


def _resolve_move_destination_index(page_count, destination_mode, destination_page_no):
    """Insertion boundary in the original document, before removing sources."""
    if destination_mode == 0:
        return 0
    if destination_mode == 1:
        return max(0, min(page_count, destination_page_no - 1))
    if destination_mode == 2:
        return max(0, min(page_count, destination_page_no))
    return page_count


def on_preview_move_page(event):
    owner = _get_preview_owner_from_event(event)
    if owner is None or not is_pdf_file(owner.current_preview_path):
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return

    try:
        page_count = get_pdf_page_count(owner.current_preview_path)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)
        return

    if page_count <= 0:
        return

    default_source_page_no = min(get_scrolled_pdf_page_index(owner), page_count - 1) + 1
    dialog_result = _show_move_page_dialog(owner, page_count, default_source_page_no)
    if dialog_result is None:
        return

    source_indices = dialog_result["source_indices"]
    destination_index = _resolve_move_destination_index(
        page_count,
        dialog_result["destination_mode"],
        dialog_result["destination_page_no"],
    )

    try:
        with owner.busy_cursor():
            new_indices = pdf_utils.move_pdf_pages(owner.current_preview_path, source_indices, destination_index)
            # Include moved pages even when their new positions exceed the preview limit.
            show_pdf_feed(owner, owner.current_preview_path, force_all_pages=True)
            owner.selected_pdf_page_indices = set(new_indices)
            owner.pdf_selection_anchor = new_indices[0] if new_indices else None
            owner.pdf_selection_active = new_indices[0] if new_indices else None
            _paint_pdf_page_selection(owner)
            update_pdf_save_button_state(owner)
    except Exception as exc:
        wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def on_preview_optimize(event):
    from controls.filelist import get_selected_list_paths

    owner = _get_preview_owner_from_event(event)
    if owner is None:
        return
    current_path = owner.current_preview_path
    if not is_pdf_file(current_path):
        wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
        return

    selected_paths = get_selected_list_paths(owner)
    targets = [path for path in (selected_paths or [current_path])
               if is_pdf_file(path) and not os.path.isdir(path)]
    errors = []
    refresh_preview = False
    with owner.busy_cursor():
        for path in targets:
            try:
                optimize_pdf(path)
                if _normalize_preview_path(path) == _normalize_preview_path(current_path):
                    refresh_preview = True
                save_pdf(path)
                owner.refresh_list_item_size(path)
            except Exception as exc:
                errors.append(f"{path}: {exc}")
        if refresh_preview:
            try:
                update_pdf_save_button_state(owner)
                show_pdf_feed(owner, current_path)
            except Exception as exc:
                errors.append(f"{current_path}: {exc}")
    if errors:
        wx.MessageBox("\n".join(errors), tr("app_title"), wx.OK | wx.ICON_ERROR)


def on_preview_adjust_page_width(event):
    owner = _get_preview_owner_from_event(event)
    if owner:
        if not is_pdf_file(owner.current_preview_path):
            wx.MessageBox(tr("no_preview_available"), tr("app_title"), wx.OK | wx.ICON_INFORMATION)
            return
        try:
            with owner.busy_cursor():
                adjust_page_width(owner.current_preview_path)
                update_pdf_save_button_state(owner)
                show_pdf_feed(owner, owner.current_preview_path)
        except Exception as exc:
            wx.MessageBox(str(exc), tr("app_title"), wx.OK | wx.ICON_ERROR)


def on_preview_right_click(event):
    """Context menu for preview pane."""
    owner = event.GetEventObject()
    while owner and not hasattr(owner, 'filePreview'):
        owner = owner.GetParent()
    if not owner:
        return

    current_path = getattr(owner, "current_preview_path", None)
    if current_path and is_office_preview_allowed(owner, current_path):
        return

    icon_manager = image_utils.ensure_owner_icon_manager(owner)
    menu = wx.Menu()

    _build_import_export_menu(owner, menu)
    menu.AppendSeparator()
    build_save_menu(owner, menu)
    cancel_item = menu.Append(-1, tr("preview_cancel_button"))
    icon_manager.set_menu_icon2(cancel_item, "cancel")

    menu.AppendSeparator()
    zoom_in_item = menu.Append(-1, tr("preview_zoom_in_button"))
    icon_manager.set_menu_icon(zoom_in_item, wx.ART_PLUS)
    zoom_out_item = menu.Append(-1, tr("preview_zoom_out_button"))
    icon_manager.set_menu_icon(zoom_out_item, wx.ART_MINUS)
    menu.AppendSeparator()
    build_page_view_mode_menu(owner, menu)
    menu.AppendSeparator()
    rotation_menu_items = build_rotation_menu(owner, menu)
    menu.AppendSeparator()
    move_page_item = menu.Append(-1, tr("preview_move_page_button"))
    icon_manager.set_menu_icon(move_page_item, wx.ART_GO_FORWARD)
    remove_page_item = menu.Append(-1, tr("preview_remove_page_button"))
    icon_manager.set_menu_icon2(remove_page_item, "delete")
    menu.AppendSeparator()
    optimize_item = menu.Append(-1, tr("preview_optimize_button"))
    icon_manager.set_menu_icon2(optimize_item, "ok")
    adjust_page_width_item = menu.Append(-1, tr("preview_adjust_page_width_button"))
    icon_manager.set_menu_icon(adjust_page_width_item, wx.ART_REPORT_VIEW)

    current_path = getattr(owner, "current_preview_path", None)
    is_pdf_preview = is_pdf_file(current_path)
    can_rotate_image = bool(current_path) and image_utils.can_preview_image(current_path)
    can_zoom_preview = (
        is_pdf_preview
        or can_rotate_image
        or (bool(current_path) and (can_preview_html(current_path) or can_preview_text_file(current_path)))
        or is_office_preview_allowed(owner, current_path)
    )
    remove_page_item.Enable(is_pdf_preview)
    move_page_item.Enable(is_pdf_preview)
    cancel_item.Enable(is_pdf_preview and has_unsaved_pdf_changes(current_path))
    adjust_page_width_item.Enable(is_pdf_preview)
    optimize_item.Enable(is_pdf_preview)
    zoom_in_item.Enable(can_zoom_preview)
    zoom_out_item.Enable(can_zoom_preview)

    owner.Bind(wx.EVT_MENU, on_preview_cancel, cancel_item)
    owner.Bind(wx.EVT_MENU, on_preview_zoom_in, zoom_in_item)
    owner.Bind(wx.EVT_MENU, on_preview_zoom_out, zoom_out_item)
    owner.Bind(wx.EVT_MENU, on_preview_move_page, move_page_item)
    owner.Bind(wx.EVT_MENU, lambda evt: on_preview_remove_page(evt, owner=owner), remove_page_item)
    owner.Bind(wx.EVT_MENU, on_preview_optimize, optimize_item)
    owner.Bind(wx.EVT_MENU, on_preview_adjust_page_width, adjust_page_width_item)

    popup_window = owner.filePreview
    if event is not None:
        try:
            obj = event.GetEventObject()
            if isinstance(obj, wx.Window):
                popup_window = obj
        except Exception:
            pass

    popup_window.PopupMenu(menu)
    menu.Destroy()


# Deferred callbacks must use the PDF buffers of their own explorer tab.
from common.workspace_context import scope_owner_callbacks
_preview_callback_names = [name for name, function in list(globals().items())
                           if getattr(function, "__module__", None) == __name__
                           and getattr(function, "__code__", None)
                           and function.__code__.co_argcount
                           and function.__code__.co_varnames[0] == "owner"
                           and name not in {"build_file_preview_pane", "bind_preview_events"}]
scope_owner_callbacks(globals())
from controls.preview_panels import resolve_preview_owner, route_preview_callbacks
route_preview_callbacks(globals(), _preview_callback_names)
