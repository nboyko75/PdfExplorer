import queue
import threading
import unittest
from types import SimpleNamespace
from unittest import mock

from controls.preview_loader import PreviewLoader


class PreviewLoaderTests(unittest.TestCase):
    def setUp(self):
        self.callbacks = queue.Queue()
        self.loader = PreviewLoader(lambda *args: self.callbacks.put(args))

    def deliver(self):
        callback, *args = self.callbacks.get(timeout=5)
        callback(*args)

    def test_prepares_off_main_thread_and_delivers_on_dispatch_thread(self):
        complete = mock.Mock()
        self.loader.submit(threading.get_ident, complete)
        self.deliver()
        worker_id, error = complete.call_args.args
        self.assertNotEqual(worker_id, threading.get_ident())
        self.assertIsNone(error)

    def test_slow_job_does_not_block_and_pending_selections_are_coalesced(self):
        started, release = threading.Event(), threading.Event()
        old, skipped, latest = mock.Mock(), mock.Mock(), mock.Mock()

        def slow():
            started.set()
            self.assertTrue(release.wait(5))
            return "old"

        self.loader.submit(slow, old)
        self.assertTrue(started.wait(5))
        try:
            self.loader.submit(skipped, skipped)
            self.loader.submit(lambda: "latest", latest)
        finally:
            release.set()
        self.deliver()
        self.deliver()
        old.assert_not_called()
        skipped.assert_not_called()
        latest.assert_called_once_with("latest", None)

    def test_close_invalidates_already_queued_completion(self):
        complete = mock.Mock()
        self.loader.submit(lambda: "closed", complete)
        callback, *args = self.callbacks.get(timeout=5)
        self.loader.cancel()
        callback(*args)
        complete.assert_not_called()

    def test_errors_are_delivered_and_next_request_still_runs(self):
        error = ValueError("bad file")
        complete = mock.Mock()
        self.loader.submit(mock.Mock(side_effect=error), complete)
        self.deliver()
        complete.assert_called_once_with(None, error)
        self.loader.submit(lambda: "ok", complete)
        self.deliver()
        self.assertEqual(complete.call_args.args, ("ok", None))

    def test_preview_worker_keeps_snapshot_of_own_workspace(self):
        from common.workspace_context import pdf_sessions, workspace_scope
        from controls import file_preview
        panel = mock.Mock()
        panel.IsBeingDeleted.return_value = False
        owner = SimpleNamespace(filePreview=panel, current_preview_path="first.pdf",
                                preview_loader=self.loader, _pdf_session_bytes={"first.pdf": b"original"})
        started, release = threading.Event(), threading.Event()
        complete = mock.Mock()

        def prepare():
            started.set()
            self.assertTrue(release.wait(5))
            return dict(pdf_sessions())

        with mock.patch.object(file_preview, "_restore_preview_position"):
            file_preview._load_preview(owner, prepare, complete)
            self.assertTrue(started.wait(5))
            owner._pdf_session_bytes["first.pdf"] = b"edited"
            release.set()
            with workspace_scope(SimpleNamespace(_pdf_session_bytes={"other.pdf": b"other"})):
                self.deliver()
        complete.assert_called_once_with({"first.pdf": b"original"})

    def test_destroyed_window_is_not_updated(self):
        from controls import file_preview
        panel = mock.Mock()
        panel.IsBeingDeleted.return_value = True
        owner = SimpleNamespace(filePreview=panel, current_preview_path="a.txt",
                                preview_loader=self.loader)
        complete = mock.Mock()
        file_preview._load_preview(owner, lambda: "text", complete)
        self.deliver()
        complete.assert_not_called()

    def test_wait_cursor_is_local_and_restored_after_completion_or_cancel(self):
        import wx
        from controls import file_preview
        app = wx.App.Get() or wx.App(False)
        frame = wx.Frame(None)
        panel = wx.Panel(frame)
        child = wx.TextCtrl(panel)
        sibling = wx.Panel(frame)
        sibling.SetCursor(wx.Cursor(wx.CURSOR_ARROW))
        child.SetCursor(wx.Cursor(wx.CURSOR_IBEAM))
        original = child.GetCursor()
        sibling_cursor = sibling.GetCursor()
        owner = SimpleNamespace(filePreview=panel, current_preview_path="a.txt",
                                preview_loader=self.loader, preview_text=child)
        try:
            for outcome in ("success", "error", "cancel"):
                with self.subTest(outcome=outcome), \
                     mock.patch.object(file_preview, "_restore_preview_position"), \
                     mock.patch.object(file_preview, "set_preview_mode"):
                    prepare = (mock.Mock(side_effect=ValueError("bad file"))
                               if outcome == "error" else lambda: "text")
                    file_preview._load_preview(owner, prepare, mock.Mock())
                    self.assertNotEqual(child.GetCursor().GetHandle(), original.GetHandle())
                    self.assertEqual(sibling.GetCursor().GetHandle(), sibling_cursor.GetHandle())
                    if outcome == "cancel":
                        file_preview.cancel_preview_loading(owner)
                    self.deliver()
                    self.assertEqual(child.GetCursor().GetHandle(), original.GetHandle())
                    self.assertEqual(owner.preview_loading_cursors, [])
        finally:
            frame.Destroy()
            app.ProcessPendingEvents()

    def test_pdf_worker_returns_pixels_without_creating_wx_bitmaps(self):
        import tempfile
        from pathlib import Path
        import fitz
        from file_operations import pdf_utils
        with tempfile.TemporaryDirectory() as directory:
            path = str(Path(directory) / "preview.pdf")
            with fitz.open() as document:
                document.new_page(width=200, height=300)
                document.save(path)
            with mock.patch.object(pdf_utils.wx, "Bitmap") as bitmap:
                complete = mock.Mock()
                self.loader.submit(lambda: pdf_utils.get_pdf_page_previews(path, raw_pixels=True), complete)
                self.deliver()
                bitmap.FromBuffer.assert_not_called()
            result, error = complete.call_args.args
            self.assertIsNone(error)
            count, shown, pages = result
            self.assertEqual((count, shown), (1, 1))
            width, height, pixels = pages[0][1]
            self.assertEqual(len(pixels), width * height * 3)


if __name__ == "__main__":
    unittest.main()
