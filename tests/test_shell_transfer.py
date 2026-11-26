"""Native Shell transfer flags, cancellation and real unprivileged file transfers."""
import os
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from file_operations import shell_transfer


@unittest.skipUnless(os.name == "nt", "Windows Shell integration")
class ShellTransferTests(unittest.TestCase):
    def setUp(self):
        import pythoncom
        from win32com.shell import shell, shellcon
        self.pythoncom, self.shell, self.flags = pythoncom, shell, shellcon
        self.operation = mock.Mock()
        self.operation.GetAnyOperationsAborted.return_value = False
        self.addCleanup(mock.patch.stopall)
        self.initialize = mock.patch.object(pythoncom, "CoInitialize").start()
        self.uninitialize = mock.patch.object(pythoncom, "CoUninitialize").start()
        mock.patch.object(pythoncom, "CoCreateInstance", return_value=self.operation).start()
        self.item = mock.patch.object(shell, "SHCreateItemFromParsingName", side_effect=lambda path, *args: path).start()
        self.source = os.path.abspath("source.txt")
        self.destination = os.path.abspath("destination/renamed.txt")

    def test_copy_uses_owner_and_allows_native_elevation_and_error_ui(self):
        self.assertTrue(shell_transfer.transfer(SimpleNamespace(GetHandle=lambda: 123), self.source, self.destination))
        self.operation.SetOwnerWindow.assert_called_once_with(123)
        flags = self.operation.SetOperationFlags.call_args.args[0]
        self.assertTrue(flags & self.flags.FOFX_SHOWELEVATIONPROMPT)
        self.assertFalse(flags & self.flags.FOF_NOERRORUI)
        self.assertFalse(flags & self.flags.FOF_NOCONFIRMATION)
        self.operation.CopyItem.assert_called_once_with(self.source, os.path.dirname(self.destination), "renamed.txt", None)
        self.operation.DeleteItem.assert_not_called()
        self.operation.PerformOperations.assert_called_once()
        self.operation.GetAnyOperationsAborted.assert_called_once()
        self.initialize.assert_called_once()
        self.uninitialize.assert_called_once()

    def test_move_and_preconfirmed_overwrite(self):
        self.assertTrue(shell_transfer.transfer(None, self.source, self.destination, move=True, overwrite=True))
        self.operation.MoveItem.assert_called_once_with(self.source, os.path.dirname(self.destination), "renamed.txt", None)
        self.operation.CopyItem.assert_not_called()
        self.assertTrue(self.operation.SetOperationFlags.call_args.args[0] & self.flags.FOF_NOCONFIRMATION)

    def test_aborted_success_is_not_reported_as_complete(self):
        self.operation.GetAnyOperationsAborted.return_value = True
        self.assertFalse(shell_transfer.transfer(None, self.source, self.destination))
        self.uninitialize.assert_called_once()

    def test_uac_cancelled_hresult_is_quiet(self):
        self.operation.PerformOperations.side_effect = self.pythoncom.com_error(-2147023673, "Cancelled", None, None)
        self.operation.GetAnyOperationsAborted.return_value = True
        self.assertFalse(shell_transfer.transfer(None, self.source, self.destination))
        self.uninitialize.assert_called_once()

    def test_other_failures_propagate_and_release_com(self):
        self.operation.PerformOperations.side_effect = self.pythoncom.com_error(-2147024891, "Denied", None, None)
        with self.assertRaises(self.pythoncom.com_error):
            shell_transfer.transfer(None, self.source, self.destination)
        self.operation.GetAnyOperationsAborted.assert_called_once()
        self.uninitialize.assert_called_once()

    def test_setup_failure_releases_com(self):
        self.item.side_effect = OSError("missing")
        with self.assertRaises(OSError):
            shell_transfer.transfer(None, self.source, self.destination)
        self.operation.PerformOperations.assert_not_called()
        self.uninitialize.assert_called_once()

    def test_recycle_uses_elevation_and_warns_before_permanent_fallback(self):
        self.assertTrue(shell_transfer.delete(SimpleNamespace(GetHandle=lambda: 123), self.source))
        self.operation.SetOwnerWindow.assert_called_once_with(123)
        self.operation.DeleteItem.assert_called_once_with(self.source, None)
        flags = self.operation.SetOperationFlags.call_args.args[0]
        self.assertTrue(flags & self.flags.FOFX_SHOWELEVATIONPROMPT)
        self.assertTrue(flags & self.flags.FOF_ALLOWUNDO)
        self.assertTrue(flags & 0x00080000)  # FOFX_RECYCLEONDELETE
        self.assertTrue(flags & self.flags.FOF_WANTNUKEWARNING)
        self.assertFalse(flags & self.flags.FOF_NOERRORUI)
        self.uninitialize.assert_called_once()

    def test_permanent_delete_does_not_recycle(self):
        self.assertTrue(shell_transfer.delete(None, self.source, permanent=True))
        self.operation.DeleteItem.assert_called_once_with(self.source, None)
        flags = self.operation.SetOperationFlags.call_args.args[0]
        self.assertTrue(flags & self.flags.FOFX_SHOWELEVATIONPROMPT)
        self.assertFalse(flags & (self.flags.FOF_ALLOWUNDO | 0x00080000))
        self.assertFalse(flags & self.flags.FOF_NOERRORUI)

    def test_delete_cancellation_and_failure_release_com(self):
        for error in (None, -2147023673, -2147024891):
            with self.subTest(error=error):
                self.uninitialize.reset_mock()
                self.operation.GetAnyOperationsAborted.return_value = True
                self.operation.PerformOperations.side_effect = (
                    self.pythoncom.com_error(error, "Stopped", None, None) if error else None)
                if error == -2147024891:
                    with self.assertRaises(self.pythoncom.com_error):
                        shell_transfer.delete(None, self.source)
                else:
                    self.assertFalse(shell_transfer.delete(None, self.source))
                self.uninitialize.assert_called_once()

    def test_delete_setup_failure_releases_com(self):
        self.item.side_effect = OSError("missing")
        with self.assertRaises(OSError):
            shell_transfer.delete(None, self.source)
        self.operation.PerformOperations.assert_not_called()
        self.uninitialize.assert_called_once()


@unittest.skipUnless(os.name == "nt", "Windows Shell integration")
class RealShellTransferTests(unittest.TestCase):
    def test_permanent_delete_of_temporary_file_and_folder(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder).resolve()
            for directory in (False, True):
                item = root / ("folder" if directory else "file.txt")
                if directory:
                    item.mkdir()
                    (item / "nested.txt").write_text("temporary data")
                else:
                    item.write_text("temporary data")
                self.assertEqual(item.resolve().parent, root)
                self.assertTrue(shell_transfer.delete(None, str(item), permanent=True))
                self.assertFalse(item.exists())

    def test_file_and_folder_replacements_preserve_copy_move_semantics(self):
        # Only temporary, writable locations: this test never requests elevation.
        for move in (False, True):
            for directory in (False, True):
                with self.subTest(move=move, directory=directory), tempfile.TemporaryDirectory() as folder:
                    root = Path(folder)
                    source = root / "source"
                    target = root / "target"
                    if directory:
                        source.mkdir()
                        target.mkdir()
                        (source / "new.txt").write_text("new")
                        (target / "old.txt").write_text("old")
                    else:
                        source.write_text("new")
                        target.write_text("old")
                    self.assertTrue(shell_transfer.transfer(None, str(source), str(target), move=move, overwrite=True))
                    self.assertEqual(source.exists(), not move)
                    if directory:
                        self.assertEqual((target / "new.txt").read_text(), "new")
                        self.assertFalse((target / "old.txt").exists())
                    else:
                        self.assertEqual(target.read_text(), "new")


class DragTransferTests(unittest.TestCase):
    def test_drop_uses_shared_transfer_and_refreshes_after_cancel(self):
        from common.drag_and_drop import BaseFileSystemDropTarget
        from file_operations import copy_and_paste

        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "source.txt"
            source.touch()
            target = root / "target"
            target.mkdir()
            owner = SimpleNamespace()
            refresh = mock.Mock()
            drop = SimpleNamespace(owner=owner, _resolve_drop_helpers=lambda: (mock.Mock(), refresh))
            with mock.patch.object(copy_and_paste, "_transfer_path", return_value=False) as transfer, \
                 mock.patch.object(copy_and_paste, "_prune_moved_file_previews") as prune:
                BaseFileSystemDropTarget._apply_drop(drop, str(target), [str(source)], True)
            transfer.assert_called_once_with(owner, str(source), str(target / source.name), move=True, overwrite=False)
            prune.assert_called_once_with(owner)
            refresh.assert_called_once()


if __name__ == "__main__":
    unittest.main()
