"""Deletion cancellation must never trigger a permanent-delete fallback."""
import os
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest import mock

import wx

from controls import filelist


@unittest.skipUnless(os.name == "nt", "Windows deletion integration")
class DeleteOperationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = self.temp.name
        self.paths = [str(Path(self.folder) / name) for name in ("one.txt", "two.txt", "three.txt")]
        for path in self.paths:
            Path(path).write_text("keep")
        self.owner = SimpleNamespace(current_preview_path=self.paths[0])
        self.addCleanup(mock.patch.stopall)
        dialog = mock.patch.object(filelist.wx, "MessageDialog").start()
        self.confirmation = dialog.return_value.ShowModal
        self.confirmation.return_value = wx.ID_YES
        self.native = mock.patch.object(filelist.shell_transfer, "delete", return_value=True).start()
        self.message = mock.patch.object(filelist.wx, "MessageBox").start()
        self.remove = mock.patch.object(filelist, "_remove_tree_item_for_path").start()
        self.refresh = mock.patch.object(filelist, "_refresh_after_fs_change").start()
        self.show_preview = mock.patch.object(filelist.file_preview, "show_file_preview").start()
        self.prune = mock.patch.object(filelist.file_preview, "_prune_deleted_preview_tabs").start()
        mock.patch.object(filelist, "_get_displayed_list_folder", return_value=self.folder).start()
        self.legacy_recycle = mock.patch.object(filelist, "move_to_recycle_bin").start()
        self.legacy_remove = mock.patch.object(filelist.os, "remove").start()
        self.legacy_rmtree = mock.patch.object(filelist.shutil, "rmtree").start()

    def test_both_delete_modes_use_shell_after_confirmation(self):
        for permanent in (False, True):
            filelist.delete_paths(self.owner, [self.paths[0]], permanent=permanent)
            self.native.assert_called_with(self.owner, self.paths[0], permanent=permanent)
        self.assertEqual(self.confirmation.call_count, 2)
        self.assertEqual(self.remove.call_count, 2)
        self.legacy_recycle.assert_not_called()
        self.legacy_remove.assert_not_called()
        self.legacy_rmtree.assert_not_called()

    def test_declining_confirmation_does_not_invoke_shell(self):
        self.confirmation.return_value = wx.ID_NO
        for permanent in (False, True):
            filelist.delete_paths(self.owner, self.paths, permanent=permanent)
        self.native.assert_not_called()
        self.remove.assert_not_called()

    def test_cancelled_elevation_stops_batch_without_fallback(self):
        self.native.return_value = False
        filelist.delete_paths(self.owner, self.paths)
        self.native.assert_called_once_with(self.owner, self.paths[0], permanent=False)
        self.remove.assert_not_called()
        self.show_preview.assert_not_called()
        self.refresh.assert_called_once()
        self.prune.assert_called_once()
        self.message.assert_not_called()
        self.legacy_remove.assert_not_called()
        self.legacy_rmtree.assert_not_called()
        self.assertTrue(all(Path(path).exists() for path in self.paths))

    def test_completed_deletes_are_refreshed_when_later_item_is_cancelled(self):
        self.native.side_effect = [True, False]
        filelist.delete_paths(self.owner, self.paths, permanent=True)
        self.assertEqual(self.native.call_count, 2)
        self.remove.assert_called_once_with(self.owner, self.paths[0])
        self.refresh.assert_called_once()
        self.show_preview.assert_called_once_with(self.owner, None)
        self.message.assert_not_called()

    def test_shell_failure_does_not_fall_back_to_permanent_delete(self):
        self.native.side_effect = OSError("denied")
        filelist.delete_paths(self.owner, [self.paths[0]])
        self.remove.assert_not_called()
        self.legacy_remove.assert_not_called()
        self.legacy_rmtree.assert_not_called()
        self.assertIn("denied", self.message.call_args.args[0])
        self.assertTrue(Path(self.paths[0]).exists())


if __name__ == "__main__":
    unittest.main()
