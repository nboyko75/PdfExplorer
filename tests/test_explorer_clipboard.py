"""Clipboard regression tests, runnable without Windows or wxPython."""
import importlib.util
from pathlib import Path
import sys
import tempfile
import types
import unittest
from unittest import mock


def load_module():
    spec = importlib.util.spec_from_file_location(
        'clipboard_under_test', Path(__file__).resolve().parents[1] / 'file_operations/copy_and_paste.py')
    module = importlib.util.module_from_spec(spec)
    constants = types.SimpleNamespace(CLIPBOARD_MODE_COPY='copy', CLIPBOARD_MODE_CUT='cut', _OVERWRITE_DECISION=None)
    with mock.patch.dict(sys.modules, {'wx': mock.MagicMock(),
                                      'localization': types.SimpleNamespace(tr=lambda x: x),
                                      'common.consts': constants}):
        spec.loader.exec_module(module)
    return module


class ExplorerClipboardTests(unittest.TestCase):
    def setUp(self):
        self.module = load_module()
        self.owner = types.SimpleNamespace(file_clipboard_paths=['old'], file_clipboard_mode='cut')

    def test_external_copy_replaces_cached_cut(self):
        with mock.patch.object(self.module, '_read_native_clipboard', return_value=(['new'], 'copy')):
            self.assertEqual(self.module._sync_clipboard(self.owner), (['new'], 'copy'))

    def test_non_file_clipboard_clears_old_paths(self):
        with mock.patch.object(self.module, '_read_native_clipboard', return_value=([], None)):
            self.assertEqual(self.module._sync_clipboard(self.owner), ([], None))
            self.assertEqual(self.owner.file_clipboard_paths, [])

    def test_busy_clipboard_does_not_paste_cached_files(self):
        with mock.patch.object(self.module, '_read_native_clipboard', return_value=None):
            self.assertEqual(self.module._sync_clipboard(self.owner), ([], None))

    def test_internal_cut_preserved_until_clipboard_replaced(self):
        self.owner._file_clipboard_written_paths = ['old']
        self.owner._file_clipboard_written_mode = 'cut'
        self.owner._file_clipboard_sequence = 10
        with mock.patch.object(self.module, '_read_native_clipboard', return_value=(['old'], 'copy')), \
             mock.patch.object(self.module, '_clipboard_sequence_number', return_value=10):
            self.assertEqual(self.module._sync_clipboard(self.owner)[1], 'cut')
        with mock.patch.object(self.module, '_read_native_clipboard', return_value=(['old'], 'copy')), \
             mock.patch.object(self.module, '_clipboard_sequence_number', return_value=11):
            self.assertEqual(self.module._sync_clipboard(self.owner)[1], 'copy')

    def test_explorer_copy_pastes_files_and_folders_without_moving_source(self):
        with tempfile.TemporaryDirectory() as root:
            root = Path(root)
            source = root / 'source'; source.mkdir()
            file = source / 'файл.txt'; file.write_text('data')
            folder = source / 'folder'; folder.mkdir()
            (folder / 'nested.txt').write_text('nested')
            target = root / 'target'; target.mkdir()
            with mock.patch.object(self.module, '_read_native_clipboard', return_value=([str(file), str(folder)], 'copy')):
                self.module.paste_into_path(self.owner, str(target), refresh_callback=mock.Mock(), update_toolbar_callback=mock.Mock())
            self.assertEqual((target / file.name).read_text(), 'data')
            self.assertEqual((target / 'folder/nested.txt').read_text(), 'nested')
            self.assertTrue(file.exists())
            self.assertTrue(folder.exists())

    def test_cut_and_copy_between_tabs(self):
        for mode in ('cut', 'copy'):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as root:
                root = Path(root)
                source = root / 'source'
                source.mkdir()
                file = source / 'file.txt'
                file.write_text('data')
                folder = source / 'folder'
                folder.mkdir()
                (folder / 'nested.txt').write_text('nested')
                target = root / 'target'
                target.mkdir()
                host = types.SimpleNamespace()
                first = types.SimpleNamespace(host=host)
                second = types.SimpleNamespace(host=host)
                paths = [str(file), str(folder)]
                refresh = mock.Mock()
                with mock.patch.object(self.module, '_write_native_clipboard', return_value=True), \
                     mock.patch.object(self.module, '_clipboard_sequence_number', return_value=10), \
                     mock.patch.object(self.module, '_read_native_clipboard', return_value=(paths, 'copy')):
                    self.module._set_clipboard(first, paths, mode, mock.Mock())
                    self.module.paste_into_path(second, str(target),
                                                refresh_callback=refresh,
                                                update_toolbar_callback=mock.Mock())
                self.assertEqual((target / 'file.txt').read_text(), 'data')
                self.assertEqual((target / 'folder/nested.txt').read_text(), 'nested')
                self.assertEqual(file.exists(), mode == 'copy')
                self.assertEqual(folder.exists(), mode == 'copy')
                if mode == 'cut':
                    self.assertIn(str(source), refresh.call_args.kwargs['affected_dirs'])

    def test_copy_paste_in_same_folder_creates_numbered_copies(self):
        with tempfile.TemporaryDirectory() as root:
            root = Path(root)
            source = root / 'report.xlsx'
            source.write_bytes(b'original workbook')
            existing = root / 'report - Copy.xlsx'
            existing.write_bytes(b'existing copy')
            confirm, refresh = mock.Mock(), mock.Mock()
            with mock.patch.object(self.module, '_read_native_clipboard', return_value=([str(source)], 'copy')):
                for _ in range(2):
                    self.module.paste_into_path(self.owner, str(root), refresh_callback=refresh,
                                                update_toolbar_callback=mock.Mock(),
                                                confirm_overwrite_callback=confirm)
            self.assertEqual(source.read_bytes(), b'original workbook')
            self.assertEqual(existing.read_bytes(), b'existing copy')
            for number in (2, 3):
                self.assertEqual((root / f'report - Copy ({number}).xlsx').read_bytes(), b'original workbook')
            confirm.assert_not_called()
            self.assertEqual(refresh.call_count, 2)

    def test_cut_paste_in_same_folder_leaves_file_in_place(self):
        with tempfile.TemporaryDirectory() as root:
            root = Path(root)
            source = root / 'report.txt'
            source.write_text('original')
            confirm = mock.Mock()
            with mock.patch.object(self.module, '_read_native_clipboard', return_value=([str(source)], 'cut')):
                self.module.paste_into_path(self.owner, str(root), refresh_callback=mock.Mock(),
                                            update_toolbar_callback=mock.Mock(),
                                            confirm_overwrite_callback=confirm)
            self.assertEqual(list(root.iterdir()), [source])
            self.assertEqual(source.read_text(), 'original')
            confirm.assert_not_called()

    def test_external_copy_same_paths_replaces_cut_from_other_tab(self):
        host = types.SimpleNamespace()
        first = types.SimpleNamespace(host=host)
        second = types.SimpleNamespace(host=host)
        with mock.patch.object(self.module, '_write_native_clipboard', return_value=True), \
             mock.patch.object(self.module, '_clipboard_sequence_number', return_value=10):
            self.module._set_clipboard(first, ['file.txt'], 'cut', mock.Mock())
        with mock.patch.object(self.module, '_clipboard_sequence_number', return_value=11), \
             mock.patch.object(self.module, '_read_native_clipboard', return_value=(['file.txt'], 'copy')):
            self.assertEqual(self.module._sync_clipboard(second)[1], 'copy')

    def test_windows_hdrop_and_drop_effect(self):
        native = mock.Mock()
        native.IsClipboardFormatAvailable.return_value = True
        native.RegisterClipboardFormat.return_value = 123
        native.GetClipboardData.side_effect = lambda fmt: ('C:/file.txt',) if fmt == 15 else b'\x02\x00\x00\x00'
        with mock.patch.dict(sys.modules, {'win32clipboard': native}), mock.patch.object(self.module.os, 'name', 'nt'):
            paths, mode = self.module._read_native_clipboard()
        self.assertEqual(len(paths), 1)
        self.assertEqual(mode, 'cut')
        native.CloseClipboard.assert_called_once()

    def test_cancelled_elevation_preserves_pending_cut_paths_and_refreshes(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            target = root / 'target'
            target.mkdir()
            paths = []
            for name in ('completed.txt', 'cancelled.txt', 'pending.txt'):
                path = root / name
                path.write_text(name)
                paths.append(str(path))

            def transfer(owner, source, destination, **kwargs):
                if source == paths[0]:
                    Path(source).rename(destination)
                    return True
                return False

            refresh = mock.Mock()
            with mock.patch.object(self.module, '_read_native_clipboard', return_value=(paths, 'cut')), \
                 mock.patch.object(self.module, '_transfer_path', side_effect=transfer) as launch, \
                 mock.patch.object(self.module, '_prune_moved_file_previews') as prune:
                self.module.paste_into_path(self.owner, str(target), refresh_callback=refresh,
                                            update_toolbar_callback=mock.Mock())
            self.assertEqual(launch.call_count, 2)
            self.assertEqual(self.owner.file_clipboard_paths, paths[1:])
            self.assertEqual(self.owner.file_clipboard_mode, 'cut')
            self.assertTrue((target / 'completed.txt').exists())
            self.assertTrue(Path(paths[1]).exists())
            self.assertTrue(Path(paths[2]).exists())
            refresh.assert_called_once()
            prune.assert_called_once_with(self.owner)
            self.module.wx.MessageBox.assert_not_called()

    def test_cancelled_copy_stops_without_retry_or_error_dialog(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            target = root / 'target'
            target.mkdir()
            paths = [str(root / 'one.txt'), str(root / 'two.txt')]
            for path in paths:
                Path(path).touch()
            with mock.patch.object(self.module, '_read_native_clipboard', return_value=(paths, 'copy')), \
                 mock.patch.object(self.module, '_transfer_path', return_value=False) as launch:
                self.module.paste_into_path(self.owner, str(target), refresh_callback=mock.Mock(),
                                            update_toolbar_callback=mock.Mock())
            launch.assert_called_once()
            self.assertTrue(all(Path(path).exists() for path in paths))
            self.module.wx.MessageBox.assert_not_called()

    def test_transfer_rejects_same_path_and_recursive_folder_replacement(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            child = root / 'child'
            child.mkdir()
            file = child / 'file.txt'
            file.write_text('keep')
            for source, destination in ((child, child), (child, child / 'nested'), (file, root)):
                with self.subTest(source=source, destination=destination):
                    with self.assertRaises((self.module.shutil.Error, OSError)):
                        self.module._transfer_path(self.owner, str(source), str(destination), overwrite=True)
            self.assertEqual(file.read_text(), 'keep')


if __name__ == '__main__':
    unittest.main()
