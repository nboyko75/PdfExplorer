"""Elevation dispatch and visibility in the native file menus."""
import importlib
import os
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import wx

from file_operations import run_as_administrator as admin
from localization import available_locales, load_locale, tr


class RunAsAdministratorTests(unittest.TestCase):
    def context(self, paths, source="list", target=None):
        return SimpleNamespace(owner=None, source=source, selected_paths=paths, target_path=target)

    def test_selection_and_supported_extensions(self):
        with tempfile.TemporaryDirectory() as folder:
            for extension in (".EXE", ".com", ".bat", ".cmd", ".msi", ".msp", ".txt", ".pdf"):
                path = Path(folder) / ("file" + extension)
                path.touch()
                expected = str(path) if extension.lower() in admin.EXECUTABLE_EXTENSIONS else None
                for source in ("list", "main", "tree"):
                    with self.subTest(extension=extension, source=source):
                        self.assertEqual(admin.selected_executable(self.context([str(path)], source)), expected)
            executable = str(Path(folder) / "file.EXE")
            self.assertEqual(admin.selected_executable(self.context([], "tree", executable)), executable)
            directory = Path(folder) / "directory.exe"
            directory.mkdir()
            for paths in ([], [None], [executable, executable], [str(directory)], [folder + "/missing.exe"]):
                with mock.patch.object(admin.os, "startfile") as launch:
                    admin.run(self.context(paths))
                    launch.assert_not_called()

    def test_elevated_launch_and_installer_arguments(self):
        with tempfile.TemporaryDirectory() as folder:
            for extension in (".exe", ".com", ".cmd", ".bat", ".msi", ".msp"):
                path = Path(folder) / ("інсталятор with spaces" + extension)
                path.touch()
                with self.subTest(extension=extension), mock.patch.object(admin.os, "startfile") as launch:
                    admin.run(self.context([str(path)]))
                    if extension in (".msi", ".msp"):
                        switch = "/i" if extension == ".msi" else "/p"
                        executable = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "msiexec.exe")
                        launch.assert_called_once_with(executable, "runas", arguments=f'{switch} "{path}"', cwd=folder)
                    else:
                        launch.assert_called_once_with(str(path), "runas", cwd=folder)

    def test_uac_cancellation_and_failure(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "app.exe"
            path.touch()
            for code in (1223, 5):
                error = OSError("launch failed")
                error.winerror = code
                with mock.patch.object(admin.os, "startfile", side_effect=error), \
                     mock.patch.object(admin.wx, "MessageBox") as message:
                    admin.run(self.context([str(path)]))
                    if code == 1223:
                        message.assert_not_called()
                    else:
                        self.assertIn(str(path), message.call_args.args[0])
                        self.assertIn("launch failed", message.call_args.args[0])


class AdministratorMenuTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = wx.App.Get() or wx.App(False)

    def test_menus_visibility_dispatch_and_language_refresh(self):
        import main
        from common import menu_utils, window_tools
        from controls import filelist

        with tempfile.TemporaryDirectory() as folder:
            settings = Path(folder) / "settings.json"
            settings.write_text('{"preview_enabled": false, "ui_locale": "en"}')
            executable = Path(folder) / "app.exe"
            executable.touch()
            document = Path(folder) / "document.txt"
            document.touch()
            with mock.patch.object(window_tools, "_get_settings_file_path", return_value=str(settings)), \
                 mock.patch.object(menu_utils.open_with, "applications", return_value=[]):
                frame = main.FileExplorer(initial_path=folder)
                try:
                    owner = frame.active_workspace
                    # Repeat transitions to verify removal and reinsertion without duplicates.
                    for paths in ([str(executable)], [str(document)], [], [str(executable), str(document)], [str(executable)], []):
                        visible = paths == [str(executable)]
                        with mock.patch.object(filelist, "get_selected_list_paths", return_value=paths):
                            owner._update_main_menu_state()
                            items = owner.file_menu.GetMenuItems()
                            self.assertEqual(sum(item.GetItemLabel() == tr("context_run_as_administrator") for item in items), int(visible))
                            if visible:
                                self.assertEqual(items[1], owner.file_run_as_administrator_item)
                                with mock.patch.object(admin.os, "startfile") as launch:
                                    owner.ProcessEvent(wx.CommandEvent(wx.EVT_MENU.typeId, items[1].GetId()))
                                    launch.assert_called_once_with(str(executable), "runas", cwd=folder)
                        for source in ("list", "tree"):
                            context = menu_utils.FileCommandContext(owner, source, folder, paths)
                            menu = menu_utils.build_file_operations_menu(context)
                            try:
                                items = menu.GetMenuItems()
                                self.assertEqual(sum(item.GetItemLabel() == tr("context_run_as_administrator") for item in items), int(visible))
                                if visible:
                                    self.assertEqual(items[0].GetItemLabel(), tr("context_open"))
                                    self.assertEqual(items[1].GetItemLabel(), tr("context_run_as_administrator"))
                                    with mock.patch.object(admin.os, "startfile") as launch:
                                        owner.ProcessEvent(wx.CommandEvent(wx.EVT_MENU.typeId, items[1].GetId()))
                                        launch.assert_called_once_with(str(executable), "runas", cwd=folder)
                            finally:
                                menu.Destroy()
                    with mock.patch.object(filelist, "get_selected_list_paths", return_value=[str(executable)]):
                        owner._update_main_menu_state()
                        for locale in available_locales():
                            values = importlib.import_module("localization.localization_" + locale).TRANSLATIONS
                            self.assertTrue(values["context_run_as_administrator"].strip())
                            load_locale(locale)
                            owner.refresh_locale()
                            self.assertEqual(owner.file_run_as_administrator_item.GetItemLabel(), values["context_run_as_administrator"])
                finally:
                    load_locale("en")
                    frame.Destroy()


if __name__ == "__main__":
    unittest.main()
