"""Launch executable files and Windows Installer packages with elevation."""
import os
import subprocess

import wx

from file_operations.open_with import selected_file
from localization import tr


EXECUTABLE_EXTENSIONS = frozenset({".exe", ".com", ".bat", ".cmd", ".msi", ".msp"})


def selected_executable(context):
    path = selected_file(context)
    return path if path and os.path.splitext(path)[1].lower() in EXECUTABLE_EXTENSIONS else None


def run(context, event=None):
    path = selected_executable(context)
    if path is None:
        return
    path = os.path.abspath(path)
    extension = os.path.splitext(path)[1].lower()
    try:
        if extension in (".msi", ".msp"):
            # Installer packages need an elevated msiexec, not a package runas verb.
            executable = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "msiexec.exe")
            arguments = subprocess.list2cmdline(["/i" if extension == ".msi" else "/p", path])
            os.startfile(executable, "runas", arguments=arguments, cwd=os.path.dirname(path))
        else:
            os.startfile(path, "runas", cwd=os.path.dirname(path))
    except OSError as exc:
        if getattr(exc, "winerror", None) != 1223:  # Declining UAC is not an error.
            wx.MessageBox(f"{path}\n\n{exc}", tr("context_run_as_administrator"),
                          wx.OK | wx.ICON_ERROR, context.owner)
