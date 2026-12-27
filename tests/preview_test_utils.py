"""Pump native completion callbacks while waiting for preview workers in GUI tests."""
import time
import wx


def wait_for_preview(*owners):
    deadline = time.monotonic() + 10
    while time.monotonic() < deadline:
        loaders = [getattr(owner, "preview_loader", None) for owner in owners]
        running = any(loader is not None and loader.running for loader in loaders)
        wx.GetApp().ProcessPendingEvents()
        if not running and not any(loader is not None and loader.running for loader in loaders):
            return
        time.sleep(0.005)
    raise AssertionError("Preview worker did not finish")
