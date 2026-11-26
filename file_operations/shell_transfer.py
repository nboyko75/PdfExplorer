"""Windows file operations with native progress, errors and UAC prompts."""
import os


def _perform_operations(operation):
    import pythoncom

    try:
        operation.PerformOperations()
    except pythoncom.com_error as exc:
        aborted = operation.GetAnyOperationsAborted()
        if aborted and (exc.hresult & 0xffffffff) in (
                0x800704C7, 0x80004004, 0x80270000):
            return False
        raise
    return not operation.GetAnyOperationsAborted()


def delete(owner, path, permanent=False):
    """Delete a confirmed item, returning False if Windows cancels or skips it."""
    import pythoncom
    from win32com.shell import shell, shellcon

    operation = item = None
    pythoncom.CoInitialize()
    try:
        operation = pythoncom.CoCreateInstance(
            shell.CLSID_FileOperation, None, pythoncom.CLSCTX_INPROC_SERVER,
            shell.IID_IFileOperation)
        get_handle = getattr(owner, "GetHandle", None)
        if callable(get_handle):
            operation.SetOwnerWindow(get_handle())
        flags = (shellcon.FOF_NOCONFIRMATION | shellcon.FOF_NO_CONNECTED_ELEMENTS
                 | shellcon.FOFX_SHOWELEVATIONPROMPT)
        if not permanent:
            # FOFX_RECYCLEONDELETE is absent from older pywin32 constants.
            flags |= (shellcon.FOF_ALLOWUNDO | 0x00080000
                      | shellcon.FOF_WANTNUKEWARNING)
        # Keep native errors and elevation enabled. WANTNUKEWARNING ensures a
        # recycle request cannot silently become a permanent deletion.
        operation.SetOperationFlags(flags)
        item = shell.SHCreateItemFromParsingName(os.path.abspath(path), None, shell.IID_IShellItem)
        operation.DeleteItem(item, None)
        return _perform_operations(operation)
    finally:
        operation = item = None
        pythoncom.CoUninitialize()


def transfer(owner, source, destination, move=False, overwrite=False):
    """Return False when Windows cancels/skips the operation; never retry a move.

    Let the Shell broker elevation before modifying files. Retrying a partially
    completed shutil.move could otherwise copy or delete the wrong data.
    """
    import pythoncom
    from win32com.shell import shell, shellcon

    source = os.path.abspath(source)
    destination = os.path.abspath(destination)
    operation = source_item = folder_item = existing_item = method = None
    pythoncom.CoInitialize()
    try:
        operation = pythoncom.CoCreateInstance(
            shell.CLSID_FileOperation, None, pythoncom.CLSCTX_INPROC_SERVER,
            shell.IID_IFileOperation)
        get_handle = getattr(owner, "GetHandle", None)
        if callable(get_handle):
            operation.SetOwnerWindow(get_handle())
        flags = (shellcon.FOF_NOCONFIRMMKDIR | shellcon.FOF_NO_CONNECTED_ELEMENTS
                 | shellcon.FOF_NOCOPYSECURITYATTRIBS | shellcon.FOF_ALLOWUNDO
                 | shellcon.FOFX_SHOWELEVATIONPROMPT)
        if overwrite:
            flags |= shellcon.FOF_NOCONFIRMATION
        # Keep error UI enabled: Windows offers Retry/Cancel for failures and
        # obtains administrator credentials itself when elevation is required.
        operation.SetOperationFlags(flags)
        source_item = shell.SHCreateItemFromParsingName(source, None, shell.IID_IShellItem)
        folder_item = shell.SHCreateItemFromParsingName(
            os.path.dirname(destination), None, shell.IID_IShellItem)
        if overwrite and os.path.exists(destination) and (
                os.path.isdir(source) or os.path.isdir(destination)):
            # Preserve DocExplorer's confirmed folder-replacement semantics.
            # Ordinary file replacements are handled directly by Copy/MoveItem.
            existing_item = shell.SHCreateItemFromParsingName(destination, None, shell.IID_IShellItem)
            operation.DeleteItem(existing_item, None)
        method = operation.MoveItem if move else operation.CopyItem
        method(source_item, folder_item, os.path.basename(destination), None)
        return _perform_operations(operation)
    finally:
        method = operation = source_item = folder_item = existing_item = None
        pythoncom.CoUninitialize()
