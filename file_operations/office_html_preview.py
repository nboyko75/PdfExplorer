"""Render Word and Excel documents to cached HTML using Microsoft Office COM."""

import hashlib
import logging
import os
import re
import shutil
import sys
import tempfile
import time

from file_operations.office_session import preview_document, save_word_html

try:
    import pythoncom
    import win32com.client as win32_client
except ImportError:  # pragma: no cover - optional outside Windows
    pythoncom = None
    win32_client = None


from common.consts import _CACHE_ROOT
from file_operations.document_types import WORD_EXTENSIONS, EXCEL_EXTENSIONS, HTML_OFFICE_EXTENSIONS

logger = logging.getLogger(__name__)


def is_html_office_document(path):
    return bool(path) and os.path.splitext(path)[1].lower() in HTML_OFFICE_EXTENSIONS


def source_signature(path):
    """Identify saved Office content even when file metadata is preserved."""
    stat = os.stat(path)
    digest = hashlib.sha256()
    with open(path, "rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return stat.st_size, stat.st_mtime_ns, digest.hexdigest()


def _cache_directory(path):
    size, mtime_ns, content_digest = source_signature(path)
    identity = "|".join(
        (
            os.path.normcase(os.path.abspath(path)),
            str(size),
            str(mtime_ns),
            content_digest,
        )
    )
    if os.path.splitext(path)[1].lower() in EXCEL_EXTENSIONS:
        identity += "|excel-hidden-columns-v1"
    digest = hashlib.sha256(identity.encode("utf-8", errors="surrogatepass")).hexdigest()
    return os.path.join(_CACHE_ROOT, digest)


def _require_office_com():
    if sys.platform != "win32":
        raise RuntimeError("Microsoft Office HTML preview is supported on Windows only.")
    if pythoncom is None or win32_client is None:
        raise RuntimeError("Microsoft Office automation requires the pywin32 package.")


def _export_word_to_html(source_path, html_path):
    with preview_document(win32_client, pythoncom, "Word", source_path) as document:
        save_word_html(document, html_path)


def _export_excel_to_html(source_path, html_path):
    with preview_document(win32_client, pythoncom, "Excel", source_path) as document:
        document.SaveAs(
            Filename=os.path.abspath(html_path),
            FileFormat=44,  # xlHtml
            ReadOnlyRecommended=False,
            CreateBackup=False,
            AddToMru=False,
        )
    _fix_excel_hidden_columns(os.path.dirname(os.path.abspath(html_path)))


def _fix_excel_hidden_columns(directory):
    """Make Excel's hidden COL declarations work in Chromium/WebView2."""
    def fix_style(match):
        # display:none on COL does not hide its cells in Chromium. Collapsing
        # the column also handles COL spans and cells spanning hidden columns.
        style = re.sub(rb'(^|;)(\s*)display\s*:\s*none(\s*(?:!important\s*)?)(?=;|$)',
                       rb'\1\2visibility:collapse\3', match[3], flags=re.I)
        return match[1] + match[2] + style + match[2]

    # Excel exports worksheet frames into a companion resource directory.
    for root, _, names in os.walk(directory):
        for name in names:
            if os.path.splitext(name)[1].lower() not in {'.htm', '.html'}:
                continue
            path = os.path.join(root, name)
            with open(path, 'rb') as handle:
                original = handle.read()
            repaired = re.sub(rb'(<col\b[^>]*?\bstyle\s*=\s*)([\'\"])(.*?)\2',
                              fix_style, original, flags=re.I | re.S)
            if repaired != original:
                # Byte edits preserve the encoding chosen by Excel.
                with open(path, 'wb') as handle:
                    handle.write(repaired)


def render_to_html(path):
    """Return a cached HTML rendering of a Word or Excel document."""
    if not os.path.isfile(path):
        raise FileNotFoundError(path)
    if not is_html_office_document(path):
        raise RuntimeError("Only Word and Excel documents can be rendered to HTML.")
    _require_office_com()

    cache_dir = _cache_directory(path)
    html_path = os.path.join(cache_dir, "document.html")
    if os.path.isfile(html_path) and os.path.getsize(html_path) > 0:
        return html_path

    os.makedirs(_CACHE_ROOT, exist_ok=True)
    work_dir = cache_dir + ".rendering"
    shutil.rmtree(work_dir, ignore_errors=True)
    os.makedirs(work_dir, exist_ok=True)
    work_html = os.path.join(work_dir, "document.html")

    try:
        extension = os.path.splitext(path)[1].lower()
        if extension in WORD_EXTENSIONS:
            _export_word_to_html(path, work_html)
        else:
            _export_excel_to_html(path, work_html)

        if not os.path.isfile(work_html) or os.path.getsize(work_html) <= 0:
            raise RuntimeError("Microsoft Office did not create the HTML preview.")

        shutil.rmtree(cache_dir, ignore_errors=True)
        os.replace(work_dir, cache_dir)
        return html_path
    except Exception:
        shutil.rmtree(work_dir, ignore_errors=True)
        raise


def remove_stale_cache(max_age_days=14):
    """Best-effort cleanup of old HTML previews and their resource folders."""
    if not os.path.isdir(_CACHE_ROOT):
        return
    cutoff = time.time() - max(1, int(max_age_days)) * 86400
    for name in os.listdir(_CACHE_ROOT):
        path = os.path.join(_CACHE_ROOT, name)
        try:
            if os.path.getmtime(path) < cutoff:
                shutil.rmtree(path, ignore_errors=True)
        except OSError:
            pass
