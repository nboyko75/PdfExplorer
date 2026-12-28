"""Local content matching and cell-level Excel merge via owned COM sessions."""
from contextlib import contextmanager
from collections import Counter
from bisect import bisect_right
from dataclasses import dataclass, field
from dataclasses import replace
import gc
import hashlib
import locale
import math
import os
import re
import shutil
import tempfile
import zipfile
import posixpath
import xml.etree.ElementTree as ET
from file_operations.merge_structure import align_grids, added_axes

EXTENSIONS = {'.xlsx', '.xlsm', '.xls', '.xlsb'}
MAX_CELLS = 200000


class MergeError(Exception):
    def __init__(self, key, **params):
        self.key, self.params = key, params
        super().__init__(key)


class CellSaveErrors(Exception):
    """Cell edits rejected on the temporary copy; the original is untouched."""

    def __init__(self, errors):
        self.errors = errors  # (sheet, row, column, exception)
        super().__init__('Some cells could not be saved')


def is_excel(path):
    return bool(path and os.path.isfile(path) and os.path.splitext(path)[1].lower() in EXTENSIONS
                and not os.path.basename(path).startswith('~$'))


def fingerprint(path):
    digest = hashlib.sha256()
    with open(path, 'rb') as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(chunk)
    return digest.hexdigest()


def merge_backup_path(path):
    stem, extension = os.path.splitext(path)
    backup, number = stem + '.merge-backup' + extension, 1
    while os.path.exists(backup):
        backup = f'{stem}.merge-backup.{number}{extension}'
        number += 1
    return backup


def is_merge_backup(path):
    stem = os.path.splitext(os.path.basename(path))[0]
    return bool(re.search(r'\.merge-backup(?:\.\d+)?$', stem, re.IGNORECASE))


def get_system_decimal_separator():
    try:
        import ctypes
        kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
        buffer = ctypes.create_unicode_buffer(16)
        result = kernel32.GetLocaleInfoEx(None, 0x0000000E, buffer, len(buffer))
        if result != 0:
            value = buffer.value.strip()
            if value:
                return value
    except Exception:
        pass
    try:
        value = locale.localeconv().get('decimal_point')
        if value:
            return str(value)
    except Exception:
        pass
    return '.'


def format_system_number(value):
    if value is None or isinstance(value, bool):
        return str(value)
    separator = get_system_decimal_separator()
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return value
        if '.' in text and re.fullmatch(r'[+-]?(?:\d+\.\d*|\.\d+)(?:[eE][+-]?\d+)?', text):
            return text.replace('.', separator)
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float):
            if not math.isfinite(value):
                return str(value)
            text = str(value)
            if '.' in text:
                return text.replace('.', separator)
            return text
        return str(value)
    return str(value)


def coerce_numeric_string(value):
    if not isinstance(value, str):
        return value
    text = value.strip()
    if not text or text.startswith('='):
        return value
    if re.fullmatch(r'[+-]?(?:\d+\.\d*|\.\d+)(?:[eE][+-]?\d+)?', text):
        if re.fullmatch(r'[+-]?0+\d+', text):
            return value
        number = float(text)
        return int(number) if number.is_integer() else number
    return value


@dataclass(frozen=True)
class Cell:
    value: object = None
    formula: bool = False
    display_text: object = field(default=None, compare=False)
    result: object = field(default=None, compare=False)

    @property
    def key(self):
        # Excel numbers are equivalent regardless of int/float representation.
        kind = 'formula' if self.formula else ('bool' if isinstance(self.value, bool)
               else 'number' if isinstance(self.value, (int, float)) else type(self.value).__name__)
        return kind, self.value


EMPTY = Cell()


def is_blank_value(value):
    return value is None or (isinstance(value, str) and not value.strip())


def is_empty_display(cell):
    if is_blank_value(cell.value) or (isinstance(cell.display_text, str) and not cell.display_text.strip()):
        return True
    return (cell.formula and cell.display_text is None
            and is_blank_value(cell.result))


def source_key(path):
    """One identity for a workbook in the file list and its merge choices."""
    return os.path.normcase(os.path.abspath(path))


@dataclass
class Sheet:
    cells: dict = field(default_factory=dict)
    rows: int = 1
    cols: int = 1
    hidden_rows: set = field(default_factory=set)
    hidden_cols: set = field(default_factory=set)
    styles: dict = field(default_factory=dict)
    row_heights: dict = field(default_factory=dict)
    col_widths: dict = field(default_factory=dict)
    styles_loaded: bool = False


@dataclass
class Book:
    path: str
    digest: str
    sheets: dict
    original: object = None


@dataclass
class Conflict:
    sheet: str
    row: int
    col: int
    values: list
    sources: list
    selected: object = None
    selected_source: object = None


def populated_rows(sheet):
    """Rows with actual content in visible columns; zero, False and formulas count."""
    return {row for (row, col), cell in sheet.cells.items()
            if row not in sheet.hidden_rows and col not in sheet.hidden_cols
            and not is_blank_value(cell.value)}


def conflicts_for(base, others, add_structure=False, include_deletions=False):
    conflicts = []
    for name, sheet in base.sheets.items():
        related = [book for book in others if name in book.sheets]
        original_rows = populated_rows(sheet)
        related_rows = {id(book): populated_rows(book.sheets[name]) for book in related}
        deletion_positions = {}
        if include_deletions:
            for book in related:
                other = book.sheets[name]
                if sheet.rows and other.rows and (sheet.rows, sheet.cols) != (other.rows, other.cols):
                    grids = [{pos: cell.key for pos, cell in model.cells.items() if not is_empty_display(cell)}
                             for model in (sheet, other)]
                    axes = [(list(range(1, model.rows + 1)), list(range(1, model.cols + 1)))
                            for model in (sheet, other)]
                    maps, _ = align_grids(grids, axes)
                    reverse_rows = {v: k for k, v in maps[1][0].items()}
                    reverse_cols = {v: k for k, v in maps[1][1].items()}
                    deletion_positions[id(book)] = (
                        {r: reverse_rows.get(v) for r, v in maps[0][0].items()},
                        {c: reverse_cols.get(v) for c, v in maps[0][1].items()})
        positions = set(sheet.cells)
        for book in related:
            positions.update(book.sheets[name].cells)
        for row, col in sorted(positions):
            if ((not add_structure and row not in original_rows)
                    or row in sheet.hidden_rows or col in sheet.hidden_cols):
                continue
            original = sheet.cells.get((row, col), EMPTY)
            values, sources = [original], [[source_key((base.original or base).path)]]
            for book in related:
                source_row, source_col = row, col
                if id(book) in deletion_positions:
                    rm, cm = deletion_positions[id(book)]
                    source_row, source_col = rm.get(row), cm.get(col)
                if (source_row in book.sheets[name].hidden_rows or source_col in book.sheets[name].hidden_cols
                        or (not include_deletions and source_row not in related_rows[id(book)])):
                    continue
                value = book.sheets[name].cells.get((source_row, source_col), EMPTY)
                if is_empty_display(value) and not (include_deletions and not is_empty_display(original)):
                    continue  # Only the original (first choice) may be empty.
                index = next((i for i, item in enumerate(values) if item.key == value.key), None)
                if index is None:
                    values.append(value)
                    sources.append([source_key(book.path)])
                else:
                    sources[index].append(source_key(book.path))
            if len(values) > 1:
                conflicts.append(Conflict(name, row, col, values, sources,
                                          next((i for i in range(1, len(values)) if len(sources[i]) == 1), 1)))
    return conflicts


def format_conflict_values(app, base, conflicts):
    """Display numeric choices using the destination cell's Excel format."""
    if not conflicts:
        return
    document = open_book(app, base.path)
    sheet = cell = None
    try:
        for conflict in conflicts:
            sheet = document.Worksheets(conflict.sheet)
            cell = sheet.Cells(conflict.row, conflict.col)
            number_format = cell.NumberFormat
            values = []
            for value in conflict.values:
                number = value.result if value.formula else value.value
                if isinstance(number, (int, float)) and not isinstance(number, bool):
                    value = replace(value, display_text=str(
                        app.WorksheetFunction.Text(number, number_format)))
                values.append(value)
            conflict.values = values
    finally:
        sheet = cell = None
        document.Close(False)


def prepare_structure(base, others, folder):
    """Create a review copy with inserted axes; the source files stay untouched."""
    aligned = [replace(book, sheets=dict(book.sheets)) for book in others]
    plans = {}
    for name, sheet in base.sheets.items():
        related = [(index, book.sheets[name]) for index, book in enumerate(others)
                   if name in book.sheets]
        if not related:
            continue
        models = [sheet] + [model for _, model in related]
        axes, grids = [], []
        for model in models:
            rows = list(range(1, max([model.rows] + [r for r, c in model.cells]) + 1))
            cols = list(range(1, max([model.cols] + [c for r, c in model.cells]) + 1))
            # Match visible axes on both sides. Keeping hidden destination
            # axes in the match shifts source headers into those hidden slots.
            rows = [r for r in rows if r not in model.hidden_rows]
            cols = [c for c in cols if c not in model.hidden_cols]
            axes.append((rows, cols))
            row_set, col_set = set(rows), set(cols)
            grids.append({pos: cell.key for pos, cell in model.cells.items()
                          if pos[0] in row_set and pos[1] in col_set
                          and not is_empty_display(cell)})
        maps, (rows, cols) = align_grids(grids, axes)
        # Put the original hidden axes back into the union without importing
        # hidden source axes. These slots stay in the destination workbook.
        counts = [rows, cols]
        for dimension, hidden in enumerate((sheet.hidden_rows, sheet.hidden_cols)):
            limit = max([sheet.rows if dimension == 0 else sheet.cols]
                        + [pos[dimension] for pos in sheet.cells])
            original_map = maps[0][dimension]
            hidden = {n for n in hidden if 1 <= n <= limit}
            insertions, previous = [], 0
            for number in sorted(set(original_map) | hidden):
                if number in hidden:
                    insertions.append((number, previous + 1))
                else:
                    previous = original_map[number]
            boundaries = [position for _, position in insertions]
            for mapping in maps:
                axis = mapping[dimension]
                for source, target in axis.items():
                    axis[source] = target + bisect_right(boundaries, target)
            for offset, (number, position) in enumerate(insertions):
                original_map[number] = position + offset
            counts[dimension] += len(insertions)
        rows, cols = counts
        added_rows, added_cols = added_axes(maps[0][0], rows), added_axes(maps[0][1], cols)
        if added_rows or added_cols:
            if rows * cols > MAX_CELLS:
                raise MergeError('merge_too_large', path=base.path, count=MAX_CELLS)
            plans[name] = added_rows, added_cols
        for (index, model), (rm, cm) in zip(related, maps[1:]):
            aligned[index].sheets[name] = replace(model,
                cells={(rm[r], cm[c]): cell for (r, c), cell in model.cells.items()
                       if r in rm and c in cm}, rows=rows, cols=cols,
                hidden_rows=set(), hidden_cols=set())
    if not plans:
        return base, aligned
    os.makedirs(folder, exist_ok=True)
    fd, path = tempfile.mkstemp(prefix='structure_', suffix=os.path.splitext(base.path)[1], dir=folder)
    os.close(fd)
    try:
        if fingerprint(base.path) != base.digest:
            raise MergeError('merge_changed', path=base.path)
        shutil.copy2(base.path, path)
        with excel_app() as app:
            document = open_book(app, path, readonly=False)
            try:
                if document.ReadOnly:
                    raise MergeError('merge_readonly')
                for name, (rows, cols) in plans.items():
                    sheet = document.Worksheets(name)
                    if sheet.ProtectContents:
                        raise MergeError('merge_protected', sheet=name)
                    for row in rows:
                        sheet.Rows(row).Insert()
                        sheet.Rows(row).Hidden = False
                    for col in cols:
                        sheet.Columns(col).Insert()
                        sheet.Columns(col).Hidden = False
                document.Save()
            finally:
                sheet = None
                document.Close(False)
                document = None
            prepared = read_book(app, path, load_first_style=False)
        # Newly inserted empty rows must remain visible to the conflict picker.
        for name, (rows, cols) in plans.items():
            model = prepared.sheets[name]
            model.hidden_rows.difference_update(rows)
            model.rows = max([model.rows] + rows)
            model.cols = max([model.cols] + cols)
        prepared.original = base
        return prepared, aligned
    except Exception:
        os.remove(path)
        raise


def similarity(base, other):
    """Content cosine similarity plus same-position agreement; filenames are not evidence."""
    common = set(base.sheets) & set(other.sheets)
    if not common:
        return 0.0
    common_rows = {name: populated_rows(base.sheets[name]) & populated_rows(other.sheets[name])
                   for name in common}
    def tokens(book):
        result = Counter()
        for name in common:
            hidden = base.sheets[name].hidden_rows | other.sheets[name].hidden_rows
            hidden_cols = base.sheets[name].hidden_cols | other.sheets[name].hidden_cols
            for (row, col), cell in book.sheets[name].cells.items():
                if row not in common_rows[name] or row in hidden or col in hidden_cols:
                    continue
                result.update(re.findall(r'\w+', str(cell.value).casefold()))
        return result
    a, b = tokens(base), tokens(other)
    denom = math.sqrt(sum(v*v for v in a.values()) * sum(v*v for v in b.values()))
    cosine = sum(v*b[k] for k, v in a.items()) / denom if denom else 0
    matches = count = 0
    for name in common:
        left, right = base.sheets[name].cells, other.sheets[name].cells
        hidden_rows = base.sheets[name].hidden_rows | other.sheets[name].hidden_rows
        hidden_cols = base.sheets[name].hidden_cols | other.sheets[name].hidden_cols
        for pos in set(left) | set(right):
            if pos[0] not in common_rows[name] or pos[0] in hidden_rows or pos[1] in hidden_cols:
                continue
            count += 1
            matches += pos in left and pos in right and left[pos].key == right[pos].key
    return .65*cosine + .35*(matches/count if count else 0)


@contextmanager
def excel_app():
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    app = None
    try:
        app = win32com.client.DispatchEx('Excel.Application')
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AskToUpdateLinks = False
        app.AutomationSecurity = 3  # Never execute workbook macros.
        app.UseSystemSeparators = True
        yield app
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()


def open_book(app, path, readonly=True):
    return app.Workbooks.Open(Filename=os.path.abspath(path), UpdateLinks=0, ReadOnly=readonly,
                              Password='', WriteResPassword='', IgnoreReadOnlyRecommended=True,
                              AddToMru=False, Notify=False)


def style_value(obj, name, default):
    """Excel may return Null or reject an unsupported formatting property."""
    try:
        value = getattr(obj, name)
    except Exception:
        return default
    return default if value is None else value


def style_number(value, default, converter=int):
    try:
        return converter(value)
    except (TypeError, ValueError, OverflowError):
        return default


def excel_rgb(value, default=(0, 0, 0)):
    """Excel OLE RGB colors store the red channel in the low byte."""
    value = style_number(value, -1)
    if value < 0:
        return default
    return value & 255, (value >> 8) & 255, (value >> 16) & 255


def read_cell_style(cell):
    # DisplayFormat includes effective conditional formatting. Fall back per property.
    base_font = style_value(cell, 'Font', None)
    base_interior = style_value(cell, 'Interior', None)
    appearance = style_value(cell, 'DisplayFormat', None)
    font = style_value(appearance, 'Font', base_font)
    interior = style_value(appearance, 'Interior', base_interior)
    def font_value(name, default):
        value = style_value(font, name, None)
        return style_value(base_font, name, default) if value is None else value
    def fill_value(name, default):
        value = style_value(interior, name, None)
        return style_value(base_interior, name, default) if value is None else value
    color = excel_rgb(font_value('Color', 0))
    fill = excel_rgb(fill_value('Color', 0xFFFFFF), (255, 255, 255))
    size = style_number(font_value('Size', 11), 11, float)
    if not math.isfinite(size) or size <= 0:
        size = 11
    return dict(font_name=str(font_value('Name', 'Calibri') or 'Calibri'), font_size=size,
                bold=bool(font_value('Bold', False)), italic=bool(font_value('Italic', False)),
                underline=style_number(font_value('Underline', -4142), -4142) not in (-4142, 0),
                strike=bool(font_value('Strikethrough', False)), foreground=color,
                background=fill if style_number(fill_value('Pattern', -4142), -4142) != -4142 else (255, 255, 255),
                horizontal=style_number(style_value(cell, 'HorizontalAlignment', 1), 1),
                vertical=style_number(style_value(cell, 'VerticalAlignment', -4107), -4107))


def parse_range_styles(xml, top, left, rows, cols, hidden_rows, hidden_cols):
    """Decode one Excel XML Spreadsheet snapshot entirely in Python."""
    ns = '{urn:schemas-microsoft-com:office:spreadsheet}'
    root = ET.fromstring(xml)
    definitions = {node.get(ns + 'ID'): node for node in root.findall('.//' + ns + 'Style')}
    cache = {}
    defaults = dict(font_name='Calibri', font_size=11, bold=False, italic=False,
                    underline=False, strike=False, foreground=(0, 0, 0), background=(255, 255, 255),
                    horizontal=1, vertical=-4107)
    def rgb(text, default):
        try:
            return tuple(int(text.lstrip('#')[i:i+2], 16) for i in (0, 2, 4))
        except (AttributeError, ValueError):
            return default
    def resolve(key, visiting=None):
        if key in cache:
            return cache[key]
        visiting = set() if visiting is None else visiting
        if key in visiting:
            return defaults.copy()
        visiting.add(key)
        node = definitions.get(key)
        parent = node.get(ns + 'Parent', 'Default') if node is not None else 'Default'
        result = resolve(parent, visiting).copy() if key != 'Default' else defaults.copy()
        if node is not None:
            font = node.find(ns + 'Font')
            if font is not None:
                for name, field in [('FontName', 'font_name'), ('Size', 'font_size')]:
                    value = font.get(ns + name)
                    if value is not None and value != '':
                        result[field] = style_number(value, 11, float) if name == 'Size' else value
                for name, field in [('Bold', 'bold'), ('Italic', 'italic'), ('StrikeThrough', 'strike')]:
                    value = font.get(ns + name)
                    if value is not None:
                        result[field] = value == '1'
                if font.get(ns + 'Underline') is not None:
                    result['underline'] = font.get(ns + 'Underline') != 'None'
                result['foreground'] = rgb(font.get(ns + 'Color'), result['foreground'])
            fill = node.find(ns + 'Interior')
            if fill is not None:
                result['background'] = rgb(fill.get(ns + 'Color'), result['background'])
            align = node.find(ns + 'Alignment')
            if align is not None:
                result['horizontal'] = {'Left': -4131, 'Right': -4152, 'Center': -4108,
                    'CenterAcrossSelection': 7, 'Automatic': 1}.get(align.get(ns + 'Horizontal'), result['horizontal'])
                result['vertical'] = {'Top': -4160, 'Center': -4108, 'Bottom': -4107}.get(align.get(ns + 'Vertical'), result['vertical'])
        cache[key] = result
        visiting.remove(key)
        return result
    table = root.find('.//' + ns + 'Table')
    if table is None:
        raise ValueError('Excel returned no worksheet formatting table')
    column_styles = {}
    col_index = 0
    for column in table.findall(ns + 'Column'):
        col_index = int(column.get(ns + 'Index', col_index + 1))
        span = int(column.get(ns + 'Span', 0))
        for index in range(col_index, col_index + span + 1):
            column_styles[index] = column.get(ns + 'StyleID', 'Default')
        col_index += span
    result = {}
    # Include row/column defaults and styled blank cells without any extra COM calls.
    for r in range(rows):
        row = top + r
        if row not in hidden_rows:
            for c in range(cols):
                col = left + c
                if col not in hidden_cols:
                    result[row, col] = resolve(column_styles.get(c + 1, table.get(ns + 'StyleID', 'Default')))
    row_index = 0
    for row_node in table.findall(ns + 'Row'):
        row_index = int(row_node.get(ns + 'Index', row_index + 1))
        row = top + row_index - 1
        if row in hidden_rows or not top <= row < top + rows:
            continue
        row_style = row_node.get(ns + 'StyleID')
        if row_style:
            for col in range(left, left + cols):
                if col not in hidden_cols:
                    result[row, col] = resolve(row_style)
        col_index = 0
        for cell in row_node.findall(ns + 'Cell'):
            col_index = int(cell.get(ns + 'Index', col_index + 1))
            col = left + col_index - 1
            if col not in hidden_cols and left <= col < left + cols:
                key = cell.get(ns + 'StyleID')
                if key:
                    result[row, col] = resolve(key)
            col_index += int(cell.get(ns + 'MergeAcross', 0))
    return result


def read_range_styles(sheet, top, left, rows, cols, hidden_rows, hidden_cols):
    # Value(11) returns styles for the entire range in one COM transfer.
    import pythoncom
    area = sheet.Range(sheet.Cells(top, left), sheet.Cells(top + rows - 1, left + cols - 1))
    dispid = area._oleobj_.GetIDsOfNames('Value')
    xml = area._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET, True, 11)
    return parse_range_styles(xml, top, left, rows, cols, hidden_rows, hidden_cols)


def axis_values(sheet, axis, count, property_name):
    """Read uniform row/column blocks once; split mixed or unsupported blocks."""
    result = {}
    def visit(first, last):
        if first == last:
            result[first] = getattr(getattr(sheet, axis)(first), property_name)
            return
        try:
            if axis == 'Rows':
                area = sheet.Range(sheet.Cells(first, 1), sheet.Cells(last, 1)).EntireRow
            else:
                area = sheet.Range(sheet.Cells(1, first), sheet.Cells(1, last)).EntireColumn
            value = getattr(area, property_name)
        except Exception:
            value = None
        if isinstance(value, (bool, int, float)):
            result.update(dict.fromkeys(range(first, last + 1), value))
        else:
            middle = (first + last) // 2
            visit(first, middle)
            visit(middle + 1, last)
    if count:
        visit(1, count)
    return result


def read_sheet_layout(sheet, model):
    used = sheet.UsedRange
    top, left = int(used.Row), int(used.Column)
    rows, cols = int(used.Rows.Count), int(used.Columns.Count)
    styles = read_range_styles(sheet, top, left, rows, cols, model.hidden_rows, model.hidden_cols)
    heights = {r: style_number(sheet.Rows(r).Height, 15, float)
               for r in range(1, model.rows + 1) if r not in model.hidden_rows}
    widths = {c: style_number(sheet.Columns(c).Width, 48, float)
              for c in range(1, model.cols + 1) if c not in model.hidden_cols}
    return styles, heights, widths


def load_sheet_layout(book, name):
    if fingerprint(book.path) != book.digest:
        raise MergeError('merge_changed', path=book.path)
    with excel_app() as app:
        document = open_book(app, book.path)
        try:
            result = read_sheet_layout(document.Worksheets(name), book.sheets[name])
        finally:
            document.Close(False)
    if fingerprint(book.path) != book.digest:
        raise MergeError('merge_changed', path=book.path)
    return result


def saved_hidden_axes(path):
    """Read saved OOXML flags without mixed-range COM Hidden coercion."""
    if os.path.splitext(path)[1].lower() not in ('.xlsx', '.xlsm'):
        return {}
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    rel_ns = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    try:
        with zipfile.ZipFile(path) as archive:
            workbook = ET.fromstring(archive.read('xl/workbook.xml'))
            relations = ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
            targets = {item.get('Id'): item.get('Target') for item in relations}
            result = {}
            for sheet in workbook.findall(ns + 'sheets/' + ns + 'sheet'):
                target = targets[sheet.get(rel_ns + 'id')]
                target = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl', target))
                root = ET.fromstring(archive.read(target))
                rows = {int(row.get('r')) for row in root.findall(ns + 'sheetData/' + ns + 'row')
                        if row.get('hidden') in ('1', 'true')}
                cols = set()
                for col in root.findall(ns + 'cols/' + ns + 'col'):
                    if col.get('hidden') in ('1', 'true'):
                        cols.update(range(int(col.get('min')), int(col.get('max')) + 1))
                result[sheet.get('name')] = rows, cols
            return result
    except (OSError, zipfile.BadZipFile, KeyError, ValueError, ET.ParseError):
        return {}  # Encrypted/legacy files use individual COM axis checks.


def read_book(app, path, load_first_style=True, progress=None, values_only=False):
    digest = fingerprint(path)
    saved_axes = saved_hidden_axes(path)
    document = open_book(app, path)
    sheet = used = None
    try:
        sheets = {}
        total = 0
        visible_sheets = [item for item in document.Worksheets
                          if style_value(item, 'Visible', -1) == -1]
        for sheet_index, sheet in enumerate(visible_sheets):
            if progress:
                progress(sheet_index, len(visible_sheets), str(sheet.Name))
            if style_value(sheet, 'Visible', -1) != -1:
                continue
            used = sheet.UsedRange
            rows, cols = int(used.Rows.Count), int(used.Columns.Count)
            total += rows * cols
            if total > MAX_CELLS:
                raise MergeError('merge_too_large', path=os.path.basename(path), count=MAX_CELLS)
            start_row, start_col = int(used.Row), int(used.Column)
            data = used.Formula
            results = used.Value2
            if rows == cols == 1:
                data = ((data,),)
                results = ((results,),)
            # Excel has already applied the saved AutoFilter on opening.
            # Track excluded rows separately: an invisible cell is not a blank.
            saved = saved_axes.get(str(sheet.Name))
            if saved is not None:
                hidden_rows, hidden_cols = map(set, saved)
            else:
                hidden_rows = {row for row in range(1, start_row + rows) if sheet.Rows(row).Hidden}
                hidden_cols = {col for col in range(1, start_col + cols) if sheet.Columns(col).Hidden}
            number_format = None if values_only else style_value(used, 'NumberFormat', None)
            cells = {}
            styles = {}
            empty_rows = set(range(1, start_row))
            for r, line in enumerate(data):
                if all(is_blank_value(value) for value in line):
                    empty_rows.add(start_row + r)
                    continue
                if progress and r % 128 == 0:
                    progress(sheet_index + .85 * r / max(1, rows), len(visible_sheets), str(sheet.Name))
                for c, value in enumerate(line):
                    row, col = start_row+r, start_col+c
                    if value is not None:
                        result = results[r][c]
                        formula = False
                        # Ordinary text in General/Text format needs no per-cell COM call.
                        if values_only:
                            formula = isinstance(value, str) and value.startswith('=') and bool(sheet.Cells(row, col).HasFormula)
                            text = None
                        elif isinstance(value, str) and not value.startswith('=') and number_format in ('General', '@'):
                            text = value
                        else:
                            excel_cell = sheet.Cells(row, col)
                            formula = isinstance(value, str) and value.startswith('=') and bool(excel_cell.HasFormula)
                            text = str(excel_cell.Text or '')
                        if (not values_only and isinstance(result, (int, float))
                                and not isinstance(result, bool)):
                            # Range.Text depends on column width (rounding,
                            # scientific notation or ####). Use Excel's own
                            # formatter with the saved format for the grid.
                            try:
                                text = str(app.WorksheetFunction.Text(result, excel_cell.NumberFormat))
                            except Exception:
                                if text and set(text) == {'#'}:
                                    text = format_system_number(result)
                        # Value2 preserves the source's numeric/boolean type;
                        # Formula is needed only for actual formula cells.
                        cells[row, col] = Cell(value if formula else result, formula, text, result)
                    excel_cell = None
            model = Sheet(cells, start_row+rows-1, start_col+cols-1,
                          hidden_rows, hidden_cols, styles)
            # Empty rows are excluded from layout work as well as comparison.
            model.hidden_rows.update(empty_rows)
            if load_first_style and not values_only and not sheets:
                model.styles, model.row_heights, model.col_widths = read_sheet_layout(sheet, model)
                model.styles_loaded = True
            sheets[str(sheet.Name)] = model
            if progress:
                progress(sheet_index + 1, len(visible_sheets), str(sheet.Name))
        if fingerprint(path) != digest:
            raise MergeError('merge_changed', path=path)
        return Book(path, digest, sheets)
    finally:
        sheet = used = None
        document.Close(False)
        document = None


def search_books(path, base=None, cache=None, progress=None):
    matches, skipped = [], []
    with excel_app() as app:
        if base is None or fingerprint(path) != base.digest:
            base = read_book(app, path, load_first_style=False)
        cache = {} if cache is None else cache
        with os.scandir(os.path.dirname(path)) as entries:
            candidates = sorted((e.path for e in entries if e.is_file() and is_excel(e.path)
                                 and not is_merge_backup(e.path)
                                 and os.path.normcase(os.path.abspath(e.path)) != os.path.normcase(os.path.abspath(path))),
                                key=str.casefold)
        for index, candidate in enumerate(candidates):
            def report(current=0, total=1, sheet=''):
                if progress:
                    progress(index + current / max(1, total), len(candidates),
                             os.path.basename(candidate) + (' — ' + sheet if sheet else ''))
            report()
            try:
                book = cache.get(candidate)
                if book is None or fingerprint(candidate) != book.digest:
                    book = read_book(app, candidate, load_first_style=False, progress=report, values_only=True)
                    cache[candidate] = book
                score = similarity(base, book)
                if score >= .45:
                    matches.append((book, score))
            except Exception as exc:
                skipped.append((candidate, exc))
            report(1, 1)
    return base, sorted(matches, key=lambda item: (-item[1], item[0].path.casefold())), skipped


def save_merge(base, conflicts, backup_original=True, change_color=None, deletion_color=None,
               skip_cells=()):
    if any(c.selected is None for c in conflicts):
        raise MergeError('merge_unresolved')
    if fingerprint(base.path) != base.digest:
        raise MergeError('merge_changed', path=base.path)
    target = base.original or base
    if fingerprint(target.path) != target.digest:
        raise MergeError('merge_changed', path=target.path)
    skipped = set(skip_cells)
    changes = [c for c in conflicts if c.selected != 0
               and (c.sheet, c.row, c.col) not in skipped]
    if not changes and base.original is None:
        return
    # Edit a sibling copy; replace the original only after a successful Excel save.
    fd, temporary = tempfile.mkstemp(prefix='DocExplorer_merge_', suffix=os.path.splitext(base.path)[1],
                                     dir=os.path.dirname(target.path))
    os.close(fd)
    try:
        shutil.copy2(base.path, temporary)
        with excel_app() as app:
            document = open_book(app, temporary, readonly=False)
            cell = sheet = None
            persisted = {}
            try:
                if document.ReadOnly:
                    raise MergeError('merge_readonly')
                errors = []
                for conflict in changes:
                    try:
                        sheet = document.Worksheets(conflict.sheet)
                        cell = sheet.Cells(conflict.row, conflict.col)
                        if sheet.ProtectContents or cell.HasArray:
                            raise MergeError('merge_protected', sheet=conflict.sheet)
                        if cell.MergeCells:
                            area = cell.MergeArea
                            if int(area.Row) != conflict.row or int(area.Column) != conflict.col:
                                raise MergeError('merge_protected', sheet=conflict.sheet)
                        value = conflict.values[conflict.selected]
                        deleted = not value.formula and value.value in (None, '')
                        if deleted and deletion_color is not None:
                            value = conflict.values[0]
                        saved = coerce_numeric_string(value.value) if not value.formula else value.value
                        if value.formula:
                            # Do not introduce implicit external links from another workbook.
                            if re.search(r'\[[^\]]+\][^!]*!', str(value.value)):
                                raise MergeError('merge_external_formula', sheet=conflict.sheet)
                            cell.Formula = value.value
                        elif isinstance(saved, (int, float)) and not isinstance(saved, bool):
                            # Text-formatted targets must accept a numeric value,
                            # independent of the localized label in the merge UI.
                            if cell.NumberFormat == '@':
                                cell.NumberFormat = 'General'
                            cell.Value2 = saved
                        elif isinstance(saved, str):
                            # Preserve identifiers and literal text, including '='.
                            old_format = cell.NumberFormat
                            try:
                                cell.NumberFormat = '@'
                                cell.Value2 = saved
                            finally:
                                cell.NumberFormat = old_format
                        else:
                            cell.Value2 = saved
                        color = deletion_color if deleted else change_color
                        if color is not None:
                            red, green, blue = color
                            cell.Interior.Pattern = 1
                            cell.Interior.Color = red | (green << 8) | (blue << 16)
                        persisted[conflict.sheet, conflict.row, conflict.col] = (cell.Formula if value.formula else saved)
                    except Exception as exc:
                        errors.append((conflict.sheet, conflict.row, conflict.col, exc))
                if errors:
                    # Discard all edits on this copy. An approved retry starts
                    # from the source again, so partially written cells stay intact.
                    raise CellSaveErrors(errors)
                document.Save()
            finally:
                cell = sheet = None
                document.Close(False)
                document = None
            # Reopen the saved copy and verify persisted values before replacement.
            verified = open_book(app, temporary)
            try:
                for conflict in changes:
                    value = conflict.values[conflict.selected]
                    if deletion_color is not None and not value.formula and value.value in (None, ''):
                        value = conflict.values[0]
                    check = verified.Worksheets(conflict.sheet).Cells(conflict.row, conflict.col)
                    actual = check.Formula if value.formula else check.Value2
                    check = None
                    expected = persisted[conflict.sheet, conflict.row, conflict.col]
                    if not value.formula and expected == '':
                        expected = None
                        actual = None if actual == '' else actual
                    equal = actual == expected
                    if type(expected) in (int, float):
                        equal = (type(actual) in (int, float)
                                 and math.isclose(actual, expected, rel_tol=1e-14, abs_tol=0.0))
                    if not equal:
                        raise RuntimeError(f'{conflict.sheet}!R{conflict.row}C{conflict.col}: '
                                           f'saved value {actual!r} differs from {expected!r}.')
                    check = None
            finally:
                verified.Close(False)
                verified = None
        if fingerprint(target.path) != target.digest:
            raise MergeError('merge_changed', path=target.path)
        if backup_original:
            # Retain the exact source bytes as a recovery copy.
            shutil.copy2(target.path, merge_backup_path(target.path))
        os.replace(temporary, target.path)
        # Keep the in-memory original in step with the file for subsequent saves.
        for conflict in changes:
            model = base.sheets[conflict.sheet]
            if change_color is not None or deletion_color is not None:
                model.styles_loaded = False
            value = conflict.values[conflict.selected]
            if deletion_color is not None and not value.formula and value.value in (None, ''):
                value = conflict.values[0]
            if not value.formula:
                saved = persisted[conflict.sheet, conflict.row, conflict.col]
                value = Cell(saved, display_text=value.display_text, result=saved)
            if value.value is None:
                model.cells.pop((conflict.row, conflict.col), None)
            else:
                model.cells[conflict.row, conflict.col] = value
            model.rows = max(model.rows, conflict.row)
            model.cols = max(model.cols, conflict.col)
        target.sheets = base.sheets
        target.digest = fingerprint(target.path)
    finally:
        if os.path.exists(temporary):
            os.remove(temporary)


def render_preview(path, folder):
    """Use Excel's HTML exporter, as in the app's Office preview pane."""
    os.makedirs(folder, exist_ok=True)
    output = os.path.join(folder, 'document.html')
    with excel_app() as app:
        document = open_book(app, path)
        try:
            document.SaveAs(Filename=output, FileFormat=44, ReadOnlyRecommended=False,
                            CreateBackup=False, AddToMru=False)
        finally:
            document.Close(False)
            document = None
    return output
