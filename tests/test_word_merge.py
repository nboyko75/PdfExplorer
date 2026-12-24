"""Word matching, review, and transactional-save regression tests."""
import ast
from contextlib import contextmanager
import json
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from file_operations import word_merge as m


def document(text, path='original.docx'):
    return m.Document(path, '', text)


def table_document(grids, path='original.docx', irregular=()):
    result = document('', path)
    for index, grid in enumerate(grids):
        start, cells = len(result.text), {}
        for row, values in enumerate(grid, 1):
            for col, value in enumerate(values, 1):
                cells[row, col] = len(result.text), len(result.text) + len(value)
                result.text += value + '\r\x07'
        result.tables.append(m.Table(start, len(result.text), len(grid), len(grid[0]),
                                     {} if index in irregular else cells))
    result.text += '\r'
    return result


class WordMergeTests(unittest.TestCase):
    def test_unique_alternative_is_preferred_over_shared_value(self):
        base = document('old\r')
        others = [document(value + '\r', str(i)) for i, value in enumerate(['shared', 'shared', 'unique'])]
        conflicts, _ = m.conflicts_for(base, others)
        self.assertEqual(conflicts[0].values[conflicts[0].selected], 'unique')

    def test_partial_deletion_has_no_structural_scope(self):
        base = document('keep removed end\r')
        self.assertIsNone(m.deletion_scope(base, m.Conflict(5, 13, ['removed ', ''], [], 1)))

    def test_save_removes_complete_table_row_without_prompt(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'original.docx'
            path.write_bytes(b'original')
            base = table_document([[['Header'], ['Removed'], ['Last']]], str(path))
            base.digest = m.fingerprint(path)
            other = table_document([[['Header'], ['Last']]], 'other.docx')
            conflicts, _ = m.conflicts_for(base, [other], include_deletions=True)
            doc = Mock(ReadOnly=False, ProtectionType=-1, TrackRevisions=False)
            doc.Revisions.Count = 0
            @contextmanager
            def app():
                yield object()
            with patch.object(m, 'word_app', app), patch.object(m, 'open_document', return_value=doc), \
                    patch.object(m, 'checked_range', return_value=Mock(Text='Removed')), \
                    patch.object(m, 'read_document', return_value=other):
                m.save_merge(base, conflicts, backup_original=False)
            doc.Range.return_value.Rows.Delete.assert_called_once_with()
            self.assertEqual(base.text, other.text)

    def test_split_tables_with_different_grids_compare_all_cells(self):
        base = table_document([[['Heading'], ['A', 'old'], ['B', 'keep'], ['C', 'old']]])
        other = table_document([[['Heading'], ['A', 'new']], [['B', 'keep']], [['C', 'new']]], 'other.docx')
        # Simulate redundant grid columns created by Word when splitting tables.
        base.tables[0].cols = 4
        base.tables[0].cells = {(r, c * 2): bounds for (r, c), bounds in base.tables[0].cells.items()}
        for add_structure in (False, True):
            conflicts, skipped = m.conflicts_for(base, [other], add_structure=add_structure, include_deletions=True)
            self.assertFalse(skipped)
            self.assertEqual([c.values for c in conflicts], [['old', 'new'], ['old', 'new']])
            self.assertEqual(len(base.tables), 1)
            self.assertEqual(len(other.tables), 3)

    def test_split_table_normalization_rejects_intervening_content(self):
        base = table_document([[['A'], ['B']]])
        other = table_document([[['A']], [['B']]], 'other.docx')
        other.tables[1].start += 1
        self.assertIsNone(m.comparable_split_tables(base, other))

    def test_cell_paragraph_count_changes_without_structure_option(self):
        base = table_document([[['Header'], ['old'], ['old']]])
        other = table_document([[['Header'], ['new\rsecond'], ['third\rfourth']]], 'other.docx')
        conflicts, skipped = m.conflicts_for(base, [other])
        self.assertFalse(skipped)
        self.assertEqual([c.values for c in conflicts], [['old', 'new\rsecond'], ['old', 'third\rfourth']])

    def test_deletion_marking_does_not_retain_removed_words(self):
        self.assertEqual(m.marked_replacement('keep removed end', 'keep end', (255, 192, 203)),
                         ('keep end', []))
        self.assertEqual(m.marked_replacement('removed', '', None), ('', []))
        self.assertEqual(m.marked_replacement('removed', '', (255, 192, 203)), ('removed', [(0, 7)]))

    def test_missing_middle_row_marks_only_deleted_row(self):
        base = table_document([[['Header'], ['Removed'], ['Last']]])
        other = table_document([[['Header'], ['Last']]], 'other.docx')
        conflicts, skipped = m.conflicts_for(base, [other], include_deletions=True)
        self.assertFalse(skipped)
        self.assertEqual([c.values for c in conflicts], [['Removed', '']])

    def test_save_deletion_retains_text_with_exact_pink_shading(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'original.docx'
            path.write_bytes(b'original')
            base = m.Document(str(path), m.fingerprint(path), 'removed\r')
            conflict = m.Conflict(0, 7, ['removed', ''], [], 1)
            area = Mock(Text='removed')
            area.Font.Color = 123
            doc = Mock(ReadOnly=False, ProtectionType=-1, TrackRevisions=False)
            doc.Revisions.Count = 0
            doc.Range.return_value = area
            @contextmanager
            def app():
                yield object()
            with patch.object(m, 'word_app', app), patch.object(m, 'open_document', return_value=doc), \
                    patch.object(m, 'read_document', return_value=document('removed\r')):
                m.save_merge(base, [conflict], backup_original=False, deletion_color=(255, 192, 203))
            self.assertEqual(area.Text, 'removed')
            self.assertEqual(area.Paragraphs.Item(1).Range.Shading.BackgroundPatternColor, 255 | 192 << 8 | 203 << 16)
            self.assertEqual(area.Font.Color, 123)

    def test_structure_option_keeps_text_changes_in_irregular_tables(self):
        base = table_document([[['Item', 'Color'], ['Car', 'Red']]], irregular=(0,))
        other = table_document([[['Item', 'Color'], ['Car', 'Blue']]], 'other.docx', (0,))
        with patch.object(m, 'word_app') as office:
            prepared, sources = m.prepare_structure(base, [other], 'unused')
        office.assert_not_called()
        conflicts, skipped = m.conflicts_for(prepared, sources, add_structure=True)
        self.assertFalse(skipped)
        self.assertEqual([c.values for c in conflicts], [['Red', 'Blue']])

    def test_structure_option_reports_uninserted_irregular_rows(self):
        base = table_document([[['Header'], ['Red']]], irregular=(0,))
        other = table_document([[['Header'], ['Blue'], ['Added']]], 'other.docx', (0,))
        prepared, sources = m.prepare_structure(base, [other], 'unused')
        conflicts, skipped = m.conflicts_for(prepared, sources, add_structure=True)
        self.assertIs(prepared, base)
        self.assertTrue(skipped)
        self.assertNotIn('Added', [value for c in conflicts for value in c.values])

    def test_structure_option_handles_different_table_counts(self):
        base = table_document([[['Header', 'Red', 'End']]])
        other = table_document([[['Header', 'Blue', 'End']], [['Extra table']]], 'other.docx')
        prepared, sources = m.prepare_structure(base, [other], 'unused')
        conflicts, skipped = m.conflicts_for(prepared, sources, add_structure=True)
        self.assertIs(prepared, base)
        self.assertEqual([c.values for c in conflicts], [['Red', 'Blue']])
        self.assertTrue(skipped)

    def test_irregular_tables_still_respect_protected_text(self):
        base = table_document([[['Red']]], irregular=(0,))
        base.protected = [(0, 3)]
        other = table_document([[['Blue']]], 'other.docx', (0,))
        prepared, sources = m.prepare_structure(base, [other], 'unused')
        conflicts, skipped = m.conflicts_for(prepared, sources, add_structure=True)
        self.assertFalse(conflicts)
        self.assertTrue(skipped)

    def test_irregular_table_does_not_block_additions_in_regular_table(self):
        for dimension in ('row', 'column'):
            with self.subTest(dimension=dimension), tempfile.TemporaryDirectory() as folder:
                path = Path(folder) / 'original.docx'
                path.write_bytes(b'original')
                regular = [['Header'], ['Last']] if dimension == 'row' else [['Header', 'Last']]
                extended = [['Header'], ['Added'], ['Last']] if dimension == 'row' else [['Header', 'Added', 'Last']]
                blank = [['Header'], [''], ['Last']] if dimension == 'row' else [['Header', '', 'Last']]
                base = table_document([[['Red']], regular], str(path), (0,))
                base.digest = m.fingerprint(path)
                other = table_document([[['Blue']], extended], 'other.docx', (0,))
                original_cells = dict(other.tables[1].cells)
                prepared_copy = table_document([[['Red']], blank], irregular=(0,))
                doc = Mock()
                doc.Tables.return_value.Rows.Count = 2
                doc.Tables.return_value.Columns.Count = 2
                @contextmanager
                def app():
                    yield object()
                with patch.object(m, 'word_app', app), patch.object(m, 'open_document', return_value=doc), \
                        patch.object(m, 'read_document', return_value=prepared_copy):
                    prepared, sources = m.prepare_structure(base, [other], folder)
                self.assertIs(prepared.original, base)
                doc.Tables.assert_called_once_with(2)
                axis = doc.Tables.return_value.Rows if dimension == 'row' else doc.Tables.return_value.Columns
                axis.Add.assert_called_once()
                conflicts, skipped = m.conflicts_for(prepared, sources, add_structure=True)
                self.assertFalse(skipped)
                self.assertEqual([c.values for c in conflicts], [['Red', 'Blue'], ['', 'Added']])
                self.assertEqual(path.read_bytes(), b'original')
                self.assertEqual(other.tables[1].cells, original_cells)

    def test_text_and_table_cell_choices(self):
        base = document('Invoice\rAmount: 100 USD\rItem\r\x07Red\r\x07')
        other = document('Invoice\rAmount: 200 USD\rItem\r\x07Blue\r\x07', 'other.doc')
        conflicts, skipped = m.conflicts_for(base, [other])
        self.assertFalse(skipped)
        self.assertEqual([c.values for c in conflicts], [['100', '200'], ['Red', 'Blue']])
        self.assertTrue(all(c.selected == 1 for c in conflicts))
        for conflict in conflicts:
            self.assertEqual(base.text[conflict.start:conflict.end], conflict.values[0])

    def test_inserted_paragraph_does_not_shift_later_matches(self):
        base = document('Heading\rFirst paragraph\rAnchor\rAmount: 100 USD\r')
        other = document('Heading\rAdded paragraph\rFirst paragraph\rAnchor\rAmount: 200 USD\r', 'b.docx')
        conflicts, skipped = m.conflicts_for(base, [other])
        self.assertEqual([c.values for c in conflicts], [['100', '200']])
        self.assertEqual(skipped, [('b.docx', 1)])

    def test_overlapping_sources_select_first_unique_choice(self):
        base = document('The red car arrived.\r')
        a = document('The blue car arrived.\r', 'a.docx')
        b = document('The motorcycle arrived.\r', 'b.docx')
        conflicts, skipped = m.conflicts_for(base, [a, b])
        self.assertFalse(skipped)
        self.assertEqual(len(conflicts), 1)
        self.assertEqual(conflicts[0].values, ['red car', 'blue car', 'motorcycle'])
        self.assertEqual(conflicts[0].selected, 1)

    def test_duplicate_values_have_provenance_and_auto_selection(self):
        base = document('Price 100\r')
        sources = [document('Price 200\r', name) for name in ('a.docx', 'b.docm')]
        conflict = m.conflicts_for(base, sources)[0][0]
        self.assertEqual(conflict.values, ['100', '200'])
        self.assertEqual(conflict.sources[1], [m.source_key(d.path) for d in sources])
        self.assertEqual(conflict.selected, 1)

    def test_inline_insertions_and_deletions(self):
        for original, changed in [('The car arrived.\r', 'The red car arrived.\r'),
                                  ('The red car arrived.\r', 'The car arrived.\r'),
                                  ('The car arrived. \r', 'The car arrived.\r')]:
            base, other = document(original), document(changed, 'b.docx')
            conflicts, skipped = m.conflicts_for(base, [other])
            self.assertFalse(skipped)
            text = original
            for c in reversed(conflicts):
                text = text[:c.start] + c.values[c.selected] + text[c.end:]
            self.assertEqual(text, changed)

    def test_repeated_text_changes_only_correct_occurrence(self):
        base = document('100 apples and 100 pears\r100 oranges\r')
        other = document('100 apples and 200 pears\r100 oranges\r', 'b.docx')
        conflict = m.conflicts_for(base, [other])[0][0]
        self.assertEqual(conflict.start, base.text.index('100 pears'))

    def test_fields_and_content_controls_are_excluded(self):
        base = document('Price 100\r')
        base.protected = [(6, 9)]
        conflicts, skipped = m.conflicts_for(base, [document('Price 200\r', 'b.docx')])
        self.assertFalse(conflicts)
        self.assertEqual(skipped, [('b.docx', 1)])

    def test_table_structure_is_not_replaced_with_plain_paragraph(self):
        conflicts, skipped = m.conflicts_for(document('Red\r\x07'), [document('Blue\r', 'b.docx')])
        self.assertFalse(conflicts)
        self.assertTrue(skipped)

    def test_unicode_offsets(self):
        self.assertEqual(m.word_offset('A\U0001f600Б', 2), 3)
        self.assertEqual(m.word_offset('Cell\r\x07Next', 6), 5)

    def test_similarity_uses_content(self):
        self.assertGreater(m.similarity(document('Invoice total 100'), document('Invoice total 200')), .45)
        self.assertEqual(m.similarity(document('Invoice total'), document('Other content')), 0)
        self.assertEqual(m.similarity(document(''), document('')), 0)

    def test_preview_escapes_values_and_keeps_original_html(self):
        c = m.Conflict(0, 3, ['old', '<script>&"'], [['original.docx'], ['other.docx']], 1)
        output = m.review_html('<html><table><tr><td>MARKER</td></tr></table></html>',
                               ['MARKER'], [c], {},
                               {'choose': 'Choose', 'empty': 'Empty', 'keep': 'Keep original'}, 'session')
        self.assertIn('<td><select ', output)
        self.assertIn('&lt;script&gt;&amp;', output)
        self.assertIn('old [original.docx]', output)
        self.assertIn('wordMerge.postMessage', output)
        with self.assertRaises(m.MergeError):
            m.review_html('missing', ['MARKER'], [c], {},
                          {'choose': 'Choose', 'empty': 'Empty', 'keep': 'Keep'}, '')

    def test_menu_accepts_office_files_in_all_command_contexts(self):
        tree = ast.parse((ROOT/'common/menu_utils.py').read_text())
        node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == 'merge_selected_path')
        scope = {}
        exec(compile(ast.Module(body=[node], type_ignores=[]), 'menu', 'exec'), scope)
        with tempfile.TemporaryDirectory() as folder:
            for name in ('test.doc', 'test.docx', 'test.docm', 'UPPER.DOCX', 'test.xlsx',
                         'test.xls', 'test.xlsm', 'test.xlsb', 'test.pdf', '~$test.docx'):
                path = Path(folder)/name
                path.touch()
                expected = None if name in ('test.pdf', '~$test.docx') else str(path)
                for source in ('list', 'main', 'tree'):
                    with self.subTest(name=name, source=source):
                        context = SimpleNamespace(source=source, selected_paths=[str(path)],
                                                  target_path=str(path) if source == 'tree' else None)
                        self.assertEqual(scope['merge_selected_path'](context), expected)
            for paths in ([], [str(path), str(path)], [folder], [str(Path(folder)/'missing.docx')]):
                context = SimpleNamespace(source='list', selected_paths=paths, target_path=None)
                self.assertIsNone(scope['merge_selected_path'](context))

    def test_stale_preview_messages_cannot_change_current_choices(self):
        tree = ast.parse((ROOT/'controls/merge_documents.py').read_text())
        cls = next(n for n in tree.body if isinstance(n, ast.ClassDef) and n.name == 'WordMergeDialog')
        method = next(n for n in cls.body if isinstance(n, ast.FunctionDef) and n.name == 'on_word_choice')
        scope = {'json': json}
        exec(compile(ast.Module(body=[method], type_ignores=[]), 'choice', 'exec'), scope)
        dialog = Mock(disposed=False, busy=False, compared=True, review_token='new')
        dialog.conflicts = [m.Conflict(0, 1, ['a', 'b'], [], None)]
        for token, index, choice in [('old', 0, 1), ('new', -1, 1), ('new', 0, 4), ('new', True, 1)]:
            event = Mock()
            event.GetString.return_value = json.dumps(dict(token=token, conflict=index, choice=choice))
            scope['on_word_choice'](dialog, event)
            self.assertIsNone(dialog.conflicts[0].selected)
        event.GetString.return_value = json.dumps(dict(token='new', conflict=0, choice=0))
        scope['on_word_choice'](dialog, event)
        self.assertEqual(dialog.conflicts[0].selected, 0)

    def test_save_verifies_before_replacing_and_preserves_backup(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder)/'original.docx'
            path.write_bytes(b'original bytes')
            base = m.Document(str(path), m.fingerprint(path), 'Price 100\r')
            conflict = m.conflicts_for(base, [document('Price 200\r', 'b.docx')])[0][0]
            doc = Mock(ReadOnly=False, ProtectionType=-1, TrackRevisions=False)
            doc.Revisions.Count = 0
            doc.Range.return_value.Text = '100'
            def opened(app, filename, **kwargs):
                doc.Range.return_value.Text = '100'
                doc.Save.side_effect = lambda: Path(filename).write_bytes(b'saved bytes')
                return doc
            @contextmanager
            def app():
                yield object()
            with patch.object(m, 'word_app', app), patch.object(m, 'open_document', opened), \
                    patch.object(m, 'read_document', return_value=document('WRONG')):
                with self.assertRaises(m.MergeError):
                    m.save_merge(base, [conflict])
            self.assertEqual(path.read_bytes(), b'original bytes')
            self.assertEqual(list(Path(folder).iterdir()), [path])
            with patch.object(m, 'word_app', app), patch.object(m, 'open_document', opened), \
                    patch.object(m, 'read_document', return_value=document('Price 200\r')):
                m.save_merge(base, [conflict])
            self.assertEqual(path.read_bytes(), b'saved bytes')
            self.assertEqual(path.with_name('original.merge-backup.docx').read_bytes(), b'original bytes')
            self.assertEqual(base.text, 'Price 200\r')
            self.assertEqual(base.digest, m.fingerprint(path))

    def test_save_rejects_unresolved_and_changed_original(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder)/'a.docx'
            path.write_bytes(b'original')
            base = m.Document(str(path), m.fingerprint(path), 'a\r')
            conflict = m.Conflict(0, 1, ['a', 'b'], [], None)
            with self.assertRaises(m.MergeError):
                m.save_merge(base, [conflict])
            conflict.selected = 1
            path.write_bytes(b'changed')
            with self.assertRaises(m.MergeError):
                m.save_merge(base, [conflict])
            self.assertEqual(path.read_bytes(), b'changed')

    def test_save_highlights_only_replacement_text_and_preserves_shading(self):
        for color, expected_index in ((None, 7), ((255, 255, 0), 7),
                                      ((18, 52, 86), 9), ((0, 0, 0), 1),
                                      ((0, 255, 0), 4)):
            with self.subTest(color=color), tempfile.TemporaryDirectory() as folder:
                path = Path(folder) / 'original.docx'
                path.write_bytes(b'original')
                base = m.Document(str(path), m.fingerprint(path), 'A\U0001f600 old keep delete\r')
                conflicts = [m.Conflict(3, 6, ['old', 'new\U0001f600'], [], 1),
                             m.Conflict(7, 11, ['keep', 'reject'], [], 0),
                             m.Conflict(12, 18, ['delete', ''], [], 1)]
                ranges = {}
                def area(start, end):
                    if (start, end) not in ranges:
                        ranges[start, end] = Mock(Text={(4, 7): 'old', (13, 19): 'delete'}.get((start, end), ''),
                                                  HighlightColorIndex=7)
                        ranges[start, end].Shading.BackgroundPatternColor = 123
                        ranges[start, end].Shading.Texture = 10
                        ranges[start, end].Font.Color = 456
                        ranges[start, end].Font.Shading.BackgroundPatternColor = 789
                        ranges[start, end].Font.Shading.Texture = 20
                    return ranges[start, end]
                doc = Mock(ReadOnly=False, ProtectionType=-1, TrackRevisions=False)
                doc.Revisions.Count = 0
                doc.Range.side_effect = area
                @contextmanager
                def app():
                    yield object()
                with patch.object(m, 'word_app', app), patch.object(m, 'open_document', return_value=doc), \
                        patch.object(m, 'read_document', return_value=document('A\U0001f600 new\U0001f600 keep \r')):
                    m.save_merge(base, conflicts, backup_original=False, change_color=color)
                self.assertEqual(ranges[4, 7].Text, 'new\U0001f600')
                self.assertEqual(ranges[13, 19].Text, '')
                self.assertEqual(set(ranges), {(4, 7), (13, 19)} | ({(4, 9)} if color is not None else set()))
                for offsets, area in ranges.items():
                    marked = color is not None and offsets == (4, 9)
                    self.assertEqual(area.Font.Color, 456)
                    self.assertEqual(area.Font.Shading.Texture, 20)
                    self.assertEqual(area.Font.Shading.BackgroundPatternColor, 789)
                    self.assertEqual(area.Shading.BackgroundPatternColor, 123)
                    self.assertEqual(area.Shading.Texture, 10)
                    self.assertEqual(area.HighlightColorIndex, expected_index if marked else 7)


if __name__ == '__main__':
    unittest.main()
