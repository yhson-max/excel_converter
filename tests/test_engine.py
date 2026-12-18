import unittest
from io import BytesIO

from openpyxl import Workbook, load_workbook

from engine import HEADERS, SHEETS, Layout, detect, export, extract, parse_aliases, read_ids, validate


def sheet(rows, title='Sheet'):
    ws = Workbook().active
    ws.title = title
    for row in rows:
        ws.append(row)
    return ws


class EngineTests(unittest.TestCase):
    def test_roundtrip(self):
        ws = sheet([
            [None, 'PP', 'Tensile strength'],
            [None, 'Ingredients', 'Properties'],
            ['Category', 'Polymer', 'Mechanical'],
            ['Unit', 'phr', 'MPa'],
            ['EXP_1', 0, 31],
            ['EXP_2', None, '--'],
        ])
        layout, _ = detect(ws)
        records = extract(ws, layout)
        self.assertEqual(layout.start, 5)
        self.assertEqual(records[0]['values']['EXP_1'], 0)
        single = load_workbook(BytesIO(export(records, 'single')))
        self.assertEqual(single.sheetnames, ['단일템플릿'])
        self.assertEqual(single.active['B5'].value, 0)
        self.assertIsNone(single.active['B6'].value)
        self.assertEqual(single.active['C6'].value, '--')
        separated = load_workbook(BytesIO(export(records, 'separated')))
        self.assertEqual(separated.sheetnames, list(SHEETS))
        self.assertEqual(tuple(cell.value for cell in separated[SHEETS[1]][1][:3]), HEADERS[0])

    def test_horizontal_merged_metadata_only(self):
        ws = sheet([
            ['Category', 'Name', 'Unit', 'EXP_1', 'EXP_2'],
            ['Polymer', 'PP', '%', 80, 70],
            [None, 'GF', '%', 20, None],
        ], 'Formulation')
        ws.merge_cells('A2:A3')
        ws.merge_cells('E2:E3')
        layout, _ = detect(ws)
        records = extract(ws, layout)
        self.assertEqual(layout.orientation, 'columns')
        self.assertEqual(records[1]['category'], 'Polymer')
        self.assertIsNone(records[1]['values']['EXP_2'])

    def test_shifted_header_and_ambiguous_variable(self):
        ws = sheet([
            ['Project'],
            [None, '변수명', 'PP', '인장 강도'],
            [None, '단위', 'phr', 'MPa'],
            [None, 'EXP_1', 70, 130],
            [None, 'EXP_2', 72, 131],
        ], 'Formulation')
        layout, _ = detect(ws)
        records = extract(ws, layout)
        self.assertEqual((layout.id, layout.name, layout.unit, layout.start), (2, 2, 3, 4))
        self.assertEqual([r['type'] for r in records], ['Ingredients', 'Unclassified'])
        self.assertTrue(validate(records)[0])

    def test_duplicate_ids_and_alias_collision(self):
        repeated = sheet([['ID', 'PP'], ['EXP_1', 80], ['EXP_1', 90]])
        with self.assertRaisesRegex(ValueError, '중복'):
            extract(repeated, detect(repeated)[0])
        ws = sheet([['ID', 'PP'], ['LAB-A', 80], ['LAB-B', 90]])
        with self.assertRaisesRegex(ValueError, '적용 후'):
            extract(ws, Layout(end=3), aliases=parse_aliases('LAB-A\tLAB-B'))
        with self.assertRaisesRegex(ValueError, '없는 원본'):
            extract(ws, Layout(end=3), aliases=parse_aliases('LAB-C\tEXP_3'))

    def test_manifest_multi_block_and_aliases(self):
        first = sheet([['ID', 'PP'], ['001 ', 11], ['002', 22]], 'Formulation')
        second = sheet([['ID', 'Mixing'], ['LAB-B', 220], ['LAB-A', 110]], 'Processing')
        manifest = read_ids(sheet([['002', '001 ', '003']], 'Experiments'), 'columns', 1, 1, 3)
        left = extract(first, Layout(end=3))
        entries = extract(second, Layout(end=3))
        self.assertTrue(validate(left + entries)[0])
        self.assertTrue(validate(left + entries, manifest)[0])
        right = extract(second, Layout(end=3), aliases=parse_aliases('LAB-A\t001 \nLAB-B\t002'))
        self.assertEqual(right[0]['id_sources']['001 '], ('LAB-A', 'Processing!A3'))
        errors, warnings, ids = validate(left + right, manifest)
        self.assertFalse(errors)
        self.assertTrue(warnings)
        self.assertEqual(ids, ['002', '001 ', '003'])
        ws = load_workbook(BytesIO(export(left + right, 'single', manifest))).active
        self.assertEqual([cell.value for cell in ws[5]], ['002', 22, 220])
        self.assertEqual([cell.value for cell in ws[6]], ['001 ', 11, 110])
        self.assertEqual([cell.value for cell in ws[7]], ['003', None, None])

    def test_literal_strings_errors_and_uncached_formulas(self):
        formulas = sheet([
            ['ID', 'PP'],
            ['EXP_1', '=2+2'],
            ['EXP_2', '=literal'],
            ['EXP_3', '#N/A'],
            ['EXP_4', '#N/A'],
        ])
        formulas['B3'].data_type = 's'
        formulas['B4'].data_type = 's'
        buffer = BytesIO()
        formulas.parent.save(buffer)
        values = load_workbook(buffer, data_only=True).active
        records = extract(values, Layout(end=5), formula_ws=formulas)
        self.assertEqual(records[0]['formula_blanks'], ('Sheet!B2',))
        self.assertTrue(any('Sheet!B2' in message for message in validate(records)[1]))
        ws = load_workbook(BytesIO(export(records, 'single'))).active
        self.assertIsNone(ws['B5'].value)
        self.assertEqual((ws['B6'].value, ws['B6'].data_type), ('=literal', 's'))
        self.assertEqual((ws['B7'].value, ws['B7'].data_type), ('#N/A', 's'))
        self.assertEqual((ws['B8'].value, ws['B8'].data_type), ('#N/A', 'e'))

    def test_blank_policies_and_omitted_sheets(self):
        ws = sheet([
            ['ID', 'PP', '온도', '설명'],
            ['EXP_1', 5, 0, '--'],
            ['EXP_2', 7, 10, True],
            ['EXP_3', 8, None, None],
        ])
        recipe = extract(ws, Layout(end=4), group='원료')
        process = extract(ws, Layout(end=4, first_var=3, last_var=4), group='공정 변수')
        records = recipe + process
        for policy, replacement in [('keep', None), ('zero', 0), ('mean', 5)]:
            with self.subTest(policy=policy):
                book = load_workbook(BytesIO(export(
                    records, 'separated', fill=policy, excluded={'Ingredients', 'Properties'},
                )))
                self.assertEqual(book.sheetnames, [SHEETS[0], SHEETS[2]])
                self.assertEqual(book[SHEETS[2]]['F2'].value, replacement)
                self.assertEqual(book[SHEETS[2]]['D2'].value, 0)
                self.assertEqual(book[SHEETS[2]]['D3'].value, '--')
                self.assertIs(book[SHEETS[2]]['E3'].value, True)
                self.assertEqual(book[SHEETS[2]]['F3'].value, 0 if policy == 'zero' else None)
        self.assertIsNone(process[0]['values']['EXP_3'])
