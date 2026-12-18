import unittest
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook
from streamlit.testing.v1 import AppTest
from app import MAPPING_TABS, PALETTE, cell_style, color_bands
from engine import Layout, extract

APP = Path(__file__).resolve().parents[1] / 'app.py'
XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'


class AppTests(unittest.TestCase):
    def test_source_preview_arrows_reach_dz(self):
        app = AppTest.from_file(str(APP), default_timeout=25).run()
        source = Workbook()
        source.active['A1'] = '왼쪽'
        source.active['DZ1'] = '오른쪽'
        data = BytesIO()
        source.save(data)
        app.file_uploader[0].set_value(('wide.xlsx', data.getvalue(), XLSX)).run()

        def button(label):
            return next(item for item in app.button if item.label == label)

        self.assertTrue(button('← 이전').disabled)
        self.assertEqual(list(app.dataframe[0].value.columns)[0], 'A')
        for first_column in ('AO', 'CC', 'DQ'):
            button('다음 →').click().run()
            self.assertFalse(app.exception)
            self.assertEqual(list(app.dataframe[0].value.columns)[0], first_column)
        self.assertEqual(list(app.dataframe[0].value.columns)[-1], 'DZ')
        self.assertTrue(button('다음 →').disabled)
        self.assertTrue(any('DQ–DZ열 · 4/4' in item.value for item in app.caption))
        button('← 이전').click().run()
        self.assertEqual(list(app.dataframe[0].value.columns)[0], 'CC')

    def test_upload_map_validate_and_confirm_both_outputs(self):
        app = AppTest.from_file(str(APP), default_timeout=25).run()
        self.assertFalse(app.exception)
        source = Workbook()
        recipe = source.active
        recipe.title = 'Formulation'
        for row in [('변수명', 'PP'), ('단위', 'phr'), ('EXP_1', 0), ('EXP_2', '--')]:
            recipe.append(row)
        manifest = source.create_sheet('Experiments')
        for item in ('EXP_2', 'EXP_1'):
            manifest.append([item])
        data = BytesIO()
        source.save(data)
        app.file_uploader[0].set_value(('recipe.xlsx', data.getvalue(), XLSX)).run()
        self.assertFalse(app.exception)
        self.assertFalse(app.error)

        next(widget for widget in app.button if widget.label == '선택 영역 분류 및 추가').click().run()
        self.assertFalse(app.exception)
        self.assertFalse(app.error)
        self.assertEqual([tab.label for tab in app.tabs], [*MAPPING_TABS, '단일템플릿'])
        self.assertFalse(app.get('download_button'))

        next(widget for widget in app.selectbox if widget.label == '목록 시트').select('Experiments').run()
        next(widget for widget in app.button if widget.label == '실험 목록 적용').click().run()
        self.assertFalse(app.exception)
        self.assertFalse(app.error)
        preview = app.tabs[len(MAPPING_TABS)].dataframe[0].value
        self.assertEqual(preview.iloc[4, :].tolist(), ['EXP_2', '--'])
        self.assertEqual(preview.iloc[5, :].tolist(), ['EXP_1', '0'])

        app.checkbox[0].check().run()
        self.assertFalse(app.exception)
        self.assertEqual(len(app.get('download_button')), 1)
        next(widget for widget in app.radio if widget.label == '출력 양식').set_value('separated').run()
        self.assertFalse(app.exception)
        self.assertEqual(len(app.tabs), len(MAPPING_TABS) + 4)
        self.assertFalse(app.checkbox[0].value)
        self.assertFalse(app.get('download_button'))

        app.checkbox[0].check().run()
        self.assertFalse(app.exception)
        self.assertEqual(len(app.get('download_button')), 1)

    def test_invalid_workbook_is_reported(self):
        app = AppTest.from_file(str(APP), default_timeout=25).run()
        app.file_uploader[0].set_value(('invalid.xlsx', b'not a workbook', XLSX)).run()
        self.assertFalse(app.exception)
        self.assertIn('파일을 열 수 없습니다', app.error[0].value)

    def test_transposed_manual_stages_keep_settings_and_report_mapping_errors(self):
        app = AppTest.from_file(str(APP), default_timeout=45).run()
        source = Workbook()
        for row in [
            ('', '이름', '단위', 'LAB-A', 'LAB-B'),
            ('', 'PP', 'phr', 0, 25),
            ('', '인장강도', 'MPa', 31, 32),
        ]:
            source.active.append(row)
        data = BytesIO()
        source.save(data)
        app.file_uploader[0].set_value(('sample.xlsx', data.getvalue(), XLSX)).run()

        def widget(kind, label):
            return next(item for item in getattr(app, kind) if item.label == label)

        widget('radio', '매핑 시작 방식').set_value('수동').run()
        widget('radio', '실험 배치 방향').set_value('columns').run()
        widget('text_input', '첫 실험 데이터 열').set_value('d').run()
        widget('text_area', '원본 ID → 출력 ID').set_value('LAB-A\tEXP_1').run()
        widget('radio', '매핑 단계').set_value('변수 범위').run()
        self.assertFalse(any(item.label == '첫 실험 데이터 열' for item in app.text_input))
        widget('number_input', '마지막 측정 변수 행').set_value(2).run()
        widget('radio', '매핑 단계').set_value('확인 및 추가').run()
        widget('button', '선택 영역 분류 및 추가').click().run()
        self.assertFalse(app.exception)
        table = app.dataframe[-1].value
        self.assertEqual(table.loc[0, '카테고리'], '영역 매핑')
        self.assertIn('Sheet!D2:E2', table.loc[0, '대상'])

        widget('radio', '매핑 단계').set_value('실험 ID와 범위').run()
        self.assertEqual(widget('text_input', '첫 실험 데이터 열').value, 'd')
        self.assertEqual(widget('text_area', '원본 ID → 출력 ID').value, 'LAB-A\tEXP_1')
        widget('radio', '매핑 단계').set_value('헤더와 메타데이터').run()
        widget('text_input', '변수 이름이 적힌 헤더 열').set_value('2').run()
        widget('text_input', '단위가 적힌 헤더 열').set_value('XFD').run()
        self.assertTrue(app.error)
        widget('radio', '매핑 단계').set_value('확인 및 추가').run()
        self.assertTrue(widget('button', '선택 영역 분류 및 추가').disabled)
        widget('radio', '매핑 단계').set_value('헤더와 메타데이터').run()
        widget('text_input', '단위가 적힌 헤더 열').set_value('C').run()
        self.assertFalse(any('conic-gradient' in item.proto.body for item in app.get('html')))
        widget('radio', '매핑 단계').set_value('확인 및 추가').run()
        widget('button', '선택 영역 분류 및 추가').click().run()
        self.assertFalse(app.exception)
        records = list(app.session_state.records.values())
        self.assertEqual([(record['name'], record['group']) for record in records], [('PP', '배합 비율')])
        self.assertEqual(app.tabs[len(MAPPING_TABS)].dataframe[0].value.iloc[4, :].tolist(), ['EXP_1', '0'])
        self.assertTrue(any('배합 단위' in line.value for line in app.markdown))

    def test_source_group_colors_follow_both_orientations(self):
        source = Workbook()
        rows = [
            ('이름', 'PP', 'GF', '혼합 속도', '인장강도', '보조 변수', '기록값'),
            ('유형', '원료', '배합 비율', '공정 변수', '물성', '기타 변수', ''),
            ('카테고리', '수지', '충전재', '혼합', '기계 물성', '', ''),
            ('단위', 'wt%', 'wt%', 'rpm', 'MPa', '%', '%'),
            ('EXP_1', 25, 10, 110, 32, 2, 8),
        ]
        for orientation in ('rows', 'columns'):
            with self.subTest(orientation=orientation):
                sheet = source.create_sheet(f'Formulation {orientation}')
                for values in (rows if orientation == 'rows' else zip(*rows)):
                    sheet.append(values)
                layout = Layout(
                    orientation=orientation, type=2, category=3, unit=4, start=5, end=5, last_var=7,
                )
                records = extract(sheet, layout)
                visible = range(1, 8)
                bands, ids = color_bands(sheet, sheet, layout, None, records, visible, visible)
                draft_bands, draft_ids = color_bands(sheet, sheet, layout, '원료', records, visible, visible)
                for index, group in enumerate(('원료', '배합 비율', '공정 변수', '물성', '미분류', '원료'), 2):
                    for offset, color in enumerate(PALETTE[group], 1):
                        coordinate = (offset, index) if orientation == 'rows' else (index, offset)
                        self.assertIn(color, cell_style(*coordinate, bands, ids))
                ratio_value = (5, 3) if orientation == 'rows' else (3, 5)
                self.assertIn(PALETTE['원료'][-1], cell_style(*ratio_value, draft_bands, draft_ids))
                protected, protected_ids = color_bands(
                    sheet, sheet, layout, '원료', records, visible, visible, protect_saved=True,
                )
                self.assertIn(PALETTE['배합 비율'][-1], cell_style(*ratio_value, protected, protected_ids))
                self.assertEqual([record['type'] for record in records[:2]], ['Ingredients', 'Ingredients'])

    def test_optional_processing_tab_and_reuse_company_preset(self):
        def workbook(experiment_id, value, include_property=False):
            source = Workbook()
            sheet = source.active
            sheet.title = 'Factory'
            sheet.append(('실험', '공정온도'))
            sheet.append((experiment_id, value))
            source.create_sheet('IDs').append((experiment_id,))
            if include_property:
                properties = source.create_sheet('Results')
                properties.append(('실험', '측정 결과'))
                properties.append((experiment_id, 5))
            data = BytesIO()
            source.save(data)
            return 'factory.xlsx', data.getvalue(), XLSX

        def widget(app, kind, label):
            return next(item for item in getattr(app, kind) if item.label == label)

        with TemporaryDirectory() as directory, patch('presets.PRESET_DIRECTORY', Path(directory)):
            app = AppTest.from_file(str(APP), default_timeout=25).run()
            app.file_uploader[0].set_value(workbook('A-1', 110, include_property=True)).run()
            area_key = f'{app.session_state.source.token}_mapping_area'
            app.session_state[area_key] = '별도 영역'
            app.run()
            widget(app, 'radio', '파싱할 영역').set_value('공정 (Processing)').run()
            widget(app, 'radio', '매핑 단계').set_value('확인 및 추가').run()
            widget(app, 'button', '영역 파싱 저장').click().run()
            self.assertFalse(app.exception)
            self.assertEqual([r['type'] for r in app.session_state.records.values()], ['Processing'])
            widget(app, 'radio', '파싱할 영역').set_value('원료 (Ingredients)').run()
            widget(app, 'checkbox', '이 영역 정보 없음 (출력에서 제외)').check().run()
            widget(app, 'radio', '출력 양식').set_value('separated').run()
            self.assertFalse(any('Formulation' in tab.label for tab in app.tabs))
            self.assertTrue(any('Processing' in tab.label for tab in app.tabs))
            self.assertEqual(len(app.session_state.records), 1)


            widget(app, 'selectbox', '원본 시트').select('Results').run()
            widget(app, 'radio', '파싱할 영역').set_value('물성 (Properties)').run()
            widget(app, 'radio', '매핑 단계').set_value('확인 및 추가').run()
            widget(app, 'button', '영역 파싱 저장').click().run()
            widget(app, 'selectbox', '목록 시트').select('IDs').run()
            widget(app, 'button', '실험 목록 적용').click().run()
            widget(app, 'radio', '출력 빈 값 처리').set_value('mean').run()
            widget(app, 'text_input', '저장할 회사명').set_value('공정 회사').run()
            widget(app, 'button', '프리셋 저장').click().run()
            saved = next(Path(directory).glob('*.json')).read_text(encoding='utf-8')
            self.assertNotIn('A-1', saved)
            self.assertNotIn('110', saved)

            reopened = AppTest.from_file(str(APP), default_timeout=25).run()
            reopened.file_uploader[0].set_value(workbook('B-1', 220)).run()
            widget(reopened, 'selectbox', '적용할 회사').select('공정 회사').run()
            widget(reopened, 'button', '현재 매핑을 프리셋으로 교체').click().run()
            self.assertFalse(reopened.session_state.records)
            self.assertIn('Results', reopened.error[0].value)
            widget(reopened, 'multiselect', '프리셋에서 적용할 영역').set_value(['공정 (Processing)']).run()
            widget(reopened, 'button', '현재 매핑을 프리셋으로 교체').click().run()
            self.assertFalse(reopened.exception)
            records = list(reopened.session_state.records.values())
            self.assertEqual([(r['type'], r['values']) for r in records], [('Processing', {'B-1': 220})])
            self.assertEqual(reopened.session_state.manifest, {'B-1': 'IDs!A1'})
            self.assertEqual(reopened.session_state.absent, {'Ingredients'})
            self.assertEqual(widget(reopened, 'radio', '출력 빈 값 처리').value, 'mean')

    def test_fill_impact(self):
        from app import fill_counts
        records = [{'values': {'a': 0, 'b': None}}, {'values': {'a': '--'}}]
        for policy, total in [('keep', 0), ('zero', 4), ('mean', 2)]:
            self.assertEqual(fill_counts(records, ['a', 'b', 'c'], policy), (4, total))

    def test_jump_and_invalid_column(self):
        book = Workbook()
        book.active['DZ151'] = 'end'
        file = BytesIO()
        book.save(file)
        app = AppTest.from_file(str(APP), default_timeout=25).run()
        app.file_uploader[0].set_value(('wide.xlsx', file.getvalue(), XLSX)).run()
        for address, first in [('dz', 'DQ'), ('EA', 'DQ'), ('1', 'A')]:
            next(w for w in app.text_input if w.label == '열로 이동').set_value(address).run()
            self.assertFalse(app.exception)
            self.assertEqual(app.dataframe[0].value.columns[0], first)
            self.assertEqual(bool(app.error), address == 'EA')

    def test_reset_keeps_file(self):
        book = Workbook()
        book.active.append(['ID', 'PP'])
        book.active.append(['EXP_1', 20])
        file = BytesIO()
        book.save(file)
        app = AppTest.from_file(str(APP), default_timeout=25).run()
        app.file_uploader[0].set_value(('sample.xlsx', file.getvalue(), XLSX)).run()
        for label in ['선택 영역 분류 및 추가', '초기화 확정']:
            next(w for w in app.button if w.label == label).click().run()
            self.assertFalse(app.exception)
            self.assertEqual(bool(app.session_state.records), label != '초기화 확정')
        self.assertTrue(app.session_state.source)
        self.assertFalse(app.session_state.blocks)

    def test_bilingual_reuse_between_all_separate_areas(self):
        book = Workbook()
        sheet = book.active
        for row in [('ID', 'Name', 'LAB-A', 'LAB-B'), ('', 'PP', 0, 25),
                    ('', 'Mixing speed', 100, 110), ('', 'Tensile strength', 31, 32)]:
            sheet.append(row)
        copy = book.copy_worksheet(sheet)
        copy.title = 'Second sheet'
        data = BytesIO()
        book.save(data)
        app = AppTest.from_file(str(APP), default_timeout=25).run()
        app.file_uploader[0].set_value(('mapping.xlsx', data.getvalue(), XLSX)).run()

        def widget(kind, label):
            return next(item for item in getattr(app, kind) if item.label == label)

        area_key = f'{app.session_state.source.token}_mapping_area'
        app.session_state[area_key] = '별도 영역'
        app.run()
        widget('checkbox', '이 영역 정보 없음 (출력에서 제외)').check().run()
        widget('radio', '파싱할 영역').set_value('공정 (Processing)').run()
        widget('radio', '실험 배치 방향').set_value('columns').run()
        widget('text_input', '첫 실험 데이터 열').set_value('C').run()
        widget('text_input', '마지막 실험 데이터 열').set_value('D').run()
        widget('text_area', '원본 ID → 출력 ID').set_value('LAB-A\tEXP_1').run()

        widget('radio', '파싱할 영역').set_value('물성 (Properties)').run()
        widget('selectbox', '실험 설정을 가져올 영역').select(('Sheet', '공정 (Processing)')).run()
        widget('button', '실험 설정 가져오기').click().run()
        self.assertFalse(app.exception)

        self.assertEqual(widget('text_input', '첫 실험 데이터 열').value, 'C')
        self.assertEqual(widget('text_area', '원본 ID → 출력 ID').value, 'LAB-A\tEXP_1')

        app.radio(key='ui_language').set_value('English').run()
        self.assertFalse(app.exception)
        self.assertEqual(app.title[0].value, 'Excel Template Converter')
        self.assertEqual(widget('radio', 'Area to map').value, '물성 (Properties)')
        self.assertEqual(widget('text_input', 'First experiment data column').value, 'C')
        widget('selectbox', 'Source sheet').select('Second sheet').run()
        widget('radio', 'Area to map').set_value('원료 (Ingredients)').run()
        widget('checkbox', 'No data for this area (exclude from export)').uncheck().run()
        widget('selectbox', 'Copy experiment settings from').select(('Sheet', '물성 (Properties)')).run()
        widget('button', 'Copy experiment settings').click().run()
        self.assertEqual(widget('text_input', 'First experiment data column').value, 'C')
        self.assertEqual(widget('text_input', 'Last experiment data column').value, 'D')
        widget('radio', 'Mapping step').set_value('변수 범위').run()
        widget('number_input', 'First measurement variable row').set_value(2).run()
        widget('number_input', 'Last measurement variable row').set_value(2).run()
        widget('radio', 'Mapping step').set_value('헤더와 메타데이터').run()
        widget('text_input', 'Variable name header column').set_value('B').run()
        widget('radio', 'Mapping step').set_value('확인 및 추가').run()
        widget('button', 'Save area mapping').click().run()
        self.assertFalse(app.exception)
        self.assertIn('Single template', [tab.label for tab in app.tabs])
        self.assertEqual(list(app.session_state.records.values())[0]['values'], {'EXP_1': 0, 'LAB-B': 25})
        issue_frame = next(frame.value for frame in app.dataframe if 'Severity' in frame.value.columns)
        self.assertIn('Output units are blank.', issue_frame['Details'].tolist())
        app.radio(key='ui_language').set_value('한국어').run()
        self.assertFalse(app.exception)
        self.assertIn('단일템플릿', [tab.label for tab in app.tabs])
