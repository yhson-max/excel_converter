from locale_text import t, local, message, error_text, english, set_language, translator

from dataclasses import asdict, dataclass
from hashlib import sha256
from io import BytesIO
from itertools import islice
import re

import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from engine import (
    FILL_POLICIES, GROUP_TYPES, SHEETS, Issue, Layout, bounds, check_records, classify_variable, detect,
    export, extract, limits, parse_aliases, position, read_ids, template_rows, text,
    variable_headers, blank_replacement,
)
from presets import PRESET_DIRECTORY, Block, Reference, list_presets, load_preset, save_preset

MAPPING_AREAS = {
    '혼합 영역': (),
    '원료 (Ingredients)': ('원료', '배합 비율'),
    '공정 (Processing)': ('공정 변수',),
    '물성 (Properties)': ('물성',),
}
MAPPING_TABS = ('혼합 영역', '별도 영역')
AREA_TYPES = {area: GROUP_TYPES[groups[0]] for area, groups in MAPPING_AREAS.items() if groups}
ORIENTATIONS = {'rows': '실험별 행', 'columns': '실험별 열'}
EDIT_FIELDS = ('include', 'group', 'name', 'category', 'unit')
PALETTE = {
    # Variable name, type, category, unit, data.
    '원료': ('#166534', '#15803D', '#86EFAC', '#BBF7D0', '#DCFCE7'),
    '배합 비율': ('#065F46', '#047857', '#6EE7B7', '#A7F3D0', '#D1FAE5'),
    '공정 변수': ('#9A3412', '#C2410C', '#FDBA74', '#FED7AA', '#FFEDD5'),
    '물성': ('#6B21A8', '#7E22CE', '#D8B4FE', '#E9D5FF', '#F3E8FF'),
    '미분류': ('#334155', '#475569', '#94A3B8', '#CBD5E1', '#E2E8F0'),
}
HEADER_ROLES = ('name', 'type', 'category', 'unit')
ID_COLOR = '#111827'
STAGES = ('실험 ID와 범위', '변수 범위', '헤더와 메타데이터', '확인 및 추가')
AUTO_GROUP = '헤더·단위로 제안'
PREVIEW_ROWS = 150
PREVIEW_COLS = 40


@dataclass
class SourceWorkbook:
    token: str
    values: Workbook
    formulas: Workbook
    sizes: dict[str, tuple[int, int]]
    suggestions: dict[str, tuple[Layout, str]]


def clear_workbook():
    previous = st.session_state.pop('source', None)
    if previous:
        for key in list(st.session_state):
            if key.startswith((previous.token, f'review_{previous.token}_', 'confirm_')):
                del st.session_state[key]
    for key in ('records', 'blocks', 'manifest', 'reference', 'absent', 'revision', 'notice'):
        st.session_state.pop(key, None)


def load_source(upload):
    raw = upload.getvalue()
    token = sha256(raw).hexdigest()
    current = st.session_state.get('source')
    if current is None or current.token != token:
        clear_workbook()
        st.session_state.records = {}
        st.session_state.blocks = []
        st.session_state.manifest = None
        st.session_state.reference = None
        st.session_state.absent = set()
        st.session_state.revision = 0
        with BytesIO(raw) as buffer:
            values = load_workbook(buffer, data_only=True)
            buffer.seek(0)
            formulas = load_workbook(buffer, data_only=False)
        current = SourceWorkbook(token, values, formulas, {}, {})
        st.session_state.source = current
    return current


def source_address(orientation, experiment, variable):
    row, column = position(orientation, experiment, variable)
    return f'{get_column_letter(column)}{row}'


def display_axis(axis, index):
    return get_column_letter(index) if axis == '열' else str(index)


def color_bands(ws, formula_ws, layout, selected_group, records, row_numbers, col_numbers, protect_saved=False):
    bands = {}
    ids = []
    visible = {'rows': col_numbers, 'columns': row_numbers}
    saved_draft_variables = set()
    for record in records:
        if record['origin'][0] != ws.title or not record['include']:
            continue
        mapped = record['layout']
        row, col = record['origin'][2:]
        _, variable = position(mapped.orientation, row, col)
        if mapped == layout and record.get('mapping_group') == selected_group:
            saved_draft_variables.add(variable)
        if variable in visible[mapped.orientation]:
            bands.setdefault((mapped.orientation, variable), []).append((mapped, record['group'], 3 if protect_saved else 1))
        if mapped not in ids:
            ids.append(mapped)
    if layout:
        if layout not in ids:
            ids.append(layout)
        for variable in visible[layout.orientation]:
            if layout.first_var <= variable <= layout.last_var and variable != layout.id:
                cells = variable_headers(ws, layout, variable, formula_ws)
                data = {field: text(cell.value) for field, cell in cells.items()}
                group, _ = classify_variable(
                    data['name'], ws.title, data.get('type', ''), data.get('unit', ''),
                    data.get('category', ''), selected=selected_group,
                )
                priority = 2 if selected_group and variable not in saved_draft_variables else 0
                bands.setdefault((layout.orientation, variable), []).append((layout, group, priority))
    return bands, ids


def cell_style(row, column, bands, ids):
    matches = []
    for orientation in ('rows', 'columns'):
        e, v = position(orientation, row, column)
        for mapped, group, priority in bands.get((orientation, v), ()):
            role = next((i for i, field in enumerate(HEADER_ROLES) if e == getattr(mapped, field)), None)
            if role is not None or mapped.start <= e <= mapped.end:
                matches.append((role is not None, priority, group, role))
    if matches:
        _, _, group, role = max(matches, key=lambda match: (match[1] == 3, *match[:2]))
        color = PALETTE[group][role if role is not None else -1]
        foreground = 'white' if role in (0, 1) else '#172033'
        return f'background-color: {color}; color: {foreground}'
    for mapped in ids:
        e, v = position(mapped.orientation, row, column)
        if mapped.start <= e <= mapped.end and v == mapped.id:
            return f'background-color: {ID_COLOR}; color: white'
    return ''


def parse_column(value, maximum, minimum=1):
    value = value.strip().upper()
    if re.fullmatch(r'[A-Z]{1,3}', value):
        column = column_index_from_string(value)
    elif re.fullmatch(r'[0-9]{1,6}', value):
        column = int(value)
    else:
        raise ValueError('열은 A, AA 같은 문자 또는 1, 27 같은 숫자로 입력하세요.')
    if not minimum <= column <= maximum:
        allowed = f'A–{get_column_letter(maximum)}'
        extra_ko = ' 또는 0(없음)' if minimum == 0 else ''
        extra_en = ' or 0 (none)' if minimum == 0 else ''
        raise ValueError(message(f'입력할 수 있는 열은 {allowed}{extra_ko}입니다.',
                                 f'Enter a column in {allowed}{extra_en}.'))
    return column


def column_field(container, title, key, initial, maximum, description, minimum=1):
    if key not in st.session_state:
        st.session_state[key] = display_axis('열', initial) if initial else '0'
    value = container.text_input(
        title, key=key, max_chars=8,
        help=local(f'{description} Excel 열 문자 또는 숫자(A=1, AA=27)를 사용할 수 있습니다.', f'{description} Use Excel column letters or numbers (A=1, AA=27).'),
    )
    return parse_column(value, maximum, minimum)


def source_grid(container, ws, formula_ws, size, layout, groups, key, field_key, records,
                *, paint_draft=True, protect_saved=False):
    nr, nc = size
    with container:
        st.subheader(t('01  원본 범위 확인'), anchor='source-grid')
        st.caption(f'{ws.title} · A1:{get_column_letter(nc)}{nr}')
        legend = [
            f'<span style="display:inline-block;margin:0 6px 6px 0;padding:3px 9px;'
            f'border-radius:5px;background:{dark};color:white">{t(group)}</span>'
            for group, (dark, *_) in (*PALETTE.items(), ('실험 ID', (ID_COLOR,)))
        ]
        st.html(''.join(legend))
        offsets = st.columns(2)
        first_row = 1
        if nr > PREVIEW_ROWS:
            first_row = int(offsets[0].number_input(t('미리보기 시작 행'), 1, nr, key=f'{key}_top'))
        page_key = f'{key}_column_page'
        last_page = (nc - 1) // PREVIEW_COLS
        if last_page:
            jump = f'{key}_jump'
            def go_to_column():
                try:
                    col = parse_column(st.session_state[jump], nc)
                except ValueError:
                    return
                st.session_state[page_key] = (col - 1) // PREVIEW_COLS
                st.session_state[jump] = ''
            address = offsets[0].text_input(t('열로 이동'), placeholder=t('열 문자 또는 번호 입력 후 Enter'),
                                            key=jump, on_change=go_to_column)
            if address:
                try:
                    parse_column(address, nc)
                except ValueError as error:
                    offsets[0].error(error_text(error))
            st.caption(t('드래그는 현재 화면 안에서만 가능합니다. 여러 페이지에 걸치면 매핑에서 실험 범위와 변수 범위의 시작·끝 좌표를 직접 입력하세요.'))
        page = min(st.session_state.get(page_key, 0), last_page)
        first_col = page * PREVIEW_COLS + 1
        last_col = min(nc, first_col + PREVIEW_COLS - 1)
        if last_page:
            def move_columns(step):
                st.session_state[page_key] = page + step

            previous, page_range, following = offsets[1].columns([1, 2, 1], gap='small')
            previous.button(
                t('← 이전'), key=f'{key}_previous_columns', disabled=page == 0,
                on_click=move_columns, args=(-1,), help=t('이전 열 범위를 표시합니다.'),
            )
            page_range.caption(
                local(f'{get_column_letter(first_col)}–{get_column_letter(last_col)}열 · {page + 1}/{last_page + 1}', f'Columns {get_column_letter(first_col)}–{get_column_letter(last_col)} · {page + 1}/{last_page + 1}')
            )
            following.button(
                t('다음 →'), key=f'{key}_next_columns', disabled=page == last_page,
                on_click=move_columns, args=(1,), help=t('다음 열 범위를 표시합니다.'),
            )
        row_numbers = range(first_row, min(nr + 1, first_row + PREVIEW_ROWS))
        col_numbers = range(first_col, last_col + 1)
        frame = pd.DataFrame(
            [[text(ws.cell(r, c).value) for c in col_numbers] for r in row_numbers],
            columns=[get_column_letter(c) for c in col_numbers], index=pd.Index(row_numbers, name=t('행')),
        )
        bands, ids = color_bands(
            ws, formula_ws, layout if paint_draft else None, groups, records, row_numbers, col_numbers,
            protect_saved=protect_saved,
        )

        def style(row):
            return [cell_style(row.name, col, bands, ids) for col in col_numbers]

        selection_key = f'{key}_grid_revision'
        selection_revision = st.session_state.get(selection_key, 0)
        grid = st.dataframe(
            frame.style.apply(style, axis=1), width='stretch', height=340,
            key=f'{key}_grid_{first_row}_{first_col}_{selection_revision}',
            on_select='rerun', selection_mode=('multi-cell', 'multi-column'),
        )
        if layout is None:
            return
        st.caption(t('그룹마다 색을 적용하고, 같은 그룹의 변수명·유형·카테고리·단위·데이터를 서로 다른 명도로 표시합니다.'))
        selected = [
            position(layout.orientation, first_row + row, column_index_from_string(column))
            for row, column in grid.selection.cells
        ]

        def apply_selection():
            experiments, variables = zip(*selected)
            for name, value in {
                'start': min(experiments), 'end': max(experiments),
                'first_var': min(variables), 'last_var': max(variables),
            }.items():
                st.session_state[f'{field_key}_draft'][name] = value
                is_column = (layout.orientation == 'rows') == (name in ('first_var', 'last_var'))
                if is_column:
                    letter = get_column_letter(value)
                    st.session_state[f'{field_key}_{name}_column'] = letter
                    st.session_state[f'{field_key}_draft'][f'{name}_text'] = letter
                    st.session_state[f'{field_key}_draft'].setdefault('column_errors', {}).pop(name, None)
                else:
                    st.session_state[f'{field_key}_{name}'] = value
            st.session_state[selection_key] = selection_revision + 1

        st.button(
            t('선택 셀을 측정값 범위에 적용'), disabled=not selected, on_click=apply_selection,
            help=t('드래그한 직사각형을 실험 시작·끝과 변수 시작·끝에 적용합니다.'),
        )


def reuse_experiment_settings(source, ws, size, area, mapping_key):
    """Copy the experiment coordinates without changing the target variable mapping."""
    history = st.session_state.setdefault(f'{source.token}_experiment_settings', {})
    choices = {key: history[key] for key in reversed(history) if key[1] != area}
    for block in reversed(st.session_state.blocks):
        other = next((name for name, groups in MAPPING_AREAS.items() if block.group in groups), None)
        if other and other != area:
            choices.setdefault((block.sheet, other), asdict(block.layout) | {'aliases': ''})
    if not choices:
        st.caption(t('다른 영역에서 실험 설정을 입력하면 여기에서 가져올 수 있습니다.'))
        return

    selected = st.selectbox(t('실험 설정을 가져올 영역'), list(choices),
                            format_func=lambda item, translate=translator(): f'{translate(item[1])} · {item[0]}',
                            key=f'{mapping_key}_reuse_source')
    settings = choices[selected]
    exp_limit, var_limit = limits(settings['orientation'], size)
    fits = 1 <= settings['id'] <= var_limit and 1 <= settings['start'] <= settings['end'] <= exp_limit
    if not fits:
        st.warning(local('선택한 설정의 좌표가 현재 시트 범위를 벗어납니다.',
                         'The selected coordinates are outside the current sheet.'))
    orientation = settings['orientation']
    field_key = f'{mapping_key}_{orientation}'

    def apply():
        st.session_state[f'{mapping_key}_orientation'] = orientation
        st.session_state[f'{mapping_key}_reuse_pending'] = settings.copy()
        for field in ('id', 'start', 'end', 'aliases'):
            for suffix in ('', '_column'):
                st.session_state.pop(f'{field_key}_{field}{suffix}', None)
        st.session_state.pop(f'{field_key}_issue', None)

    st.button(t('실험 설정 가져오기'), key=f'{mapping_key}_reuse', on_click=apply, disabled=not fits,
              help=t('실험 방향, ID 위치, 데이터 시작·끝과 ID 대응표를 복사합니다.'))


def mapping_controls(source, ws, size, area):
    choices = MAPPING_AREAS[area]
    sheet_key = f'{source.token}_{ws.title}_{area}'
    if min(size) < 2:
        st.info(t('측정값 영역에는 실험 ID 및 변수 헤더가 필요합니다.'))
        return None, None, None, None, [], False
    mode = st.radio(
        t('매핑 시작 방식'), ['자동 후보', '수동'], index=int(bool(choices)), horizontal=True, format_func=translator(), key=f'{sheet_key}_mode',
        help=t('자동 후보는 ID 패턴과 헤더를 추정합니다. 수동은 단계별로 원본 좌표를 지정합니다.'),
    )
    if mode == '자동 후보' or choices:
        if ws.title not in source.suggestions:
            source.suggestions[ws.title] = detect(ws, size)
        base, reason = source.suggestions[ws.title]
        if mode == '자동 후보':
            st.caption(t(reason))
    else:
        base = Layout(end=size[0], last_var=size[1])
    mapping_key = f'{sheet_key}_{mode}'
    if choices:
        reuse_experiment_settings(source, ws, size, area, mapping_key)
    orientation = st.radio(
        t('실험 배치 방향'), list(ORIENTATIONS), index=int(base.orientation == 'columns'),
        format_func={key: t(label) for key, label in ORIENTATIONS.items()}.get, horizontal=True, key=f'{mapping_key}_orientation',
        help=t('ID가 한 열에 아래로 나열되면 실험별 행, 한 행에 오른쪽으로 나열되면 실험별 열입니다.'),
    )
    exp_limit, var_limit = limits(orientation, size)
    if orientation != base.orientation:
        base = Layout(orientation=orientation, end=exp_limit, last_var=var_limit)
    exp_axis, var_axis = ('행', '열') if orientation == 'rows' else ('열', '행')
    field_key = f'{mapping_key}_{orientation}'
    defaults = asdict(base)
    for field in ('name', 'type', 'category', 'unit', 'start', 'end'):
        defaults[field] = min(defaults[field], exp_limit)
    for field in ('id', 'first_var', 'last_var'):
        defaults[field] = min(defaults[field], var_limit)
    draft = st.session_state.setdefault(f'{field_key}_draft', {**defaults, 'aliases': '', 'group': choices[0] if choices else AUTO_GROUP})
    copied = st.session_state.pop(f'{mapping_key}_reuse_pending', None)
    shared_fields = ('id', 'start', 'end', 'aliases')
    if copied:
        for field in shared_fields:
            draft[field] = copied[field]
            draft.pop(f'{field}_text', None)
            draft.get('column_errors', {}).pop(field, None)
        st.session_state[f'{field_key}_stage'] = STAGES[0]
        st.success(t('실험 설정을 가져왔습니다. 변수 범위와 헤더를 확인한 뒤 저장하세요.'))
    stage = st.radio(
        t('매핑 단계'), STAGES, index=3 if mode == '자동 후보' else 0, horizontal=True,
        key=f'{field_key}_stage', format_func=translator(),
    )

    def remembered(container, widget, field, title, *args, **kwargs):
        key = f'{field_key}_{field}'
        if key not in st.session_state:
            st.session_state[key] = draft[field]

        def store_value():
            draft[field] = st.session_state[key]

        return getattr(container, widget)(title, *args, key=key, on_change=store_value, **kwargs)

    column_errors = draft.setdefault('column_errors', {})

    def coordinate(container, field, title, maximum, description, minimum=1):
        is_variable_axis = field in ('id', 'first_var', 'last_var')
        axis = var_axis if is_variable_axis else exp_axis
        if axis == '행':
            return remembered(container, 'number_input', field, title, minimum, maximum, help=description)
        input_key = f'{field_key}_{field}_column'
        if input_key not in st.session_state and f'{field}_text' in draft:
            st.session_state[input_key] = draft[f'{field}_text']
        try:
            draft[field] = column_field(
                container, title, input_key, draft[field], maximum, description, minimum,
            )
            column_errors.pop(field, None)
        except ValueError as error:
            column_errors[field] = error.args[0]
            container.error(error_text(error))
        draft[f'{field}_text'] = st.session_state[input_key]
        return draft[field]

    if stage == STAGES[0]:
        columns = st.columns(3)
        coordinate(columns[0], 'id', local(f'ID가 들어 있는 {var_axis}', f'Experiment ID {t(var_axis)}'), var_limit,
               t('실험 번호 또는 샘플 ID가 반복되는 한 줄의 위치입니다. 열은 A=1, B=2입니다.'))
        coordinate(columns[1], 'start', local(f'첫 실험 데이터 {exp_axis}', f'First experiment data {t(exp_axis)}'), exp_limit,
               t('첫 ID와 첫 측정값을 읽는 위치입니다. 헤더는 범위에서 제외합니다.'))
        coordinate(columns[2], 'end', local(f'마지막 실험 데이터 {exp_axis}', f'Last experiment data {t(exp_axis)}'), exp_limit,
               t('마지막 ID와 마지막 측정값을 읽는 위치입니다. 이 위치도 포함합니다.'))
        with st.expander(t('실험 ID 대응표 (선택)')):
            remembered(st, 'text_area', 'aliases', t('원본 ID → 출력 ID'),
                       placeholder='LAB-A\tEXP_1\nLAB-B\tEXP_2',
                       help=t('Excel에서 원본 ID와 출력 ID 두 열을 헤더 없이 복사해 붙여넣으세요.'))
    elif stage == STAGES[1]:
        columns = st.columns(2)
        coordinate(columns[0], 'first_var', local(f'첫 측정 변수 {var_axis}', f'First measurement variable {t(var_axis)}'), var_limit,
               t('추가할 블록의 첫 원료, 비율, 공정 변수 또는 물성입니다. 실험 ID 위치를 제외하세요.'))
        coordinate(columns[1], 'last_var', local(f'마지막 측정 변수 {var_axis}', f'Last measurement variable {t(var_axis)}'), var_limit,
               t('같은 블록의 마지막 변수입니다. 범위가 떨어져 있으면 블록을 나누어 추가하세요.'))
    elif stage == STAGES[2]:
        columns = st.columns(2)
        fields = (
            ('name', t('변수 이름이 적힌'), t('각 변수의 이름을 가져옵니다. 예를 들어 PP, 혼합 온도, 인장강도입니다.'), 1),
            ('type', t('출력 유형이 적힌'), t('원료·공정·물성처럼 변수의 큰 분류가 있는 줄입니다. 없으면 0을 입력하세요.'), 0),
            ('category', t('세부 카테고리가 적힌'), t('수지, 첨가제, 기계적 물성처럼 출력 Category에 넣을 줄입니다. 없으면 0입니다.'), 0),
            ('unit', t('단위가 적힌'), t('wt%, °C, MPa처럼 각 변수의 단위가 있는 줄입니다. 없으면 0입니다.'), 0),
        )
        for index, (field, title, help_text, minimum) in enumerate(fields):
            coordinate(columns[index % 2], field, local(f'{title} 헤더 {exp_axis}', f'{title} header {t(exp_axis)}'), exp_limit, help_text, minimum)
    elif len(choices) != 1:
        remembered(
            st, 'selectbox', 'group', t('이 블록의 그룹'), choices or (AUTO_GROUP, *GROUP_TYPES), format_func=translator(),
            help=t('한 블록이 한 그룹이면 직접 지정하세요. 여러 그룹이 섞이면 헤더와 단위로 제안합니다.'),
        )

    if choices:
        history = st.session_state[f'{source.token}_experiment_settings']
        if (draft['start'] <= draft['end']
                and not any(field in column_errors for field in shared_fields)):
            history.pop((ws.title, area), None)
            history[(ws.title, area)] = {'orientation': orientation, **{field: draft[field] for field in shared_fields}}
    layout = Layout(**{field: draft[field] for field in defaults})
    group = None if draft['group'] == AUTO_GROUP else draft['group']
    a = source_address(orientation, layout.start, layout.first_var)
    b = source_address(orientation, layout.end, layout.last_var)
    if stage == STAGES[3]:
        st.write(local(f'**측정값 범위** {a}:{b} · **실험 ID {t(var_axis)}** {display_axis(var_axis, layout.id)}', f'**Measurement range** {a}:{b} · **Experiment ID {t(var_axis)}** {display_axis(var_axis, layout.id)}'))
        headings = ' · '.join(
            f'{t(title)} {display_axis(exp_axis, getattr(layout, field))}'
            for field, title in (('name', t('변수명')), ('type', t('유형')), ('category', t('카테고리')), ('unit', t('단위')))
            if getattr(layout, field)
        )
        st.caption(local(f'헤더 {exp_axis} · {headings}', f'Header {t(exp_axis)} · {headings}'))
        if len(choices) == 1:
            st.caption(local(f'출력 그룹 · {choices[0]}', f'Output group · {t(choices[0])}'))
    else:
        st.caption(local(f'현재 측정값 범위 {a}:{b} · 열 번호는 A=1, B=2입니다.', f'Measurement range {a}:{b} · A=1, B=2.'))

    additions = None
    error_key = f'{field_key}_issue'
    signature = (layout, draft['aliases'], group)
    if stage == STAGES[3] and column_errors:
        st.error(t('열 좌표를 수정하세요. ') + ' / '.join(map(t, column_errors.values())))
    button = t('영역 파싱 저장') if choices else t('선택 영역 분류 및 추가')
    if stage == STAGES[3] and st.button(button, type='primary', key=f'{field_key}_add', disabled=bool(column_errors)):
        try:
            additions = extract(
                ws, layout, aliases=parse_aliases(draft['aliases']),
                formula_ws=source.formulas[ws.title], size=size, group=group,
            )
            if not additions:
                raise ValueError(t('선택한 영역에서 이름이 있는 변수를 찾지 못했습니다.'))
            st.session_state.pop(error_key, None)
        except ValueError as error:
            st.session_state[error_key] = (signature, Issue(
                '오류', '영역 매핑', f'{ws.title}!{a}:{b}', (error.args[0] if len(error.args) == 1 else str(error)),
                t('실험 ID와 범위, 변수 범위, 헤더 또는 ID 대응표를 확인하세요.'),
            ))
    saved_error = st.session_state.get(error_key)
    issues = [saved_error[1]] if saved_error and saved_error[0] == signature else []
    paint_draft = not choices or mode == '자동 후보' or any(draft[k] != defaults[k] for k in defaults)
    return layout, field_key, group, additions, issues, paint_draft


def experiment_manifest(source):
    issue = None
    with st.expander(t('실험 목록 교차검증 (선택)')):
        st.caption(t('기준 실험 목록이 들어 있는 시트의 ID 범위를 지정하세요. 출력은 이 목록의 ID와 순서를 따릅니다.'))
        columns = st.columns(2)
        name = columns[0].selectbox(t('목록 시트'), source.values.sheetnames, key=f'{source.token}_manifest_sheet')
        orientation = columns[1].radio(
            t('목록 방향'), list(ORIENTATIONS), format_func={key: t(label) for key, label in ORIENTATIONS.items()}.get,
            horizontal=True, key=f'{source.token}_manifest_orientation',
        )
        if name not in source.sizes:
            source.sizes[name] = bounds(source.formulas[name])
        exp_limit, var_limit = limits(orientation, source.sizes[name])
        key = f'{source.token}_{name}_{orientation}_manifest'
        columns = st.columns(3)
        exp_axis, var_axis = ('행', '열') if orientation == 'rows' else ('열', '행')
        def reference_coordinate(container, field, axis, title, maximum, initial, description):
            input_key = f'{key}_{field}'
            if axis == '열':
                try:
                    return column_field(container, title, f'{input_key}_column', initial, maximum, description)
                except ValueError as error:
                    container.error(error_text(error))
                    return None
            st.session_state.setdefault(input_key, initial)
            return int(container.number_input(title, 1, maximum, key=input_key, help=description))

        index = reference_coordinate(
            columns[0], 'index', var_axis, local(f'기준 ID가 있는 {var_axis}', f'Reference ID {t(var_axis)}'), var_limit, 1,
            t('기준 실험 목록의 ID가 한 줄로 나열된 위치입니다.'),
        )
        start = reference_coordinate(
            columns[1], 'start', exp_axis, local(f'첫 기준 ID {t(exp_axis)}', f'First reference ID {t(exp_axis)}'), exp_limit, 1,
            t('헤더를 제외한 첫 ID의 위치입니다.'),
        )
        end = reference_coordinate(
            columns[2], 'end', exp_axis, local(f'마지막 기준 ID {t(exp_axis)}', f'Last reference ID {t(exp_axis)}'), exp_limit, exp_limit,
            t('기준 목록에 포함할 마지막 ID입니다.'),
        )
        issue_key = f'{key}_issue'
        signature = (index, start, end)
        actions = st.columns(2)
        if actions[0].button(t('실험 목록 적용'), disabled=None in signature):
            try:
                st.session_state.manifest = read_ids(
                    source.values[name], orientation, index, start, end, source.sizes[name],
                )
                st.session_state.reference = Reference(name, orientation, index, start, end)
                st.session_state.pop(issue_key, None)
            except ValueError as error:
                a, b = (source_address(orientation, e, index) for e in (start, end))
                st.session_state[issue_key] = (signature, Issue(
                    '오류', '기준 실험 목록', f'{name}!{a}:{b}', (error.args[0] if len(error.args) == 1 else str(error)),
                    t('기준 목록의 방향, 시작과 끝, 비어 있거나 중복된 ID를 확인하세요.'),
                ))
        if actions[1].button(t('실험 목록 해제'), disabled=st.session_state.manifest is None):
            st.session_state.manifest = None
            st.session_state.reference = None
            st.session_state.pop(issue_key, None)
        saved_error = st.session_state.get(issue_key)
        if saved_error and saved_error[0] == signature:
            issue = saved_error[1]
        manifest = st.session_state.manifest
        if manifest:
            st.caption(local(f'적용된 목록 ID {len(manifest)}개 · {next(iter(manifest.values()))}–{next(reversed(manifest.values()))}', f'{len(manifest)} reference IDs applied · {next(iter(manifest.values()))}–{next(reversed(manifest.values()))}'))
    return manifest, [issue] if issue else []


def review(additions):
    st.subheader(t('03  분류 검토'), anchor='review')
    records = st.session_state.records
    current = list(records.values())
    revised = None
    if current:
        frame = pd.DataFrame([
            {field: record[field] for field in ('key', *EDIT_FIELDS, 'reason')} for record in current
        ])
        group_labels = {t(group): group for group in GROUP_TYPES}
        frame['group'] = frame['group'].map(t)
        frame['reason'] = frame['reason'].map(t)
        edited = st.data_editor(
            frame, hide_index=True, width='stretch', disabled=['key', 'reason'],
            key=f'review_{st.session_state.source.token}_{st.session_state.revision}_{st.session_state.ui_language}',
            column_config={
                'key': st.column_config.TextColumn(t('원본 헤더 셀'), help=t('이 변수명을 가져온 시트와 셀 주소입니다.')),
                'reason': st.column_config.TextColumn(t('초기 분류 근거'), help=t('앱이 제안한 이유 또는 매핑에서 지정한 그룹입니다.')),
                'include': st.column_config.CheckboxColumn(t('포함'), help=t('체크된 변수만 출력과 검증에 포함합니다.')),
                'group': st.column_config.SelectboxColumn(
                    t('그룹'), options=list(group_labels), required=True,
                    help=t('원료와 배합 비율은 화면에서 구분하며 Excel에는 둘 다 Ingredients로 출력합니다.'),
                ),
                'name': st.column_config.TextColumn(
                    t('출력 변수명'), required=True, help=t('Excel 출력에서 이 변수를 식별할 이름입니다.'),
                ),
                'category': st.column_config.TextColumn(t('카테고리'), help=t('변수의 소분류로 출력 Category에 들어갑니다.')),
                'unit': st.column_config.TextColumn(t('단위'), help=t('출력에 사용할 단위 표기입니다. 값은 변환하지 않습니다.')),
            },
        )
        revised = {}
        for record, edits in zip(current, edited.to_dict('records')):
            revised[record['origin']] = {
                **record, 'include': bool(edits['include']),
                'type': GROUP_TYPES[group_labels[edits['group']]],
                **{field: text(edits[field]) for field in EDIT_FIELDS if field not in ('include', 'group')},
                'group': group_labels[edits['group']],
            }
        actions = st.columns(2)
        if actions[0].button(t('분류 편집 저장')):
            st.session_state.records = revised
            st.session_state.revision += 1
            st.rerun()
        with actions[1].popover(t('전체 매핑 초기화')):
            st.warning(t('현재 파일의 매핑, 입력 좌표, 기준 목록, 제외 및 빈 값 설정을 지웁니다. 저장된 회사 프리셋은 유지됩니다.'))
            st.button(t('초기화 확정'), on_click=clear_workbook)

    if additions:
        revised = revised if revised is not None else dict(records)
        for record in additions:
            revised[record['origin']] = record
        st.session_state.records = revised
        first = additions[0]
        block = Block(first['origin'][0], first['layout'], first['mapping_group'])
        st.session_state.blocks = [
            previous for previous in st.session_state.blocks
            if (previous.sheet, previous.layout) != (block.sheet, block.layout)
        ] + [block]
        st.session_state.revision += 1
        st.session_state.notice = message(f'{len(additions)}개 변수를 추가하거나 갱신했습니다.', f'Added or updated {len(additions)} variables.')
        st.rerun()
    if notice := st.session_state.pop('notice', None):
        st.success(t(notice))
    if not revised:
        st.info(t('원본 시트에서 측정값 범위를 지정하고 변수를 추가하세요.'))
        return []
    return list(revised.values())


def review_details(records):
    with st.expander(t('변수별 판단 근거 및 값 확인')):
        selected = st.selectbox(
            t('확인할 변수'), range(len(records)),
            format_func=lambda i: f"{records[i]['name']} ({records[i]['key']})",
        )
        record = records[selected]
        st.write(local(f"**초기 분류** {record['suggested_group']} · {record['reason']}", f"**Initial classification** {t(record['suggested_group'])} · {t(record['reason'])}"))
        if not record['include']:
            st.write(t('**현재 결과** 이 변수는 출력에서 제외됩니다.'))
        elif record['type'] == 'Unclassified':
            st.write(t('**현재 결과** 미분류 변수입니다. 위 표에서 그룹을 지정해야 다운로드할 수 있습니다.'))
        else:
            st.write(local(f"**현재 결과** {record['group']} → {record['type']} · 단위 {record['unit'] or '미지정'}", f"**Current result** {t(record['group'])} → {record['type']} · Unit {record['unit'] or t('미지정')}"))
        count = len(record['values'])
        blanks = sum(value is None for value in record['values'].values())
        st.caption(local(f'연결된 실험 {count}개 · 값 있음 {count - blanks}개 · 빈 값 {blanks}개', f'{count} linked experiments · {count - blanks} values present · {blanks} blanks'))
        headers = {
            t('출력 ID'): t('Excel 출력에서 실험을 연결하는 ID입니다.'),
            t('원본 ID'): t('선택한 범위의 실험 ID입니다.'),
            t('원본 ID 셀'): t('실험 ID를 읽어온 셀 주소입니다.'),
            t('원본 값 셀'): t('이 변수의 값을 읽어온 셀 주소입니다.'),
        }
        st.dataframe(
            pd.DataFrame([
                dict(zip(headers, (target, original, id_cell, record['sources'][target])))
                for target, (original, id_cell) in record['id_sources'].items()
            ]),
            width='stretch', hide_index=True,
            column_config={key: st.column_config.TextColumn(key, help=help_text) for key, help_text in headers.items()},
        )


def issue_table(issues):
    st.subheader(t('오류 및 경고'))
    if not issues:
        st.caption(t('검증에서 발견된 오류나 경고가 없습니다.'))
        return
    errors = sum(issue.severity == '오류' for issue in issues)
    warnings = sum(issue.severity == '경고' for issue in issues)
    st.caption(local(f'오류 {errors}건 · 경고 {warnings}건 · 안내 {len(issues) - errors - warnings}건', f'{errors} errors · {warnings} warnings · {len(issues) - errors - warnings} notices'))
    st.markdown(t('[범위·ID 수정](#mapping)　 [변수명·그룹 수정](#review)　 [원본 확인](#source-grid)'))
    level = st.radio('표시할 항목', ['전체', '오류', '경고', '안내'], horizontal=True, format_func=translator())
    if level != '전체':
        issues = [item for item in issues if item.severity == level]
        if not issues:
            st.caption(t('해당 수준의 항목이 없습니다.'))
            return
    columns = {
        t('수준'): (72, t('출력을 막는 오류와 확인이 필요한 경고를 구분합니다.')),
        t('카테고리'): (130, t('문제가 발생한 항목입니다.')),
        t('대상'): (210, t('영향받은 범위 또는 변수와 원본 좌표입니다.')),
        t('내용'): (325, t('검증에서 확인한 문제입니다.')),
        t('확인·수정 방법'): (325, t('수정하거나 점검할 위치와 방법입니다.')),
    }
    st.dataframe(
        pd.DataFrame([
            dict(zip(columns, map(t, (issue.severity, issue.category, issue.target, issue.detail, issue.action))))
            for issue in sorted(issues, key=lambda issue: issue.severity != '오류')
        ]),
        width='stretch', hide_index=True,
        column_config={
            key: st.column_config.TextColumn(key, width=width, help=help_text)
            for key, (width, help_text) in columns.items()
        },
    )


def fill_counts(records, ids, policy):
    empty = replaced = 0
    for record in records:
        count = sum(record['values'].get(key) is None for key in ids)
        empty += count
        if count and blank_replacement(record, policy) is not None:
            replaced += count
    return empty, replaced


def output_section(records, manifest, pending, excluded, fill):
    st.subheader(t('04  검증 및 출력'), anchor='output')
    chosen = [record for record in records if record['include'] and record['type'] not in excluded]
    mode = st.radio(
        t('출력 양식'), ('single', 'separated'),
        format_func={'single': t('단일형'), 'separated': t('분리형')}.get, horizontal=True,
        help=t('단일형은 한 시트, 분리형은 실험 목록과 배합·공정·물성 시트로 출력합니다.'),
    )
    issues, ids = check_records(chosen, manifest, mode, fill)
    issues = [*pending, *issues]
    issue_table(issues)
    if any(issue.severity == '오류' for issue in issues):
        st.info(t('위 오류 표에서 확인할 항목을 수정하면 출력 미리보기가 표시됩니다.'))
        return issues
    empty, replaced = fill_counts(chosen, ids, fill)
    st.info(local(f'{FILL_POLICIES[fill]}  ·  출력 대상 빈 셀 {empty:,}개 중 {replaced:,}개 대체 · {empty-replaced:,}개 유지', f'{t(FILL_POLICIES[fill])} · {replaced:,} of {empty:,} blank output cells will be filled · {empty - replaced:,} will stay blank'))
    if fill == 'mean' and empty > replaced:
        st.caption(t('숫자 관측값이 없는 변수는 평균을 계산할 수 없어 빈 셀을 유지합니다.'))
    st.caption(local(f'실험 {len(ids)}개 · 변수 {len(chosen)}개 · 각 시트의 처음 {PREVIEW_ROWS}행과 {PREVIEW_COLS}열 미리보기', f'{len(ids)} experiments · {len(chosen)} variables · Preview shows the first {PREVIEW_ROWS} rows and {PREVIEW_COLS} columns of each sheet'))
    sheets = list(template_rows(chosen, mode, ids, fill=fill, excluded=excluded))
    tabs = st.tabs([t(title) for title, _ in sheets])
    for (title, rows), tab in zip(sheets, tabs):
        preview = [[text(value) for value in row[:PREVIEW_COLS]] for row in islice(rows, PREVIEW_ROWS)]
        if preview and t(title) != title and title == SHEETS[1]:
            preview[0][2] = t(preview[0][2])
        with tab:
            st.dataframe(pd.DataFrame(preview), hide_index=True, width='stretch')
    fingerprint = sha256(repr((
        st.session_state.source.token, st.session_state.revision, mode, manifest, sorted(excluded), fill,
        [tuple(record[field] for field in EDIT_FIELDS) for record in records],
    )).encode()).hexdigest()
    if st.checkbox(t('실험 ID 대응과 검증 결과를 확인했습니다.'), key=f'confirm_{fingerprint}'):
        try:
            output = export(chosen, mode, manifest, fill=fill, excluded=excluded)
        except (ValueError, OverflowError) as error:
            st.error(local(f'내보내기 실패 · {error}', f'Export failed · {error_text(error)}'))
            return
        st.download_button(
            t('변환 Excel 다운로드'), output, f'converted_{mode}.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', on_click='ignore',
        )
    return issues


def preset_controls(source):
    with st.expander(t('회사별 프리셋')):
        st.caption(t('추가한 영역과 적용한 기준 실험 목록의 설정을 이 설치 폴더에 저장합니다.'))
        presets = list_presets(PRESET_DIRECTORY)
        save_column, load_column = st.columns(2)
        company = save_column.text_input(t('저장할 회사명'), max_chars=100).strip()
        replacing = company in presets
        if save_column.button(
            t('프리셋 덮어쓰기') if replacing else t('프리셋 저장'),
            disabled=not company or not st.session_state.blocks,
        ):
            try:
                save_preset(
                    PRESET_DIRECTORY, company, st.session_state.blocks, st.session_state.reference,
                    absent=st.session_state.absent, fill=st.session_state.get(f'{source.token}_fill', 'keep'),
                )
                presets = list_presets(PRESET_DIRECTORY)
                save_column.success(local(f'{company} 프리셋을 저장했습니다.', f'Saved the preset for {company}.'))
            except (OSError, ValueError) as error:
                save_column.error(local(f'프리셋을 저장하지 못했습니다. {error}', f'Could not save the preset. {error_text(error)}'))
        selected = load_column.selectbox(t('적용할 회사'), sorted(presets), index=None, placeholder=t('회사 선택'))
        if selected is None:
            return
        try:
            blocks, reference, absent, fill = load_preset(presets[selected])
        except (OSError, ValueError) as error:
            load_column.error(local(f'프리셋을 읽지 못했습니다. {error}', f'Could not read the preset. {error_text(error)}'))
            return
        area_by_group = {group: area for area, groups in MAPPING_AREAS.items() for group in groups}
        blocks_by_area = [area_by_group.get(block.group, '혼합 영역') for block in blocks]
        areas = list(dict.fromkeys(blocks_by_area))
        key = f'{source.token}_{selected}_preset'
        if len(areas) > 1:
            defaults = [area for area in areas if AREA_TYPES.get(area) not in absent]
            selected_areas = load_column.multiselect(
                t('프리셋에서 적용할 영역'), areas, default=defaults, format_func=translator(), key=f'{key}_areas',
            )
            blocks = [block for block, area in zip(blocks, blocks_by_area) if area in selected_areas]
        if reference and not load_column.checkbox(t('기준 실험 목록도 적용'), value=True, key=f'{key}_reference'):
            reference = None
        for block in blocks:
            data = block.layout
            start = source_address(data.orientation, data.start, data.first_var)
            end = source_address(data.orientation, data.end, data.last_var)
            state = t('시트 있음') if block.sheet in source.values.sheetnames else t('시트 없음')
            load_column.text(f"{block.sheet}!{start}:{end} · {t(block.group or '혼합')} · {state}")
        omitted = ', '.join(sorted(absent)) or t('없음')
        load_column.caption(local(f'제외 그룹 {omitted} · {FILL_POLICIES[fill]} · 기준 목록 {reference.sheet if reference else "없음"}', f"Excluded groups: {omitted} · {t(FILL_POLICIES[fill])} · Reference list: {reference.sheet if reference else t('없음')}"))
        if st.session_state.records:
            load_column.warning(local(f'현재 변수 {len(st.session_state.records)}개와 기준 목록을 교체합니다. 개별 ID 대응과 분류 편집은 다시 확인하세요.', f'This replaces {len(st.session_state.records)} variables and the reference list. Review individual ID aliases and classification edits afterward.'))
        if load_column.button(t('현재 매핑을 프리셋으로 교체'), disabled=not blocks):
            try:
                mapped = preset_records(source, blocks)
                manifest = preset_reference_ids(source, reference) if reference else None
            except (OSError, ValueError, TypeError) as error:
                load_column.error(local(f'프리셋을 적용하지 못했습니다. {error}', f'Could not apply the preset. {error_text(error)}'))
                return
            st.session_state.records = mapped
            st.session_state.blocks = blocks
            st.session_state.manifest = manifest
            st.session_state.reference = reference
            st.session_state.absent = absent
            st.session_state[f'{source.token}_fill'] = fill
            for kind in AREA_TYPES.values():
                st.session_state[f'{source.token}_{kind}_absent'] = kind in absent
            for state_key in list(st.session_state):
                if state_key.startswith(source.token) and state_key.endswith('_issue'):
                    del st.session_state[state_key]
            if reference:
                st.session_state[f'{source.token}_manifest_sheet'] = reference.sheet
                st.session_state[f'{source.token}_manifest_orientation'] = reference.orientation
                reference_key = f'{source.token}_{reference.sheet}_{reference.orientation}_manifest'
                for field in ('index', 'start', 'end'):
                    value = getattr(reference, field)
                    is_column = (reference.orientation == 'rows') == (field == 'index')
                    if is_column:
                        st.session_state[f'{reference_key}_{field}_column'] = get_column_letter(value)
                    else:
                        st.session_state[f'{reference_key}_{field}'] = value
            st.session_state.revision += 1
            st.session_state.notice = message(f'{selected} 프리셋의 {len(blocks)}개 영역을 적용했습니다.', f'Applied {len(blocks)} preset areas for {selected}.')
            st.rerun()


def preset_records(source, blocks):
    records = {}
    for block in blocks:
        if block.sheet not in source.values.sheetnames:
            raise ValueError(local(f'프리셋에 지정한 {block.sheet!r} 시트를 찾을 수 없습니다.', f'Preset sheet {block.sheet!r} was not found.'))
        sheet = source.values[block.sheet]
        formula_sheet = source.formulas[block.sheet]
        if block.sheet not in source.sizes:
            source.sizes[block.sheet] = bounds(formula_sheet)
        size = source.sizes[block.sheet]
        try:
            additions = extract(sheet, block.layout, formula_ws=formula_sheet, size=size, group=block.group)
            if not additions:
                raise ValueError(t('영역에 이름이 있는 변수가 없습니다.'))
        except ValueError as error:
            raise ValueError(local(f'{block.sheet}의 {block.group or "혼합 영역"}을 확인하세요. {error}', f"Check {t(block.group or '혼합 영역')} on {block.sheet}. {error_text(error)}")) from error
        records.update((record['origin'], record) for record in additions)
    return records


def preset_reference_ids(source, reference):
    name = reference.sheet
    if name not in source.values.sheetnames:
        raise ValueError(local(f'기준 실험 목록에 지정한 {name!r} 시트를 찾을 수 없습니다.', f'Reference experiment list sheet {name!r} was not found.'))
    if name not in source.sizes:
        source.sizes[name] = bounds(source.formulas[name])
    try:
        return read_ids(
            source.values[name], reference.orientation, reference.index,
            reference.start, reference.end, source.sizes[name],
        )
    except ValueError as error:
        raise ValueError(local(f'{name}의 기준 실험 목록을 확인하세요. {error}', f'Check the reference experiment list on {name}. {error_text(error)}')) from error


def main():
    set_language(st.session_state.get('ui_language', '한국어'))
    st.set_page_config(page_title=t('Excel 템플릿 변환기'), layout='wide')
    st.radio('Language / 언어', ('한국어', 'English'), key='ui_language', horizontal=True, label_visibility='collapsed')
    st.html("""<style>
    .st-key-banner {background:linear-gradient(110deg,#112c42,#116661);padding:24px 30px;border-radius:16px}
    .st-key-banner h1,.st-key-banner p {color:white!important}
    .st-key-banner h1 {font-size:1.85rem;padding:0}
    </style>""")
    with st.container(key='banner'):
        st.caption('for Polymerize template')
        st.title(t('Excel 템플릿 변환기'), anchor=False)
        st.write(t('파일을 업로드한 후 매핑을 완료하면 Polymerize 양식으로 변경'))
    upload = st.file_uploader(t('원본 Excel 파일'), type=['xlsx'], key='source_upload')
    if upload is None:
        clear_workbook()
        for col, title, body in zip(st.columns(3), [t('혼합 영역'), t('별도 영역'), t('회사별 프리셋')],
                [t('여러 유형이 한 표에 있으면 헤더와 단위로 분류를 제안합니다.'),
                 t('유형 헤더가 없으면 원료·공정·물성별로 범위를 지정하세요.'),
                 t('같은 양식의 새 파일은 업로드 후 저장한 좌표를 불러오세요.')]):
            with col.container(border=True):
                st.markdown(f'**{title}**')
                st.write(body)
        return
    try:
        source = load_source(upload)
    except Exception:
        st.error(t('Excel 파일을 열 수 없습니다. 손상 여부와 .xlsx 형식을 확인하세요.'))
        return
    preset_controls(source)
    name = st.selectbox(t('원본 시트'), source.values.sheetnames, key=f'{source.token}_sheet')
    ws = source.values[name]
    if name not in source.sizes:
        source.sizes[name] = bounds(source.formulas[name])
    size = source.sizes[name]
    status = st.container()
    grid_container = st.container(border=True)
    st.subheader(t('02  영역 매핑'), anchor='mapping')
    st.caption(t('한 표에 여러 유형이 섞이면 혼합 영역을, 유형별로 저장하려면 별도 영역을 선택하세요. 자동 후보는 좌표를 제안하며 수동에서는 직접 입력합니다.'))
    tab_key = f'{source.token}_mapping_area'
    labels = [t(tab) for tab in MAPPING_TABS]
    previous_tab = st.session_state.get(tab_key)
    for index, tab in enumerate(MAPPING_TABS):
        if previous_tab in (tab, english(tab)) and previous_tab != labels[index]:
            st.session_state[tab_key] = labels[index]
            break
    tabs = st.tabs(labels, key=tab_key, on_change='rerun')
    separate = tabs[1].open
    with tabs[1 if separate else 0]:
        area = '혼합 영역'
        absent = st.session_state.absent
        if separate:
            area = st.radio(t('파싱할 영역'), list(AREA_TYPES), format_func=translator(), horizontal=True, key=f'{source.token}_separate_area')
            kind = AREA_TYPES[area]
            absent_key = f'{source.token}_{kind}_absent'
            if absent_key not in st.session_state:
                st.session_state[absent_key] = kind in absent
            unavailable = st.checkbox(
                t('이 영역 정보 없음 (출력에서 제외)'), key=absent_key,
                help=t('저장한 매핑은 유지합니다. 체크를 해제하면 다시 출력에 포함할 수 있습니다.'),
            )
            if unavailable:
                absent.add(kind)
            else:
                absent.discard(kind)
            saved_count = sum(record['type'] == kind for record in st.session_state.records.values())
            st.caption(local(f'저장한 변수 {saved_count}개', f'{saved_count} saved variables') + (t(' · 출력 제외') if unavailable else ''))
        if separate and unavailable:
            layout, field_key, group, additions, mapping_issues, paint_draft = None, None, None, None, [], False
        else:
            layout, field_key, group, additions, mapping_issues, paint_draft = mapping_controls(source, ws, size, area)
    if absent:
        st.caption(t('출력 제외 영역 · ') + ', '.join(t(area) for area, kind in AREA_TYPES.items() if kind in absent))
    fill = st.radio(
        t('출력 빈 값 처리'), list(FILL_POLICIES), format_func={key: t(label) for key, label in FILL_POLICIES.items()}.get, horizontal=True,
        key=f'{source.token}_fill',
        help=t('측정값 빈 셀에만 적용합니다. 평균은 변수별 숫자 관측값으로 계산하고, 숫자가 없으면 빈 셀을 유지합니다.'),
    )
    manifest, manifest_issues = experiment_manifest(source)
    records = review(additions)
    with status:
        st.markdown(t('[원본](#source-grid)　 [매핑](#mapping)　 [분류](#review)') + (t('　 [검증 및 출력](#output)') if records else ''))
        for col, (label, kind) in zip(st.columns(3), AREA_TYPES.items()):
            saved = [r for r in st.session_state.records.values() if r['type'] == kind]
            active = sum(r['type'] == kind and r['include'] for r in records)
            value = t('출력 제외') if kind in absent else (local(f'{active}개 포함', f'{active} included') if saved or active else t('미지정'))
            col.metric(t(label.split()[0]) + local(f' · 저장 {len(saved)}개', f' · {len(saved)} saved'), value, border=True)
        unclassified = sum(r['group'] == '미분류' and r['include'] for r in records)
        st.caption(local(f'편집 중 · {name} / {area}　|　저장 범위 {len(st.session_state.blocks)}개　|　미분류 {unclassified}개', f'Editing · {name} / {t(area)} | {len(st.session_state.blocks)} saved ranges | {unclassified} unclassified'))
    source_grid(
        grid_container, ws, source.formulas[name], size, layout, group,
        f'{source.token}_{name}', field_key, records, paint_draft=paint_draft, protect_saved=separate,
    )
    issues = [*mapping_issues, *manifest_issues]
    if records:
        review_details(records)
        issues = output_section(records, manifest, issues, absent, fill)
    elif issues:
        issue_table(issues)


if __name__ == '__main__':
    main()
