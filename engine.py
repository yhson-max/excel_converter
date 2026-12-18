from locale_text import message, english

"""Deterministic extraction and export; coordinates are 1-based Excel coordinates."""
import re
from collections import Counter
from dataclasses import dataclass
from io import BytesIO
from math import isfinite
from statistics import mean

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell

TYPES = ('Ingredients', 'Processing', 'Properties', 'Unclassified')
GROUP_TYPES = {
    '원료': 'Ingredients',
    '배합 비율': 'Ingredients',
    '공정 변수': 'Processing',
    '물성': 'Properties',
    '미분류': 'Unclassified',
}
TYPE_GROUPS = {kind: group for group, kind in GROUP_TYPES.items() if group != '배합 비율'}
RATIO_HINT = re.compile(r'배합\s*(비율|비|률|율)|함량|혼합비|\b(ratio|loading|fraction|phr)\b|\bwt\s*%', re.I)
RATIO_UNITS = {'%', 'wt%', 'vol%', 'mol%', 'phr', 'pph', 'ppm'}
EXPLICIT_GROUPS = {
    **{group: group for group in GROUP_TYPES},
    '배합비': '배합 비율',
    'ratio': '배합 비율',
    'formulation ratio': '배합 비율',
    '기타': '미분류',
    '기타 변수': '미분류',
    'other': '미분류',
    'unclassified': '미분류',
}
SHEETS = (
    '분리템플릿_experiment(실험 갯수)',
    '분리템플릿_Formulation(배합물)',
    '분리템플릿_Processing(공정)',
    '분리템플릿_Properties(물성)',
)
HEADERS = (
    ('Ingredient Category', 'Ingredients Name', 'Ingredient Unit(단위)'),
    ('Processing Category', 'Processing Name', 'Processing Unit'),
    ('Properties Category', 'Properties Name', 'Properties Unit'),
)
TYPE_NAMES = (
    ('ingredients', 'ingredient', 'formulation', '원료', '배합'),
    ('processing', 'process', '공정'),
    ('properties', 'property', '물성', '평가'),
)
SHEET_HINTS = (('formulation', '배합', '원료'), ('processing', '공정'), ('properties', '물성'))
NAME_HINTS = (
    r'\b(pp|pbt|pet|epdm|gf|resin|solvent|flg|mlg)\b|수지|첨가제|원료',
    r'mixing|moulding|molding|rpm|lhsv|reaction time|반응|혼합|압출|사출',
    r'tensile|modulus|elongation|impact|conductivity|hdt|순도|인장|충격|강도|전도율|물성',
)


def text(value):
    return '' if value is None else str(value)


def label(value):
    return text(value).strip()


def filled(value):
    return value is not None and value != ''


def type_of(value):
    normalized = label(value).lower()
    return next((kind for kind, names in zip(TYPES, TYPE_NAMES) if normalized in names), 'Unclassified')


def _classification(name, sheet='', explicit=''):
    declared = type_of(explicit)
    if declared != 'Unclassified':
        return declared, message(f'유형 헤더 값 {text(explicit)!r}을 적용했습니다.', f'Applied type header value {text(explicit)!r}.'), False
    sheet_hits = {
        kind for kind, hints in zip(TYPES, SHEET_HINTS)
        if any(hint in sheet.lower() for hint in hints)
    }
    name_hits = {
        kind for kind, pattern in zip(TYPES, NAME_HINTS)
        if re.search(pattern, label(name).lower())
    }
    matches = sheet_hits | name_hits
    if len(matches) == 1:
        evidence = []
        if name_hits:
            evidence.append(message(f'변수명 {name!r}', f'variable name {name!r}'))
        if sheet_hits:
            evidence.append(message(f'시트명 {sheet!r}', f'sheet name {sheet!r}'))
        return next(iter(matches)), message(f"{' 및 '.join(evidence)}에서 유형 단서를 찾았습니다.", f"Found classification evidence in {' and '.join(map(english, evidence))}."), False
    if matches:
        candidates = ', '.join(TYPE_GROUPS[kind] for kind in TYPES if kind in matches)
        return 'Unclassified', message(f'변수명과 시트명의 분류 단서가 겹칩니다 ({candidates}).', f'Variable name and sheet name point to different groups ({candidates}).'), True
    return 'Unclassified', '유형 헤더, 변수명, 시트명에서 분류 단서를 찾지 못했습니다.', False


def classify(name, sheet='', explicit=''):
    kind, reason, _ = _classification(name, sheet, explicit)
    return kind, reason


def classify_variable(name, sheet, explicit='', unit='', category='', selected=None):
    if selected:
        return selected, message(f'매핑에서 {selected} 그룹을 직접 지정했습니다.', f'Group assigned in mapping: {english(selected)}.')
    declared_group = EXPLICIT_GROUPS.get(label(explicit).lower())
    if declared_group:
        return declared_group, message(f'유형 헤더 값 {text(explicit)!r}을 적용했습니다.', f'Applied type header value {text(explicit)!r}.')
    kind, reason, conflicts = _classification(name, sheet, explicit)
    ratio_hint = RATIO_HINT.search(f'{name} {category}')
    ingredient_hint = (
        type_of(explicit) == 'Ingredients' or re.search(NAME_HINTS[0], label(name).lower())
    )
    unit_hint = (
        kind == 'Ingredients'
        and ingredient_hint
        and re.sub(r'\s+', '', unit.lower()) in RATIO_UNITS
    )
    if (ratio_hint and kind == 'Ingredients') or unit_hint:
        evidence = '변수명·유형·카테고리의 비율 표기' if ratio_hint else message(f'배합 단위 {unit!r}', f'Formulation unit {unit!r}')
        return '배합 비율', message(f'{evidence}로 배합 비율을 제안했습니다. {reason}', f'{english(evidence)} suggests a formulation ratio. {english(reason)}')
    if ratio_hint and kind == 'Unclassified' and not conflicts:
        return '배합 비율', '변수명·유형·카테고리에서 배합 비율 표기를 찾았습니다.'
    return TYPE_GROUPS[kind], reason


def variable_headers(ws, layout, variable, formula_ws=None):
    return {
        field: meta_cell(ws, *position(layout.orientation, index, variable), formula_ws)
        for field, index in zip(
            ('name', 'type', 'category', 'unit'), (layout.name, layout.type, layout.category, layout.unit),
        ) if index
    }


@dataclass
class Layout:
    orientation: str = 'rows'
    name: int = 1
    type: int = 0
    category: int = 0
    unit: int = 0
    id: int = 1
    start: int = 2
    end: int = 2
    first_var: int = 2
    last_var: int = 2

def bounds(ws):
    last_row = last_col = 1
    for row in ws.iter_rows():
        for cell in row:
            if filled(cell.value):
                last_row = max(last_row, cell.row)
                last_col = max(last_col, cell.column)
    return last_row, last_col


def meta_cell(ws, row, column, formula_ws=None):
    cell = ws.cell(row, column)
    if cell.value is not None or (
        formula_ws is not None and formula_ws[cell.coordinate].data_type == 'f'
    ):
        return cell
    for merged in ws.merged_cells.ranges:
        if merged.min_row <= row <= merged.max_row and merged.min_col <= column <= merged.max_col:
            return ws.cell(merged.min_row, merged.min_col)
    return cell


def position(orientation, experiment, variable):
    if orientation not in ('rows', 'columns'):
        raise ValueError('실험 방향을 확인하세요.')
    return (experiment, variable) if orientation == 'rows' else (variable, experiment)


def limits(orientation, size):
    return position(orientation, *size)


ID_PATTERN = re.compile(r'^(?:exp(?:eriment)?|sample|run|시험|실험)[ _-]*[0-9]+$', re.I)
FIELD_TOKENS = {
    'name': ('name', 'descr', 'description', '변수명', '이름'),
    'type': ('type', '유형'),
    'category': ('category', '카테고리', '분류'),
    'unit': ('unit', 'units', '단위'),
}


def detect(ws, size=None):
    size = size or bounds(ws)
    candidates = []
    for orientation in ('rows', 'columns'):
        exp_limit, var_limit = limits(orientation, size)
        for variable in range(1, min(var_limit, 12) + 1):
            hits = [
                experiment for experiment in range(1, exp_limit + 1)
                if ID_PATTERN.fullmatch(label(ws.cell(*position(orientation, experiment, variable)).value))
            ]
            if hits:
                candidates.append((len(hits), orientation, variable, hits[0], hits[-1]))
    if not candidates:
        return Layout(end=size[0], last_var=size[1]), '실험 ID 패턴을 찾지 못했습니다. 좌표를 확인하세요.'

    count, orientation, id_index, start, end = max(candidates, key=lambda candidate: candidate[0])
    _, var_limit = limits(orientation, size)
    metadata = {}
    for index in range(1, start):
        header = label(ws.cell(*position(orientation, index, id_index)).value).lower()
        tokens = re.findall(r'\w+', header)
        for field, names in FIELD_TOKENS.items():
            if field == 'name' and 'tag' in tokens and 'name' in tokens:
                metadata.setdefault('tag_name', index)
                continue
            if any(name in tokens for name in names):
                metadata.setdefault(field, index)

    for index in range(1, start):
        values = [
            meta_cell(ws, *position(orientation, index, variable)).value
            for variable in range(id_index + 1, var_limit + 1)
        ]
        populated = [v for v in values if filled(v)]
        if not populated or index in metadata.values():
            continue
        if all(type_of(v) != 'Unclassified' for v in populated):
            metadata.setdefault('type', index)
        elif all(is_unit(v) for v in populated):
            metadata.setdefault('unit', index)

    tag_name = metadata.pop('tag_name', None)
    if 'name' not in metadata:
        metadata['name'] = tag_name or next((
            index for index in range(start - 1, 0, -1)
            if index not in metadata.values() and any(
                filled(meta_cell(ws, *position(orientation, index, v)).value)
                for v in range(id_index + 1, var_limit + 1)
            )
        ), 1)
    reason = '실험 ID 패턴 기반 후보입니다. 방향과 좌표를 확인하세요.'
    if sum(candidate[0] == count for candidate in candidates) > 1:
        reason = '실험 ID 패턴이 여러 방향 또는 위치에서 일치했습니다. 후보 좌표를 확인하세요.'
    return Layout(
        orientation=orientation, id=id_index, start=start, end=end,
        first_var=id_index + 1, last_var=var_limit, **metadata,
    ), reason


def is_unit(value):
    return label(value).lower() in {
        '%', 'wt%', 'vol%', 'phr', 'ppm', 'mpa', 'gpa', 'pa', 'pa·s', 'rpm', 'min',
        's', 'h', '°c', 'degc', '℃', 'kj/m2', 'w/mk', 'g/cm3', 'mm', 'kg', 'g',
    }


def duplicates(values):
    return [key for key, count in Counter(values).items() if count > 1]


def source(ws, cell):
    return f'{ws.title}!{cell.coordinate}'


def read_ids(ws, orientation, index, start, end, size=None):
    exp_limit, var_limit = limits(orientation, size or bounds(ws))
    if not (1 <= start <= end <= exp_limit and 1 <= index <= var_limit):
        raise ValueError('실험 ID 위치 또는 범위를 확인하세요.')
    ids = []
    for experiment in range(start, end + 1):
        cell = ws.cell(*position(orientation, experiment, index))
        experiment_id = text(cell.value)
        if not experiment_id.strip() or cell.data_type == 'e':
            raise ValueError(message(f'실험 ID가 비어 있거나 Excel 오류입니다 ({source(ws, cell)}).', f'The experiment ID is blank or contains an Excel error ({source(ws, cell)}).'))
        ids.append((experiment_id, source(ws, cell)))
    repeated = duplicates(experiment_id for experiment_id, _ in ids)
    if repeated:
        raise ValueError(message(f'실험 ID 중복 {repeated}', f'Duplicate experiment IDs: {repeated}'))
    return dict(ids)


def parse_aliases(paste):
    aliases = {}
    for number, line in enumerate(paste.splitlines(), 1):
        if not line:
            continue
        parts = line.split('\t')
        if len(parts) != 2 or any(not part.strip() for part in parts):
            raise ValueError(message(f'ID 대응표 {number}행에 원본 ID와 출력 ID를 탭으로 구분해 입력하세요.', f'Separate source and output IDs with a tab on alias line {number}.'))
        original, target = parts
        if original in aliases:
            raise ValueError(message(f'ID 대응표에 원본 ID가 중복됩니다 ({original!r}).', f'The source ID appears more than once in the alias list ({original!r}).'))
        aliases[original] = target
    return aliases


def extract(ws, layout, *, aliases=None, formula_ws=None, size=None, group=None):
    if group is not None and group not in GROUP_TYPES:
        raise ValueError('매핑 그룹을 확인하세요.')
    size = size or bounds(formula_ws if formula_ws is not None else ws)
    exp_limit, var_limit = limits(layout.orientation, size)
    metadata_indices = (layout.type, layout.category, layout.unit)
    if not 1 <= layout.start <= layout.end <= exp_limit:
        raise ValueError('첫 실험 데이터부터 마지막 실험 데이터까지의 순서와 범위를 확인하세요.')
    if not 1 <= layout.first_var <= layout.last_var <= var_limit:
        raise ValueError('첫 측정 변수부터 마지막 측정 변수까지의 순서와 범위를 확인하세요.')
    if not 1 <= layout.name < layout.start:
        raise ValueError('변수 이름이 적힌 헤더는 첫 실험 데이터 앞에 있어야 합니다.')
    if not all(0 <= index < layout.start for index in metadata_indices):
        raise ValueError('유형·카테고리·단위 헤더는 첫 실험 데이터 앞에 지정하세요. 없으면 0입니다.')
    if layout.first_var <= layout.id <= layout.last_var:
        raise ValueError('실험 ID 위치가 변수 범위에 포함됩니다.')

    def pos(experiment, variable):
        return position(layout.orientation, experiment, variable)

    def uncached(cell):
        return formula_ws is not None and cell.value is None and formula_ws[cell.coordinate].data_type == 'f'

    raw_ids = read_ids(ws, layout.orientation, layout.id, layout.start, layout.end, size)
    aliases = aliases or {}
    unknown = aliases.keys() - raw_ids.keys()
    if unknown:
        raise ValueError(message(f'선택한 범위에 없는 원본 ID {sorted(unknown)}', f'Source IDs outside the selected range: {sorted(unknown)}'))
    if any(not label(target) for target in aliases.values()):
        raise ValueError('출력 ID가 비어 있습니다.')
    ids = [aliases.get(original, original) for original in raw_ids]
    repeated = duplicates(ids)
    if repeated:
        raise ValueError(message(f'ID 대응 적용 후 실험 ID 중복 {repeated}', f'Duplicate experiment IDs after applying aliases: {repeated}'))
    id_sources = {
        target: (original, coordinate)
        for target, (original, coordinate) in zip(ids, raw_ids.items())
    }

    records = []
    for variable in range(layout.first_var, layout.last_var + 1):
        metadata = variable_headers(ws, layout, variable, formula_ws)
        name = text(metadata['name'].value)
        measurement_cells = [
            ws.cell(*pos(e, variable)) for e in range(layout.start, layout.end + 1)
        ]
        if not name.strip():
            if uncached(metadata['name']) or any(filled(c.value) or uncached(c) for c in measurement_cells):
                raise ValueError(message(f'변수명이 비어 있습니다 ({source(ws, ws.cell(*pos(layout.name, variable)))}).', f'The variable name is blank ({source(ws, ws.cell(*pos(layout.name, variable)))}).'))
            continue
        attributes = {field: text(cell.value) for field, cell in metadata.items()}
        visual_group, reason = classify_variable(
            name, ws.title, attributes.get('type', ''), attributes.get('unit', ''),
            attributes.get('category', ''), selected=group,
        )
        records.append(dict(
            key=source(ws, ws.cell(*pos(layout.name, variable))),
            origin=(ws.title, layout.orientation, *pos(layout.name, variable)),
            name=name, type=GROUP_TYPES[visual_group], group=visual_group,
            suggested_group=visual_group, mapping_group=group, layout=layout, category=attributes.get('category', ''),
            unit=attributes.get('unit', ''), reason=reason, include=True,
            values={e: c.value for e, c in zip(ids, measurement_cells)},
            sources={e: source(ws, c) for e, c in zip(ids, measurement_cells)},
            id_sources=id_sources,
            formula_blanks=tuple(dict.fromkeys(
                source(ws, c) for c in (*metadata.values(), *measurement_cells) if uncached(c)
            )),
            excel_errors={e for e, c in zip(ids, measurement_cells) if c.data_type == 'e'},
        ))
    return records


@dataclass(frozen=True)
class Issue:
    severity: str
    category: str
    target: str
    detail: str
    action: str


FILL_POLICIES = {'keep': '빈 값 유지', 'zero': '빈 값 모두 0 삽입', 'mean': '변수별 평균값 삽입'}


def blank_replacement(record, policy):
    if policy == 'zero':
        return 0
    if policy == 'mean':
        numeric = [
            value for value in record['values'].values()
            if type(value) in (int, float) and isfinite(value)
        ]
        return mean(numeric) if numeric else None
    return None


def check_records(records, manifest=None, mode=None, fill='keep'):
    issues = []
    observed = list(dict.fromkeys(e for record in records for e in record['values']))
    ids = list(manifest) if manifest is not None else observed
    expected = set(ids)

    def report(severity, category, detail, action, *, record=None, target='전체'):
        if record is not None:
            target = message(f"{record['name'] or '(이름 없음)'} · {record['key']}",
                             f"{record['name'] or '(Unnamed)'} · {record['key']}")
        issues.append(Issue(severity, category, target, detail, action))

    if not records:
        report('오류', '출력 대상', '포함할 변수가 없습니다.', '분류 검토에서 포함을 선택하세요.')
    if manifest is not None:
        unknown = set(observed) - expected
        unused = expected - set(observed)
        if unknown:
            report('오류', '실험 ID', message(f'실험 목록에 없는 출력 ID {sorted(unknown)}', f'Output IDs missing from the reference list: {sorted(unknown)}'),
                   '기준 실험 목록이나 해당 블록의 ID 대응표를 확인하세요.')
        if unused:
            report('경고', '실험 ID', message(f'선택한 변수에 없는 목록 ID {sorted(unused)}가 있습니다.', f'{sorted(unused)} reference IDs have no selected variables.'),
                   '목록의 ID를 확인하고 필요한 원본 범위를 추가하세요.')
    elif len(observed) > 1 and records:
        remaining = [set(record['values']) for record in records]
        reachable = remaining.pop(0)
        while remaining:
            connected = [group for group in remaining if group & reachable]
            if not connected:
                report('오류', '실험 ID', '공통 ID로 연결되지 않는 실험 범위가 있습니다.',
                       '기준 실험 목록을 지정하거나 ID 대응표로 동일한 실험을 연결하세요.')
                break
            reachable = reachable.union(*connected)
            remaining = [group for group in remaining if not group & reachable]

    single_limit = mode == 'single' and (len(records) > 16_383 or len(ids) > 1_048_572)
    separated_limit = mode == 'separated' and (
        len(ids) > 16_381 or max(Counter(r['type'] for r in records).values(), default=0) > 1_048_575
    )
    if single_limit or separated_limit:
        report('오류', 'Excel 크기', '선택한 출력 양식이 Excel의 최대 행 또는 열 수를 초과합니다.',
               '출력 양식을 바꾸거나 변환할 실험 및 변수 수를 줄이세요.')
    if any(len(experiment) > 32_767 for experiment in ids):
        report('오류', 'Excel 크기', '실험 ID가 Excel 셀의 문자 수 제한을 초과합니다.',
               'ID 대응표에서 길이가 짧은 출력 ID를 지정하세요.')

    seen = {}
    for record in records:
        name = record['name']
        identity = (record['type'], record['category'], name, record['unit'])
        if record['type'] not in TYPES[:3] or not name.strip():
            report('오류', '분류·헤더', '출력 그룹 또는 변수명이 비어 있습니다.',
                   '그룹과 변수명을 검토하거나 해당 변수를 제외하세요.', record=record)
        if identity in seen:
            report('오류', '중복 변수', message(f"출력 유형·카테고리·변수명·단위가 {seen[identity]}와 일치합니다.", f'The type, category, name, and unit match {seen[identity]}.'),
                   '같은 변수를 제외하거나 구분할 수 있는 이름과 카테고리를 입력하세요.', record=record)
        seen[identity] = record['key']
        if any(len(record[field]) > 32_767 for field in ('name', 'category', 'unit')):
            report('오류', 'Excel 크기', '메타데이터가 Excel 셀의 문자 수 제한을 초과합니다.',
                   '이름, 카테고리 또는 단위를 줄이세요.', record=record)
        if not record['unit'].strip():
            report('경고', '단위', '출력 단위가 비어 있습니다.', '원본 단위를 확인하고 필요한 경우 입력하세요.', record=record)
        missing = expected - record['values'].keys()
        if missing:
            report('경고', '실험 ID', message(f'이 변수에 없는 실험 ID {len(missing)}개가 있습니다.', f'This variable is missing {len(missing)} experiment IDs.'),
                   '선택한 원본 범위와 ID 대응표를 확인하세요.', record=record)
        blanks = sum(value is None for value in record['values'].values())
        if blanks or (missing and fill != 'keep'):
            replacement = blank_replacement(record, fill)
            if replacement is not None:
                report('안내', '빈 값', message(f'출력 빈 값 {blanks + len(missing)}개를 {replacement:.10g}(으)로 채웁니다.', f'Fill {blanks + len(missing)} blank output cells with {replacement:.10g}.'),
                       '출력 미리보기에서 대체 값을 확인하세요.', record=record)
            else:
                action = ('평균을 계산할 숫자 관측값이 없어 빈 셀로 출력됩니다.'
                          if fill == 'mean' else '원본 셀을 확인하세요. 빈 셀로 출력됩니다.')
                report('경고', '빈 값', message(f'출력 빈 값 {blanks + len(missing)}개가 있습니다.', f'{blanks + len(missing)} output cells are blank.'), action, record=record)
        strings = sum(isinstance(v, str) for v in record['values'].values())
        if strings:
            report('경고', '문자·Excel 오류', message(f'문자 값 또는 Excel 오류 값 {strings}개가 있습니다.', f'{strings} cells contain text or Excel errors.'),
                   '원본 표기인지 확인하세요. 값은 그대로 출력됩니다.', record=record)
        if coordinates := record.get('formula_blanks'):
            shown = ', '.join(coordinates[:8])
            extra = max(0, len(coordinates) - 8)
            shown_en = shown + (f' and {extra} more' if extra else '')
            if extra:
                shown += f' 외 {extra}개'
            report('경고', '수식', message(f'저장된 계산값이 없는 수식이 있습니다 ({shown}).', f'Some formulas have no cached result ({shown_en}).'),
                   '계산값이 필요하면 Excel에서 재계산 후 저장하고 다시 업로드하세요.', record=record)
    return issues, ids


def validate(records, manifest=None, mode=None):
    issues, ids = check_records(records, manifest, mode)
    return ([issue.detail for issue in issues if issue.severity == '오류'],
            [issue.detail for issue in issues if issue.severity == '경고'], ids)


def template_rows(records, mode, ids, *, fill='keep', excluded=()):
    records = sorted(records, key=lambda record: TYPES.index(record['type']))
    replacements = [blank_replacement(record, fill) for record in records]

    def value(record, experiment, replacement):
        value = record['values'].get(experiment)
        if experiment in record.get('excel_errors', ()):
            return ExcelError(value)
        return replacement if value is None else value

    if mode == 'single':
        def rows():
            for field, title in [('name', None), ('type', None), ('category', 'Category'), ('unit', 'Unit')]:
                yield [title] + [record[field] for record in records]
            for experiment in ids:
                yield [experiment] + [
                    value(record, experiment, replacement) for record, replacement in zip(records, replacements)
                ]

        yield '단일템플릿', rows()
    else:
        def sheet_rows(kind, headers):
            yield list(headers) + ids
            for record, replacement in zip(records, replacements):
                if record['type'] == kind:
                    yield [record['category'], record['name'], record['unit']] + [
                        value(record, experiment, replacement) for experiment in ids
                    ]

        yield SHEETS[0], ([experiment] for experiment in ('EXPERIMENTS', *ids))
        for kind, title, headers in zip(TYPES, SHEETS[1:], HEADERS):
            if kind not in excluded:
                yield title, sheet_rows(kind, headers)


class ExcelError(str):
    pass


def export(records, mode, manifest=None, *, fill='keep', excluded=()):
    if mode not in ('single', 'separated'):
        raise ValueError('출력 양식을 확인하세요.')
    if fill not in FILL_POLICIES:
        raise ValueError('빈 값 출력 옵션을 확인하세요.')
    records = [record for record in records if record['type'] not in excluded]
    errors, _, ids = validate(records, manifest, mode)
    if errors:
        raise ValueError(' / '.join(errors))
    workbook = Workbook(write_only=True)
    for title, rows in template_rows(records, mode, ids, fill=fill, excluded=excluded):
        sheet = workbook.create_sheet(title)
        for values in rows:
            cells = []
            for value in values:
                if isinstance(value, str):
                    cell = WriteOnlyCell(sheet, value=value)
                    cell.data_type = 'e' if isinstance(value, ExcelError) else 's'
                    cells.append(cell)
                else:
                    cells.append(value)
            sheet.append(cells)
    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()
