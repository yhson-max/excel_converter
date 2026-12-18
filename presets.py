"""Local storage for workbook-independent mapping settings."""
import json
from dataclasses import asdict, dataclass
from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile

from engine import FILL_POLICIES, GROUP_TYPES, TYPES, Layout

PRESET_DIRECTORY = Path(__file__).resolve().parent / '.presets'


@dataclass(frozen=True)
class Block:
    sheet: str
    layout: Layout
    group: str | None


@dataclass(frozen=True)
class Reference:
    sheet: str
    orientation: str
    index: int
    start: int
    end: int


def list_presets(directory):
    presets = {}
    for path in sorted(directory.glob('*.json')):
        try:
            data = json.loads(path.read_text(encoding='utf-8'))
            if isinstance(data.get('company'), str):
                presets[data['company']] = path
        except (OSError, UnicodeError, ValueError, AttributeError):
            continue
    return presets


def save_preset(directory, company, blocks, reference=None, *, absent=(), fill='keep'):
    directory.mkdir(parents=True, exist_ok=True)
    file_name = sha256(company.encode()).hexdigest() + '.json'
    data = {
        'version': 1,
        'company': company,
        'blocks': [asdict(block) for block in blocks],
        'reference': asdict(reference) if reference else None,
        'absent': sorted(absent),
        'fill': fill,
    }
    temporary = None
    try:
        with NamedTemporaryFile(mode='w', encoding='utf-8', dir=directory, delete=False) as stream:
            temporary = Path(stream.name)
            json.dump(data, stream, indent=2, ensure_ascii=False)
        temporary.replace(directory / file_name)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def load_preset(path):
    data = json.loads(path.read_text(encoding='utf-8'))
    if not isinstance(data, dict) or data.get('version') != 1:
        raise ValueError('지원하는 프리셋 파일 형식이 아닙니다.')
    try:
        blocks = [Block(item['sheet'], Layout(**item['layout']), item['group']) for item in data['blocks']]
        reference = Reference(**data['reference']) if data.get('reference') is not None else None
    except (KeyError, TypeError) as error:
        raise ValueError('프리셋의 영역 설정을 읽을 수 없습니다.') from error
    for block in blocks:
        settings = asdict(block.layout)
        orientation = settings.pop('orientation')
        if (
            not isinstance(block.sheet, str)
            or orientation not in ('rows', 'columns')
            or any(type(value) is not int for value in settings.values())
            or (block.group is not None and (not isinstance(block.group, str) or block.group not in GROUP_TYPES))
        ):
            raise ValueError('프리셋에 올바르지 않은 시트, 방향, 좌표 또는 그룹이 있습니다.')
    if not blocks:
        raise ValueError('프리셋에 추가된 영역이 없습니다.')
    if reference and (
        not isinstance(reference.sheet, str)
        or reference.orientation not in ('rows', 'columns')
        or any(type(value) is not int for value in (reference.index, reference.start, reference.end))
    ):
        raise ValueError('프리셋에 올바르지 않은 기준 실험 목록 설정이 있습니다.')
    absent = data.get('absent', [])
    fill = data.get('fill', 'keep')
    if not isinstance(absent, list) or any(kind not in TYPES[:3] for kind in absent):
        raise ValueError('프리셋의 제외 영역을 읽을 수 없습니다.')
    if not isinstance(fill, str) or fill not in FILL_POLICIES:
        raise ValueError('프리셋의 빈 값 처리 옵션을 읽을 수 없습니다.')
    return blocks, reference, set(absent), fill
