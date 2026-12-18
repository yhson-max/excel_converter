"""Display translations while keeping workbook data and mapping keys stable."""
import json
from contextvars import ContextVar
from pathlib import Path

_ENGLISH = json.loads(Path(__file__).with_name('en.json').read_text(encoding='utf-8'))
_language = ContextVar('ui_language', default='한국어')


def set_language(language):
    _language.set(language)


class Message(str):
    def __new__(cls, korean, english):
        item = super().__new__(cls, korean)
        item.english = english
        return item

    def __getnewargs__(self):
        return str(self), self.english


message = Message


def english(value):
    if isinstance(value, Message):
        return value.english
    return _ENGLISH.get(value, value)


def t(value):
    return english(value) if _language.get() == 'English' else str(value)


def local(korean, english_text):
    return english_text if _language.get() == 'English' else korean


def error_text(error):
    return t(error.args[0]) if len(error.args) == 1 and isinstance(error.args[0], str) else str(error)


def translator():
    """Bind widget option formatting to the language selected on this run."""
    return english if _language.get() == 'English' else str
