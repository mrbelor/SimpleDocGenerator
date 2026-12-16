"""Общие константы проекта."""

import sys
from pathlib import Path

APP_NAME = "DocGenerator"

# номер версии вшивает сборка: build.yml и батник пишут _version.py из git-тега
try:
    from _version import VERSION
except ImportError:
    VERSION = "v0.0.0 (dev)"  # запуск из исходников

# Режимы главного окна
MODE_GEN = "Генератор"
MODE_POST = "Таблица с почты"
MODE_COMPO = "Компоновка"

# Плейсхолдеры для дропдауна шаблонов (не реальные файлы)
TEMPLATE_PLACEHOLDER = "Шаблон не выбран"
TEMPLATE_NOT_FOUND = "Файл не найден"
INVALID_TEMPLATES = frozenset({TEMPLATE_PLACEHOLDER, TEMPLATE_NOT_FOUND})

# Выбор листа в файле данных: пункт «все листы» = текущее поведение
SHEET_ALL = "Все листы"

# Сообщения об ошибках генерации (возвращаются контроллером, проверяются вьюхой)
ERR_NO_DATA = "Нет данных!"
ERR_NO_TEMPLATE = "Шаблон не выбран!"
ERR_TEMPLATE_FILE_MISSING = "Файл шаблона не найден!"
POPUP_ERRORS = frozenset({ERR_NO_DATA, ERR_NO_TEMPLATE, ERR_TEMPLATE_FILE_MISSING})

# Компоновка писем по папкам
PACKETS = ("1", "2", "3", "УК")
SLASH_REPLACEMENT = "_"
COMPO_TABLE_EXTS = (".xls", ".xlsx")
COMPO_WORD_EXTS = (".docx",)

BASE_DIR = Path(__file__).parent


def resource(relative: str) -> Path:
    """Путь к ресурсу программы и при запуске из исходников, и внутри собранного exe."""
    if getattr(sys, "frozen", False):
        return Path(sys._MEIPASS) / relative
    return BASE_DIR / relative
