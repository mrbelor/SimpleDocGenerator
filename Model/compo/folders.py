"""Имена папок адресов и подпапок пакетов."""

from __future__ import annotations

import re
from pathlib import Path

from constants import PACKETS, SLASH_REPLACEMENT

from .errors import UserError

# Символы, которые Windows не разрешает в именах. "/" заменяем явно, остальные - ошибка.
_FORBIDDEN = re.compile(r'[\\:*?"<>|]')


def folder_name(address: str) -> str:
    """Имя папки для адреса. Единственная замена: "/" -> SLASH_REPLACEMENT."""
    name = address.replace("/", SLASH_REPLACEMENT)
    bad = sorted(set(_FORBIDDEN.findall(name)))
    if bad:
        raise UserError(
            f'Адрес "{address}" нельзя сделать именем папки: в нём есть {" ".join(bad)}. '
            "Исправьте адрес в таблице."
        )
    # Windows молча отрезает точки и пробелы в конце имени: две папки могли бы слиться
    if name != name.rstrip(" ."):
        raise UserError(
            f'Адрес "{address}" заканчивается точкой или пробелом. Исправьте адрес в таблице.'
        )
    return name


def packet_dirs(root: Path, address: str) -> dict[str, Path]:
    """Пути подпапок 1, 2, 3, УК для адреса (без создания)."""
    base = root / folder_name(address)
    return {p: base / p for p in PACKETS}
