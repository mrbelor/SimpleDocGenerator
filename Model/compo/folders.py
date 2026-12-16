"""Имена папок адресов и подпапок пакетов."""

from __future__ import annotations

import re
from pathlib import Path

from constants import PACKETS, SLASH_REPLACEMENT

from .errors import UserError

# Символы, которые Windows не разрешает в именах. "/" заменяем явно, остальные - ошибка.
_FORBIDDEN = re.compile(r'[\\:*?"<>|]')


def trim_after_third_comma(address: str) -> str:
    """Удаляет третью запятую и всё после неё (третью запятую включительно)."""
    parts = address.split(",", 3)
    if len(parts) <= 3:
        return address
    return ",".join(parts[:3]).rstrip()


def folder_name(address: str, trim_3rd_comma: bool = False) -> str:
    """Имя папки для адреса. Единственная замена символов: "/" -> SLASH_REPLACEMENT."""
    target = trim_after_third_comma(address) if trim_3rd_comma else address
    if not target:
        raise UserError(
            f'Адрес "{address}" стал пустым после очистки по 3-ей запятой. '
            "Исправьте адрес в таблице или снимите галочку очистки."
        )
    name = target.replace("/", SLASH_REPLACEMENT)
    bad = sorted(set(_FORBIDDEN.findall(name)))
    if bad:
        raise UserError(
            f'Адрес "{address}" нельзя сделать именем папки: в нём есть {" ".join(bad)}. '
            "Исправьте адрес в таблице."
        )
    # Windows молча отрезает точки и пробелы в конце имени: две папки могли бы слиться
    if name != name.rstrip(" ."):
        if trim_3rd_comma and target != address:
            raise UserError(
                f'После очистки по 3-ей запятой адрес "{target}" заканчивается точкой или пробелом '
                f'(исходный: "{address}"). Снимите галочку очистки или исправьте адрес в таблице.'
            )
        raise UserError(
            f'Адрес "{address}" заканчивается точкой или пробелом. Исправьте адрес в таблице.'
        )
    return name


def check_folder_names(rows: list, trim_3rd_comma: bool = False) -> None:
    """Проверяет допустимость и уникальность имён папок для всех строк таблицы."""
    seen: dict[str, tuple[str, list[int]]] = {}
    for r in rows:
        name = folder_name(r.address, trim_3rd_comma=trim_3rd_comma)
        key = name.casefold()
        if key in seen:
            seen[key][1].append(r.row)
        else:
            seen[key] = (name, [r.row])

    dups = [
        (orig_name, row_nums)
        for orig_name, row_nums in seen.values()
        if len(row_nums) > 1
    ]
    if dups:
        lines = [f'  "{nm}": строки {", ".join(map(str, ns))}' for nm, ns in dups]
        if trim_3rd_comma:
            raise UserError(
                f"После очистки адреса после 3-ей запятой совпали имена папок ({len(dups)} шт.):\n"
                + "\n".join(lines)
                + "\nСнимите галочку «очищать адрес после 3-ей запятой» или исправьте адреса в таблице."
            )
        raise UserError(
            f"В таблице совпадают имена папок адресов ({len(dups)} шт.):\n"
            + "\n".join(lines)
            + "\nУберите повторы и откройте таблицу заново."
        )


def packet_dirs(root: Path, address: str, trim_3rd_comma: bool = False) -> dict[str, Path]:
    """Пути подпапок 1, 2, 3, УК для адреса (без создания)."""
    base = root / folder_name(address, trim_3rd_comma=trim_3rd_comma)
    return {p: base / p for p in PACKETS}
