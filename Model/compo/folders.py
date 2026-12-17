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


def folder_name(address: str, trim_3rd_comma: bool = False, trim_novosibirsk: bool = False, account: str = "") -> str:
    """Имя папки для адреса. Единственная замена символов: "/" -> SLASH_REPLACEMENT."""
    target = address
    if trim_novosibirsk:
        target = re.sub(r",\s*обл Новосибирская(?=\s*(?:,|$))", "", target)
        target = re.sub(r",\s*г Новосибирск(?=\s*(?:,|$))", "", target).rstrip()
    if trim_3rd_comma:
        target = trim_after_third_comma(target)
    if not target:
        raise UserError(
            f'Адрес "{address}" стал пустым после очистки. '
            "Исправьте адрес в таблице или снимите галочку очистки."
        )
    if account:
        if _FORBIDDEN.search(account) or "/" in account or any(ord(c) < 32 for c in account):
            raise UserError(f'Лицевой счёт "{account}" содержит недопустимые символы для имени папки.')
        target += f" - {account}"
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


def check_folder_names(rows: list, trim_3rd_comma: bool = False, trim_novosibirsk: bool = False) -> None:
    """Проверяет допустимость и уникальность имён папок для всех строк таблицы."""
    seen: dict[str, tuple[str, list[int]]] = {}
    for r in rows:
        name = folder_name(r.address, trim_3rd_comma=trim_3rd_comma, trim_novosibirsk=trim_novosibirsk, account=r.account)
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
        if trim_3rd_comma or trim_novosibirsk:
            raise UserError(
                f"После очистки адресов совпали имена папок ({len(dups)} шт.):\n"
                + "\n".join(lines)
                + "\nСнимите галочки очистки адресов или исправьте адреса в таблице."
            )
        raise UserError(
            f"В таблице совпадают имена папок адресов ({len(dups)} шт.):\n"
            + "\n".join(lines)
            + "\nУберите повторы и откройте таблицу заново."
        )


def packet_dirs(root: Path, address: str, trim_3rd_comma: bool = False, trim_novosibirsk: bool = False) -> dict[str, Path]:
    """Пути подпапок 1, 2, 3, УК для адреса (без создания)."""
    base = root / folder_name(address, trim_3rd_comma=trim_3rd_comma, trim_novosibirsk=trim_novosibirsk)
    return {p: base / p for p in PACKETS}
