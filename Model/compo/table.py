"""Главная таблица компоновки: список адресов. Читается один раз через python-calamine."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from python_calamine import CalamineWorkbook

from .errors import UserError


@dataclass(frozen=True)
class TableRow:
    row: int       # номер строки в Excel, как видит пользователь (шапка = 1)
    address: str   # значение ключевого столбца, без пробелов по краям
    account: str = ""


class Table:
    """Открывает книгу один раз и отдаёт листы, столбцы и адреса."""

    def __init__(self, path: str | Path):
        self.path = Path(path)
        try:
            self._wb = CalamineWorkbook.from_path(str(self.path))
        except Exception as e:
            raise UserError(
                f'Не удалось открыть таблицу "{self.path.name}": {e}. '
                "Проверьте, что это файл Excel (.xls или .xlsx) и он не повреждён."
            ) from e
        self._cache: dict[str, list[list]] = {}

    @property
    def sheets(self) -> list[str]:
        return list(self._wb.sheet_names)

    def _rows(self, sheet: str) -> list[list]:
        if sheet not in self._cache:
            self._cache[sheet] = self._wb.get_sheet_by_name(sheet).to_python(skip_empty_area=False)
        return self._cache[sheet]

    def columns(self, sheet: str) -> list[str]:
        rows = self._rows(sheet)
        return [str(c).strip() for c in rows[0]] if rows else []

    def addresses(self, sheet: str, column: str) -> list[TableRow]:
        """Адреса из столбца. Пустые ячейки пропускаются. Дубли - ошибка."""
        cols = self.columns(sheet)
        if column not in cols:
            raise UserError(f'На листе "{sheet}" нет столбца "{column}".')
        idx = cols.index(column)

        result: list[TableRow] = []
        for n, row in enumerate(self._rows(sheet)[1:], start=2):
            value = str(row[idx]).strip() if idx < len(row) and row[idx] is not None else ""
            if value:
                result.append(TableRow(n, value))

        if not result:
            raise UserError(f'В столбце "{column}" (лист "{sheet}") нет ни одного адреса.')
        check_duplicates(result)
        return result


def check_duplicates(rows: list[TableRow]) -> None:
    """Одинаковые адреса в таблице - ошибка. Сравнение строк буква в букву."""
    seen: dict[str, list[int]] = {}
    for r in rows:
        seen.setdefault(r.address, []).append(r.row)
    dups = {a: ns for a, ns in seen.items() if len(ns) > 1}
    if dups:
        lines = [f'  "{a}": строки {", ".join(map(str, ns))}' for a, ns in dups.items()]
        raise UserError(
            f"В таблице повторяются адреса ({len(dups)} шт.):\n"
            + "\n".join(lines)
            + "\nУберите повторы и откройте таблицу заново."
        )
