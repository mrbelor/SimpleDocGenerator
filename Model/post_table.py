"""Поиск отправлений по дате и адресу в отчёте Почты России."""

from collections import defaultdict
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

from python_calamine import CalamineWorkbook, SheetVisibleEnum
from xlsxwriter import Workbook

from .compo.address_match import address_key
from .compo.errors import UserError
from .compo.folders import folder_name
from .pipeline import REPORT_DIR, _write_bytes_atomic


def _day(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip().split(" ", 1)[0].split("T", 1)[0]
    for fmt in ("%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def _extract(header, row):
    buf = BytesIO()
    with Workbook(buf, {"in_memory": True, "strings_to_urls": False,
                        "strings_to_formulas": False, "default_date_format": "dd.mm.yyyy"}) as book:
        sheet = book.add_worksheet()
        bold = book.add_format({"bold": True, "text_wrap": True, "valign": "top"})
        sheet.set_row(0, 60)
        sheet.write_row(0, 0, header, bold)
        for i, (name, value) in enumerate(zip(header, row)):
            sheet.set_column(i, i, min(55, max(16, len(str(value)) + 2, len(str(name)) // 3)))
            if str(name).strip().casefold() == "шпи" and isinstance(value, (int, float)):
                value = str(int(value))
            sheet.write(1, i, value)
    return buf.getvalue()


def _find_folder(root, address, account):
    # Обе галочки генератора меняют только имя папки, не ключ поиска отправления.
    for trim, nsk in ((False, False), (False, True), (True, False), (True, True)):
        try:
            path = root / folder_name(address, trim, nsk, account)
        except UserError:
            continue
        if path.is_dir():
            return path
    return None


def read_post(path):
    """Читаем видимые листы с исходными типами ячеек для записи в Excel."""
    with CalamineWorkbook.from_path(str(path)) as book:
        sheets = {meta.name: book.get_sheet_by_name(meta.name).to_python()
                  for meta in book.sheets_metadata if meta.visible == SheetVisibleEnum.Visible}
    if not sheets:
        raise UserError("В таблице с почты нет видимых листов.")
    return sheets


def post_column_defaults(header):
    names = [str(value).strip().casefold().replace("ё", "е") for value in header]
    return tuple(names.index(title) if title in names else None
                 for title in ("дата сдачи отправления", "адрес получателя"))


def distribute_post(records, columns, rows, root: Path, config_path, progress, confirm, *,
                    dates, postal_columns=None):
    """Пишет только найденные отправления в уже существующие папки."""
    if (root / REPORT_DIR).is_dir():
        root = root / REPORT_DIR
    if not root.is_dir():
        raise UserError("Выберите папку с готовым отчётом.")
    progress(0, 1, "Ищу отправления...")
    if not rows:
        raise UserError("Таблица с почты пуста.")
    header = rows[0]
    date_idx, addr_idx = postal_columns if postal_columns is not None else post_column_defaults(header)
    if (date_idx is None or addr_idx is None or date_idx == addr_idx
            or not (0 <= date_idx < len(header) and 0 <= addr_idx < len(header))):
        raise UserError("Выберите разные столбцы для даты отправки и адреса получателя.")
    by_day = defaultdict(list)
    for row in rows[1:]:
        day = _day(row[date_idx])
        addr = str(row[addr_idx]).strip()
        if day and addr:
            by_day[day].append((address_key(addr, config_path), row))

    targets = {}
    warnings = []
    uk_column = columns.get("uk")
    has_uk_address = False
    for num, rec in enumerate(records, 2):
        address = str(rec[columns["address"]]).strip()
        account = str(rec.get(columns.get("account"), "")).strip()
        uk_address = str(rec.get(uk_column) or "").strip()
        has_uk_address |= bool(uk_address)
        folder = None
        for packet in ("1", "2", "3", "УК"):
            day = dates.get("2" if packet == "УК" else packet)
            addr = uk_address if packet == "УК" else address
            if not addr or day not in by_day:
                continue
            key = address_key(addr, config_path)
            if not (key.streets or key.unknown or key.fixed):
                continue
            match = next((row for other, row in by_day[day] if key.matches(other)), None)
            if match is None:
                continue
            if not address or ("account" in columns and not account):
                warnings.append(f"Строка {num}. Нет адреса или лицевого счёта для поиска папки.")
                break
            if folder is None:
                folder = _find_folder(root, address, account)
                if folder is None:
                    recipient = f"{address} - {account}" if account else address
                    warnings.append(f"Строка {num}. Нет папки для {recipient}.")
                    break
            dest = folder / packet / "Почта.xlsx"
            if not dest.parent.is_dir():
                warnings.append(f"Нет папки {dest.parent}.")
                continue
            targets.setdefault(dest, match)

    if dates.get("2") in by_day:
        if uk_column is None:
            warnings.insert(0, "Пакет УК пропущен: выберите столбец «Адрес УК» в главной таблице.")
        elif not has_uk_address:
            warnings.insert(0, "Пакет УК пропущен: выбранный столбец «Адрес УК» пуст.")
    existing = [path for path in targets if path.exists()]
    if existing:
        warnings.append("При продолжении программа заменит файлы:\n" +
                        "\n".join(str(p.relative_to(root)) for p in existing))
    if warnings and not confirm(warnings):
        return None

    for i, (path, row) in enumerate(targets.items(), 1):
        try:
            _write_bytes_atomic(_extract(header, row), path)
        except OSError as exc:
            raise UserError(f"Сохранено файлов: {i - 1}.\nНе удалось записать {path}.\n{exc}") from exc
        if i % 10 == 0 or i == len(targets):
            progress(i, len(targets), f"Сохраняю файлы: {i} из {len(targets)}")
    return len(targets)
