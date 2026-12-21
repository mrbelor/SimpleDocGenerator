"""Единый проход: предварительная проверка, генерация Word, перевод в PDF и раскладка по папкам."""

from __future__ import annotations

import html
import io
import os
import re
import shutil
import sys
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from pypdf import PdfReader, PdfWriter
from python_calamine import CalamineWorkbook

from constants import PACKETS

from .compo.errors import UserError
from .compo.folders import check_folder_names, folder_name
from .compo.letters import Letter, check_page_anomalies, read_pages
from .compo.table import TableRow
from .compo.word_pdf import convert_all, remove_dir
from .docmeta import find_page_stamps, strip_stamps
from .load import Source, transform_time
from .shablon import MyDocxTemplate, _safe_render, generate_documents, generate_word_with_map
from .sign import (Signer, _ALT_RE, _CHECK_ALT_RE, _TEXT_COL_RE, _TEXT_NAME_RE,
                   check_matches, mark_placeholders)
from .table import TableGenerator

ITOG_DIR = "Итог"
ITOG_WORD_DIR = "Word"
ITOG_PDF_DIR = "PDF"
REPORT_DIR = "Отчет"

_TAG_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
_EXCEL_EXTS = (".xls", ".xlsx")
_WORD_EXTS = (".docx",)


@dataclass(frozen=True)
class TemplateSpec:
    name: str
    path: Path
    packet: str | None = None


@dataclass
class CheckResult:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    data: list[dict] = field(default_factory=list)
    table_rows: list[TableRow] = field(default_factory=list)

    @property
    def has_errors(self) -> bool:
        return bool(self.errors)

    @property
    def has_warnings(self) -> bool:
        return bool(self.warnings)


@dataclass(frozen=True)
class FolderBuildResult:
    folders_count: int
    templates_count: int
    sliced_pdfs_count: int
    output_dir: Path


def _is_row_non_empty(row: dict) -> bool:
    return any(str(v).strip() for k, v in row.items() if isinstance(k, str) and not k.startswith("__"))


def prepare_data_and_addresses(
    source: Source | None,
    sheet: str | None,
    split_folders: bool,
    address_column: str | None,
    trim_3rd_comma: bool,
    trim_novosibirsk: bool = False,
    account_column: str | None = None,
) -> tuple[list[dict], list[TableRow]]:
    """Готовит записи данных и (если включена раскладка по папкам) валидирует столбец адресов."""
    if source is None:
        raise UserError("Файл данных не выбран.")

    sheets = list(source.sheets.keys())
    if not sheets:
        raise UserError("В файле данных нет видимых листов.")

    if split_folders:
        active_sheet = sheet if (sheet and sheet in source.sheets) else sheets[0]
        raw_records = source.records(active_sheet)
        filtered: list[tuple[int, dict]] = [
            (idx + 2, rec) for idx, rec in enumerate(raw_records) if _is_row_non_empty(rec)
        ]
        if not filtered:
            raise UserError(f'На листе "{active_sheet}" нет заполненных строк.')
        if not address_column:
            raise UserError("Не выбран столбец с адресом.")
        cols = list(raw_records[0].keys()) if raw_records else []
        if address_column not in cols:
            raise UserError(f'На листе "{active_sheet}" нет столбца "{address_column}".')

        if account_column is not None and account_column not in cols:
            raise UserError("Выберите столбец с лицевым счётом.")

        table_rows: list[TableRow] = []
        for excel_row, rec in filtered:
            addr = str(rec.get(address_column, "")).strip()
            if not addr:
                raise UserError(
                    f'В столбце "{address_column}" пустой адрес (строка {excel_row}). '
                    "Заполните адрес или удалите строку."
                )
            value = rec.get(account_column, "")
            account = str(int(value) if isinstance(value, float) and value.is_integer() else value).strip()
            if account_column is not None and not account:
                raise UserError(f'В столбце "{account_column}" пустой лицевой счёт (строка {excel_row}).')
            table_rows.append(TableRow(excel_row, addr, account))
        check_folder_names(table_rows, trim_3rd_comma=trim_3rd_comma, trim_novosibirsk=trim_novosibirsk)
        data = transform_time([rec for _, rec in filtered])
        return data, table_rows

    target_sheet = sheet if (sheet and sheet in source.sheets) else None
    raw_records = source.records(target_sheet)
    if not raw_records:
        raise UserError("В выбранном источнике нет данных.")
    return transform_time(raw_records), []


def _extract_excel_template_columns(tpl_path: Path) -> list[str]:
    try:
        wb = CalamineWorkbook.from_path(str(tpl_path))
    except Exception as e:
        raise UserError(f'Не удалось прочитать шаблон Excel "{tpl_path.name}": {e}') from e

    cols: list[str] = []
    seen: set[str] = set()
    for sname in wb.sheet_names:
        for row in wb.get_sheet_by_name(sname).to_python():
            for val in row:
                if isinstance(val, str) and "{{" in val:
                    for m in _TAG_RE.finditer(val):
                        expr = m.group(1).strip()
                        if expr == ":num":
                            continue
                        field_name = expr.split(":", 1)[0].strip()
                        if field_name and field_name not in seen:
                            seen.add(field_name)
                            cols.append(field_name)
    return cols


def _read_docx_xml_parts(tpl_path: Path) -> list[str]:
    try:
        with zipfile.ZipFile(tpl_path) as zf:
            if "word/document.xml" not in zf.namelist():
                raise UserError(f'Файл "{tpl_path.name}" не является корректным документом Word (.docx).')
            names = [
                n for n in zf.namelist()
                if n == "word/document.xml"
                or (n.startswith("word/header") and n.endswith(".xml"))
                or (n.startswith("word/footer") and n.endswith(".xml"))
            ]
            return [zf.read(n).decode("utf-8", "ignore") for n in names]
    except UserError:
        raise
    except Exception as e:
        raise UserError(f'Не удалось открыть шаблон Word "{tpl_path.name}": {e}') from e


def _extract_docx_tags(xml_parts: list[str]) -> tuple[list[str], list[str], list[str]]:
    """Возвращает (обычные_столбцы, столбцы_подписи, литералы_подписи_в_кавычках)."""
    text_cols: list[str] = []
    sign_cols: list[str] = []
    sign_names: list[str] = []
    seen_text: set[str] = set()
    seen_scol: set[str] = set()
    seen_sname: set[str] = set()

    for raw_xml in xml_parts:
        # Проверяем синтаксис замещающего текста картинок (mark_placeholders кинет ValueError при ошибке)
        mark_placeholders(raw_xml)
        for m in _ALT_RE.finditer(raw_xml):
            q_name, col_name = m.group(2), m.group(3)
            if q_name is not None:
                nm = html.unescape(q_name).strip()
                if nm and nm not in seen_sname:
                    seen_sname.add(nm)
                    sign_names.append(nm)
            elif col_name is not None:
                cn = html.unescape(col_name).strip()
                if cn and cn not in seen_scol:
                    seen_scol.add(cn)
                    sign_cols.append(cn)

        plain = re.sub(r"<[^>]+>", "", raw_xml)
        for m in _TEXT_NAME_RE.finditer(plain):
            nm = html.unescape(m.group(1)).strip()
            if nm and nm not in seen_sname:
                seen_sname.add(nm)
                sign_names.append(nm)

        without_qsign = _TEXT_NAME_RE.sub("", plain)
        for m in _TEXT_COL_RE.finditer(without_qsign):
            cn = html.unescape(m.group(1)).strip()
            if cn and cn not in seen_scol:
                seen_scol.add(cn)
                sign_cols.append(cn)

        for m in _TAG_RE.finditer(without_qsign):
            expr = m.group(1).strip()
            if expr == ":table" or expr.endswith(":table"):
                continue
            parts = [p.strip() for p in expr.split(":")]
            if len(parts) >= 2 and parts[-1] == "sign":
                continue
            field_name = parts[0]
            if not field_name or field_name[0] in ('"', "'", "«", "“", "„", "&"):
                continue
            if field_name not in seen_text:
                seen_text.add(field_name)
                text_cols.append(field_name)

    return text_cols, sign_cols, sign_names


def _validate_docx_template(
    tpl: TemplateSpec,
    data: list[dict],
    split_folders: bool,
    config_path: str | None,
) -> list[str]:
    """Полная проверка одного шаблона .docx: пакет, синтаксис Jinja, все подписи и недостающие теги."""
    warnings: list[str] = []
    xml_parts = _read_docx_xml_parts(tpl.path)
    table_spec = TableGenerator._load_marker_spec(str(tpl.path))
    is_table = table_spec is not None

    if split_folders:
        if is_table and tpl.packet != "УК":
            raise UserError(
                f'Шаблон "{tpl.name}" содержит таблицу реестра ({{{{...:table}}}}), '
                f'но для него выбран пакет "{tpl.packet}". Выберите пакет «УК».'
            )
        if not is_table and tpl.packet == "УК":
            warnings.append(
                f'Шаблон "{tpl.name}" назначен в пакет «УК», но не содержит тега реестра {{{{...:table}}}} '
                "(будет создано отдельное письмо на каждую строку таблицы)."
            )

    try:
        text_cols, sign_cols, sign_names = _extract_docx_tags(xml_parts)
    except ValueError as e:
        raise UserError(f'Шаблон "{tpl.name}": {e}') from e

    data_cols = set(data[0].keys()) if data else set()

    # 1. Пробный рендер первой записи/группы в памяти (ловит синтаксис Jinja, пробелы в тегах и ошибки картинок)
    try:
        dry_signer = Signer(str(tpl.path))
        if is_table:
            tg = TableGenerator()
            grouped = tg._make_grouped_data(data, table_spec)
            import Model.shablon as shablon_mod
            tg._render_group(
                grouped[0], str(tpl.path), shablon_mod, config_path, table_spec, signer=dry_signer, row=1
            )
            check_items = [(idx, grp) for idx, grp in enumerate(grouped, 1)]
        else:
            dtpl = MyDocxTemplate(str(tpl.path))
            _safe_render(dtpl, data[0], config_path=config_path, signer=dry_signer, row=1)
            check_items = [(idx, rec) for idx, rec in enumerate(data, 1)]

        # 2. Быстрая проверка наличия папок и файлов подписей по ВСЕМ строкам таблицы
        all_signer = Signer(str(tpl.path))
        checks = {(html.unescape(m[2]).strip(), html.unescape(m[3]).strip())
                  for xml in xml_parts for m in _CHECK_ALT_RE.finditer(xml)}
        for column, expected in checks:
            if any(check_matches(item, column, expected) for _, item in check_items):
                all_signer.pick_check()

        for nm in sign_names:
            all_signer.pick(nm, 1)
        for col in sign_cols:
            if col not in data_cols:
                from .sign import _missing_col
                raise _missing_col(col, data[0])
            for row_num, rec in check_items:
                all_signer.pick(rec.get(col, ""), row_num)
    except UserError:
        raise
    except Exception as e:
        raise UserError(f'Шаблон "{tpl.name}": {e}') from e

    # 3. Недостающие обычные текстовые столбцы -> подробное предупреждение (Warning)
    missing = [c for c in text_cols if c not in data_cols]
    if is_table and table_spec.uk not in data_cols and table_spec.uk not in missing:
        missing.append(table_spec.uk)
    if missing:
        tags_str = ", ".join("{{" + c + "}}" for c in missing)
        warnings.append(
            f'Шаблон "{tpl.name}": в таблице нет столбцов для тегов: {tags_str}. '
            "В готовом документе эти поля останутся незаполненными."
        )
    return warnings


def preflight_check(
    source: Source | None,
    sheet: str | None,
    templates: list[TemplateSpec],
    split_folders: bool,
    address_column: str | None,
    trim_3rd_comma: bool,
    config_path: str | None,
    trim_novosibirsk: bool = False,
    account_column: str | None = None,
) -> CheckResult:
    """Мгновенная предпроверка перед выбором папки и запуском генерации."""
    res = CheckResult()
    if source is None:
        res.errors.append("Файл данных не выбран.")
        return res

    if not templates:
        res.errors.append("Не добавлено ни одного шаблона.")
        return res

    for tpl in templates:
        if not tpl.path.is_file():
            res.errors.append(f'Файл шаблона не найден: "{tpl.name}".')
            return res

    if split_folders:
        excel_tpls = [t.name for t in templates if t.path.suffix.lower() in _EXCEL_EXTS]
        if excel_tpls:
            res.errors.append(
                "Шаблоны Excel нельзя разложить по PDF-пакетам (1, 2, 3, УК): "
                + ", ".join(excel_tpls)
                + ".\nВыключите тумблер «Раскладывать по папкам» или уберите Excel-шаблон из списка."
            )
            return res

    try:
        data, table_rows = prepare_data_and_addresses(
            source=source,
            sheet=sheet,
            split_folders=split_folders,
            address_column=address_column,
            trim_3rd_comma=trim_3rd_comma,
            trim_novosibirsk=trim_novosibirsk,
            account_column=account_column,
        )
        res.data = data
        res.table_rows = table_rows
    except UserError as e:
        res.errors.append(str(e))
        return res

    if split_folders:
        no_pkt = [t.name for t in templates if t.packet not in PACKETS]
        if no_pkt:
            res.errors.append("Не выбран пакет (1, 2, 3 или УК) у шаблонов: " + ", ".join(no_pkt))
            return res


    data_cols = set(res.data[0].keys()) if res.data else set()
    for tpl in templates:
        ext = tpl.path.suffix.lower()
        try:
            if ext in _EXCEL_EXTS:
                ecols = _extract_excel_template_columns(tpl.path)
                missing = [c for c in ecols if c not in data_cols]
                if missing:
                    tags_str = ", ".join("{{" + c + "}}" for c in missing)
                    res.warnings.append(
                        f'Шаблон "{tpl.name}": в таблице нет столбцов для тегов: {tags_str}.'
                    )
            elif ext in _WORD_EXTS:
                warns = _validate_docx_template(tpl, res.data, split_folders, config_path)
                res.warnings.extend(warns)
            else:
                res.errors.append(f'Формат шаблона "{tpl.name}" не поддерживается.')
        except UserError as e:
            res.errors.append(str(e))

    return res


def output_stems(templates: list[TemplateSpec]) -> list[str]:
    """Разные имена общих файлов для повторно добавленных шаблонов."""
    reserved = {tpl.path.stem.casefold() for tpl in templates}
    used: set[str] = set()
    result = []
    for tpl in templates:
        stem = tpl.path.stem
        candidate = stem
        number = 2
        if candidate.casefold() in used:
            while True:
                candidate = f"{stem} ({number})"
                number += 1
                if candidate.casefold() not in reserved | used:
                    break
        used.add(candidate.casefold())
        result.append(candidate)
    return result


def existing_folder_targets(
    output_dir: Path,
    table_rows: list[TableRow],
    templates: list[TemplateSpec],
    trim_3rd_comma: bool,
    trim_novosibirsk: bool = False,
) -> list[Path]:
    """Список уже существующих файлов Итог/{Word,PDF} и папок Отчет/<адрес> внутри output_dir."""
    found: list[Path] = []
    word_dir = output_dir / ITOG_DIR / ITOG_WORD_DIR
    pdf_dir = output_dir / ITOG_DIR / ITOG_PDF_DIR
    report_dir = output_dir / REPORT_DIR

    for stem in output_stems(templates):
        w = word_dir / f"{stem}.docx"
        p = pdf_dir / f"{stem}.pdf"
        if w.exists():
            found.append(w)
        if p.exists():
            found.append(p)

    for row in table_rows:
        fdir = report_dir / folder_name(row.address, trim_3rd_comma=trim_3rd_comma, trim_novosibirsk=trim_novosibirsk, account=row.account)
        if fdir.exists():
            found.append(fdir)

    return found


def _copy_atomic(src: Path, dst: Path) -> None:
    """Атомарное копирование в целевую папку (безопасно между разными дисками и сетевыми шарами)."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    part = dst.with_name(f"{dst.name}.part")
    shutil.copy2(src, part)
    os.replace(part, dst)


def _write_bytes_atomic(data: bytes, dst: Path) -> None:
    part = dst.with_name(f"{dst.name}.part")
    with open(part, "wb") as f:
        f.write(data)
    os.replace(part, dst)


def _group_pdf_pages_by_stamp(raw_pages: list[str], doc_name: str) -> list[tuple[int, list[int]]]:
    """Группирует страницы готового PDF по фоновым штампам [[SDG:N]]."""
    page_stamps = find_page_stamps(raw_pages)
    if raw_pages and not any(page_stamps):
        raise UserError(
            f'В PDF "{doc_name}" Word не сохранил служебные метки начала писем. '
            "Невозможно безопасно разложить страницы по адресам."
        )
    groups: list[tuple[int, list[int]]] = []

    for i, stamps in enumerate(page_stamps):
        if len(stamps) > 1:
            nums = ", ".join(f"№{s}" for s in stamps)
            raise UserError(
                f'Шаблон "{doc_name}", страница PDF {i + 1}: на одной странице оказались сразу несколько писем '
                f"({nums}). Проверьте разрывы страниц в шаблоне."
            )
        if not stamps:
            if not groups:
                if strip_stamps(raw_pages[i]).strip():
                    raise UserError(
                        f'Шаблон "{doc_name}", страница PDF {i + 1}: перед первым письмом есть лишняя страница.'
                    )
                continue
            groups[-1][1].append(i)
        else:
            groups.append((stamps[0], [i]))

    if not groups:
        raise UserError(f'В PDF "{doc_name}" не найдено ни одной страницы с письмами.')
    return groups


def run_folder_pipeline(
    data: list[dict],
    table_rows: list[TableRow],
    templates: list[TemplateSpec],
    output_dir: Path,
    trim_3rd_comma: bool,
    config_path: str | None,
    progress=lambda done, total, text: None,
    confirm_warnings=None,
    trim_novosibirsk: bool = False,
) -> FolderBuildResult | None:
    """За один проход генерирует Word, переводит в PDF и раскладывает нарезанные PDF по папкам адресов.

    Возвращает FolderBuildResult или None, если пользователь остановил сборку на окне предупреждения.
    """
    check_folder_names(table_rows, trim_3rd_comma=trim_3rd_comma, trim_novosibirsk=trim_novosibirsk)
    tmp = Path(tempfile.mkdtemp(prefix="sdg_pipeline_"))
    tmp_word = tmp / "word"
    tmp_pdf = tmp / "pdf"
    tmp_word.mkdir(parents=True, exist_ok=True)
    tmp_pdf.mkdir(parents=True, exist_ok=True)

    preserve_tmp = False
    t_count = len(templates)
    total_units = max(1, t_count * 100 + len(table_rows))

    try:
        staged_items: list[tuple[TemplateSpec, Path, dict[int, list[int]]]] = []

        # 1. Генерация общих файлов Word (.docx)
        for idx, tpl in enumerate(templates):
            base_u = idx * 45
            progress(base_u, total_units, f"Генерация Word ({idx + 1}/{t_count}): {tpl.name}")
            staged_docx = tmp_word / f"{idx:02d}_{tpl.path.stem}.docx"

            def _doc_prog(done: int, tot: int, b=base_u, name=tpl.name, i=idx):
                frac = int(45 * done / max(1, tot))
                progress(b + frac, total_units, f"Генерация Word ({i + 1}/{t_count}): {name} ({done}/{tot})")

            _, letter_map = generate_word_with_map(
                data, str(tpl.path), staged_docx, config_path=config_path, progress=_doc_prog
            )
            staged_items.append((tpl, staged_docx, letter_map))

        # 2. Пакетный перевод Word -> PDF в одной сессии Microsoft Word
        word_base = t_count * 45
        docx_list = [item[1] for item in staged_items]
        pdfs_map = convert_all(
            docx_list,
            tmp_pdf,
            lambda i, _nm: progress(
                word_base + i * 35,
                total_units,
                f"Перевод Word -> PDF ({i + 1}/{t_count}): {templates[i].name}",
            ),
        )

        # 3. Разметка PDF по меткам [[SDG:N]] и проверка однородности страниц
        parsed_pdfs: list[tuple[TemplateSpec, Path, Path, dict[int, list[int]], list[tuple[int, list[int]]]]] = []
        layout_warnings: list[str] = []

        parse_base = t_count * 80
        for idx, (tpl, staged_docx, letter_map) in enumerate(staged_items):
            progress(parse_base + idx * 10, total_units, f"Разметка PDF: {tpl.name}")
            staged_pdf = pdfs_map[staged_docx]
            raw_pages = read_pages(staged_pdf)
            groups = _group_pdf_pages_by_stamp(raw_pages, tpl.name)

            missing_stamps = set(letter_map.keys()) - {st for st, _ in groups}
            if missing_stamps:
                nums = ", ".join(map(str, sorted(missing_stamps)[:5]))
                raise UserError(
                    f'В PDF "{tpl.name}" не найдены метки писем № {nums}. Проверьте шаблон Word.'
                )

            letters_for_check = [Letter(Path(tpl.name), p_idxs, []) for _, p_idxs in groups]
            anomaly = check_page_anomalies(letters_for_check, Path(tpl.name))
            if anomaly:
                layout_warnings.append(anomaly)

            parsed_pdfs.append((tpl, staged_docx, staged_pdf, letter_map, groups))

        # 4. Если после вёрстки Word обнаружилось расхождение страниц - спрашиваем до записи в output_dir
        if layout_warnings and confirm_warnings is not None:
            if not confirm_warnings(layout_warnings):
                return None

        # 5. Запись чистового дерева: Итог/Word, Итог/PDF и Отчет/<адрес>/{1, 2, 3, УК}
        itog_word = output_dir / ITOG_DIR / ITOG_WORD_DIR
        itog_pdf = output_dir / ITOG_DIR / ITOG_PDF_DIR
        report_root = output_dir / REPORT_DIR
        itog_word.mkdir(parents=True, exist_ok=True)
        itog_pdf.mkdir(parents=True, exist_ok=True)
        report_root.mkdir(parents=True, exist_ok=True)

        folder_names_by_idx: list[str] = [
            folder_name(r.address, trim_3rd_comma=trim_3rd_comma, trim_novosibirsk=trim_novosibirsk, account=r.account) for r in table_rows
        ]
        # Очищаем старые папки адресов только теперь, когда все Word и PDF успешно собраны
        for fname in folder_names_by_idx:
            existing_dir = report_root / fname
            if existing_dir.exists():
                shutil.rmtree(existing_dir)

        write_base = t_count * 90
        for i, fname in enumerate(folder_names_by_idx):
            if i % 10 == 0 or i == len(folder_names_by_idx) - 1:
                progress(write_base + i, total_units, f"Создание папок: {i + 1}/{len(folder_names_by_idx)}")
            for pk in PACKETS:
                (report_root / fname / pk).mkdir(parents=True, exist_ok=True)

        sliced_total = 0
        slice_base = write_base + len(folder_names_by_idx)
        slice_total_units = slice_base + t_count * 10

        stems = output_stems(templates)
        for idx, (tpl, staged_docx, staged_pdf, letter_map, groups) in enumerate(parsed_pdfs):
            progress(slice_base + idx * 10, slice_total_units, f"Раскладка PDF ({idx + 1}/{t_count}): {tpl.name}")
            stem = stems[idx]
            _copy_atomic(staged_docx, itog_word / f"{stem}.docx")
            _copy_atomic(staged_pdf, itog_pdf / f"{stem}.pdf")

            reader = PdfReader(str(staged_pdf))
            for stamp_num, page_indices in groups:
                row_indices = letter_map.get(stamp_num, [])
                if not row_indices:
                    continue
                writer = PdfWriter()
                for p_i in page_indices:
                    writer.add_page(reader.pages[p_i])
                buf = io.BytesIO()
                writer.write(buf)
                pdf_bytes = buf.getvalue()

                for r_idx in row_indices:
                    fname = folder_names_by_idx[r_idx]
                    target_pdf = report_root / fname / tpl.packet / f"{stem}.pdf"
                    _write_bytes_atomic(pdf_bytes, target_pdf)
                    sliced_total += 1

        progress(slice_total_units, slice_total_units, "Готово")
        return FolderBuildResult(
            folders_count=len(table_rows),
            templates_count=t_count,
            sliced_pdfs_count=sliced_total,
            output_dir=output_dir,
        )
    except Exception as error:
        # Сохраняем именно файлы сбойного запуска, не затрагивая чистовой результат.
        diagnostic_dir = tmp
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
            diagnostic_dir = Path(tempfile.mkdtemp(prefix="Диагностика_", dir=output_dir))
            shutil.copytree(tmp, diagnostic_dir, dirs_exist_ok=True)
        except OSError:
            # Если папка результата недоступна, оставляем исходные временные файлы.
            diagnostic_dir = tmp
            preserve_tmp = True
        raise UserError(
            f"{error}\n\nФайлы сбойного запуска сохранены:\n{diagnostic_dir}"
        ) from error
    finally:
        if not preserve_tmp:
            remove_dir(tmp)
