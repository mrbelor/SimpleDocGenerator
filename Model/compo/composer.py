"""Сценарий компоновки: проверка напрямую по Word (.docx) и сборка PDF по папкам.

Проверка читает файлы Word (.docx) напрямую без запуска Microsoft Word и без перевода в PDF:
находит письма по скрытым меткам (или резервно по тексту) и сопоставляет адреса с таблицей.
Если пользователь отклонит результат или поменяет файлы, время на конвертацию в PDF не тратится.
Конвертация Word -> PDF выполняется только при сборке папок.
"""

from __future__ import annotations

import os
import shutil
import tempfile
from dataclasses import dataclass, field
from pathlib import Path

from pypdf import PdfReader, PdfWriter

from constants import COMPO_WORD_EXTS, PACKETS

from .address_match import address_key
from .errors import UserError
from .folders import check_folder_names, folder_name
from .letters import Letter, find_letters, find_letters_docx
from .table import TableRow
from .word_pdf import convert_all, remove_dir

# Письма, адреса которых нет в таблице: кладутся сюда, чтобы не потерялись.
LOST_DIR = "Потеряшки"


@dataclass
class Job:
    rows: list[TableRow]
    output_dir: Path | None
    sources: dict[str, list[Path]] = field(default_factory=lambda: {p: [] for p in PACKETS})
    column: str = "Адрес"
    config_path: str | Path | None = None
    trim_3rd_comma: bool = False


@dataclass
class Placement:
    row: TableRow
    packet: str
    letter: Letter


@dataclass
class Report:
    tmp_dir: Path | None = None
    pdfs: dict[Path, Path] = field(default_factory=dict)
    placements: list[Placement] = field(default_factory=list)
    lost: list[tuple[str, Letter]] = field(default_factory=list)    # (пакет, письмо) без адреса в таблице
    problems: list[str] = field(default_factory=list)               # адрес не найден или найден дважды
    warnings: list[str] = field(default_factory=list)               # расхождение страниц / повреждённая метка
    notes: list[str] = field(default_factory=list)                  # для сведения
    letters_total: int = 0

    @property
    def ok(self) -> bool:
        return not self.problems and not self.warnings


def validate(job: Job) -> None:
    """Быстрые проверки до работы с файлами. Ошибка останавливает всё."""
    if not job.output_dir:
        raise UserError("Не выбрана папка для результата.")
    if not Path(job.output_dir).is_dir():
        raise UserError(f'Папка для результата не найдена: "{job.output_dir}".')
    docs = [d for pk in PACKETS for d in job.sources.get(pk, [])]
    if not docs:
        raise UserError("Не добавлено ни одного файла Word (.docx).")
    for d in docs:
        if d.suffix.lower() not in COMPO_WORD_EXTS:
            raise UserError(
                f'Формат файла "{d.name}" не поддерживается. '
                "Используйте файлы Word в формате .docx."
            )
        if not d.is_file():
            raise UserError(f'Файл не найден: "{d.name}".')
    for pk in PACKETS:
        stems: set[str] = set()
        for d in job.sources.get(pk, []):
            low_stem = d.stem.lower()
            if low_stem in stems:
                raise UserError(
                    f'В пакете {pk} несколько файлов с одинаковым именем "{d.stem}". '
                    "Переименуйте один из них, чтобы PDF не перезаписали друг друга."
                )
            stems.add(low_stem)
    check_folder_names(job.rows, trim_3rd_comma=job.trim_3rd_comma)


def existing_folders(job: Job) -> list[Path]:
    """Папки результата, которые уже есть: адреса таблицы и Потеряшки."""
    root = Path(job.output_dir)
    names = [folder_name(r.address, trim_3rd_comma=job.trim_3rd_comma) for r in job.rows] + [LOST_DIR]
    return [root / n for n in names if (root / n).exists()]


def _pages(letter: Letter) -> str:
    return ", ".join(str(p + 1) for p in letter.pages)


def _match_letters(
    job: Job,
    keys: dict[str, object],
    pk: str,
    doc: Path,
    letters: list[Letter],
) -> tuple[list[Placement], list[tuple[str, Letter]], list[str], list[str]]:
    placements: list[Placement] = []
    lost: list[tuple[str, Letter]] = []
    problems: list[str] = []
    notes: list[str] = []

    lkeys = [[address_key(a, job.config_path) for a in lt.addresses] for lt in letters]
    used = [False] * len(letters)

    for row in job.rows:
        k = keys[row.address]
        found = [i for i, ks in enumerate(lkeys) if any(k.matches(x) for x in ks)]
        for i in found:
            used[i] = True
        where = f'пакет {pk}, файл "{doc.name}"'
        if not found:
            problems.append(f'Не найден: "{row.address}" (строка {row.row}) - {where}')
        elif len(found) > 1:
            pages = "; ".join(_pages(letters[i]) for i in found)
            problems.append(
                f'Найден {len(found)} раза: "{row.address}" (строка {row.row}) - {where}, '
                f"страницы {pages}. Это письмо не будет положено."
            )
        else:
            placements.append(Placement(row, pk, letters[found[0]]))

    extra = [lt for lt, u in zip(letters, used) if not u]
    if extra:
        lost.extend((pk, lt) for lt in extra)
        notes.append(
            f'Пакет {pk}, файл "{doc.name}": писем, адреса которых нет в таблице: {len(extra)}. '
            f'Они будут в папке "{LOST_DIR}". Примеры: '
            + "; ".join(f"стр. {_pages(lt)}: {lt.addresses[0]}" for lt in extra[:3])
        )

    return placements, lost, problems, notes


def check(job: Job, progress=lambda done, total, text: None) -> Report:
    """Проверяет письма напрямую в файлах Word (.docx) без конвертации в PDF."""
    validate(job)
    docs = [(pk, d) for pk in PACKETS for d in job.sources.get(pk, [])]
    total = len(docs)
    report = Report()

    keys = {r.address: address_key(r.address, job.config_path) for r in job.rows}
    for pk in PACKETS:
        if not job.sources.get(pk):
            report.notes.append(f"Пакет {pk}: файлов нет, папки {pk} будут пустыми.")

    for n, (pk, doc) in enumerate(docs):
        progress(n, total, f"Поиск писем в Word: {doc.name}")
        letters, warns = find_letters_docx(doc, pk, table_column=job.column)
        report.warnings.extend(warns)
        report.letters_total += len(letters)

        pl, lost, probs, notes = _match_letters(job, keys, pk, doc, letters)
        report.placements.extend(pl)
        report.lost.extend(lost)
        report.problems.extend(probs)
        report.notes.extend(notes)

    progress(total, total, "Проверка закончена")
    return report


def _write_atomic(writer: PdfWriter, target: Path) -> None:
    part = target.with_name(target.name + ".part")
    with open(part, "wb") as f:
        writer.write(f)
    os.replace(part, target)


def _letter_pdf(readers, letter: Letter, target: Path) -> None:
    writer = PdfWriter()
    for p in letter.pages:
        writer.add_page(readers[letter.source].pages[p])
    _write_atomic(writer, target)


def build(job: Job, report: Report, progress=lambda done, total, text: None,
          overwrite: bool = False) -> int:
    """Переводит Word в PDF, создаёт папки адресов (1, 2, 3, УК) и раскладывает нарезанные PDF.

    Папки, которые уже есть: без overwrite - ошибка, с overwrite - удаляются только после
    успешной конвертации Word -> PDF.
    """
    validate(job)
    root = Path(job.output_dir)
    existing = existing_folders(job)
    if existing and not overwrite:
        raise UserError(f"В папке для результата уже есть {len(existing)} папок с такими именами.")

    docs = [(pk, d) for pk in PACKETS for d in job.sources.get(pk, [])]
    tmp = Path(tempfile.mkdtemp(prefix="componovator_"))
    try:
        conv_steps = len(docs) * 2
        # 1. Конвертируем Word -> PDF во временную папку и определяем точные страницы в PDF
        pdfs = convert_all(
            [d for _, d in docs],
            tmp,
            lambda i, name: progress(i, conv_steps + len(job.rows), f"Word -> PDF: {name}"),
        )

        keys = {r.address: address_key(r.address, job.config_path) for r in job.rows}
        pdf_placements: list[Placement] = []
        pdf_lost: list[tuple[str, Letter]] = []

        for n, (pk, doc) in enumerate(docs):
            progress(len(docs) + n, conv_steps + len(job.rows), f"Разметка PDF: {doc.name}")
            letters, warns = find_letters(pdfs[doc], doc, pk, table_column=job.column)
            for w in warns:
                if w not in report.warnings:
                    report.warnings.append(w)
            pl, lost, _probs, _notes = _match_letters(job, keys, pk, doc, letters)
            pdf_placements.extend(pl)
            pdf_lost.extend(lost)

        # 2. Только после успешной подготовки всех PDF обновляем папки результата
        for path in existing:
            shutil.rmtree(path)

        readers = {doc: PdfReader(str(pdf)) for doc, pdf in pdfs.items()}
        write_total = conv_steps + len(job.rows) + len(pdf_placements) + len(pdf_lost)

        for i, row in enumerate(job.rows):
            fname = folder_name(row.address, trim_3rd_comma=job.trim_3rd_comma)
            progress(conv_steps + i, write_total, f"Папки: {fname}")
            for pk in PACKETS:
                (root / fname / pk).mkdir(parents=True, exist_ok=True)

        base_pl = conv_steps + len(job.rows)
        for n, pl in enumerate(pdf_placements):
            fname = folder_name(pl.row.address, trim_3rd_comma=job.trim_3rd_comma)
            progress(base_pl + n, write_total, f"PDF: {fname}")
            target = root / fname / pl.packet / f"{pl.letter.source.stem}.pdf"
            _letter_pdf(readers, pl.letter, target)

        base_lost = base_pl + len(pdf_placements)
        # Потеряшки/<пакет>/<файл Word>_стр_<N>.pdf: номер первой страницы в исходном файле
        for n, (pk, letter) in enumerate(pdf_lost):
            progress(base_lost + n, write_total, f"{LOST_DIR}: {letter.source.name}")
            folder = root / LOST_DIR / pk
            folder.mkdir(parents=True, exist_ok=True)
            _letter_pdf(readers, letter, folder / f"{letter.source.stem}_стр_{letter.pages[0] + 1}.pdf")

        progress(write_total, write_total, "Готово")
        return len(pdf_placements) + len(pdf_lost)
    finally:
        remove_dir(tmp)
        remove_dir(report.tmp_dir)
        report.tmp_dir = None
