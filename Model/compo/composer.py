"""Сценарий компоновки: проверка (в папку результата ничего не пишет) и сборка папок.

Проверка переводит Word (.docx) в PDF во временную папку, находит письма по скрытым меткам
(или резервно по тексту) и сопоставляет адреса. Сборка использует результат проверки:
Word второй раз не открывается. Если есть проблемы или предупреждения, пользователь сам решает:
разобраться или собрать то, что найдено.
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
from .folders import folder_name
from .letters import Letter, find_letters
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


@dataclass
class Placement:
    row: TableRow
    packet: str
    letter: Letter


@dataclass
class Report:
    tmp_dir: Path
    pdfs: dict[Path, Path]                                          # docx -> pdf во временной папке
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
    """Быстрые проверки до работы с Word. Ошибка останавливает всё."""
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
    for row in job.rows:          # имена папок проверяем заранее
        folder_name(row.address)


def existing_folders(job: Job) -> list[Path]:
    """Папки результата, которые уже есть: адреса таблицы и Потеряшки."""
    root = Path(job.output_dir)
    names = [folder_name(r.address) for r in job.rows] + [LOST_DIR]
    return [root / n for n in names if (root / n).exists()]


def _pages(letter: Letter) -> str:
    return ", ".join(str(p + 1) for p in letter.pages)


def check(job: Job, progress=lambda done, total, text: None) -> Report:
    validate(job)
    docs = [(pk, d) for pk in PACKETS for d in job.sources.get(pk, [])]
    total = len(docs) * 2
    tmp = Path(tempfile.mkdtemp(prefix="componovator_"))
    try:
        pdfs = convert_all([d for _, d in docs], tmp,
                           lambda i, name: progress(i, total, f"Word -> PDF: {name}"))
        report = Report(tmp, pdfs)

        keys = {r.address: address_key(r.address, job.config_path) for r in job.rows}
        for pk in PACKETS:
            if not job.sources.get(pk):
                report.notes.append(f"Пакет {pk}: файлов нет, папки {pk} будут пустыми.")

        for n, (pk, doc) in enumerate(docs):
            progress(len(docs) + n, total, f"Поиск писем: {doc.name}")
            letters, warns = find_letters(pdfs[doc], doc, pk, table_column=job.column)
            report.warnings.extend(warns)
            report.letters_total += len(letters)
            lkeys = [[address_key(a, job.config_path) for a in lt.addresses] for lt in letters]
            used = [False] * len(letters)

            for row in job.rows:
                k = keys[row.address]
                found = [i for i, ks in enumerate(lkeys) if any(k.matches(x) for x in ks)]
                for i in found:
                    used[i] = True
                where = f'пакет {pk}, файл "{doc.name}"'
                if not found:
                    report.problems.append(f'Не найден: "{row.address}" (строка {row.row}) - {where}')
                elif len(found) > 1:
                    pages = "; ".join(_pages(letters[i]) for i in found)
                    report.problems.append(
                        f'Найден {len(found)} раза: "{row.address}" (строка {row.row}) - {where}, '
                        f"страницы {pages}. Это письмо не будет положено.")
                else:
                    report.placements.append(Placement(row, pk, letters[found[0]]))

            extra = [lt for lt, u in zip(letters, used) if not u]
            if extra:
                report.lost += [(pk, lt) for lt in extra]
                report.notes.append(
                    f'Пакет {pk}, файл "{doc.name}": писем, адреса которых нет в таблице: {len(extra)}. '
                    f'Они будут в папке "{LOST_DIR}". Примеры: '
                    + "; ".join(f"стр. {_pages(lt)}: {lt.addresses[0]}" for lt in extra[:3]))
        progress(total, total, "Проверка закончена")
        return report
    except BaseException:
        remove_dir(tmp)
        raise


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
    """Создать папки адресов с подпапками 1, 2, 3, УК и разложить PDF. Возвращает число PDF.

    Папки, которые уже есть: без overwrite - ошибка, с overwrite - удаляются целиком.
    """
    validate(job)
    root = Path(job.output_dir)
    existing = existing_folders(job)
    if existing and not overwrite:
        raise UserError(f"В папке для результата уже есть {len(existing)} папок с такими именами.")
    for path in existing:
        shutil.rmtree(path)
    readers = {doc: PdfReader(str(pdf)) for doc, pdf in report.pdfs.items()}
    total = len(job.rows) + len(report.placements) + len(report.lost)

    for i, row in enumerate(job.rows):
        progress(i, total, f"Папки: {row.address}")
        for pk in PACKETS:
            (root / folder_name(row.address) / pk).mkdir(parents=True, exist_ok=True)

    for n, pl in enumerate(report.placements):
        progress(len(job.rows) + n, total, f"PDF: {pl.row.address}")
        target = root / folder_name(pl.row.address) / pl.packet / f"{pl.letter.source.stem}.pdf"
        _letter_pdf(readers, pl.letter, target)

    # Потеряшки/<пакет>/<файл Word>_стр_<N>.pdf: номер первой страницы в исходном файле
    for n, (pk, letter) in enumerate(report.lost):
        progress(len(job.rows) + len(report.placements) + n, total, f"{LOST_DIR}: {letter.source.name}")
        folder = root / LOST_DIR / pk
        folder.mkdir(parents=True, exist_ok=True)
        _letter_pdf(readers, letter, folder / f"{letter.source.stem}_стр_{letter.pages[0] + 1}.pdf")

    progress(total, total, "Готово")
    remove_dir(report.tmp_dir)
    return len(report.placements) + len(report.lost)
