"""Контроллер режима «Компоновка»: связывает вкладку компоновки с Model.compo."""

from __future__ import annotations

import os
import threading
import traceback
from pathlib import Path

from constants import COMPO_TABLE_EXTS, COMPO_WORD_EXTS, PACKETS
from Model.compo import (
    LOST_DIR,
    Job,
    Report,
    Table,
    TableRow,
    UserError,
    build,
    check,
    check_folder_names,
    existing_folders,
    remove_dir,
)


def _idle(method):
    """Пока идёт фоновая работа, действия пользователя не принимаются."""
    def wrapper(self, *args, **kw):
        if self.busy:
            return None
        return method(self, *args, **kw)
    wrapper.__name__ = method.__name__
    return wrapper


def _print_exc() -> None:
    try:
        traceback.print_exc()
    except Exception:
        pass


class CompoController:
    """Управляет состоянием и фоновыми задачами режима «Компоновка»."""

    def __init__(self, view, config_manager) -> None:
        self.view = view
        self.config = config_manager
        self.table: Table | None = None
        self.sheet: str | None = None
        self.column: str | None = None
        self.rows: list[TableRow] = []
        self.words: dict[Path, str | None] = {}   # файл -> пакет (None = не выбран)
        self.output: Path | None = None
        self.report: Report | None = None
        self.table_error: str | None = None
        self.trim_3rd_comma: bool = False         # при запуске выключено
        self.busy = False

    # -- главная таблица ------------------------------------------------------

    @_idle
    def open_table(self, path: Path) -> None:
        self._reset_check()
        self.table_error = None
        self.column = None
        try:
            self.table = Table(path)
        except UserError as e:
            self.table, self.rows = None, []
            self.view.table.show_empty()
            self.view.set_status(str(e), "red")
            return
        self.config.config["last_compo_table_folder"] = str(path.parent)
        self.config.save()
        self.view.table.show_file(path.name)
        sheets = self.table.sheets
        self.view.table.set_sheets(sheets)
        self.select_sheet(sheets[0])

    @_idle
    def clear_table(self) -> None:
        self._reset_check()
        self.table, self.sheet, self.column, self.rows, self.table_error = None, None, None, [], None
        self.view.table.show_empty()
        self.view.set_status("")

    @_idle
    def select_sheet(self, sheet: str) -> None:
        self._reset_check()
        self.sheet, self.column, self.rows, self.table_error = sheet, None, [], None
        self.view.table.set_columns(self.table.columns(sheet))

    def _load_selected_column(self) -> None:
        if not self.table or not self.sheet or not self.column:
            return
        self.table_error = None
        try:
            rows = self.table.addresses(self.sheet, self.column)
            check_folder_names(rows, trim_3rd_comma=self.trim_3rd_comma)
            self.rows = rows
        except UserError as e:
            self.rows = []
            self.table_error = str(e)
            self.view.set_status(self.table_error, "red")
            return
        self.view.set_status(f"Адресов в таблице: {len(self.rows)}", "gray")

    @_idle
    def select_column(self, column: str) -> None:
        """Адреса и имена папок проверяются сразу до любой работы с Word."""
        self._reset_check()
        self.column = column
        self._load_selected_column()

    @_idle
    def set_trim_3rd_comma(self, value: bool) -> None:
        """Переключает обрезку имени папки по 3-ей запятой и перепроверяет коллизии."""
        self._reset_check()
        self.trim_3rd_comma = bool(value)
        if self.table and self.sheet and self.column:
            self._load_selected_column()

    # -- файлы Word (.docx) ---------------------------------------------------

    @_idle
    def drop_table(self, paths: list[Path]) -> None:
        """Файлы брошены на зону главной таблицы: нужен ровно один Excel."""
        names = ", ".join(p.name for p in paths)
        if len(paths) != 1 or paths[0].suffix.lower() not in COMPO_TABLE_EXTS:
            self.view.show_error(
                "Не тот файл",
                "Главная таблица - это один файл Excel (.xls или .xlsx).\n\n"
                f"Перетащено: {names}\n\nФайлы Word (.docx) перетащите ниже, в зону «Письма».",
            )
            return
        self.open_table(paths[0])

    @_idle
    def drop_words(self, paths: list[Path]) -> None:
        """Файлы брошены на зону писем: принимается только .docx."""
        words = [p for p in paths if p.suffix.lower() in COMPO_WORD_EXTS]
        other = [p for p in paths if p.suffix.lower() not in COMPO_WORD_EXTS]
        for p in words:
            self.add_word(p)
        if other:
            other_names = ", ".join(p.name for p in other)
            hints: list[str] = []
            if any(p.suffix.lower() == ".doc" for p in other):
                hints.append("Старый формат .doc (Word 97-2003) не поддерживается: пересохраните файл в Word как .docx.")
            if any(p.suffix.lower() in COMPO_TABLE_EXTS for p in other):
                hints.append("Таблицу Excel перетащите выше, в зону «Главная таблица».")
            extra = ("\n\n" + "\n".join(hints)) if hints else ""
            self.view.show_error(
                "Не тот файл",
                f"Письма - это файлы Word (.docx).\n\nНе добавлены: {other_names}{extra}",
            )

    @_idle
    def add_word(self, path: Path) -> None:
        if path.suffix.lower() not in COMPO_WORD_EXTS:
            hint = (
                "\n\nСтарый формат .doc (Word 97-2003) не поддерживается: пересохраните файл в Word как .docx."
                if path.suffix.lower() == ".doc" else ""
            )
            self.view.show_error("Не тот файл", f'Нужен файл Word (.docx), получено: "{path.name}".{hint}')
            return
        if path in self.words:
            self.view.set_status(f'Файл "{path.name}" уже в списке.', "orange")
            return
        self._reset_check()
        self.config.config["last_compo_words_folder"] = str(path.parent)
        self.config.save()
        self.words[path] = None
        self.view.add_word_row(path)

    @_idle
    def remove_word(self, path: Path) -> None:
        self._reset_check()
        self.words.pop(path, None)
        self.view.remove_word_row(path)

    @_idle
    def set_packet(self, path: Path, packet: str) -> None:
        self._reset_check()
        self.words[path] = packet

    @_idle
    def set_output(self, path: Path) -> None:
        self._reset_check()
        self.output = path
        self.config.config["last_compo_output_folder"] = str(path)
        self.config.save()
        self.view.show_output(path)

    def get_last_table_folder(self) -> str:
        return self.config.config.get("last_compo_table_folder", str(Path.home()))

    def get_last_words_folder(self) -> str:
        return self.config.config.get("last_compo_words_folder", str(Path.home()))

    def get_last_output_folder(self) -> str:
        folder = self.config.config.get("last_compo_output_folder", str(Path.home() / "Downloads"))
        return folder if os.path.isdir(folder) else str(Path.home())

    # -- проверка и сборка ----------------------------------------------------

    def _job(self) -> Job:
        if not self.table:
            raise UserError("Не выбрана главная таблица.")
        if self.table_error:
            raise UserError(self.table_error)
        if not self.rows or not self.column:
            raise UserError("Не выбран столбец с адресом.")
        no_packet = [p.name for p, pk in self.words.items() if pk is None]
        if no_packet:
            raise UserError("Не выбран пакет (1, 2, 3 или УК) у файлов: " + ", ".join(no_packet))
        sources = {p: [] for p in PACKETS}
        for path, pk in self.words.items():
            sources[pk].append(path)
        return Job(
            rows=self.rows,
            output_dir=self.output,
            sources=sources,
            column=self.column,
            config_path=str(self.config.address_config_file),
            trim_3rd_comma=self.trim_3rd_comma,
        )

    @_idle
    def check(self) -> None:
        try:
            job = self._job()
        except UserError as e:
            self.view.set_status(str(e), "red")
            return
        self._run(lambda: check(job, self._progress), self._checked)

    def _checked(self, report: Report) -> None:
        self.report = report
        head = (
            f"Адресов: {len(self.rows)}, писем найдено: {report.letters_total}, "
            f"будет положено PDF: {len(report.placements)}."
        )
        lines: list[str] = []
        if report.problems:
            lines += [f"Проблемы ({len(report.problems)}):"] + report.problems
        if report.warnings:
            if lines:
                lines.append("")
            lines += [f"Предупреждения ({len(report.warnings)}):"] + report.warnings
        if report.notes:
            if lines:
                lines.append("")
            lines += ["Для сведения:"] + report.notes

        if report.ok:
            text, kind = "Проверка пройдена. " + head, "green"
        elif report.problems and report.warnings:
            text, kind = (
                f"Проблем: {len(report.problems)}, предупреждений: {len(report.warnings)}. {head} "
                "Можно проверить или собрать то, что найдено."
            ), "orange"
        elif report.problems:
            text, kind = (
                f"Проблем: {len(report.problems)}. {head} "
                "Можно разобраться или собрать то, что найдено."
            ), "orange"
        else:
            text, kind = (
                f"Предупреждений: {len(report.warnings)}. {head} "
                "Можно проверить страницы в Word или собрать папки."
            ), "orange"

        self.view.set_status("\n".join([text] + lines), kind)
        self.view.allow_build(True)

    @_idle
    def build(self) -> None:
        if self.report is None:
            return
        try:
            job = self._job()
            existing = existing_folders(job)
        except UserError as e:
            self.view.set_status(str(e), "red")
            return
        report = self.report
        if existing and not self.view.ask_overwrite(existing):
            self.view.set_status("Сборка отменена: папки не тронуты.", "gray")
            return
        prev_warns = set(report.warnings)

        def done(count: int) -> None:
            self.report = None
            self.view.allow_build(False)
            lost = f", в папке {LOST_DIR}: {len(report.lost)}" if report.lost else ""
            head = f"Готово: папок адресов {len(self.rows)}, PDF {count}{lost}. Папка: {self.output}"
            new_warns = [w for w in report.warnings if w not in prev_warns]
            if new_warns:
                msg = "\n".join([head, f"Предупреждения ({len(new_warns)}):"] + new_warns)
                self.view.set_status(msg, "orange")
            else:
                self.view.set_status(head, "green")

        self._run(lambda: build(job, report, self._progress, overwrite=bool(existing)), done)

    def _reset_check(self) -> None:
        """Любое изменение входных данных делает старую проверку недействительной."""
        if self.report is not None:
            remove_dir(self.report.tmp_dir)
        self.report = None
        self.view.allow_build(False)

    def cleanup(self) -> None:
        if self.report is not None:
            remove_dir(self.report.tmp_dir)
            self.report = None

    def _progress(self, done: int, total: int, text: str) -> None:
        self.view.after_ui(lambda: (self.view.set_progress(done, total), self.view.set_status(text)))

    def _run(self, work, on_done) -> None:
        self.busy = True
        self.view.set_busy(True)
        self.view.set_status("Работаю...")

        def target() -> None:
            try:
                result = work()
                self.view.after_ui(lambda: on_done(result))
            except UserError as e:
                msg = str(e)
                self.view.after_ui(lambda: self.view.set_status(msg, "red"))
            except Exception as e:
                _print_exc()
                msg = f"Непредвиденная ошибка: {e}"
                self.view.after_ui(lambda: self.view.set_status(msg, "red"))
            finally:
                self.view.after_ui(self._idle_again)

        threading.Thread(target=target, daemon=True).start()

    def _idle_again(self) -> None:
        self.busy = False
        self.view.set_busy(False)
