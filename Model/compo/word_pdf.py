"""Word -> PDF через настоящий Microsoft Word.

Windows: COM (pywin32). macOS: AppleScript. Дальше обе ОС работают с одинаковым PDF
и одинаковым кодом, поэтому результат на них один и тот же.

Каждый входной Word переводится в PDF целиком один раз: страницы ровно такие,
какими их видит и печатает Word.
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from .errors import UserError

WD_FORMAT_PDF = 17          # wdExportFormatPDF
WD_DO_NOT_SAVE = 0          # wdDoNotSaveChanges


def convert_all(docs: list[Path], out_dir: Path, progress=lambda i, name: None) -> dict[Path, Path]:
    """Перевести все файлы в PDF внутри out_dir. Возвращает {docx: pdf}."""
    if sys.platform == "win32":
        return _convert_windows(docs, out_dir, progress)
    if sys.platform == "darwin":
        return _convert_mac(docs, out_dir, progress)
    raise UserError("Перевод Word в PDF работает только на Windows и macOS (нужен Microsoft Word).")


def _pdf_name(i: int, doc: Path) -> str:
    return f"{i:02d}_{doc.stem}.pdf"


# -- Windows ------------------------------------------------------------------

def _convert_windows(docs, out_dir, progress):
    try:
        import pythoncom
        import win32com.client
    except ImportError as e:
        raise UserError("Не найден модуль pywin32. Переустановите программу.") from e

    pythoncom.CoInitialize()          # COM в фоновом потоке
    word = None
    original_print_drawings = None
    result = {}
    try:
        try:
            # отдельный экземпляр Word: открытые документы пользователя не трогаем
            word = win32com.client.DispatchEx("Word.Application")
        except Exception as e:
            raise UserError("Не удалось запустить Microsoft Word. Проверьте, что Word установлен.") from e
        word.Visible = False
        word.DisplayAlerts = 0
        # Параметры, влияющие на сохранение текстовых блоков в PDF.
        # Сбой чтения диагностических данных не мешает самому экспорту.
        export_info = {}
        for name, read in (
            ("word_version", lambda: str(word.Version)),
            ("word_build", lambda: str(word.Build)),
            ("print_drawing_objects", lambda: bool(word.Options.PrintDrawingObjects)),
            ("print_hidden_text", lambda: bool(word.Options.PrintHiddenText)),
        ):
            try:
                export_info[name] = read()
            except Exception:
                export_info[name] = None
        try:
            (out_dir / "word-export.json").write_text(
                json.dumps(export_info, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        except OSError:
            pass
        # Метки являются текстовыми блоками. Эта настройка Word отключает их экспорт.
        original_print_drawings = word.Options.PrintDrawingObjects
        word.Options.PrintDrawingObjects = True
        for i, doc in enumerate(docs):
            progress(i, doc.name)
            pdf = out_dir / _pdf_name(i, doc)
            d = None
            try:
                d = word.Documents.Open(str(doc), ConfirmConversions=False, ReadOnly=True,
                                        AddToRecentFiles=False, Visible=False)
                d.ExportAsFixedFormat(str(pdf), WD_FORMAT_PDF)
            except Exception as e:
                raise UserError(f'Word не смог перевести в PDF файл "{doc.name}": {e}') from e
            finally:
                if d is not None:
                    d.Close(WD_DO_NOT_SAVE)
            result[doc] = pdf
    finally:
        try:
            if word is not None:
                try:
                    if original_print_drawings is not None:
                        word.Options.PrintDrawingObjects = original_print_drawings
                finally:
                    word.Quit()
        finally:
            pythoncom.CoUninitialize()
    return result


# -- macOS --------------------------------------------------------------------

def _mac_sandbox() -> Path:
    """Папка внутри контейнера Word на macOS (работает даже при переопределённом HOME)."""
    rel = "Library/Containers/com.microsoft.Word/Data/tmp"
    cand = Path.home() / rel
    if cand.parent.exists():
        return cand
    try:
        import pwd
        real_home = Path(pwd.getpwuid(os.getuid()).pw_dir)
        alt = real_home / rel
        if alt.parent.exists():
            return alt
    except Exception:
        pass
    return cand


def _osa(s: str) -> str:
    return s.replace("\\", "\\\\").replace('"', '\\"')


def _convert_mac(docs, out_dir, progress):
    sandbox = _mac_sandbox()
    if not sandbox.parent.exists():
        raise UserError("Не найден Microsoft Word. Установите Word, без него PDF не сделать.")
    sandbox.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix="componovator_", dir=sandbox))
    result = {}
    try:
        for i, doc in enumerate(docs):
            progress(i, doc.name)
            src = work / f"in_{i:02d}{doc.suffix.lower()}"
            tmp_pdf = work / f"out_{i:02d}.pdf"
            shutil.copyfile(doc, src)
            script = f'''
                tell application "Microsoft Word"
                    open file name "{_osa(str(src))}"
                    set d to document "{_osa(src.name)}"
                    save as d file name "{_osa(str(tmp_pdf))}" file format format PDF
                    close d saving no
                end tell'''
            r = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
            if r.returncode != 0 or not tmp_pdf.exists():
                raise UserError(f'Word не смог перевести в PDF файл "{doc.name}": {r.stderr.strip()}')
            pdf = out_dir / _pdf_name(i, doc)
            shutil.move(str(tmp_pdf), pdf)
            result[doc] = pdf
    finally:
        shutil.rmtree(work, ignore_errors=True)
    return result


def remove_dir(path: Path | None) -> None:
    if path and os.path.isdir(path):
        shutil.rmtree(path, ignore_errors=True)
