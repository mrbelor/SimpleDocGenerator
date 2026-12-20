"""Контроллер: связывает главное окно с Model (единый проход и классический режим) и ConfigManager."""

from __future__ import annotations

import os
import sys
import time
import traceback
from uuid import uuid4
from pathlib import Path

from constants import APP_NAME, PACKETS, SHEET_ALL
from Model import generate_documents, open_source
from Model.compo.errors import UserError
from Model.post_table import read_post
from Model.pipeline import (
    CheckResult,
    FolderBuildResult,
    TemplateSpec,
    existing_folder_targets,
    output_stems,
    preflight_check,
    prepare_data_and_addresses,
    run_folder_pipeline,
)

from .config_manager import ConfigManager


def _print_exc() -> None:
    try:
        traceback.print_exc()
    except Exception:
        pass


class MainController:
    """Основной контроллер приложения."""

    def __init__(self) -> None:
        self.config = ConfigManager()
        self.name = APP_NAME

        self.post_sheets = {}
        self.post_path = None
        self.source = None  # Model.Source | None
        self.source_sheet: str | None = None  # None -> «Все листы» (только при split_folders=False)
        self.address_column: str | None = None
        self.account_column: str | None = None
        self.trim_novosibirsk: bool = False
        self.trim_3rd_comma: bool = False     # при запуске всегда выключено
        self.split_folders: bool = True       # тумблер «Раскладывать по папкам» (по умолчанию вкл)

        self.active_templates: list[dict] = self._load_saved_active_templates()

    # ------------------------------------------------------------------
    # Состояние списка активных шаблонов и пакетов
    # ------------------------------------------------------------------

    def _load_saved_active_templates(self) -> list[dict]:
        raw = self.config.config.get("active_templates", [])
        if not isinstance(raw, list):
            return []
        available = set(self.config.get_templates())
        loaded: list[dict] = []
        for entry in raw:
            if not isinstance(entry, dict):
                continue
            name = entry.get("name")
            pkt = entry.get("packet")
            if isinstance(name, str) and name in available:
                loaded.append({"id": uuid4().hex, "name": name, "packet": pkt if pkt in PACKETS else None})
        return loaded

    def _save_active_templates(self) -> None:
        self.config.config["active_templates"] = [
            {"name": item["name"], "packet": item["packet"]} for item in self.active_templates
        ]
        self.config.save()

    def get_saved_templates(self) -> list[str]:
        """Все шаблоны во внутренней папке templates/."""
        return self.config.get_templates()

    def sync_active_with_disk(self) -> bool:
        """Убирает из активного списка шаблоны, если пользователь удалил их файлы из папки шаблонов."""
        available = set(self.config.get_templates())
        before = len(self.active_templates)
        self.active_templates = [it for it in self.active_templates if it["name"] in available]
        if len(self.active_templates) != before:
            self._save_active_templates()
            return True
        return False

    def add_active_from_saved(self, name: str) -> tuple[bool, str]:
        """Добавляет уже сохранённый в templates/ шаблон в текущий список запуска."""
        if not (self.config.templates_dir / name).is_file():
            return False, f'Файл шаблона не найден: "{name}"'
        self.active_templates.append({"id": uuid4().hex, "name": name, "packet": None})
        self._save_active_templates()
        return True, name

    def import_and_add_template(self, path: str) -> tuple[bool, str, bool]:
        """Копирует файл с диска в templates/ и добавляет отдельную строку в список запуска.

        Возвращает (успех, имя_или_ошибка, добавлена_новая_строка).
        """
        p = Path(path)
        if p.suffix.lower() == ".doc":
            return (
                False,
                f'Старый формат .doc (Word 97-2003) не поддерживается: "{p.name}".\n'
                "Пересохраните шаблон в Word как .docx.",
                False,
            )
        success, name = self.config.add_template(path)
        if not success or not name:
            return False, f'Не удалось добавить шаблон: "{p.name}"', False
        self.config.config["last_template_folder"] = str(p.parent)
        self.active_templates.append({"id": uuid4().hex, "name": name, "packet": None})
        self._save_active_templates()
        return True, name, True

    def remove_active_template(self, row_id: str) -> None:
        """Убирает строку из текущего запуска, не удаляя сам файл из папки шаблонов."""
        self.active_templates = [it for it in self.active_templates if it["id"] != row_id]
        self._save_active_templates()

    def set_template_packet(self, row_id: str, packet: str | None) -> None:
        pkt = packet if packet in PACKETS else None
        for it in self.active_templates:
            if it["id"] == row_id:
                it["packet"] = pkt
                break
        self._save_active_templates()

    def set_split_folders(self, enabled: bool) -> None:
        """Переключает режим раскладки по папкам, сохраняя все выбранные пакеты 1/2/3/УК и столбец адреса."""
        self.split_folders = bool(enabled)
        if self.split_folders and self.source is not None and self.source_sheet is None:
            sheets = self.get_sheets()
            if sheets:
                self.source_sheet = sheets[0]

    def get_template_specs(self) -> list[TemplateSpec]:
        return [
            TemplateSpec(
                name=it["name"],
                path=self.config.templates_dir / it["name"],
                packet=it["packet"],
            )
            for it in self.active_templates
        ]

    # ------------------------------------------------------------------
    # Данные (Excel / CSV) и адреса
    # ------------------------------------------------------------------

    def get_sheets(self) -> list[str]:
        return list(self.source.sheets.keys()) if self.source else []

    def effective_sheet(self) -> str | None:
        sheets = self.get_sheets()
        if not sheets:
            return None
        if self.split_folders:
            return self.source_sheet if self.source_sheet in sheets else sheets[0]
        return self.source_sheet if (self.source_sheet in sheets) else None

    def get_columns(self) -> list[str]:
        if self.source is None:
            return []
        sh = self.effective_sheet()
        if sh is None:
            sheets = self.get_sheets()
            sh = sheets[0] if sheets else None
        if not sh or sh not in self.source.sheets:
            return []
        return [str(c) for c in self.source.sheets[sh].columns]

    def load_source(self, file_path: str) -> tuple[bool, str]:
        """Читает Excel/CSV один раз, дальше листы и столбцы переключаются из памяти."""
        try:
            src = open_source(file_path)
            sheets = list(src.sheets.keys())
            if not sheets:
                return False, "В файле нет видимых листов."
            self.source = src
            self.source_sheet = sheets[0]
            cols = self.get_columns()
            if self.address_column not in cols:
                self.address_column = None
            self._sync_account_column(cols)
            self.config.config["last_data_folder"] = os.path.dirname(file_path)
            self.config.save()
            return True, self.get_source_label()
        except Exception as e:
            _print_exc()
            return False, f"Ошибка чтения файла: {e}"

    def load_post(self, path: str) -> tuple[bool, str]:
        try:
            self.post_sheets = read_post(path)
            self.post_path = Path(path)
            return True, self.post_label(next(iter(self.post_sheets)))
        except Exception as exc:
            return False, f"Ошибка чтения файла: {exc}"

    def post_label(self, sheet):
        count = max(0, len(self.post_sheets[sheet]) - 1)
        suffix = f" -> {sheet}" if len(self.post_sheets) > 1 else ""
        return f"{self.post_path.name}{suffix}  ({count} строк)"

    def clear_post(self):
        self.post_sheets = {}
        self.post_path = None

    def get_report_folder(self):
        folder = self.config.config.get("last_report_folder")
        return self._nearest_existing_dir(folder) if folder else self.get_last_output_folder()

    def remember_report_folder(self, folder):
        self.config.config["last_report_folder"] = str(folder)
        self.config.save()

    def clear_source(self) -> None:
        self.source = None
        self.source_sheet = None
        self.address_column = None
        self.account_column = None

    def select_sheet(self, choice: str) -> str:
        if choice == SHEET_ALL and not self.split_folders:
            self.source_sheet = None
        else:
            self.source_sheet = choice
        cols = self.get_columns()
        if self.address_column not in cols:
            self.address_column = None
        self._sync_account_column(cols)
        return self.get_source_label()

    def get_source_label(self, *, single_sheet=False) -> str:
        if self.source is None:
            return "файл не выбран"
        sh = self.effective_sheet()
        if single_sheet and sh is None:
            sh = self.get_sheets()[0]
        rows_cnt = len(self.source.sheets[sh]) if sh is not None else sum(map(len, self.source.sheets.values()))
        if sh is None or len(self.get_sheets()) <= 1:
            return f"{self.source.path.name}  ({rows_cnt} строк)"
        return f"{self.source.path.name} -> {sh}  ({rows_cnt} строк)"

    def _sync_account_column(self, columns: list[str]) -> None:
        if self.account_column not in columns:
            names = {"лс", "лицевой_счет", "лицевой счет", "лицевой счёт", "лицевой счет абонента"}
            self.account_column = next((c for c in columns if c.casefold() in names), None)

    def select_account_column(self, column: str | None) -> tuple[bool, str]:
        self.account_column = column
        return self.validate_current_addresses()

    def select_address_column(self, column: str | None) -> tuple[bool, str]:
        self.address_column = column
        return self.validate_current_addresses()

    def set_trim_3rd_comma(self, enabled: bool) -> tuple[bool, str]:
        self.trim_3rd_comma = bool(enabled)
        if self.source and self.address_column and self.split_folders:
            return self.validate_current_addresses()
        return True, ""

    def set_trim_novosibirsk(self, enabled: bool) -> tuple[bool, str]:
        self.trim_novosibirsk = bool(enabled)
        return self.validate_current_addresses()

    def validate_current_addresses(self) -> tuple[bool, str]:
        if not self.source or not self.address_column or not self.split_folders:
            return True, ""
        try:
            _, table_rows = prepare_data_and_addresses(
                source=self.source,
                sheet=self.effective_sheet(),
                split_folders=True,
                address_column=self.address_column,
                account_column=self.account_column,
                trim_3rd_comma=self.trim_3rd_comma,
                trim_novosibirsk=self.trim_novosibirsk,
            )
            return True, f"Адресов в таблице: {len(table_rows)}"
        except UserError as e:
            return False, str(e)

    # ------------------------------------------------------------------
    # Предпроверка и выполнение (оба режима)
    # ------------------------------------------------------------------

    def run_preflight(self) -> CheckResult:
        self.sync_active_with_disk()
        return preflight_check(
            source=self.source,
            sheet=self.effective_sheet(),
            templates=self.get_template_specs(),
            split_folders=self.split_folders,
            address_column=self.address_column,
            account_column=self.account_column,
            trim_3rd_comma=self.trim_3rd_comma,
            trim_novosibirsk=self.trim_novosibirsk,
            config_path=str(self.config.address_config_file),
        )

    def get_existing_targets(self, output_dir: Path, check_result: CheckResult) -> list[Path]:
        return existing_folder_targets(
            output_dir=output_dir,
            table_rows=check_result.table_rows,
            templates=self.get_template_specs(),
            trim_3rd_comma=self.trim_3rd_comma,
            trim_novosibirsk=self.trim_novosibirsk,
        )

    def execute_folder_pipeline(
        self,
        check_result: CheckResult,
        output_dir: Path,
        progress=lambda done, total, text: None,
        confirm_warnings=None,
    ) -> FolderBuildResult | None:
        return run_folder_pipeline(
            data=check_result.data,
            table_rows=check_result.table_rows,
            templates=self.get_template_specs(),
            output_dir=output_dir,
            trim_3rd_comma=self.trim_3rd_comma,
            trim_novosibirsk=self.trim_novosibirsk,
            config_path=str(self.config.address_config_file),
            progress=progress,
            confirm_warnings=confirm_warnings,
        )

    def execute_plain_files(
        self,
        check_result: CheckResult,
        custom_file_path: str | None = None,
        custom_dir_path: str | None = None,
        progress=lambda done, total, text: None,
    ) -> list[Path]:
        """Старый режим без раскладки по папкам (1 шаблон или несколько шаблонов)."""
        specs = self.get_template_specs()
        addr_cfg = str(self.config.address_config_file)
        saved_paths: list[Path] = []

        if len(specs) == 1:
            tpl = specs[0]
            out_path = self._resolve_single_output_path(tpl.name, custom_file_path)
            self._persist_single_output_meta(tpl.name, out_path, custom_file_path)
            tot = max(1, len(check_result.data))
            res = generate_documents(
                check_result.data,
                str(tpl.path),
                out_path,
                config_path=addr_cfg,
                progress=lambda d, t: progress(d, t, f"Формирую {Path(out_path).name}: {d}/{t}"),
            )
            progress(tot, tot, "Готово")
            saved_paths.append(Path(res))
            return saved_paths

        target_dir = Path(custom_dir_path) if custom_dir_path else Path(self.get_last_output_folder())
        target_dir.mkdir(parents=True, exist_ok=True)
        self.remember_output_folder(target_dir)

        src_stem = self.source.path.stem if self.source else "Результат"
        total_steps = max(1, len(specs) * max(1, len(check_result.data)))
        row_cnt = max(1, len(check_result.data))

        stems = output_stems(specs)
        for i, tpl in enumerate(specs):
            ext = tpl.path.suffix.lower()
            out_ext = ext if ext in (".xls", ".xlsx") else ".docx"
            base = f"{src_stem}_{stems[i]}"
            candidate = target_dir / f"{base}{out_ext}"
            if custom_dir_path is None and candidate.exists():
                candidate = target_dir / f"{base}_{int(time.time())}{out_ext}"

            base_step = i * row_cnt
            res = generate_documents(
                check_result.data,
                str(tpl.path),
                str(candidate),
                config_path=addr_cfg,
                progress=lambda d, t, b=base_step, nm=candidate.name: progress(
                    b + d, total_steps, f"Формирую {nm}: {d}/{t}"
                ),
            )
            saved_paths.append(Path(res))

        progress(total_steps, total_steps, "Готово")
        return saved_paths

    # ------------------------------------------------------------------
    # Память папок и имён файлов
    # ------------------------------------------------------------------

    def remember_output_folder(self, folder: str | Path) -> None:
        self.config.config["last_output_folder"] = str(Path(folder))
        self.config.save()

    def get_suggested_filename(self, template_name: str) -> str:
        saved = self.config.config.get("template_names", {})
        if template_name in saved:
            return saved[template_name]
        base = os.path.splitext(template_name)[0]
        return f"Результат_{base}"

    def get_output_name(self) -> str | None:
        """Имя для подписи под зелёной кнопкой «Сформировать» в режиме без папок."""
        if self.source is None:
            return None
        stem = self.source.path.stem
        cnt = len(self.active_templates)
        if cnt <= 1:
            return f"{stem}_результат"
        return f"{stem}_<шаблон> ({cnt} шт.)"

    def _resolve_single_output_path(self, template_name: str, custom_path: str | None) -> str:
        if custom_path:
            return custom_path
        save_dir = Path(self.get_last_output_folder())
        save_dir.mkdir(parents=True, exist_ok=True)
        base_name = f"{self.source.path.stem}_результат"
        tmpl_suffix = Path(template_name).suffix.lower()
        out_suffix = tmpl_suffix if tmpl_suffix in (".xls", ".xlsx") else ".docx"
        candidate = save_dir / f"{base_name}{out_suffix}"
        if candidate.exists():
            candidate = save_dir / f"{base_name}_{int(time.time())}{out_suffix}"
        return str(candidate)

    def _persist_single_output_meta(self, template_name: str, output_path: str, custom_path: str | None) -> None:
        self.config.config["last_output_folder"] = os.path.dirname(output_path)
        if custom_path:
            base_name = os.path.splitext(os.path.basename(custom_path))[0]
            self.config.config.setdefault("template_names", {})[template_name] = base_name
        self.config.save()

    # ------------------------------------------------------------------
    # UI-хелперы
    # ------------------------------------------------------------------

    def open_templates_folder(self) -> None:
        path = str(self.config.templates_dir)
        if sys.platform == "win32":
            os.startfile(path)
        elif sys.platform == "darwin":
            os.system(f'open "{path}"')
        else:
            os.system(f'xdg-open "{path}"')

    def set_appearance_mode(self, mode: str) -> None:
        self.config.config["appearance_mode"] = mode.lower()
        self.config.save()

    def get_last_data_folder(self) -> str:
        folder = self.config.config.get("last_data_folder", str(Path.home()))
        return self._nearest_existing_dir(folder)

    def get_last_template_folder(self) -> str:
        folder = self.config.config.get("last_template_folder", str(Path.home()))
        return self._nearest_existing_dir(folder)

    def get_last_output_folder(self) -> str:
        folder = self.config.config.get("last_output_folder", str(Path.home() / "Downloads"))
        return self._nearest_existing_dir(folder)

    @staticmethod
    def _nearest_existing_dir(folder: str) -> str:
        if not folder:
            return str(Path.home())
        p = Path(folder)
        while not p.is_dir() and p != p.parent:
            p = p.parent
        return str(p) if p.is_dir() else str(Path.home())

    def get_save_folder_name(self) -> str:
        folder = self.config.config.get("last_output_folder", "")
        if not folder:
            return "Не выбрана"
        abs_path = os.path.abspath(folder)
        name = os.path.basename(abs_path)
        return name if name else abs_path
