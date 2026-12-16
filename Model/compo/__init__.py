"""Модуль компоновки и раскладки сгенерированных писем Word по папкам PDF."""

from .composer import LOST_DIR, Job, Placement, Report, build, check, existing_folders, validate
from .errors import UserError
from .folders import check_folder_names, folder_name, trim_after_third_comma
from .table import Table, TableRow
from .word_pdf import remove_dir

__all__ = [
    "LOST_DIR",
    "Job",
    "Placement",
    "Report",
    "Table",
    "TableRow",
    "UserError",
    "build",
    "check",
    "check_folder_names",
    "existing_folders",
    "folder_name",
    "remove_dir",
    "trim_after_third_comma",
    "validate",
]
