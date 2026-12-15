"""Модуль компоновки и раскладки сгенерированных писем Word по папкам PDF."""

from .composer import LOST_DIR, Job, Placement, Report, build, check, existing_folders, validate
from .errors import UserError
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
    "existing_folders",
    "remove_dir",
    "validate",
]
