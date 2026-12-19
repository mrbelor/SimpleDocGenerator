"""Вторая таблица и дополнительные поля раздела «Таблица с почты»."""

from pathlib import Path
from subprocess import SubprocessError
from tkinter import filedialog as fd

import customtkinter as ctk
from openpyxl.utils import get_column_letter

from Model.compo.errors import UserError
from Model.post_table import distribute_post, post_column_defaults
from .native_calendar import open_calendar, read_date


class PostPanel(ctk.CTkFrame):
    def __init__(self, app):
        super().__init__(app.gen_container, border_width=1, corner_radius=8)
        self.app = app
        self.controller = app.controller
        self.label, _, _ = app.build_file_row(
            self, "ТАБЛИЦА С ПОЧТЫ (EXCEL)", self.choose, self.clear)
        row = ctk.CTkFrame(self, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=(4, 8))
        self.sheet = app.build_sheet_menu(row, self.select_sheet)
        postal_fields = ctk.CTkFrame(self, fg_color="transparent")
        postal_fields.pack(fill="x", padx=12, pady=(0, 8))
        postal_fields.columnconfigure((0, 1), weight=1, uniform="postal")
        self.post_menus = []
        self.post_column_choices = {}
        for col, title in enumerate(("Дата отправки", "Адрес получателя")):
            ctk.CTkLabel(postal_fields, text=title, font=("Arial", 11), height=18).grid(
                row=0, column=col, padx=(0, 8), sticky="w")
            menu = ctk.CTkOptionMenu(postal_fields, values=["- столбец -"], width=120,
                                     dynamic_resizing=False, state="disabled")
            menu.grid(row=1, column=col, padx=(0, 8), sticky="ew")
            self.post_menus.append(menu)

        # Поля главной таблицы остаются внутри общей карточки данных.
        self.uk_title = ctk.CTkLabel(app.fields, text="Адрес УК:", font=("Arial", 11))
        self.dates = ctk.CTkFrame(app.data_card, fg_color="transparent")
        self.uk_menu = ctk.CTkOptionMenu(
            app.fields, width=126, dynamic_resizing=False, values=["- столбец -"],
            state="disabled", text_color=("black", "white"))
        self.packet_dates = {}
        self.calendar_process = None
        self.calendar_check = None
        self.bind("<Destroy>", self.close_calendar)
        app.bind("<ButtonPress-1>", self.dismiss_calendar_on_click, add="+")
        self.date_buttons = {}
        for col, (key, title) in enumerate((("1", "Дата отправки 1"),
                                           ("2", "Дата отправки 2 и УК"),
                                           ("3", "Дата отправки 3"))):
            ctk.CTkLabel(self.dates, text=title, font=("Arial", 11), height=18).grid(
                row=0, column=col, padx=(4, 12), sticky="w")
            button = ctk.CTkButton(self.dates, text="Выбрать дату ▾", width=120, height=23,
                                   font=("Arial", 12),
                                   command=lambda k=key: self.select_date(k))
            button.grid(row=1, column=col, padx=(4, 12), sticky="w")
            self.date_buttons[key] = button

        self.shared_fields = ((app.sheet_title, app.sheet_menu),
                              (app.account_title, app.account_menu),
                              (app.addr_col_title, app.col_menu))

    def show(self):
        self.app.addr_col_title.configure(text="Адрес:")
        self.app.account_title.configure(text="Лицевой счёт:")
        self.app.fields.columnconfigure((1, 3), weight=1, uniform="field")
        fields = (*self.shared_fields, (self.uk_title, self.uk_menu))
        for index, (label, menu) in enumerate(fields):
            row, col = divmod(index, 2)
            label.grid(row=row, column=2 * col, columnspan=1, sticky="w",
                       padx=(12 * col, 5), pady=(4, 0))
            menu.grid(row=row, column=2 * col + 1, columnspan=1, sticky="ew", padx=0, pady=(4, 0))
        self.dates.pack(fill="x", padx=8, pady=(0, 8))
        self.grid(row=1, column=0, sticky="nsew", padx=20, pady=(10, 0))

    def hide(self):
        self.close_calendar()
        self.uk_title.grid_forget()
        self.uk_menu.grid_forget()
        self.dates.pack_forget()
        self.grid_remove()

    def select_date(self, key):
        if self.app.is_busy():
            return
        self.close_calendar()
        button = self.date_buttons[key]
        current = self.packet_dates.get(key)
        self.after_idle(self.open_calendar, key, button, current)

    def open_calendar(self, key, button, current):
        try:
            self.calendar_process = open_calendar(button, current)
        except (ImportError, OSError):
            self.app.show_modal_error("Ошибка", "Не удалось открыть системный календарь.")
            return
        self.poll_calendar(key)

    def poll_calendar(self, key):
        self.calendar_check = None
        process = self.calendar_process
        if process.poll() is None:
            self.calendar_check = self.after(40, self.poll_calendar, key)
            return
        self.calendar_process = None
        try:
            chosen = read_date(process, self.packet_dates.get(key))
        except (OSError, SubprocessError, ValueError):
            self.app.show_modal_error("Ошибка", "Не удалось открыть системный календарь.")
            return
        self.set_date(key, chosen)

    def set_date(self, key, chosen):
        if chosen is None:
            self.packet_dates.pop(key, None)
        else:
            self.packet_dates[key] = chosen
        self.date_buttons[key].configure(text=chosen.strftime("%d.%m.%Y ▾") if chosen else "Выбрать дату ▾")

    def dismiss_calendar_on_click(self, event):
        if self.calendar_process is not None and self.calendar_process.poll() is None:
            self.close_calendar()

    def close_calendar(self, event=None):
        if self.calendar_check is not None:
            self.after_cancel(self.calendar_check)
            self.calendar_check = None
        if self.calendar_process is not None:
            if self.calendar_process.poll() is None:
                self.calendar_process.terminate()
            self.calendar_process = None

    def refresh_columns(self, cols, reset=False):
        names = {c.casefold().replace("ё", "е").replace("_", " "): c for c in cols}
        if not self.controller.address_column:
            self.controller.address_column = names.get("адрес") or names.get("адрес объекта")
        choice = self.uk_menu.get()
        if reset or (choice != "- столбец -" and choice not in cols):
            choice = names.get("адрес ук") or "- столбец -"
        self.uk_menu.configure(values=["- столбец -", *cols], state="normal" if cols else "disabled")
        self.uk_menu.set(choice)

    def choose(self):
        path = fd.askopenfilename(initialdir=self.controller.get_last_data_folder(),
                                  filetypes=[("Excel", "*.xlsx *.xls")])
        if path:
            self.app.process_data_file(path, postal=True)

    def loaded(self, msg):
        sheets = list(self.controller.post_sheets)
        self.sheet.configure(values=sheets, state="normal" if len(sheets) > 1 else "disabled")
        self.sheet.set(sheets[0])
        self.refresh_post_columns(sheets[0])
        self.app.flash_file_label(self.label, msg)

    def refresh_post_columns(self, sheet):
        rows = self.controller.post_sheets.get(sheet) or []
        header = rows[0] if rows else []
        names = [str(value).strip() for value in header]
        # При одинаковых заголовках буква столбца различает варианты.
        labels = [name if name and names.count(name) == 1
                  else f"{get_column_letter(index + 1)} | {name or 'Без заголовка'}"
                  for index, name in enumerate(names)]
        if len(set(labels)) != len(labels):
            labels = [f"{get_column_letter(index + 1)} | {name}"
                      for index, name in enumerate(names)]
        self.post_column_choices = dict(zip(labels, range(len(labels))))
        for menu, index in zip(self.post_menus, post_column_defaults(header)):
            menu.configure(values=["- столбец -", *labels], state="normal" if labels else "disabled")
            menu.set(labels[index] if index is not None else "- столбец -")

    def select_sheet(self, sheet):
        self.refresh_post_columns(sheet)
        self.app.flash_file_label(self.label, self.controller.post_label(sheet))
        self.app.show_status("")

    def clear(self):
        self.controller.clear_post()
        self.sheet.configure(values=["- лист -"], state="disabled")
        self.sheet.set("- лист -")
        self.refresh_post_columns(None)
        self.app.reset_file_label(self.label)
        self.app.show_status("")

    def run(self):
        if self.app.is_busy():
            return
        self.close_calendar()
        source = self.controller.source
        sheet = self.app.sheet_menu.get()
        rows = self.controller.post_sheets.get(self.sheet.get())
        try:
            if source is None or rows is None:
                raise UserError("Выберите главную таблицу и таблицу с почты.")
            names = {str(c): c for c in source.sheets[sheet].columns}
            choices = dict(uk=self.uk_menu.get(), address=self.controller.address_column,
                           account=self.controller.account_column)
            cols = {k: names[v] for k, v in choices.items() if v in names}
            if not {"address", "account"} <= cols.keys() or not self.packet_dates:
                raise UserError("Выберите адрес, лицевой счёт и хотя бы одну дату отправки.")
            postal_columns = tuple(self.post_column_choices.get(menu.get()) for menu in self.post_menus)
            if None in postal_columns or len(set(postal_columns)) != 2:
                raise UserError("В таблице с почты выберите разные столбцы для даты и адреса получателя.")
        except UserError as exc:
            self.app.show_status("Проверка не пройдена.", "red")
            self.app.show_modal_error("Ошибка проверки", str(exc))
            return

        chosen = fd.askdirectory(title="Выберите папку с готовым отчётом",
                                 initialdir=self.controller.get_report_folder(), mustexist=True)
        if not chosen:
            self.app.show_status("")
            return
        self.controller.remember_report_folder(chosen)
        dates = self.packet_dates.copy()
        self.app._cancel_reset_job()
        self.app._set_busy(True)
        self.app.show_status("Ищу отправления...")
        self.app._run_generation_worker(
            self.app.gen_btn, "Разложить по папкам...", "Таблица с почты",
            lambda progress, confirm: distribute_post(
                source.records(sheet), cols, rows, Path(chosen),
                self.controller.config.address_config_file, progress, confirm, dates=dates,
                postal_columns=postal_columns),
            self.done)

    def done(self, button, text, count):
        self.app._set_busy(False)
        if count is None:
            button.configure(text=text, image=None)
            self.app.show_status("Остановлено пользователем.")
        else:
            self.app._flash_button_checkmark(button, text)
            self.app.show_status(f"Готово. Сохранено файлов: {count}.", "green")
