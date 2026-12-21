# this file is fully vibecoded

from __future__ import annotations

import os
from pathlib import Path
import queue
import re
import sys
import threading
import traceback

import customtkinter as ctk
from PIL import Image
from tkinter import filedialog as fd, messagebox
from tkinterdnd2 import DND_FILES, REFUSE_DROP, TkinterDnD

from Controller.main_controller import MainController
from .post_panel import PostPanel
from constants import (
    MODE_GEN,
    MODE_POST,
    PACKETS,
    SHEET_ALL,
    VERSION,
)

_DATA_EXTENSIONS = {".xls", ".xlsx", ".csv"}
_TEMPLATE_EXTENSIONS = {".docx", ".xls", ".xlsx"}

PH_FILE = "файл не выбран - перетащите сюда или выберите кнопкой справа"
PH_SHEET = "- лист -"
PH_COL = "- столбец -"
NO_ACCOUNT_COL = "Без лицевого счёта"
PH_SAVED_TPL = "Выбрать сохранённый..."

WIN_SIZE = (660, 620)
WIN_MIN_SIZE = (620, 560)

GRAY_BTN = dict(fg_color=("gray75", "gray28"), hover_color=("gray65", "gray38"))
RED_BTN = dict(fg_color="#c0392b", hover_color="#e74c3c")
GREEN_BTN = dict(fg_color="#27ae60", hover_color="#2ecc71")
BLUE_BTN = dict(fg_color="#2980b9", hover_color="#3498db")
YELLOW_BTN = dict(fg_color="#f39c12", hover_color="#f5b041")

COLORS = {
    "red": "#e74c3c",
    "green": "#2ecc71",
    "orange": "#f39c12",
    "gray": ("gray45", "gray60"),
}


def _print_exc() -> None:
    try:
        traceback.print_exc()
    except Exception:
        pass


def parse_drop(data: str) -> list[str]:
    """Разбирает пути из события drag&drop: '{путь с пробелами} путь2'."""
    return [a or b for a, b in re.findall(r"\{([^}]*)\}|(\S+)", data)]


class TemplateRow(ctk.CTkFrame):
    """Строка активного шаблона: имя, переключатель пакета [1][2][3][УК] (или бейдж Excel) и удаление из списка."""

    def __init__(
        self,
        parent,
        name: str,
        packet: str | None,
        packets_visible: bool,
        icon_trash,
        on_packet,
        on_remove,
        row_id: str,
        **kw,
    ):
        super().__init__(parent, fg_color=("gray86", "gray22"), corner_radius=6, **kw)
        self.row_id = row_id
        self.tpl_name = name
        self.is_excel = Path(name).suffix.lower() in (".xls", ".xlsx")
        self._selected_packet: str | None = packet if packet in PACKETS else None
        self._on_packet = on_packet

        ctk.CTkLabel(self, text=name, anchor="w", font=("Arial", 12)).pack(
            side="left", fill="x", expand=True, padx=(10, 6), pady=5
        )
        self.del_btn = ctk.CTkButton(
            self,
            text="",
            image=icon_trash,
            width=30,
            height=28,
            command=lambda: on_remove(self.row_id),
            **RED_BTN,
        )
        self.del_btn.pack(side="right", padx=(6, 8), pady=5)

        if self.is_excel:
            self.packet_widget = None
        else:
            self.packet_widget = ctk.CTkSegmentedButton(
                self,
                values=list(PACKETS),
                width=172,
                font=("Arial", 11, "bold"),
                command=self._handle_packet_click,
            )
            if self._selected_packet:
                self.packet_widget.set(self._selected_packet)

        self.set_packets_visible(packets_visible)

    def _handle_packet_click(self, value: str) -> None:
        self._selected_packet = value
        self._on_packet(self.row_id, value)

    def set_packets_visible(self, visible: bool) -> None:
        """Прячет или возвращает кнопки 1/2/3/УК без потери выбранного значения."""
        if self.packet_widget is None:
            return
        if visible:
            self.packet_widget.pack(side="right", pady=5)
            if self._selected_packet:
                self.packet_widget.set(self._selected_packet)
        else:
            self.packet_widget.pack_forget()


class App(ctk.CTk, TkinterDnD.DnDWrapper):
    """Основное окно приложения SimpleDocGenerator («Генератор» и «Таблица с почты»)."""

    def __init__(self) -> None:
        super().__init__()
        self.TkdndVersion = TkinterDnD._require(self)

        self.controller = MainController()
        self._mode = MODE_GEN
        self._busy = False
        self._task: threading.Thread | None = None
        self._task_text = ""
        self._reset_vis_job = None
        self._locked_states: dict = {}
        self._ui_queue: queue.SimpleQueue = queue.SimpleQueue()
        self.tpl_rows: list[TemplateRow] = []

        appearance = self.controller.config.config.get("appearance_mode", "dark")
        ctk.set_appearance_mode(appearance)
        ctk.set_default_color_theme("blue")

        self.title(self.controller.name)
        self._icon_path = self.controller.config.resource_path(os.path.join("exe_belly", "app_icon.ico"))
        self._set_icon(self)

        self._init_icons()
        self._setup_ui()
        self._setup_overlay()
        self._setup_error_popup()

        self.minsize(*WIN_MIN_SIZE)
        self._place(*WIN_SIZE)

        self.drop_target_register(DND_FILES)
        self.dnd_bind("<<DropEnter>>", self._on_drag_enter)
        self.dnd_bind("<<DropLeave>>", self._on_drag_leave)
        self.dnd_bind("<<Drop>>", self._on_drop)

        self.bind_all("<Button-1>", self.hide_error_popup)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._poll_ui_queue()

    # ------------------------------------------------------------------
    # Очередь главного потока Tk
    # ------------------------------------------------------------------

    def after_ui(self, fn) -> None:
        self._ui_queue.put(fn)

    def _poll_ui_queue(self) -> None:
        if not self.winfo_exists():
            return
        while not self._ui_queue.empty():
            try:
                fn = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            fn()
        self.after(40, self._poll_ui_queue)

    # ------------------------------------------------------------------
    # Иконки и геометрия окна (с учётом DPI на Windows)
    # ------------------------------------------------------------------

    def _set_icon(self, win) -> None:
        if self._icon_path.exists():
            try:
                win.iconbitmap(str(self._icon_path))
            except Exception:
                pass

    def _init_icons(self) -> None:
        def load(name: str, size=(20, 20)) -> ctk.CTkImage:
            path = self.controller.config.resource_path(os.path.join("exe_belly", "icons", f"{name}.png"))
            img = Image.open(path)
            return ctk.CTkImage(light_image=img, dark_image=img, size=size)

        self.icon_sun = load("sun")
        self.icon_moon = load("moon")
        self.icon_folder = load("folder", (18, 18))
        self.icon_trash = load("trash", (16, 16))
        self.icon_loading = load("loading")
        self.icon_check = load("check")

        logo_path = self.controller.config.resource_path(os.path.join("exe_belly", "logo.png"))
        logo_img = Image.open(logo_path)
        self.icon_logo = ctk.CTkImage(light_image=logo_img, dark_image=logo_img, size=(36, 36))

    def _work_area(self) -> tuple[int, int, int, int]:
        if sys.platform == "win32":
            try:
                import ctypes
                from ctypes import wintypes
                r = wintypes.RECT()
                ctypes.windll.user32.SystemParametersInfoW(0x30, 0, ctypes.byref(r), 0)
                return r.left, r.top, r.right - r.left, r.bottom - r.top
            except Exception:
                pass
        return 0, 0, self.winfo_screenwidth(), self.winfo_screenheight() - 60

    def _place(self, width: int, height: int) -> None:
        scale = ctk.ScalingTracker.get_window_scaling(self)
        left, top, area_w, area_h = self._work_area()
        title = round(40 * scale)
        height = min(height, int((area_h - title) / scale))
        w, h = round(width * scale), round(height * scale)
        x = left + max(0, (area_w - w) // 2)
        y = top + max(0, (area_h - h - title) // 2)
        self.geometry(f"{width}x{height}+{x}+{y}")

    # ------------------------------------------------------------------
    # Построение UI
    # ------------------------------------------------------------------

    def _setup_ui(self) -> None:
        self._build_header()
        self._build_mode_switcher()

        # Общая сетка. При переключении карточка данных остаётся на месте.
        self.gen_container = ctk.CTkFrame(self, fg_color="transparent")
        self.gen_container.pack(fill="both", expand=True)
        self.gen_container.columnconfigure(0, weight=1)
        self.gen_container.rowconfigure(1, weight=1)

        self._build_data_card(self.gen_container)
        self._build_templates_card(self.gen_container)
        self._build_action_area(self.gen_container)

        self.progress_bar = ctk.CTkProgressBar(self)
        self.status_label = ctk.CTkLabel(
            self.gen_container, text="", font=("Arial", 12), wraplength=610
        )
        self.status_label.grid(row=3, column=0, sticky="ew", pady=(0, 8))

        self.post_container = PostPanel(self)

        self._rebuild_template_rows()
        self._apply_split_folders_ui()
        self.update_save_info()

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=20, pady=(10, 0))

        ctk.CTkLabel(header, image=self.icon_logo, text="").pack(side="left", padx=(0, 8))
        ctk.CTkLabel(header, text="SimpleDocGenerator", font=("Arial", 15, "bold")).pack(side="left")
        ctk.CTkLabel(header, text=VERSION, font=("Arial", 10), text_color="gray").pack(
            side="left", padx=(6, 0), pady=(4, 0)
        )

        mode = self.controller.config.config.get("appearance_mode", "dark")
        self.theme_btn = ctk.CTkButton(
            header,
            text="",
            image=self.icon_sun if mode == "dark" else self.icon_moon,
            width=40,
            height=40,
            fg_color=("gray70", "gray30"),
            hover_color=("gray60", "gray40"),
            text_color=("black", "white"),
            command=self.toggle_theme,
        )
        self.theme_btn.pack(side="right")

    def _build_mode_switcher(self) -> None:
        self.mode_switch = ctk.CTkSegmentedButton(
            self,
            values=[MODE_GEN, MODE_POST],
            height=30,
            font=("Arial", 13, "bold"),
            command=self._on_mode_change,
        )
        self.mode_switch.set(MODE_GEN)
        self.mode_switch.pack(fill="x", padx=20, pady=(8, 0))

    def build_file_row(self, card, title, pick, clear):
        ctk.CTkLabel(card, text=title, font=("Arial", 13, "bold")).pack(
            anchor="w", padx=12, pady=(9, 3))
        row = ctk.CTkFrame(card, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=2)
        row.columnconfigure(0, weight=1)
        label = ctk.CTkLabel(row, text=PH_FILE, text_color="gray", anchor="w", width=1)
        label.grid(row=0, column=0, sticky="ew")
        pick_btn = ctk.CTkButton(row, text="", image=self.icon_folder, width=36, height=30,
                                 command=pick, **GRAY_BTN)
        pick_btn.grid(row=0, column=1, padx=(6, 3))
        clear_btn = ctk.CTkButton(row, text="", image=self.icon_trash, width=36, height=30,
                                  command=clear, **RED_BTN)
        clear_btn.grid(row=0, column=2)
        return label, pick_btn, clear_btn

    @staticmethod
    def build_sheet_menu(row, command):
        ctk.CTkLabel(row, text="Лист:", font=("Arial", 11)).pack(side="left", padx=(0, 4))
        menu = ctk.CTkOptionMenu(row, values=[PH_SHEET], width=132, dynamic_resizing=False,
                                 text_color=("black", "white"), command=command, state="disabled")
        menu.pack(side="left", padx=(0, 14))
        return menu

    def _build_data_card(self, parent) -> None:
        self.data_card = ctk.CTkFrame(parent, border_width=1, corner_radius=8)
        self.data_card.grid(row=0, column=0, sticky="ew", padx=20, pady=(10, 0))
        self.data_path_label, self.pick_data_btn, self.clear_data_btn = self.build_file_row(
            self.data_card, "ДАННЫЕ (EXCEL / CSV)", self.select_data_file, self.clear_data_file)
        self.fields = ctk.CTkFrame(self.data_card, fg_color="transparent")
        self.fields.pack(fill="x", padx=12, pady=(0, 8))
        self.sheet_title = ctk.CTkLabel(self.fields, text="Лист:", font=("Arial", 11))
        self.addr_col_title = ctk.CTkLabel(self.fields, font=("Arial", 11))
        self.account_title = ctk.CTkLabel(self.fields, font=("Arial", 11))
        self.col_var = ctk.StringVar(value=PH_COL)
        self.account_var = ctk.StringVar(value=PH_COL)
        style = dict(dynamic_resizing=False, text_color=("black", "white"), state="disabled")
        self.sheet_menu = ctk.CTkOptionMenu(self.fields, width=132, values=[PH_SHEET],
                                            command=self.on_sheet_change, **style)
        self.col_menu = ctk.CTkOptionMenu(self.fields, variable=self.col_var, width=176,
                                          values=[PH_COL], command=self.on_address_column_change, **style)
        self.account_menu = ctk.CTkOptionMenu(self.fields, variable=self.account_var, width=176,
                                              values=[PH_COL], command=self.on_account_column_change, **style)
        self._show_generator_fields()

    def _show_generator_fields(self):
        self.fields.columnconfigure((1, 3), weight=0, uniform="")
        self.addr_col_title.configure(text="Столбец с адресом:")
        self.account_title.configure(text="Столбец с лицевым счётом:")
        self.sheet_title.grid(row=0, column=0, sticky="w", padx=(0, 4), pady=(4, 0))
        self.sheet_menu.grid(row=0, column=1, columnspan=2, sticky="w", padx=(0, 14), pady=(4, 0))
        self.addr_col_title.grid(row=0, column=3, sticky="w", padx=(0, 4), pady=(4, 0))
        self.col_menu.grid(row=0, column=4, sticky="w", pady=(4, 0))
        self.account_title.grid(row=1, column=0, columnspan=2, sticky="w", padx=(0, 4), pady=(6, 0))
        self.account_menu.grid(row=1, column=2, columnspan=3, sticky="w", pady=(6, 0))

    def _build_templates_card(self, parent) -> None:
        self.tpl_card = ctk.CTkFrame(parent, border_width=1, corner_radius=8)
        self.tpl_card.grid(row=1, column=0, sticky="nsew", padx=20, pady=(10, 0))

        # Верхняя строка шапки (3В): ШАБЛОНЫ слева, тумблер «Раскладывать по папкам» справа
        th = ctk.CTkFrame(self.tpl_card, fg_color="transparent")
        th.pack(fill="x", padx=12, pady=(8, 4))
        ctk.CTkLabel(th, text="ШАБЛОНЫ", font=("Arial", 13, "bold")).pack(side="left")

        self.split_var = ctk.BooleanVar(value=self.controller.split_folders)
        self.split_switch = ctk.CTkSwitch(
            th,
            text="Раскладывать по папкам",
            variable=self.split_var,
            command=self.on_split_folders_toggle,
            font=("Arial", 11),
            switch_width=38,
            switch_height=19,
        )
        self.split_switch.pack(side="right")
        # На macOS Cocoa Tk перерисовка новых виджетов внутри <Button-1> блокируется до <ButtonRelease-1>
        for sub in (self.split_switch, getattr(self.split_switch, "_canvas", None), getattr(self.split_switch, "_text_label", None)):
            if sub is not None:
                sub.bind("<ButtonRelease-1>", lambda _e: self.after(10, self._flush_layout_redraw), add="+")

        # Панель выбора шаблона (1А): [Выбрать сохранённый... v] [+] ... [📁 Открыть папку шаблонов]
        bar = ctk.CTkFrame(self.tpl_card, fg_color="transparent")
        bar.pack(fill="x", padx=12, pady=(0, 6))

        self.saved_tpl_var = ctk.StringVar(value=PH_SAVED_TPL)
        self.saved_tpl_menu = ctk.CTkOptionMenu(
            bar,
            variable=self.saved_tpl_var,
            values=self._saved_dropdown_values(),
            width=235,
            height=29,
            dynamic_resizing=False,
            text_color=("black", "white"),
            command=self.on_pick_saved_template,
        )
        self.saved_tpl_menu.pack(side="left", padx=(0, 5))
        self.saved_tpl_menu.bind("<Enter>", lambda _e: self.refresh_saved_templates_menu())
        self.saved_tpl_menu.bind("<Button-1>", lambda _e: self.refresh_saved_templates_menu(), add="+")

        self.add_disk_btn = ctk.CTkButton(
            bar,
            text="+",
            width=32,
            height=29,
            font=("Arial", 16, "bold"),
            text_color=("black", "white"),
            command=self.select_template_files,
            **GRAY_BTN,
        )
        self.add_disk_btn.pack(side="left")

        self.open_tpl_dir_btn = ctk.CTkButton(
            bar,
            text=" Открыть папку шаблонов",
            image=self.icon_folder,
            compound="left",
            height=29,
            font=("Arial", 12),
            text_color=("black", "white"),
            command=self.controller.open_templates_folder,
            **GRAY_BTN,
        )
        self.open_tpl_dir_btn.pack(side="right")

        self.tpl_list_frame = ctk.CTkScrollableFrame(
            self.tpl_card,
            corner_radius=6,
            fg_color=("gray92", "gray17"),
        )
        self.tpl_list_frame.pack(fill="both", expand=True, padx=12, pady=(0, 10))
        self.tpl_hint = ctk.CTkLabel(
            self.tpl_list_frame,
            text="Выберите шаблон из списка выше, нажмите «+» или перетащите файлы сюда.",
            text_color="gray",
            font=("Arial", 12),
        )

    def _build_action_area(self, parent) -> None:
        """Нижняя зона кнопок: главная зелёная кнопка всегда остаётся на экране (меняет ширину и подпись)."""
        self.action_box = ctk.CTkFrame(parent, fg_color="transparent")
        self.action_box.grid(row=2, column=0, sticky="ew", padx=20, pady=(10, 0))
        self.action_box.columnconfigure((0, 1), weight=1, uniform="act")

        tr = self.trim_row = ctk.CTkFrame(self.action_box, fg_color="transparent")
        tr.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        self.trim_var = ctk.BooleanVar(value=False)
        self.trim_cb = ctk.CTkCheckBox(
            tr,
            text="в папках: обрезать по 3-й запятой",
            variable=self.trim_var,
            command=self.on_trim_toggle,
            font=("Arial", 10),
            text_color=("gray52", "gray50"),
            checkbox_width=13,
            checkbox_height=13,
            corner_radius=3,
            border_width=1,
            border_color=("gray65", "gray42"),
            fg_color=("gray60", "gray36"),
            hover_color=("gray52", "gray44"),
            checkmark_color=("white", "gray82"),
        )
        self.trim_cb.pack(side="left")
        self.trim_nsk_var = ctk.BooleanVar(value=False)
        self.trim_nsk_cb = ctk.CTkCheckBox(
            tr,
            text="в папках: убрать обл Новосибирская и г Новосибирск",
            variable=self.trim_nsk_var,
            command=self.on_trim_nsk_toggle,
            font=("Arial", 10),
            text_color=("gray52", "gray50"),
            checkbox_width=13,
            checkbox_height=13,
            corner_radius=3,
            border_width=1,
            border_color=("gray65", "gray42"),
            fg_color=("gray60", "gray36"),
            hover_color=("gray52", "gray44"),
            checkmark_color=("white", "gray82"),
        )
        self.trim_nsk_cb.pack(side="left", padx=(12, 0))

        self.left_col = ctk.CTkFrame(self.action_box, fg_color="transparent")
        self.left_col.grid(row=1, column=0, columnspan=2, sticky="ew")

        self.gen_btn = ctk.CTkButton(
            self.left_col,
            text="Сформировать как...",
            height=45,
            font=("Arial", 14, "bold"),
            text_color=("black", "white"),
            command=self.on_click_generate_folders,
            **GREEN_BTN,
        )
        self.gen_btn.pack(fill="x")

        self.save_info_label = ctk.CTkLabel(
            self.left_col,
            text="",
            font=("Arial", 12),
            text_color="gray",
            height=14,
        )
        self.save_info_label.pack(fill="x")

        self.save_name_label = ctk.CTkLabel(
            self.left_col,
            text="",
            font=("Arial", 12),
            text_color="gray",
            height=14,
        )
        self.save_name_label.pack(fill="x")

        self.gen_as_btn = ctk.CTkButton(
            self.action_box,
            text="Сформировать как...",
            height=45,
            font=("Arial", 14, "bold"),
            text_color=("black", "white"),
            command=self.on_click_generate_plain_as,
            **BLUE_BTN,
        )

    def _setup_overlay(self) -> None:
        self.overlay_frame = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)

        self._ov_top = ctk.CTkFrame(
            self.overlay_frame,
            fg_color=("gray95", "gray5"),
            border_width=4,
            border_color="#3498db",
            corner_radius=16,
        )
        self._ov_top_lbl = ctk.CTkLabel(
            self._ov_top,
            text="⬆  Данные (Excel / CSV)",
            font=("Arial", 20, "bold"),
            text_color="#3498db",
        )
        self._ov_top_lbl.place(relx=0.5, rely=0.5, anchor="center")

        self._ov_bot = ctk.CTkFrame(
            self.overlay_frame,
            fg_color=("gray95", "gray5"),
            border_width=4,
            border_color="#e67e22",
            corner_radius=16,
        )
        self._ov_bot_lbl = ctk.CTkLabel(
            self._ov_bot,
            text="⬇  Шаблоны (Word / Excel)",
            font=("Arial", 20, "bold"),
            text_color="#e67e22",
        )
        self._ov_bot_lbl.place(relx=0.5, rely=0.5, anchor="center")

    def _setup_error_popup(self) -> None:
        self.error_frame = ctk.CTkFrame(self, fg_color="#e74c3c", corner_radius=0)
        self.error_label = ctk.CTkLabel(
            self.error_frame,
            text="Неверный формат файла!",
            text_color="white",
            font=("Arial", 14, "bold"),
        )
        self.error_label.pack(padx=20, pady=15)

    # ------------------------------------------------------------------
    # Переключение режимов и тема
    # ------------------------------------------------------------------

    def is_busy(self) -> bool:
        return self._busy or (self._task is not None and self._task.is_alive())

    def _on_mode_change(self, new_mode: str) -> None:
        if new_mode == self._mode:
            return
        if self.is_busy():
            self.mode_switch.set(self._mode)
            self.show_status("Подождите окончания обработки...", "orange")
            return
        self.hide_error_popup()
        self._cancel_reset_job()
        self._mode = new_mode
        self.show_status("")
        if self.controller.source and self.controller.effective_sheet() is None:
            # «Все листы» доступно только в генераторе. Для почты показываем первый лист.
            self.data_path_label.configure(
                text=self.controller.get_source_label(single_sheet=new_mode == MODE_POST),
                text_color=("black", "white"))

        if new_mode == MODE_POST:
            self.tpl_card.grid_remove()
            self.trim_row.grid_remove()
            self.post_container.show()
            self.gen_as_btn.grid_remove()
            self.left_col.grid_configure(columnspan=2, padx=0)
            self.gen_btn.configure(text="Разложить по папкам...", command=self.post_container.run)
            self.save_info_label.configure(text="")
            self.save_name_label.configure(text="")
            self.addr_col_title.configure(text_color=("black", "white"))
            self.account_title.configure(text_color=("black", "white"))
            self._refresh_sheet_and_column_menus()
        else:
            self.post_container.hide()
            self._show_generator_fields()
            self.tpl_card.grid()
            self.trim_row.grid()
            self._apply_split_folders_ui()

    def toggle_theme(self) -> None:
        if ctk.get_appearance_mode() == "Dark":
            new_mode = "light"
            self.theme_btn.configure(image=self.icon_moon)
        else:
            new_mode = "dark"
            self.theme_btn.configure(image=self.icon_sun)
        ctk.set_appearance_mode(new_mode)
        self.controller.set_appearance_mode(new_mode)

    # ------------------------------------------------------------------
    # Модальные окна (ошибки, предупреждения и перезапись папок)
    # ------------------------------------------------------------------

    def show_error_popup(self, message: str = "Неверный формат файла!") -> None:
        self.error_label.configure(text=message)
        self.error_frame.place(relx=0.5, rely=0.5, anchor="center")
        self.error_frame.lift()

    def hide_error_popup(self, _=None) -> None:
        if hasattr(self, "error_frame") and self.error_frame.winfo_ismapped():
            self.error_frame.place_forget()

    def show_status(self, text: str, color: str = "gray") -> None:
        self.status_label.configure(text=text, text_color=COLORS.get(color, ("black", "white")))

    def show_modal_error(self, title: str, text: str) -> None:
        """Модальное окно ошибки (прокручиваемое для длинных списков строк)."""
        self.after(10, lambda: self._error_window(title, text))

    def _error_window(self, title: str, text: str) -> None:
        win = ctk.CTkToplevel(self)
        win.title(title)
        long_text = text.count("\n") >= 5 or len(text) > 260
        w, h = (540, 340) if long_text else (470, 220)
        win.geometry(f"{w}x{h}+{self.winfo_rootx() + 60}+{self.winfo_rooty() + 140}")
        win.resizable(long_text, long_text)
        win.transient(self)
        win.after(250, lambda: self._set_icon(win))

        if long_text:
            box = ctk.CTkTextbox(
                win, wrap="word", font=("Arial", 13), text_color=COLORS["red"]
            )
            box.insert("1.0", text)
            box.configure(state="disabled")
            box.pack(fill="both", expand=True, padx=18, pady=(18, 10))
        else:
            ctk.CTkLabel(
                win,
                text=text,
                justify="left",
                wraplength=430,
                text_color=COLORS["red"],
                font=("Arial", 13),
            ).pack(anchor="w", padx=20, pady=(20, 10), fill="both", expand=True)

        ctk.CTkButton(
            win,
            text="Понятно",
            command=win.destroy,
            width=130,
            text_color=("black", "white"),
            **GRAY_BTN,
        ).pack(pady=(0, 16))
        win.after(50, lambda: (win.grab_set(), win.focus_force()))
        win.bind("<Return>", lambda _e: win.destroy())
        win.bind("<Escape>", lambda _e: win.destroy())
        self.wait_window(win)

    def ask_warning_modal(self, warnings: list[str]) -> bool:
        """Модальное окно предупреждений: красная «Остановить» и жёлтая «Продолжить\\n(игнорировать)»."""
        win = ctk.CTkToplevel(self)
        win.title("Предупреждение")
        win.geometry(f"560x370+{self.winfo_rootx() + 50}+{self.winfo_rooty() + 120}")
        win.transient(self)
        win.after(250, lambda: self._set_icon(win))
        answer = {"continue": False}

        ctk.CTkLabel(
            win,
            text=f"Обнаружены предупреждения ({len(warnings)} шт.):",
            font=("Arial", 13, "bold"),
            text_color=COLORS["orange"],
            anchor="w",
        ).pack(fill="x", padx=18, pady=(14, 6))

        box = ctk.CTkTextbox(win, height=190, wrap="word", font=("Arial", 12))
        body = "\n\n".join(f"- {w}" for w in warnings)
        box.insert("1.0", body)
        box.configure(state="disabled")
        box.pack(fill="both", expand=True, padx=18)

        btns = ctk.CTkFrame(win, fg_color="transparent")
        btns.pack(fill="x", padx=18, pady=14)
        btns.columnconfigure((0, 1), weight=1)

        def close(go_on: bool) -> None:
            answer["continue"] = go_on
            win.destroy()

        ctk.CTkButton(
            btns,
            text="Остановить",
            height=46,
            font=("Arial", 13, "bold"),
            text_color="white",
            command=lambda: close(False),
            **RED_BTN,
        ).grid(row=0, column=0, sticky="ew", padx=(0, 6))

        ctk.CTkButton(
            btns,
            text="Продолжить\n(игнорировать)",
            height=46,
            font=("Arial", 13, "bold"),
            text_color="#111111",
            command=lambda: close(True),
            **YELLOW_BTN,
        ).grid(row=0, column=1, sticky="ew", padx=(6, 0))

        win.protocol("WM_DELETE_WINDOW", lambda: close(False))
        win.bind("<Escape>", lambda _e: close(False))
        win.after(50, lambda: (win.grab_set(), win.focus_force()))
        self.wait_window(win)
        return answer["continue"]

    def ask_overwrite_modal(self, existing: list[Path], base_dir: Path | None = None) -> bool:
        """Модальный диалог подтверждения перезаписи существующих файлов и папок."""
        win = ctk.CTkToplevel(self)
        win.title("Файлы или папки уже есть")
        win.geometry(f"540x350+{self.winfo_rootx() + 60}+{self.winfo_rooty() + 130}")
        win.transient(self)
        win.after(250, lambda: self._set_icon(win))
        answer = {"ok": False}

        ctk.CTkLabel(
            win,
            text=f"В выбранной папке уже есть файлы или папки ({len(existing)} шт.).\n"
                 "Перезаписать: они будут обновлены заново.",
            justify="left",
            wraplength=500,
        ).pack(anchor="w", padx=16, pady=(14, 6))

        def _disp(p: Path) -> str:
            if base_dir is not None:
                try:
                    return str(p.relative_to(base_dir))
                except ValueError:
                    pass
            return p.name

        box = ctk.CTkTextbox(win, height=175, wrap="word")
        box.insert("1.0", "\n".join(_disp(f) for f in existing))
        box.configure(state="disabled")
        box.pack(fill="both", expand=True, padx=16)

        btns = ctk.CTkFrame(win, fg_color="transparent")
        btns.pack(fill="x", padx=16, pady=12)

        def close(ok: bool) -> None:
            answer["ok"] = ok
            win.destroy()

        ctk.CTkButton(
            btns,
            text="Отмена",
            command=lambda: close(False),
            text_color=("black", "white"),
            **GRAY_BTN,
        ).pack(side="right")
        ctk.CTkButton(
            btns,
            text="Перезаписать",
            command=lambda: close(True),
            text_color="white",
            **RED_BTN,
        ).pack(side="right", padx=(0, 8))

        win.protocol("WM_DELETE_WINDOW", lambda: close(False))
        win.bind("<Escape>", lambda _e: close(False))
        win.after(50, lambda: (win.grab_set(), win.focus_force()))
        self.wait_window(win)
        return answer["ok"]

    # ------------------------------------------------------------------
    # Drag-n-drop
    # ------------------------------------------------------------------

    def _drops_closed(self) -> bool:
        return self.is_busy() or self.grab_current() is not None

    def _split_y_in_window(self) -> int:
        self.update_idletasks()
        return self.data_card.winfo_rooty() - self.winfo_rooty() + self.data_card.winfo_height() + 5

    def _on_drag_enter(self, event):
        if self._drops_closed():
            return REFUSE_DROP
        self.hide_error_popup()
        self._ov_bot_lbl.configure(text="⬇  Таблица с почты (Excel)" if self._mode == MODE_POST
                                   else "⬇  Шаблоны (Word / Excel)")
        h = max(self.winfo_height(), 1)
        split = min(max(self._split_y_in_window() / h, 0.18), 0.72)
        self._ov_top.place(relx=0.02, rely=0.01, relwidth=0.96, relheight=split - 0.02)
        self._ov_bot.place(relx=0.02, rely=split + 0.01, relwidth=0.96, relheight=0.98 - split - 0.01)
        self.overlay_frame.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.overlay_frame.lift()
        self.update_idletasks()
        return event.action

    def _on_drag_leave(self, _event) -> None:
        self.overlay_frame.place_forget()

    def _on_drop(self, event):
        self.overlay_frame.place_forget()
        if self._drops_closed():
            grab = self.grab_current()
            if grab is not None:
                grab.focus_force()
            return REFUSE_DROP
        self.focus_force()
        self.hide_error_popup()

        raw_paths = parse_drop(event.data)
        if not raw_paths:
            return event.action

        if any(Path(path).is_dir() for path in raw_paths):
            self.show_modal_error("Не тот файл", "Перетащите файл. Папку можно выбрать после нажатия кнопки внизу.")
            return REFUSE_DROP

        rel_y = event.y_root - self.winfo_rooty()
        if rel_y < self._split_y_in_window():
            if len(raw_paths) == 1 and os.path.splitext(raw_paths[0])[1].lower() in _DATA_EXTENSIONS:
                self.process_data_file(raw_paths[0])
            else:
                names = ", ".join(os.path.basename(p) for p in raw_paths)
                self.show_modal_error(
                    "Не тот файл",
                    "В верхнюю зону «Данные» нужно перетащить один файл Excel или CSV (.xlsx, .xls, .csv).\n\n"
                    f"Перетащено: {names}",
                )
        elif self._mode == MODE_POST:
            if len(raw_paths) == 1 and Path(raw_paths[0]).suffix.lower() in (".xls", ".xlsx"):
                self.process_data_file(raw_paths[0], postal=True)
            else:
                self.show_modal_error("Не тот файл", "В нижнюю зону перетащите одну таблицу с почты (.xlsx, .xls).")
        else:
            bad: list[str] = []
            has_doc = False
            for p in raw_paths:
                ext = os.path.splitext(p)[1].lower()
                if ext in _TEMPLATE_EXTENSIONS:
                    self._import_template_path(p)
                else:
                    bad.append(os.path.basename(p))
                    if ext == ".doc":
                        has_doc = True
            if bad:
                hint = (
                    "\n\nСтарый формат .doc (Word 97-2003) не поддерживается: пересохраните файл в Word как .docx."
                    if has_doc else ""
                )
                self.show_modal_error(
                    "Не тот файл",
                    "Шаблоны - это файлы Word (.docx) или Excel (.xlsx, .xls).\n\n"
                    f"Не добавлены: {', '.join(bad)}{hint}",
                )
        return event.action

    # ------------------------------------------------------------------
    # Данные, листы, столбец адреса и галочка 3-ей запятой
    # ------------------------------------------------------------------

    def select_data_file(self) -> None:
        if self.is_busy():
            return
        self.hide_error_popup()
        path = fd.askopenfilename(
            initialdir=self.controller.get_last_data_folder(),
            filetypes=[("Данные", "*.xlsx *.xls *.csv")],
        )
        if path:
            self.process_data_file(path)

    def process_data_file(self, path: str, postal: bool = False) -> None:
        if self.is_busy():
            return
        self._set_busy(True)
        self.show_status(f"Читаю {os.path.basename(path)}...", "gray")
        self.progress_bar.configure(mode="indeterminate")
        self.progress_bar.start()
        self.progress_bar.place(relx=0.5, rely=1, y=-2, anchor="s", relwidth=0.92)

        def worker() -> None:
            load = self.controller.load_post if postal else self.controller.load_source
            ok, msg = load(path)
            self.after_ui(lambda: self._on_data_loaded(ok, msg, postal))

        threading.Thread(target=worker, daemon=True).start()

    def _on_data_loaded(self, ok: bool, msg: str, postal: bool) -> None:
        self.progress_bar.stop()
        self.progress_bar.place_forget()
        self._set_busy(False)
        if not ok:
            self.show_status(msg, "red")
            return
        if postal:
            self.post_container.loaded(msg)
        else:
            self.flash_file_label(self.data_path_label, msg)
            self._refresh_sheet_and_column_menus(reset=True)
            self.update_save_info()
        self.show_status("")

    def clear_data_file(self) -> None:
        if self.is_busy():
            return
        self.controller.clear_source()
        self.reset_file_label(self.data_path_label)
        self._refresh_sheet_and_column_menus(reset=True)
        self.update_save_info()
        self.show_status("")

    @staticmethod
    def reset_file_label(label):
        label.configure(text=PH_FILE, text_color="gray")

    def flash_file_label(self, label, msg):
        label.configure(text=msg, text_color="#2ecc71")
        self.after(1800, lambda: label.configure(text_color=("black", "white"))
                   if label.cget("text") == msg else None)

    def _refresh_sheet_and_column_menus(self, reset=False) -> None:
        postal = self._mode == MODE_POST
        enabled = postal or self.controller.split_folders
        sheets = self.controller.get_sheets()
        cols = self.controller.get_columns()
        if postal or reset:
            self.post_container.refresh_columns(cols, reset)
        if not sheets:
            self.sheet_menu.configure(values=[PH_SHEET], state="disabled")
            self.sheet_menu.set(PH_SHEET)
            self.col_menu.configure(values=[PH_COL], state="disabled")
            self.col_var.set(PH_COL)
            self.account_menu.configure(values=[PH_COL], state="disabled")
            self.account_var.set(PH_COL)
            return

        if len(sheets) > 1:
            vals = sheets if enabled else [SHEET_ALL] + sheets
            self.sheet_menu.configure(values=vals, state="normal")
            eff = self.controller.effective_sheet()
            self.sheet_menu.set(eff or (sheets[0] if enabled else SHEET_ALL))
        else:
            self.sheet_menu.configure(values=sheets, state="disabled")
            self.sheet_menu.set(sheets[0])

        if cols and enabled:
            self.col_menu.configure(values=cols, state="normal")
        else:
            self.col_menu.configure(values=cols or [PH_COL], state="disabled")

        self.account_menu.configure(
            values=[NO_ACCOUNT_COL, *cols] if cols else [PH_COL],
            state="normal" if cols and enabled else "disabled",
        )
        self.account_var.set(self.controller.account_column or (NO_ACCOUNT_COL if cols else PH_COL))
        cur_col = self.controller.address_column
        self.col_var.set(cur_col if (cur_col and cur_col in cols) else PH_COL)

    def on_sheet_change(self, choice: str) -> None:
        if self.is_busy():
            return
        msg = self.controller.select_sheet(choice)
        self.flash_file_label(self.data_path_label, msg)
        self._refresh_sheet_and_column_menus(reset=True)
        if self._mode == MODE_GEN and self.controller.split_folders and self.controller.address_column:
            ok, vmsg = self.controller.validate_current_addresses()
            self.show_status(vmsg, "gray" if ok else "red")
        else:
            self.show_status("", "gray")

    def on_account_column_change(self, column: str) -> None:
        if self.is_busy() or column == PH_COL:
            return
        account_column = None if column == NO_ACCOUNT_COL else column
        if self._mode == MODE_POST:
            self.controller.account_column = account_column
            self.show_status("")
            return
        ok, msg = self.controller.select_account_column(account_column)
        self.show_status(msg, "gray" if ok else "red")

    def on_address_column_change(self, column: str) -> None:
        if self.is_busy() or column == PH_COL:
            return
        if self._mode == MODE_POST:
            self.controller.address_column = column
            self.show_status("")
            return
        ok, msg = self.controller.select_address_column(column)
        self.show_status(msg, "gray" if ok else "red")

    def on_trim_nsk_toggle(self) -> None:
        if self.is_busy():
            return
        ok, msg = self.controller.set_trim_novosibirsk(bool(self.trim_nsk_var.get()))
        if msg:
            self.show_status(msg, "gray" if ok else "red")

    def on_trim_toggle(self) -> None:
        if self.is_busy():
            return
        ok, msg = self.controller.set_trim_3rd_comma(bool(self.trim_var.get()))
        if msg:
            self.show_status(msg, "gray" if ok else "red")

    # ------------------------------------------------------------------
    # Шаблоны и тумблер «Раскладывать по папкам» (1А + 3В)
    # ------------------------------------------------------------------

    def _saved_dropdown_values(self) -> list[str]:
        saved = self.controller.get_saved_templates()
        return [PH_SAVED_TPL] + saved if saved else [PH_SAVED_TPL]

    def refresh_saved_templates_menu(self) -> None:
        if self.controller.sync_active_with_disk():
            self._rebuild_template_rows()
        vals = self._saved_dropdown_values()
        if list(self.saved_tpl_menu.cget("values")) != vals:
            self.saved_tpl_menu.configure(values=vals)
        self.saved_tpl_var.set(PH_SAVED_TPL)

    def on_pick_saved_template(self, choice: str) -> None:
        self.saved_tpl_var.set(PH_SAVED_TPL)
        if self.is_busy() or not choice or choice == PH_SAVED_TPL:
            return
        ok, msg = self.controller.add_active_from_saved(choice)
        if ok:
            self._append_template_row(choice, None, self.controller.active_templates[-1]["id"])
            self.update_save_info()
            self.show_status("", "gray")
        else:
            self.show_status(msg, "orange")

    def select_template_files(self) -> None:
        if self.is_busy():
            return
        self.hide_error_popup()
        paths = fd.askopenfilenames(
            initialdir=self.controller.get_last_template_folder(),
            filetypes=[("Шаблоны Word / Excel", "*.docx *.xls *.xlsx")],
        )
        for p in paths:
            self._import_template_path(p)

    def _import_template_path(self, path: str) -> None:
        ok, msg, added_new = self.controller.import_and_add_template(path)
        if not ok:
            self.show_modal_error("Ошибка шаблона", msg)
            return
        self.refresh_saved_templates_menu()
        if added_new:
            self._append_template_row(msg, None, self.controller.active_templates[-1]["id"])
            self.update_save_info()
            self.show_status("", "gray")
        else:
            self.show_status(f'Шаблон "{msg}" обновлён в библиотеке.', "green")

    def _rebuild_template_rows(self) -> None:
        for r in self.tpl_rows:
            r.destroy()
        self.tpl_rows.clear()

        if not self.controller.active_templates:
            self.tpl_hint.pack(pady=28)
            return

        self.tpl_hint.pack_forget()
        for item in self.controller.active_templates:
            self._append_template_row(item["name"], item["packet"], item["id"])

    def _append_template_row(self, name: str, packet: str | None, row_id: str) -> None:
        self.tpl_hint.pack_forget()
        row = TemplateRow(
            self.tpl_list_frame,
            name=name,
            row_id=row_id,
            packet=packet,
            packets_visible=self.controller.split_folders,
            icon_trash=self.icon_trash,
            on_packet=self._on_row_packet,
            on_remove=self._on_row_remove,
        )
        row.pack(fill="x", pady=(0, 5), padx=3)
        self.tpl_rows.append(row)

    def _on_row_packet(self, row_id: str, packet: str) -> None:
        if self.is_busy():
            return
        self.controller.set_template_packet(row_id, packet)

    def _on_row_remove(self, row_id: str) -> None:
        if self.is_busy():
            return
        self.controller.remove_active_template(row_id)
        for r in self.tpl_rows:
            if r.row_id == row_id:
                r.destroy()
                self.tpl_rows.remove(r)
                break
        if not self.tpl_rows:
            self.tpl_hint.pack(pady=28)
        self.update_save_info()

    def on_split_folders_toggle(self) -> None:
        if self.is_busy():
            self.split_var.set(self.controller.split_folders)
            return
        enabled = bool(self.split_var.get())
        self.controller.set_split_folders(enabled)
        self._apply_split_folders_ui()
        if self.controller.source:
            self.data_path_label.configure(text=self.controller.get_source_label())
        if enabled and self.controller.source and self.controller.address_column:
            ok, msg = self.controller.validate_current_addresses()
            self.show_status(msg, "gray" if ok else "red")
        else:
            self.show_status("", "gray")

    def _apply_split_folders_ui(self) -> None:
        """Обновляет кнопки 1/2/3/УК, блок адреса и нижние кнопки без потери состояния."""
        enabled = self.controller.split_folders
        for row in self.tpl_rows:
            row.set_packets_visible(enabled)

        self.addr_col_title.configure(text_color=("black", "white") if enabled else "gray50")
        self.account_title.configure(text_color=("black", "white") if enabled else "gray50")
        self.trim_cb.configure(state="normal" if enabled else "disabled")
        self.trim_nsk_cb.configure(state="normal" if enabled else "disabled")
        self._refresh_sheet_and_column_menus()

        if enabled:
            self.gen_as_btn.grid_remove()
            self.left_col.grid_configure(row=1, column=0, columnspan=2, padx=0)
            self.gen_btn.configure(text="Сформировать как...", command=self.on_click_generate_folders)
            self.save_info_label.configure(text="")
            self.save_name_label.configure(text="")
        else:
            self.left_col.grid_configure(row=1, column=0, columnspan=1, padx=(0, 6))
            self.gen_as_btn.grid(row=1, column=1, sticky="new", padx=(6, 0))
            self.gen_btn.configure(text="Сформировать", command=self.on_click_generate_plain)
            self.update_save_info()

        self._flush_layout_redraw()
        self.after(25, self._flush_layout_redraw)

    def _flush_layout_redraw(self) -> None:
        """Принудительно обновляет clip-регионы и холсты CustomTkinter на macOS без движения мыши."""
        if not self.winfo_exists() or getattr(self, "_flushing_redraw", False):
            return
        self._flushing_redraw = True
        try:
            self.update_idletasks()
            canvas = getattr(self.tpl_list_frame, "_parent_canvas", None)
            if canvas is not None:
                bbox = canvas.bbox("all")
                if bbox is not None:
                    canvas.configure(scrollregion=bbox)
                canvas.xview_moveto(0.0)
            for row in self.tpl_rows:
                row._draw()
                pw = row.packet_widget
                if pw is not None and pw.winfo_manager():
                    pw._draw()
                    for sub_btn in getattr(pw, "_buttons_dict", {}).values():
                        sub_btn._draw()
            self.gen_btn._draw()
            if self.gen_as_btn.winfo_manager():
                self.gen_as_btn._draw()
            self.update()
        finally:
            self._flushing_redraw = False

    # ------------------------------------------------------------------
    # Нажатия кнопок формирования (с мгновенным индикатором проверки)
    # ------------------------------------------------------------------

    def on_click_generate_folders(self) -> None:
        """Кнопка «Сформировать как...» при включённой раскладке по папкам."""
        self._start_preflight_then(self.gen_btn, "Сформировать как...", self._continue_folders_after_check)

    def on_click_generate_plain(self) -> None:
        """Зелёная кнопка «Сформировать» в режиме без папок."""
        self._start_preflight_then(self.gen_btn, "Сформировать", lambda res: self._continue_plain_after_check(res, False))

    def on_click_generate_plain_as(self) -> None:
        """Синяя кнопка «Сформировать как...» в режиме без папок."""
        self._start_preflight_then(self.gen_as_btn, "Сформировать как...", lambda res: self._continue_plain_after_check(res, True))

    def _start_preflight_then(self, clicked_btn: ctk.CTkButton, orig_text: str, next_step) -> None:
        if self.is_busy():
            return
        self.hide_error_popup()
        self._cancel_reset_job()

        # Мгновенная визуальная реакция интерфейса на клик
        self._set_busy(True)
        clicked_btn.configure(text=" Проверка...", image=self.icon_loading, compound="left")
        self.show_status("Проверка данных и шаблонов...", "gray")
        self.update_idletasks()

        def worker() -> None:
            try:
                res = self.controller.run_preflight()
            except Exception as e:
                _print_exc()
                from Model.pipeline import CheckResult
                res = CheckResult(errors=[f"Ошибка проверки: {e}"])
            self.after_ui(lambda: self._finish_preflight(clicked_btn, orig_text, res, next_step))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_preflight(self, clicked_btn: ctk.CTkButton, orig_text: str, res, next_step) -> None:
        clicked_btn.configure(text=orig_text, image=None, require_redraw=True)
        self.update_idletasks()

        if res.has_errors:
            self._set_busy(False)
            self.show_status("Проверка не пройдена.", "red")
            self.show_modal_error("Ошибка проверки", "\n\n".join(res.errors))
            return

        if res.has_warnings:
            if not self.ask_warning_modal(res.warnings):
                self._set_busy(False)
                self.show_status("Остановлено пользователем.", "orange")
                return

        self.show_status("", "gray")
        next_step(res)

    def _continue_folders_after_check(self, check_res) -> None:
        chosen = fd.askdirectory(initialdir=self.controller.get_last_output_folder())
        if not chosen:
            self._set_busy(False)
            self.show_status("", "gray")
            return

        output_dir = Path(chosen)
        # Сразу запоминаем выбранную папку, чтобы следующие запуски открывались прямо в ней по Enter
        self.controller.remember_output_folder(output_dir)
        self.update_save_info()

        existing = self.controller.get_existing_targets(output_dir, check_res)
        if existing and not self.ask_overwrite_modal(existing, base_dir=output_dir):
            self._set_busy(False)
            self.show_status("Сборка отменена: существующие папки не тронуты.", "gray")
            return

        self._run_generation_worker(
            active_btn=self.gen_btn,
            orig_text="Сформировать как...",
            task_name="Формирование и раскладка по папкам",
            work_fn=lambda prog, ask_warn: self.controller.execute_folder_pipeline(
                check_res, output_dir, progress=prog, confirm_warnings=ask_warn
            ),
            on_success=self._on_folder_pipeline_done,
        )

    def _continue_plain_after_check(self, check_res, ask_target: bool) -> None:
        specs = self.controller.get_template_specs()
        custom_file: str | None = None
        custom_dir: str | None = None

        if ask_target:
            if len(specs) == 1:
                tpl = specs[0]
                ext = tpl.path.suffix.lower()
                if ext in (".xls", ".xlsx"):
                    out_ext, filetypes = ext, [("Excel", f"*{ext}")]
                else:
                    out_ext, filetypes = ".docx", [("Word Document", "*.docx")]
                picked = fd.asksaveasfilename(
                    initialdir=self.controller.get_last_output_folder(),
                    defaultextension=out_ext,
                    initialfile=self.controller.get_suggested_filename(tpl.name),
                    filetypes=filetypes,
                )
                if not picked:
                    self._set_busy(False)
                    return
                custom_file = picked
            else:
                picked_dir = fd.askdirectory(initialdir=self.controller.get_last_output_folder())
                if not picked_dir:
                    self._set_busy(False)
                    return
                custom_dir = picked_dir
                self.controller.remember_output_folder(picked_dir)
                self.update_save_info()

        btn = self.gen_as_btn if ask_target else self.gen_btn
        orig = "Сформировать как..." if ask_target else "Сформировать"
        self._run_generation_worker(
            active_btn=btn,
            orig_text=orig,
            task_name="Формирование файлов",
            work_fn=lambda prog, _ask_warn: self.controller.execute_plain_files(
                check_res, custom_file_path=custom_file, custom_dir_path=custom_dir, progress=prog
            ),
            on_success=self._on_plain_files_done,
        )

    def _run_generation_worker(self, active_btn: ctk.CTkButton, orig_text: str, task_name: str, work_fn, on_success) -> None:
        active_btn.configure(text=" Загрузка...", image=self.icon_loading, compound="left")
        self.progress_bar.configure(mode="determinate")
        self.progress_bar.set(0)
        self.progress_bar.place(relx=0.5, rely=1, y=-2, anchor="s", relwidth=0.92)
        self._task_text = task_name

        def report_prog(done: int, total: int, text: str) -> None:
            frac = min(max(done / max(1, total), 0.0), 1.0)
            self.after_ui(lambda f=frac, t=text: (self.progress_bar.set(f), self.show_status(t, "gray")))

        def confirm_warnings_sync(warnings: list[str]) -> bool:
            ev = threading.Event()
            holder = {"ok": False}

            def _ask_on_ui() -> None:
                holder["ok"] = self.ask_warning_modal(warnings)
                ev.set()

            self.after_ui(_ask_on_ui)
            ev.wait()
            return holder["ok"]

        def target() -> None:
            try:
                result = work_fn(report_prog, confirm_warnings_sync)
                self.after_ui(lambda: self._finish_worker_ok(active_btn, orig_text, result, on_success))
            except Exception as e:
                _print_exc()
                err_msg = str(e)
                self.after_ui(lambda: self._finish_worker_err(active_btn, orig_text, err_msg))

        self._task = threading.Thread(target=target, daemon=True)
        self._task.start()

    def _finish_worker_ok(self, active_btn: ctk.CTkButton, orig_text: str, result, on_success) -> None:
        self._task = None
        self.progress_bar.stop()
        self.progress_bar.place_forget()
        self.update_save_info()
        on_success(active_btn, orig_text, result)

    def _finish_worker_err(self, active_btn: ctk.CTkButton, orig_text: str, err_msg: str) -> None:
        self._task = None
        self.progress_bar.stop()
        self.progress_bar.place_forget()
        active_btn.configure(text=orig_text, image=None, require_redraw=True)
        self._set_busy(False)
        self.show_status("Ошибка при формировании.", "red")
        self.show_modal_error("Ошибка", err_msg)

    def _on_folder_pipeline_done(self, active_btn: ctk.CTkButton, orig_text: str, result) -> None:
        if result is None:
            active_btn.configure(text=orig_text, image=None, require_redraw=True)
            self._set_busy(False)
            self.show_status("Остановлено пользователем: папка результата не изменена.", "orange")
            return
        self._flash_button_checkmark(active_btn, orig_text)
        self._set_busy(False)
        self.show_status(
            f"Готово: папок адресов {result.folders_count}, шаблонов {result.templates_count}, "
            f"нарезано PDF {result.sliced_pdfs_count}.",
            "green",
        )

    def _on_plain_files_done(self, active_btn: ctk.CTkButton, orig_text: str, saved_paths: list[Path]) -> None:
        self._flash_button_checkmark(active_btn, orig_text)
        self._set_busy(False)
        if len(saved_paths) == 1:
            self.show_status(f"Готово: {saved_paths[0].name}", "green")
        else:
            self.show_status(f"Готово: сохранено файлов - {len(saved_paths)} шт.", "green")

    def _flash_button_checkmark(self, btn: ctk.CTkButton, orig_text: str) -> None:
        self._cancel_reset_job()
        btn.configure(text="", image=self.icon_check)

        def reset_vis() -> None:
            self._reset_vis_job = None
            if btn.winfo_exists():
                btn.configure(text=orig_text, image=None, require_redraw=True)

        self._reset_vis_job = (self.after(1800, reset_vis), reset_vis)

    def _cancel_reset_job(self) -> None:
        if self._reset_vis_job is not None:
            job, reset_vis = self._reset_vis_job
            self.after_cancel(job)
            reset_vis()


    # ------------------------------------------------------------------
    # Блокировка контролов на время проверки/генерации и закрытие окна
    # ------------------------------------------------------------------

    def _interactive_widgets(self) -> list:
        kinds = (ctk.CTkButton, ctk.CTkOptionMenu, ctk.CTkSegmentedButton, ctk.CTkCheckBox, ctk.CTkSwitch)
        stack = list(self.gen_container.winfo_children())
        found = []
        while stack:
            w = stack.pop()
            if isinstance(w, kinds):
                found.append(w)
            else:
                stack.extend(w.winfo_children())
        return found

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        self.mode_switch.configure(state="disabled" if busy else "normal")
        if busy:
            self._locked_states = {}
            for w in self._interactive_widgets():
                st = w._state if isinstance(w, ctk.CTkSegmentedButton) else w.cget("state")
                self._locked_states[w] = st
                w.configure(state="disabled")
        else:
            for w, st in self._locked_states.items():
                if w.winfo_exists():
                    w.configure(state=st)
            self._locked_states = {}
            # Пересинхронизируем зависящие от режима меню
            if self._mode == MODE_GEN:
                self._apply_split_folders_ui()

    def update_save_info(self, *_) -> None:
        if self._mode == MODE_POST or not hasattr(self, "save_info_label"):
            return
        if self.controller.split_folders:
            self.save_info_label.configure(text="")
            self.save_name_label.configure(text="")
            return
        self.save_info_label.configure(text=f"Папка: {self.controller.get_save_folder_name()}")
        name = self.controller.get_output_name()
        self.save_name_label.configure(text=f"Имя: {name or 'не определено'}")

    def _on_close(self) -> None:
        if self.is_busy() and not messagebox.askyesno(
            "Идёт обработка",
            f"{self._task_text or 'Выполняется проверка'}...\n\n"
            "Закрыть программу? Текущая работа прервётся.",
            icon="warning",
        ):
            return
        self.destroy()
