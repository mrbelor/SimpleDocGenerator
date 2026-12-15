# this file is fully vibecoded

import os
from pathlib import Path
import re
import sys
import threading
import traceback

import customtkinter as ctk
from PIL import Image
from tkinter import filedialog as fd, messagebox
from tkinterdnd2 import DND_FILES, REFUSE_DROP, TkinterDnD

from Controller.compo_controller import CompoController
from Controller.main_controller import MainController
from View.compo_panel import COLORS, GRAY_BTN, RED_BTN, CompoFrame
from constants import (
    INVALID_TEMPLATES,
    MODE_COMPO,
    MODE_GEN,
    POPUP_ERRORS,
    SHEET_ALL,
    TEMPLATE_PLACEHOLDER,
    VERSION,
)

# Поддерживаемые форматы при drag-n-drop в режиме «Генератор»
_DATA_EXTENSIONS = {".xls", ".xlsx", ".csv"}
_TEMPLATE_EXTENSIONS = {".docx", ".xls", ".xlsx"}
DND_SPLIT = 45  # % высоты окна: выше -> данные, ниже -> шаблон

GEN_SIZE = (500, 548)
COMPO_SIZE = (680, 760)
COMPO_MIN_SIZE = (620, 580)


def _print_exc() -> None:
    try:
        traceback.print_exc()
    except Exception:
        pass


def parse_drop(data: str) -> list[str]:
    """Разбирает пути из события drag&drop: '{путь с пробелами} путь2'."""
    return [a or b for a, b in re.findall(r"\{([^}]*)\}|(\S+)", data)]


class App(ctk.CTk, TkinterDnD.DnDWrapper):
    """Основное окно приложения DocGenerator (режимы «Генератор» и «Компоновка»)."""

    def __init__(self) -> None:
        super().__init__()
        self.TkdndVersion = TkinterDnD._require(self)

        self.controller = MainController()
        self._mode = MODE_GEN
        self._reset_vis_job = None
        self._task = None      # поток текущей фоновой работы Генератора
        self._progress = None  # (готово, всего) от потока генерации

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

        self.minsize(*GEN_SIZE)
        self._place(*GEN_SIZE)

        self.drop_target_register(DND_FILES)
        self.dnd_bind("<<DropEnter>>", self._on_drag_enter)
        self.dnd_bind("<<DropLeave>>", self._on_drag_leave)
        self.dnd_bind("<<Drop>>", self._on_drop)

        self.bind_all("<Button-1>", self.hide_error_popup)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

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
        self.icon_folder = load("folder")
        self.icon_trash = load("trash", (16, 16))
        self.icon_loading = load("loading")
        self.icon_check = load("check")

        logo_path = self.controller.config.resource_path(os.path.join("exe_belly", "logo.png"))
        logo_img = Image.open(logo_path)
        self.icon_logo = ctk.CTkImage(light_image=logo_img, dark_image=logo_img, size=(36, 36))

    def _work_area(self) -> tuple[int, int, int, int]:
        """Рабочая область экрана без панели задач в реальных пикселях."""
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

    def _resize_to(self, width: int, height: int) -> None:
        scale = ctk.ScalingTracker.get_window_scaling(self)
        left, top, area_w, area_h = self._work_area()
        title = round(40 * scale)
        height = min(height, int((area_h - title) / scale))
        w, h = round(width * scale), round(height * scale)
        cur_x, cur_y = self.winfo_x(), self.winfo_y()
        x = max(left, min(cur_x, left + max(0, area_w - w)))
        y = max(top, min(cur_y, top + max(0, area_h - h - title)))
        self.geometry(f"{width}x{height}+{x}+{y}")

    # ------------------------------------------------------------------
    # Построение UI
    # ------------------------------------------------------------------

    def _setup_ui(self) -> None:
        self._build_header()
        self._build_mode_switcher()

        # Контейнер привычного режима «Генератор»
        self.gen_container = ctk.CTkFrame(self, fg_color="transparent")
        self.gen_container.pack(fill="both", expand=True)
        self._build_main_frame(self.gen_container)
        self._build_action_buttons(self.gen_container)
        self.progress_bar = ctk.CTkProgressBar(self)
        self.status_label = ctk.CTkLabel(self.gen_container, text="", font=("Arial", 12))
        self.status_label.pack(pady=(0, 10))
        self.update_save_info()

        # Контейнер режима «Компоновка»
        self.compo_frame = CompoFrame(self, icon_folder=self.icon_folder, icon_trash=self.icon_trash)
        self.compo_controller = CompoController(self.compo_frame, self.controller.config)
        self.compo_frame.controller = self.compo_controller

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
            width=40, height=40,
            fg_color=("gray70", "gray30"),
            hover_color=("gray60", "gray40"),
            text_color=("black", "white"),
            command=self.toggle_theme,
        )
        self.theme_btn.pack(side="right")

    def _build_mode_switcher(self) -> None:
        self.mode_switch = ctk.CTkSegmentedButton(
            self,
            values=[MODE_GEN, MODE_COMPO],
            height=30,
            font=("Arial", 13, "bold"),
            command=self._on_mode_change,
        )
        self.mode_switch.set(MODE_GEN)
        self.mode_switch.pack(fill="x", padx=20, pady=(8, 0))

    def set_mode_switch_enabled(self, enabled: bool) -> None:
        self.mode_switch.configure(state="normal" if enabled else "disabled")

    def is_busy(self) -> bool:
        gen_busy = self._task is not None
        compo_busy = bool(getattr(self, "compo_controller", None) and self.compo_controller.busy)
        return gen_busy or compo_busy

    def _on_mode_change(self, new_mode: str) -> None:
        if new_mode == self._mode:
            return
        if self.is_busy():
            self.mode_switch.set(self._mode)
            if self._mode == MODE_GEN:
                self.show_status("Подождите окончания обработки...", "orange")
            else:
                self.compo_frame.set_status("Подождите окончания обработки...", "orange")
            return

        self.hide_error_popup()
        self._mode = new_mode
        if new_mode == MODE_COMPO:
            self.gen_container.pack_forget()
            self.compo_frame.pack(fill="both", expand=True)
            self.minsize(*COMPO_MIN_SIZE)
            self._resize_to(*COMPO_SIZE)
        else:
            self.compo_frame.pack_forget()
            self.gen_container.pack(fill="both", expand=True)
            self.minsize(*GEN_SIZE)
            self._resize_to(*GEN_SIZE)

    def _build_main_frame(self, parent) -> None:
        frame = ctk.CTkFrame(parent)
        frame.pack(fill="both", expand=True, padx=20, pady=(12, 14))

        # Секция ДАННЫЕ
        ctk.CTkLabel(frame, text="ДАННЫЕ (Excel / CSV)", font=("Arial", 14, "bold")).pack(pady=(10, 5))
        self.data_path_label = ctk.CTkLabel(frame, text="Файл не выбран", text_color="gray", wraplength=400)
        self.data_path_label.pack(pady=5)
        ctk.CTkButton(
            frame, text=" Выбрать файл данных",
            image=self.icon_folder, compound="left",
            fg_color=("gray75", "gray25"), hover_color=("gray65", "gray35"),
            text_color=("black", "white"),
            command=self.select_data_file,
        ).pack(pady=5)

        self._build_sheet_controls(frame)

        self.data_separator = ctk.CTkFrame(frame, height=2, fg_color="gray30")
        self.data_separator.pack(fill="x", padx=20, pady=15)

        # Секция ШАБЛОН
        ctk.CTkLabel(frame, text="ШАБЛОН (Word / Excel)", font=("Arial", 14, "bold")).pack(pady=5)
        self._build_template_controls(frame)

        ctk.CTkButton(
            frame, text=" Открыть папку шаблонов",
            image=self.icon_folder, compound="left",
            width=200, height=28,
            fg_color=("gray75", "gray25"), hover_color=("gray65", "gray35"),
            text_color=("black", "white"),
            command=self.controller.open_templates_folder,
        ).pack(pady=(5, 0))

    def _build_sheet_controls(self, parent) -> None:
        """Выбор листа. Строка скрыта, пока в файле не окажется больше одного листа."""
        self.sheet_row = ctk.CTkFrame(parent, fg_color="transparent")

        ctk.CTkLabel(self.sheet_row, text="Лист:").pack(side="left", padx=(0, 5))

        self.sheet_var = ctk.StringVar(value=SHEET_ALL)
        self.sheet_dropdown = ctk.CTkOptionMenu(
            self.sheet_row,
            values=[SHEET_ALL],
            variable=self.sheet_var,
            width=160,
            text_color=("black", "white"),
            dynamic_resizing=True,
            command=self.on_sheet_change,
        )
        self.sheet_dropdown.pack(side="left")

    def _build_template_controls(self, parent) -> None:
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(pady=5)

        self.template_var = ctk.StringVar()
        self.template_var.trace_add("write", self.update_save_info)
        templates = self.controller.get_templates()

        self.template_dropdown = ctk.CTkOptionMenu(
            row,
            values=templates or [TEMPLATE_PLACEHOLDER],
            variable=self.template_var,
            width=125,
            text_color=("black", "white"),
            dynamic_resizing=True,
        )
        self.template_dropdown.pack(side="left", padx=(0, 5))
        self.template_var.set(templates[0] if templates else TEMPLATE_PLACEHOLDER)

        self.template_dropdown.bind("<Enter>", lambda _: self.update_templates_list())
        self.template_dropdown.bind("<Button-1>", lambda _: self.update_templates_list(), add="+")

        add_btn = ctk.CTkButton(
            row, text="+", width=30, height=30,
            font=("Arial", 16, "bold"), anchor="center",
            fg_color=("gray75", "gray25"), hover_color=("gray65", "gray35"),
            text_color=("black", "white"),
            command=self.select_template_file,
        )
        add_btn.pack(side="left", padx=2)
        add_btn.bind("<Enter>", lambda _: self.show_status("Добавить новый шаблон", "gray"))
        add_btn.bind("<Leave>", lambda _: self.show_status("", "gray"))

        del_btn = ctk.CTkButton(
            row, text="", image=self.icon_trash, width=30, height=30,
            fg_color="#c0392b", hover_color="#e74c3c", anchor="center",
            command=self.delete_template,
        )
        del_btn.pack(side="left", padx=2)
        del_btn.bind("<Enter>", lambda _: self.show_status("Удалить текущий шаблон", "red"))
        del_btn.bind("<Leave>", lambda _: self.show_status("", "gray"))

    def _build_action_buttons(self, parent) -> None:
        outer = ctk.CTkFrame(parent, fg_color="transparent")
        outer.pack(fill="x", padx=40, pady=(6, 0))

        left_col = ctk.CTkFrame(outer, fg_color="transparent")
        left_col.pack(side="left", expand=True, fill="x", padx=(0, 5))

        self.gen_btn = ctk.CTkButton(
            left_col, text="Сформировать", height=45,
            font=("Arial", 14, "bold"), fg_color="#27ae60", hover_color="#2ecc71",
            text_color=("black", "white"),
            command=self.generate,
        )
        self.gen_btn.pack(fill="x")
        self.gen_btn.bind("<Enter>", lambda _: self.show_status("Сохранить результат в текущую папку", "gray"))
        self.gen_btn.bind("<Leave>", lambda _: self.show_status("", "gray"))

        self.save_info_label = ctk.CTkLabel(
            left_col, text=f"Папка: {self.controller.get_save_folder_name()}",
            font=("Arial", 12), text_color="gray", height=12,
        )
        self.save_info_label.pack(fill="x")

        self.save_name_label = ctk.CTkLabel(
            left_col, text="Имя: не определено",
            font=("Arial", 12), text_color="gray", height=12,
        )
        self.save_name_label.pack(fill="x")

        self.gen_as_btn = ctk.CTkButton(
            outer, text="Сформировать как...", height=45,
            font=("Arial", 14, "bold"), fg_color="#2980b9", hover_color="#3498db",
            text_color=("black", "white"),
            command=self.generate_as,
        )
        self.gen_as_btn.pack(side="left", expand=True, fill="x", padx=(5, 0), anchor="n")
        self.gen_as_btn.bind("<Enter>", lambda _: self.show_status("Выбрать имя и папку для сохранения", "gray"))
        self.gen_as_btn.bind("<Leave>", lambda _: self.show_status("", "gray"))

    def _setup_overlay(self) -> None:
        self.overlay_frame = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)

        self._ov_top = ctk.CTkFrame(
            self.overlay_frame, fg_color=("gray95", "gray5"),
            border_width=4, border_color="#3498db", corner_radius=16,
        )
        self._ov_top_lbl = ctk.CTkLabel(
            self._ov_top, text="Данные (Excel / CSV)",
            font=("Arial", 20, "bold"), text_color="#3498db",
        )
        self._ov_top_lbl.place(relx=0.5, rely=0.5, anchor="center")

        self._ov_bot = ctk.CTkFrame(
            self.overlay_frame, fg_color=("gray95", "gray5"),
            border_width=4, border_color="#e67e22", corner_radius=16,
        )
        self._ov_bot_lbl = ctk.CTkLabel(
            self._ov_bot, text="Шаблон (Word / Excel)",
            font=("Arial", 20, "bold"), text_color="#e67e22",
        )
        self._ov_bot_lbl.place(relx=0.5, rely=0.5, anchor="center")

    def _setup_error_popup(self) -> None:
        self.error_frame = ctk.CTkFrame(self, fg_color="#e74c3c", corner_radius=0)
        self.error_label = ctk.CTkLabel(
            self.error_frame, text="Неверный формат файла!",
            text_color="white", font=("Arial", 14, "bold"),
        )
        self.error_label.pack(padx=20, pady=15)

    # ------------------------------------------------------------------
    # Ошибки, модальные окна и статус
    # ------------------------------------------------------------------

    def show_error_popup(self, message: str = "Неверный формат файла!") -> None:
        self.error_label.configure(text=message)
        self.error_frame.place(relx=0.5, rely=0.5, anchor="center")
        self.error_frame.lift()

    def hide_error_popup(self, _=None) -> None:
        if hasattr(self, "error_frame") and self.error_frame.winfo_ismapped():
            self.error_frame.place_forget()

    def show_status(self, text: str, color: str) -> None:
        color_map = {
            "red": "#e74c3c",
            "green": "#2ecc71",
            "orange": "#f39c12",
            "gray": ("gray60", "gray40"),
        }
        self.status_label.configure(text=text, text_color=color_map.get(color, ("black", "white")))

    def show_modal_error(self, title: str, text: str) -> None:
        """Модальное окно ошибки (откладывается через after, чтобы не подвесить Проводник при drop)."""
        self.after(10, lambda: self._error_window(title, text))

    def _error_window(self, title: str, text: str) -> None:
        win = ctk.CTkToplevel(self)
        win.title(title)
        win.geometry(f"460x210+{self.winfo_rootx() + 100}+{self.winfo_rooty() + 180}")
        win.resizable(False, False)
        win.transient(self)
        win.after(250, lambda: self._set_icon(win))
        ctk.CTkLabel(
            win, text=text, justify="left", wraplength=420,
            text_color=COLORS["red"], font=("Arial", 13),
        ).pack(anchor="w", padx=20, pady=(20, 10), fill="both", expand=True)
        ctk.CTkButton(
            win, text="Понятно", command=win.destroy, width=120,
            text_color=("black", "white"), **GRAY_BTN,
        ).pack(pady=(0, 16))
        win.after(50, lambda: (win.grab_set(), win.focus_force()))
        win.bind("<Return>", lambda _e: win.destroy())
        win.bind("<Escape>", lambda _e: win.destroy())
        self.wait_window(win)

    def ask_overwrite_modal(self, folders: list[Path]) -> bool:
        """Модальный диалог подтверждения перезаписи папок компоновки."""
        win = ctk.CTkToplevel(self)
        win.title("Папки уже есть")
        win.geometry(f"520x340+{self.winfo_rootx() + 80}+{self.winfo_rooty() + 150}")
        win.transient(self)
        win.after(250, lambda: self._set_icon(win))
        answer = {"ok": False}
        ctk.CTkLabel(
            win,
            text=f"В папке для результата уже есть папки ({len(folders)} шт.).\n"
                 "Перезаписать: эти папки будут удалены целиком и созданы заново.",
            justify="left",
            wraplength=480,
        ).pack(anchor="w", padx=16, pady=(14, 6))
        box = ctk.CTkTextbox(win, height=170, wrap="word")
        box.insert("1.0", "\n".join(f.name for f in folders))
        box.configure(state="disabled")
        box.pack(fill="both", expand=True, padx=16)
        btns = ctk.CTkFrame(win, fg_color="transparent")
        btns.pack(fill="x", padx=16, pady=12)

        def close(ok: bool) -> None:
            answer["ok"] = ok
            win.destroy()

        ctk.CTkButton(
            btns, text="Отмена", command=lambda: close(False),
            text_color=("black", "white"), **GRAY_BTN,
        ).pack(side="right")
        ctk.CTkButton(
            btns, text="Перезаписать", command=lambda: close(True), **RED_BTN,
        ).pack(side="right", padx=(0, 8))
        win.protocol("WM_DELETE_WINDOW", lambda: close(False))
        win.after(50, lambda: (win.grab_set(), win.focus_force()))
        self.wait_window(win)
        return answer["ok"]

    # ------------------------------------------------------------------
    # Drag-n-drop (переключается по активному режиму)
    # ------------------------------------------------------------------

    def _drops_closed(self) -> bool:
        return self.is_busy() or self.grab_current() is not None

    def _on_drag_enter(self, event):
        if self._drops_closed():
            return REFUSE_DROP
        self.hide_error_popup()
        h = max(self.winfo_height(), 1)
        if self._mode == MODE_COMPO:
            self._ov_top_lbl.configure(text="⬆  Главная таблица (Excel)")
            self._ov_bot_lbl.configure(text="⬇  Письма (Word .docx)")
            split = min(max(self.compo_frame.split_y_in_window() / h, 0.15), 0.75)
            self._ov_top.place(relx=0.02, rely=0.01, relwidth=0.96, relheight=split - 0.02)
            self._ov_bot.place(relx=0.02, rely=split + 0.01, relwidth=0.96, relheight=0.98 - split - 0.01)
        else:
            self._ov_top_lbl.configure(text="Данные (Excel / CSV)")
            self._ov_bot_lbl.configure(text="Шаблон (Word / Excel)")
            top_h = (DND_SPLIT - 2) / 100
            bot_y = (DND_SPLIT + 2) / 100
            bot_h = (96 - DND_SPLIT) / 100
            self._ov_top.place(relx=0.02, rely=0.02, relwidth=0.96, relheight=top_h)
            self._ov_bot.place(relx=0.02, rely=bot_y, relwidth=0.96, relheight=bot_h)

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

        rel_y = event.y_root - self.winfo_rooty()

        if self._mode == MODE_COMPO:
            paths = [Path(p) for p in raw_paths]
            if rel_y < self.compo_frame.split_y_in_window():
                self.compo_controller.drop_table(paths)
            else:
                self.compo_controller.drop_words(paths)
            return event.action

        drop_top = rel_y < self.winfo_height() * DND_SPLIT / 100
        if drop_top:
            if len(raw_paths) == 1 and os.path.splitext(raw_paths[0])[1].lower() in _DATA_EXTENSIONS:
                self.process_data_file(raw_paths[0])
            else:
                self.show_error_popup()
        else:
            if all(os.path.splitext(p)[1].lower() in _TEMPLATE_EXTENSIONS for p in raw_paths):
                for p in raw_paths:
                    self.process_template_file(p)
            else:
                self.show_error_popup()
        return event.action

    # ------------------------------------------------------------------
    # Тема
    # ------------------------------------------------------------------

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
    # Данные (режим «Генератор»)
    # ------------------------------------------------------------------

    def select_data_file(self) -> None:
        self.hide_error_popup()
        path = fd.askopenfilename(
            initialdir=self.controller.get_last_data_folder(),
            filetypes=[("Данные", "*.xlsx *.xls *.csv")],
        )
        if path:
            self.process_data_file(path)

    def process_data_file(self, path: str) -> None:
        self._in_background(
            lambda: self.controller.load_source(path),
            self._data_loaded,
            f"Читаю {os.path.basename(path)}",
        )

    def _data_loaded(self, success: bool, msg: str) -> None:
        if success:
            self._flash_data_label(msg)
            self.update_sheets_list()
            self.update_save_info()
        else:
            self.show_status(msg, "red")

    def _flash_data_label(self, msg: str) -> None:
        self.data_path_label.configure(text=msg, text_color="#2ecc71")
        self.after(2000, lambda: self.data_path_label.configure(text_color=("black", "white")))

    def update_sheets_list(self) -> None:
        """Показывает выбор листа только когда листов больше одного."""
        sheets = self.controller.get_sheets()
        if len(sheets) > 1:
            self.sheet_dropdown.configure(values=[SHEET_ALL] + sheets)
            self.sheet_var.set(SHEET_ALL)
            self.sheet_row.pack(pady=(0, 5), before=self.data_separator)
        else:
            self.sheet_row.pack_forget()

    def on_sheet_change(self, choice: str) -> None:
        """Переключает лист без перечитывания файла."""
        self._flash_data_label(self.controller.select_sheet(None if choice == SHEET_ALL else choice))

    # ------------------------------------------------------------------
    # Шаблоны (режим «Генератор»)
    # ------------------------------------------------------------------

    def select_template_file(self) -> None:
        self.hide_error_popup()
        path = fd.askopenfilename(
            initialdir=self.controller.get_last_template_folder(),
            filetypes=[("Шаблон", "*.docx *.xls *.xlsx")],
        )
        if path:
            self.process_template_file(path)

    def process_template_file(self, path: str) -> None:
        success, name = self.controller.add_template(path)
        if success:
            self.update_templates_list(select_name=name)

    def delete_template(self) -> None:
        self.hide_error_popup()
        name = self.template_var.get()
        if name and name not in INVALID_TEMPLATES:
            if self.controller.remove_template(name):
                self.update_templates_list(select_name=TEMPLATE_PLACEHOLDER)
                self.show_status(f"Удалено: {name}", "orange")

    def update_templates_list(self, select_name: str | None = None) -> None:
        templates = self.controller.get_templates()
        new_values = templates or [TEMPLATE_PLACEHOLDER]

        if list(self.template_dropdown.cget("values")) != new_values:
            self.template_dropdown.configure(values=new_values)

        current = self.template_var.get()
        if select_name:
            self.template_var.set(select_name)
        elif current not in new_values:
            self.template_var.set(TEMPLATE_PLACEHOLDER)

    # ------------------------------------------------------------------
    # Генерация (режим «Генератор»)
    # ------------------------------------------------------------------

    def _is_template_selected(self) -> bool:
        return self.template_var.get() not in INVALID_TEMPLATES

    def generate(self) -> None:
        self.hide_error_popup()
        if not self._is_template_selected():
            self.show_error_popup("Шаблон не выбран!")
            return
        self.update_templates_list()
        if not self._is_template_selected():
            self.show_error_popup("Шаблон не выбран!")
            return
        self._generate(self.template_var.get())

    def generate_as(self) -> None:
        self.hide_error_popup()
        if not self._is_template_selected():
            self.show_error_popup("Шаблон не выбран!")
            return
        self.update_templates_list()
        template = self.template_var.get()
        if not template or template in INVALID_TEMPLATES:
            self.show_error_popup("Шаблон не выбран!")
            return

        tmpl_suffix = os.path.splitext(template)[1].lower()
        if tmpl_suffix in (".xls", ".xlsx"):
            out_ext, filetypes = tmpl_suffix, [("Excel", f"*{tmpl_suffix}")]
        else:
            out_ext, filetypes = ".docx", [("Word Document", "*.docx")]

        path = fd.asksaveasfilename(
            initialdir=self.controller.get_last_output_folder(),
            defaultextension=out_ext,
            initialfile=self.controller.get_suggested_filename(template),
            filetypes=filetypes,
        )
        if path:
            self._generate(template, path)

    def _generate(self, template: str, path: str | None = None) -> None:
        work = lambda: self.controller.generate_document(
            template, custom_path=path, progress=self._set_progress
        )
        name = os.path.basename(path) if path else self.controller.get_output_name()
        if self._in_background(work, self._finish_generation, f"Формирую {name}"):
            self._start_loading()

    def _set_progress(self, done: int, total: int) -> None:
        """Зовётся из потока генерации: только запоминаем, рисует _poll_task."""
        self._progress = (done, total)

    def _finish_generation(self, success: bool, msg: str) -> None:
        if success:
            self._show_success()
        else:
            self._stop_loading()
            if msg in POPUP_ERRORS:
                self.show_error_popup(msg)
            else:
                self.show_status(msg, "red")
        self.update_save_info()

    # ------------------------------------------------------------------
    # Фоновая работа (режим «Генератор»)
    # ------------------------------------------------------------------

    def _in_background(self, work, done, text: str) -> bool:
        if self.is_busy():
            self.show_status("Подождите, идёт обработка...", "orange")
            return False
        box = []

        def target():
            try:
                box.append(work())
            except Exception as e:
                _print_exc()
                box.append((False, f"Ошибка: {e}"))

        self._progress = None
        self.set_mode_switch_enabled(False)
        self.progress_bar.configure(mode="indeterminate")
        self.progress_bar.start()
        self.progress_bar.place(relx=0.5, rely=1, y=-2, anchor="s", relwidth=0.84)
        self._task = threading.Thread(target=target, daemon=True)
        self._task.start()
        self._task_text = text
        self.after(0, lambda: self._poll_task(box, done, text))
        return True

    def _poll_task(self, box: list, done, text: str) -> None:
        if not self._task.is_alive():
            self._task = None
            self.progress_bar.stop()
            self.progress_bar.place_forget()
            self.set_mode_switch_enabled(True)
            self.show_status("", "gray")
            done(*box[0])
            return
        status = f"{text}..."
        if self._progress:
            ready, total = self._progress
            if ready < total:
                self.progress_bar.stop()
                self.progress_bar.configure(mode="determinate")
                self.progress_bar.set(ready / total)
                status = f"{text}: {ready} из {total}"
            else:
                self.progress_bar.configure(mode="indeterminate")
                self.progress_bar.start()
                status = "Сохраняю файл..."
        self.show_status(status, "gray")
        self.after(100, lambda: self._poll_task(box, done, text))

    def _on_close(self) -> None:
        if self.compo_controller.busy:
            self.compo_frame.set_status("Дождитесь окончания работы, потом закройте окно.", "orange")
            return
        if self._task and self._task.is_alive() and not messagebox.askyesno(
            "Идёт обработка",
            f"{self._task_text}...\n\nЗакрыть программу? Работа прервётся, файл не сохранится.",
            icon="warning",
        ):
            return
        self.compo_controller.cleanup()
        self.destroy()

    # ------------------------------------------------------------------
    # Анимация кнопок (режим «Генератор»)
    # ------------------------------------------------------------------

    def _start_loading(self) -> None:
        self._cancel_reset_job()
        self.gen_btn.configure(text=" Загрузка...", image=self.icon_loading, compound="left", state="disabled")
        self.gen_as_btn.configure(state="disabled")

    def _stop_loading(self) -> None:
        self._cancel_reset_job()
        self.gen_btn.configure(text="Сформировать", image=None, state="normal")
        self.gen_as_btn.configure(state="normal")

    def _show_success(self) -> None:
        self.gen_btn.configure(text="", image=self.icon_check, state="disabled")
        self.after(1500, lambda: self.gen_btn.configure(state="normal"))
        self.after(1500, lambda: self.gen_as_btn.configure(state="normal"))

        def reset_vis():
            if self.gen_btn.cget("text") == "":
                self.gen_btn.configure(text="Сформировать", image=None)

        self._reset_vis_job = self.after(2000, reset_vis)
        self.show_status("Готово!", "green")

    def _cancel_reset_job(self) -> None:
        if self._reset_vis_job:
            self.after_cancel(self._reset_vis_job)
            self._reset_vis_job = None

    # ------------------------------------------------------------------
    # Информация о сохранении
    # ------------------------------------------------------------------

    def update_save_info(self, *_) -> None:
        if not hasattr(self, "save_info_label"):
            return
        self.save_info_label.configure(text=f"Папка: {self.controller.get_save_folder_name()}")
        name = self.controller.get_output_name()
        self.save_name_label.configure(text=f"Имя: {name or 'не определено'}")
