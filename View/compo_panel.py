"""Виджеты режима «Компоновка»: главная таблица, список файлов Word и панель управления."""

from __future__ import annotations

from pathlib import Path
import queue
from tkinter import filedialog as fd

import customtkinter as ctk

from constants import COMPO_TABLE_EXTS, COMPO_WORD_EXTS, PACKETS

PH_SHEET = "- лист -"
PH_COL = "- столбец -"
GRAY_BTN = dict(fg_color=("gray70", "gray28"), hover_color=("gray60", "gray38"))
RED_BTN = dict(fg_color="#c0392b", hover_color="#e74c3c")
COLORS = {
    "red": "#e74c3c",
    "green": "#2ecc71",
    "orange": "#f39c12",
    "gray": ("gray40", "gray60"),
}


class TablePanel(ctk.CTkFrame):
    """Главная таблица: файл, лист, столбец с адресом и опция обрезки по 3-ей запятой."""

    def __init__(
        self,
        parent,
        icon_folder,
        icon_trash,
        on_pick,
        on_clear,
        on_sheet,
        on_column,
        on_trim,
        **kw,
    ):
        super().__init__(parent, **kw)
        ctk.CTkLabel(self, text="ГЛАВНАЯ ТАБЛИЦА (EXCEL)", font=("Arial", 13, "bold")).pack(
            anchor="w", padx=12, pady=(10, 4)
        )

        fr = ctk.CTkFrame(self, fg_color="transparent")
        fr.pack(fill="x", padx=12, pady=2)
        self.file_lbl = ctk.CTkLabel(fr, anchor="w")
        self.file_lbl.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(
            fr, text="", image=icon_folder, width=36, height=30, command=on_pick, **GRAY_BTN
        ).pack(side="left", padx=(6, 2))
        ctk.CTkButton(
            fr, text="", image=icon_trash, width=36, height=30, command=on_clear, **RED_BTN
        ).pack(side="left")

        dr = ctk.CTkFrame(self, fg_color="transparent")
        dr.pack(fill="x", padx=12, pady=(4, 2))
        ctk.CTkLabel(dr, text="Лист:", font=("Arial", 11)).pack(side="left", padx=(0, 4))
        self.sheet_var = ctk.StringVar(value=PH_SHEET)
        self.sheet_menu = ctk.CTkOptionMenu(
            dr, variable=self.sheet_var, values=[PH_SHEET], width=132,
            dynamic_resizing=False, command=on_sheet,
        )
        self.sheet_menu.pack(side="left", padx=(0, 14))
        ctk.CTkLabel(dr, text="Столбец с адресом:", font=("Arial", 11)).pack(side="left", padx=(0, 4))
        self.col_var = ctk.StringVar(value=PH_COL)
        self.col_menu = ctk.CTkOptionMenu(
            dr, variable=self.col_var, values=[PH_COL], width=170,
            dynamic_resizing=False, command=on_column,
        )
        self.col_menu.pack(side="left")

        tr = ctk.CTkFrame(self, fg_color="transparent")
        tr.pack(fill="x", padx=12, pady=(1, 7))
        self.trim_var = ctk.BooleanVar(value=False)
        self.trim_cb = ctk.CTkCheckBox(
            tr,
            text="очищать адрес после 3-ей запятой",
            variable=self.trim_var,
            command=lambda: on_trim(bool(self.trim_var.get())),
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

        self.show_empty()

    def show_empty(self) -> None:
        self.file_lbl.configure(
            text="файл не выбран - перетащите сюда или выберите кнопкой справа",
            text_color="gray",
        )
        self.set_sheets([])
        self.set_columns([])

    def show_file(self, name: str) -> None:
        self.file_lbl.configure(text=name, text_color=("black", "white"))

    def set_sheets(self, sheets: list[str], current: str | None = None) -> None:
        self.sheet_menu.configure(
            values=sheets or [PH_SHEET],
            state="normal" if len(sheets) > 1 else "disabled",
        )
        self.sheet_var.set(current or (sheets[0] if sheets else PH_SHEET))

    def set_columns(self, cols: list[str], current: str | None = None) -> None:
        self.col_menu.configure(values=cols or [PH_COL], state="normal" if cols else "disabled")
        self.col_var.set(current if current in cols else PH_COL)


class WordRow(ctk.CTkFrame):
    """Строка файла Word (.docx): имя, пакет [1][2][3][УК], удалить."""

    def __init__(self, parent, path: Path, icon_trash, on_packet, on_remove, **kw):
        super().__init__(parent, **kw)
        self.path = path
        ctk.CTkLabel(self, text=path.name, anchor="w").pack(
            side="left", fill="x", expand=True, padx=(10, 6)
        )
        ctk.CTkButton(
            self, text="", image=icon_trash, width=30, height=28,
            command=lambda: on_remove(self), **RED_BTN,
        ).pack(side="right", padx=(6, 8), pady=6)
        self.packet = ctk.CTkSegmentedButton(
            self, values=list(PACKETS), width=180,
            command=lambda v: on_packet(self, v),
        )
        self.packet.pack(side="right", pady=6)


class CompoFrame(ctk.CTkFrame):
    """Панель режима «Компоновка» внутри главного окна приложения."""

    def __init__(self, app, icon_folder, icon_trash, **kw):
        super().__init__(app, fg_color="transparent", **kw)
        self.app = app
        self.icon_folder = icon_folder
        self.icon_trash = icon_trash
        self.controller = None
        self.rows: list[WordRow] = []
        self._locked: dict = {}
        self._ui_queue: queue.SimpleQueue = queue.SimpleQueue()
        self._build()
        self._poll_ui_queue()

    def _build(self) -> None:
        c = lambda name: (lambda *a: getattr(self.controller, name)(*a))

        self.table = TablePanel(
            self,
            icon_folder=self.icon_folder,
            icon_trash=self.icon_trash,
            on_pick=self._pick_table,
            on_clear=c("clear_table"),
            on_sheet=c("select_sheet"),
            on_column=c("select_column"),
            on_trim=c("set_trim_3rd_comma"),
            border_width=1,
            corner_radius=8,
        )
        self.table.pack(fill="x", padx=20, pady=(10, 0))

        wh = ctk.CTkFrame(self, fg_color="transparent")
        wh.pack(fill="x", padx=20, pady=(12, 4))
        ctk.CTkLabel(wh, text="ПИСЬМА (WORD .DOCX)", font=("Arial", 13, "bold")).pack(side="left")
        ctk.CTkButton(
            wh, text="+ Добавить", height=30, text_color=("black", "white"),
            command=self._pick_words, **GRAY_BTN,
        ).pack(side="right")

        self.words = ctk.CTkScrollableFrame(self, corner_radius=8, border_width=1)
        self.words.pack(fill="both", expand=True, padx=20)
        self.hint = ctk.CTkLabel(
            self.words,
            text="Перетащите файлы Word (.docx) сюда или нажмите «+ Добавить».\n"
                 "У каждого файла выберите пакет: 1, 2, 3 или УК.",
            text_color="gray",
            font=("Arial", 12),
        )
        self.hint.pack(pady=28)

        out = ctk.CTkFrame(self, fg_color="transparent")
        out.pack(fill="x", padx=20, pady=(10, 0))
        ctk.CTkLabel(out, text="Сохранить в:", font=("Arial", 11)).pack(side="left", padx=(0, 6))
        self.out_lbl = ctk.CTkLabel(out, text="папка не выбрана", text_color="gray", anchor="w")
        self.out_lbl.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(
            out, text="", image=self.icon_folder, width=36, height=30,
            command=self._pick_out, **GRAY_BTN,
        ).pack(side="left")

        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.pack(fill="x", padx=20, pady=(10, 0))
        btns.columnconfigure((0, 1), weight=1)
        self.check_btn = ctk.CTkButton(
            btns, text="Проверить", height=44, font=("Arial", 14, "bold"),
            command=c("check"),
        )
        self.check_btn.grid(row=0, column=0, sticky="ew", padx=(0, 5))
        self.build_btn = ctk.CTkButton(
            btns, text="Собрать папки", height=44, font=("Arial", 14, "bold"),
            hover_color="#2ecc71", command=c("build"),
        )
        self.build_btn.grid(row=0, column=1, sticky="ew", padx=(5, 0))
        self.allow_build(False)

        self.progress = ctk.CTkProgressBar(self)
        self.progress.set(0)
        self.status = ctk.CTkLabel(
            self, text="", font=("Arial", 12), wraplength=620, justify="left"
        )
        self.status.pack(pady=(8, 12), padx=20, anchor="w")
        self.details = ctk.CTkTextbox(
            self, height=130, font=("Arial", 12), wrap="word",
            border_width=1, corner_radius=6,
        )

    # -- диалоги выбора -------------------------------------------------------

    def _pick_table(self) -> None:
        p = fd.askopenfilename(
            initialdir=self.controller.get_last_table_folder(),
            filetypes=[("Excel", " ".join(f"*{e}" for e in COMPO_TABLE_EXTS))],
        )
        if p:
            self.controller.open_table(Path(p))

    def _pick_words(self) -> None:
        ps = fd.askopenfilenames(
            initialdir=self.controller.get_last_words_folder(),
            filetypes=[("Word (.docx)", " ".join(f"*{e}" for e in COMPO_WORD_EXTS))],
        )
        for p in ps:
            self.controller.add_word(Path(p))

    def _pick_out(self) -> None:
        p = fd.askdirectory(initialdir=self.controller.get_last_output_folder())
        if p:
            self.controller.set_output(Path(p))

    # -- методы для CompoController -------------------------------------------

    def after_ui(self, fn) -> None:
        """Потокобезопасная передача вызова из рабочего потока в главный поток Tk."""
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
        self.after(50, self._poll_ui_queue)

    def show_error(self, title: str, text: str) -> None:
        self.app.show_modal_error(title, text)

    def ask_overwrite(self, folders: list[Path]) -> bool:
        return self.app.ask_overwrite_modal(folders)

    def add_word_row(self, path: Path) -> None:
        self.hint.pack_forget()
        row = WordRow(
            self.words,
            path,
            icon_trash=self.icon_trash,
            on_packet=lambda r, v: self.controller.set_packet(r.path, v),
            on_remove=lambda r: self.controller.remove_word(r.path),
            fg_color=("gray85", "gray22"),
            corner_radius=6,
        )
        row.pack(fill="x", pady=(0, 6), padx=2)
        self.rows.append(row)

    def remove_word_row(self, path: Path) -> None:
        for r in self.rows:
            if r.path == path:
                r.destroy()
                self.rows.remove(r)
                break
        if not self.rows:
            self.hint.pack(pady=28)

    def show_output(self, path: Path | None) -> None:
        if path:
            self.out_lbl.configure(text=str(path), text_color=("black", "white"))
        else:
            self.out_lbl.configure(text="папка не выбрана", text_color="gray")

    def set_status(self, text: str, kind: str = "gray") -> None:
        head, _, rest = text.partition("\n")
        color = COLORS.get(kind, COLORS["gray"])
        self.status.configure(text=head, text_color=color)
        self.details.configure(state="normal", text_color=color)
        self.details.delete("1.0", "end")
        if rest.strip():
            self.details.insert("1.0", rest)
            self.details.configure(state="disabled")
            self.status.pack_configure(pady=(8, 4))
            self.details.pack(fill="x", padx=20, pady=(0, 12), after=self.status)
        else:
            self.details.pack_forget()
            self.status.pack_configure(pady=(8, 12))

    def set_busy(self, busy: bool) -> None:
        self.app.set_mode_switch_enabled(not busy)
        if busy:
            self.allow_build(False)
            self._locked = {}
            for w in self._controls():
                self._locked[w] = w._state if isinstance(w, ctk.CTkSegmentedButton) else w.cget("state")
                w.configure(state="disabled")
            self.progress.pack(fill="x", padx=20, pady=(10, 0), before=self.status)
        else:
            for w, state in self._locked.items():
                if w.winfo_exists():
                    w.configure(state=state)
            self._locked = {}
            self.progress.pack_forget()

    def _controls(self) -> list:
        kinds = (ctk.CTkButton, ctk.CTkOptionMenu, ctk.CTkSegmentedButton, ctk.CTkCheckBox)
        stack, found = list(self.winfo_children()), []
        while stack:
            w = stack.pop()
            if isinstance(w, kinds):
                if w is not self.build_btn:
                    found.append(w)
            else:
                stack.extend(w.winfo_children())
        return found

    def set_progress(self, done: int, total: int) -> None:
        self.progress.set(done / total if total else 0)

    def allow_build(self, allowed: bool) -> None:
        self.build_btn.configure(
            state="normal" if allowed else "disabled",
            fg_color="#27ae60" if allowed else ("gray75", "gray30"),
        )

    def split_y_in_window(self) -> int:
        """Вертикальная граница зон перетаскивания относительно главного окна."""
        self.app.update_idletasks()
        return self.table.winfo_rooty() - self.app.winfo_rooty() + self.table.winfo_height() + 6
