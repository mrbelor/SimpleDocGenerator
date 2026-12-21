"""Выпадающий календарь внутри окна приложения."""

from calendar import Calendar
from datetime import date
from tkinter import Place

import customtkinter as ctk


_MONTHS = (
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
)


class CalendarPopup(ctk.CTkFrame):
    def __init__(self, app, anchor, current, on_select):
        super().__init__(app, corner_radius=8, border_width=1)
        self.current = current
        self.on_select = on_select
        self.today = date.today()
        self.month = (current or self.today).replace(day=1)

        ctk.CTkButton(self, text="‹", width=28, height=26,
                      command=lambda: self.move_month(-1)).grid(row=0, column=0, pady=(8, 4))
        self.title = ctk.CTkLabel(self, text="", font=ctk.CTkFont(weight="bold"))
        self.title.grid(row=0, column=1, columnspan=5, sticky="ew", pady=(8, 4))
        ctk.CTkButton(self, text="›", width=28, height=26,
                      command=lambda: self.move_month(1)).grid(row=0, column=6, pady=(8, 4))
        self.days = ctk.CTkFrame(self, fg_color="transparent")
        self.days.grid(row=1, column=0, columnspan=7, padx=8, pady=(0, 8))
        for column, weekday in enumerate(("Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс")):
            ctk.CTkLabel(self.days, text=weekday, width=30, height=22).grid(row=0, column=column)
        if current:
            ctk.CTkButton(self, text="Очистить дату", height=24,
                          command=lambda: on_select(None)).grid(
                row=2, column=0, columnspan=7, sticky="ew", padx=8, pady=(0, 8))
        self.draw_month()

        app.update_idletasks()
        left = anchor.winfo_rootx() - app.winfo_rootx()
        top = anchor.winfo_rooty() - app.winfo_rooty()
        bottom = top + anchor.winfo_height()
        width, height = self.winfo_reqwidth(), self.winfo_reqheight()
        x = max(0, min(left, app.winfo_width() - width))
        y = bottom if bottom + height <= app.winfo_height() else max(0, top - height)
        # The measured widget coordinates already include Tk scaling.
        Place.place_configure(self, x=x, y=y)
        self.lift()

    def move_month(self, offset):
        index = (self.month.year - 1) * 12 + self.month.month - 1 + offset
        if 0 <= index < 9999 * 12:
            year, month = divmod(index, 12)
            self.month = date(year + 1, month + 1, 1)
            self.draw_month()

    def draw_month(self):
        year, month = self.month.year, self.month.month
        self.title.configure(text=f"{_MONTHS[month - 1]} {year}")
        for widget in self.days.grid_slaves():
            if widget.grid_info()["row"] > 0:
                widget.destroy()

        weeks = Calendar().monthdayscalendar(year, month)
        for row, week in enumerate(weeks + [[0] * 7] * (6 - len(weeks)), start=1):
            for column, day in enumerate(week):
                if day == 0:
                    widget = ctk.CTkLabel(self.days, text="", width=30, height=24)
                else:
                    value = date(year, month, day)
                    colors = {} if value == self.current else {
                        "fg_color": "transparent",
                        "hover_color": ("gray75", "gray35"),
                        "text_color": ctk.ThemeManager.theme["CTkLabel"]["text_color"],
                        "border_width": int(value == self.today),
                    }
                    widget = ctk.CTkButton(
                        self.days, text=str(day), width=30, height=24,
                        command=lambda chosen=value: self.on_select(chosen), **colors)
                widget.grid(row=row, column=column)
