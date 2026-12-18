"""Поле для ручного ввода даты и выбора дня в календаре."""

import calendar
import re
import tkinter as tk
from datetime import date


MONTHS = (
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
)
WEEKDAYS = ("Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс")
ACCENT = "#146658"
INK = "#192f31"
MUTED = "#4d686a"
BORDER = "#a9bbba"


def format_date(value: date) -> str:
    return f"{value.day:02d}.{value.month:02d}.{value.year:04d}"


def parse_date(text: str) -> date | None:
    if not re.fullmatch(r"[0-9]{2}\.[0-9]{2}\.[0-9]{4}", text):
        return None
    day, month, year = (int(part) for part in text.split("."))
    try:
        return date(year, month, day)
    except ValueError:
        return None


class DateField(tk.Frame):
    def __init__(self, parent, variable: tk.StringVar, font_family: str):
        super().__init__(parent, bg="white", highlightbackground=BORDER, highlightthickness=1)
        self.variable = variable
        self.font_family = font_family
        self._popup = None
        self._owner_binding = None
        self.columnconfigure(0, weight=1)
        self.entry = tk.Entry(self, textvariable=variable, width=11, font=(font_family, 11),
                              bg="white", fg=INK, insertbackground=INK, relief="flat", bd=0,
                              highlightthickness=0, disabledbackground="#f3f6f5")
        self.entry.grid(row=0, column=0, sticky="ew", padx=(9, 5), pady=6)
        self._icon = tk.PhotoImage(master=self, width=18, height=18)
        for rect in ((2, 3, 16, 5), (2, 5, 4, 17), (14, 5, 16, 17),
                     (4, 15, 14, 17), (4, 7, 14, 9), (5, 1, 7, 5),
                     (11, 1, 13, 5), (6, 10, 8, 12), (10, 10, 12, 12)):
            self._icon.put(ACCENT, to=rect)
        self.calendar_button = tk.Button(self, image=self._icon, command=self.open_calendar,
                                         width=32, height=32, relief="flat", bd=0, takefocus=True,
                                         bg="#f2f7f5", activebackground="#dcebe5",
                                         highlightthickness=1, highlightbackground="#f2f7f5",
                                         highlightcolor=ACCENT)
        self.calendar_button.grid(row=0, column=1, sticky="ns")
        self.entry.bind("<FocusIn>", lambda _: self.configure(highlightbackground=ACCENT))
        self.entry.bind("<FocusOut>", lambda _: self.configure(highlightbackground=BORDER))
        self.entry.bind("<Alt-Down>", self._open_from_key)
        self.calendar_button.bind("<Return>", self._open_from_key)
        self.bind("<Destroy>", self._on_destroy)

    def _open_from_key(self, _event):
        self.open_calendar()
        return "break"

    def set_enabled(self, enabled: bool):
        if not enabled:
            self._dismiss()
        state = "normal" if enabled else "disabled"
        self.entry.configure(state=state)
        self.calendar_button.configure(state=state)

    def open_calendar(self):
        if self.calendar_button.cget("state") == "disabled":
            return
        if self._popup is not None:
            self._dismiss(restore_focus=True)
            return
        selected = parse_date(self.variable.get())
        popup = self._popup = _Calendar(self, selected)
        popup.update_idletasks()
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        if y + popup.winfo_reqheight() > self.winfo_screenheight():
            y = max(0, self.winfo_rooty() - popup.winfo_reqheight())
        x = min(x, max(0, self.winfo_screenwidth() - popup.winfo_reqwidth()))
        popup.geometry(f"{x:+d}{y:+d}")
        self._owner_binding = self.winfo_toplevel().bind("<ButtonPress-1>", self._outside, add="+")
        popup.deiconify()
        popup.lift()
        popup.initial_day.focus_set()

    def _outside(self, event):
        if event.widget != self.calendar_button:
            self._dismiss()

    def _dismiss(self, *, restore_focus=False):
        popup = self._popup
        if popup is None:
            return
        self._popup = None
        if self._owner_binding:
            self.winfo_toplevel().unbind("<ButtonPress-1>", self._owner_binding)
            self._owner_binding = None
        popup.destroy()
        if restore_focus:
            self.entry.focus_set()

    def _on_destroy(self, event):
        if event.widget == self:
            self._dismiss()


class _Calendar(tk.Toplevel):
    def __init__(self, field, selected):
        super().__init__(field)
        self.withdraw()
        self.overrideredirect(True)
        self.transient(field.winfo_toplevel())
        self.configure(bg="white", highlightbackground=BORDER, highlightthickness=1,
                       padx=7, pady=6)
        self.field = field
        self.selected = selected
        self.month = (selected or date.today()).replace(day=1)
        header = tk.Frame(self, bg="white")
        header.pack(fill="x", pady=(0, 4))
        header.columnconfigure(2, weight=1)
        self.nav = {}
        for column, label, delta in ((0, "«", -12), (1, "‹", -1), (3, "›", 1), (4, "»", 12)):
            button = self._button(header, label, lambda n=delta: self._move(n), fg=ACCENT)
            button.grid(row=0, column=column)
            self.nav[delta] = button
        self.heading = tk.Label(header, bg="white", fg=INK, font=(field.font_family, 10, "bold"))
        self.heading.grid(row=0, column=2)
        self.grid_body = tk.Frame(self, bg="white")
        self.grid_body.pack()
        for column, name in enumerate(WEEKDAYS):
            tk.Label(self.grid_body, text=name, bg="white", fg=MUTED,
                     font=(field.font_family, 9)).grid(row=0, column=column)
        self.days = []
        self._draw()
        self.bind("<Escape>", self._escape)
        self.bind("<Return>", self._enter)
        self.bind("<FocusOut>", lambda _: self.after_idle(self._check_focus))

    def _button(self, parent, text, command, *, fg=INK, bg="white"):
        return tk.Button(parent, text=text, command=command, width=3, bd=0, relief="flat",
                         font=(self.field.font_family, 10), bg=bg, fg=fg, takefocus=True,
                         highlightthickness=1, highlightcolor=ACCENT, highlightbackground=bg,
                         activebackground="#dcebe5", activeforeground=INK)

    def _move(self, delta):
        year, month = divmod(self.month.year * 12 + self.month.month - 1 + delta, 12)
        if 1 <= year <= 9999:
            self.month = date(year, month + 1, 1)
            self._draw()

    def _draw(self):
        for button in self.days:
            button.destroy()
        self.days.clear()
        self.heading.configure(text=f"{MONTHS[self.month.month - 1]} {self.month.year}")
        month_index = (self.month.year - 1) * 12 + self.month.month - 1
        for delta, button in self.nav.items():
            button.configure(state="normal" if 0 <= month_index + delta < 9999 * 12 else "disabled")
        first_weekday, day_count = calendar.monthrange(self.month.year, self.month.month)
        for day in range(1, day_count + 1):
            when = self.month.replace(day=day)
            selected = when == self.selected
            button = self._button(self.grid_body, day, lambda value=when: self._choose(value),
                                  fg="white" if selected else INK, bg=ACCENT if selected else "white")
            row, column = divmod(first_weekday + day - 1, 7)
            button.grid(row=row + 1, column=column)
            self.days.append(button)
            if day == 1 or when == (self.selected or date.today()):
                self.initial_day = button

    def _choose(self, value):
        self.field.variable.set(format_date(value))
        self.field._dismiss(restore_focus=True)

    def _enter(self, event):
        if isinstance(event.widget, tk.Button):
            event.widget.invoke()
        return "break"

    def _escape(self, _event):
        self.field._dismiss(restore_focus=True)
        return "break"

    def _check_focus(self):
        if self.field._popup is self:
            focus = str(self.tk.call("focus", "-displayof", self))
            if focus != str(self) and not focus.startswith(f"{self}."):
                self.field._dismiss()
