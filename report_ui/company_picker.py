"""Выбор баз для одного задания 1С."""

import tkinter as tk
from tkinter import ttk

from report_companies import COMPANIES

from .date_field import ACCENT, INK


def _check_icon(root, size, selected, disabled):
    icon = tk.PhotoImage(master=root, width=size, height=size)
    edge = "#bdcbc9" if disabled else ACCENT if selected else "#819a98"
    fill = edge if selected else "white"
    for y in range(size):
        for x in range(size):
            u, v = (x + .5) / size, (y + .5) / size
            inset = min(u, v, 1 - u, 1 - v)
            corner = min(u, 1 - u) + min(v, 1 - v)
            if corner < .12:
                continue
            color = edge if inset < .07 or corner < .21 else fill
            if selected and .16 < u < .86 and abs(v - (.71 - abs(u - .4))) < .088:
                color = "white"
            icon.put(color, (x, y))
    return icon


class CompanyPicker(tk.Frame):
    def __init__(self, parent, window):
        super().__init__(parent, bg="white")
        root = window.root
        heading = tk.Frame(self, bg="white")
        heading.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 6))
        window.label(heading, "Базы для выгрузки", 10, bold=True).pack(side="left")
        self.hint = window.label(heading, "", 10, color="#a1392b")
        self.hint.pack(side="right")
        style = ttk.Style(root)
        size = max(15, round(root.winfo_fpixels("12p")))
        if "Base.indicator" not in style.element_names():
            # Стиль принадлежит окну Tk и должен сохранять сами изображения.
            icons = root.company_check_icons = [
                _check_icon(root, size, checked, disabled)
                for disabled in (False, True) for checked in (False, True)
            ]
            style.element_create("Base.indicator", "image", icons[0],
                                 ("disabled", "selected", icons[3]),
                                 ("disabled", icons[2]), ("selected", icons[1]),
                                 width=size + 7, sticky="w")
        style.layout("Base.TCheckbutton", [("Checkbutton.padding", {"children": [
            ("Base.indicator", {"side": "left", "sticky": "w"}),
            ("Checkbutton.focus", {"side": "left", "children": [
                ("Checkbutton.label", {"sticky": "nswe"})]})]})])
        style.configure("Base.TCheckbutton", font=(window.font, 11), foreground=INK,
                        background="white", padding=(0, 3), focuscolor=ACCENT)
        style.map("Base.TCheckbutton", foreground=[("disabled", "#607977")])
        self.choices = {}
        self.checks = {}
        for col, name in enumerate(COMPANIES):
            self.columnconfigure(col, weight=1)
            choice = self.choices[name] = tk.BooleanVar(root, True)
            check = ttk.Checkbutton(self, text=name, style="Base.TCheckbutton",
                                    cursor="hand2", variable=choice)
            check.grid(row=1, column=col, sticky=("w", "", "e")[col])
            self.checks[name] = check
            choice.trace_add("write", window.refresh_period)

    def selected(self):
        return tuple(name for name, value in self.choices.items() if value.get())

    def set_enabled(self, enabled):
        for check in self.checks.values():
            check.configure(state="normal" if enabled else "disabled")
