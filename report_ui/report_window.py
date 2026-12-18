"""Окно выбора периода финансового отчёта."""

import calendar
from datetime import date, timedelta
import tkinter as tk
from tkinter import font, ttk

from .company_picker import CompanyPicker
from .date_field import ACCENT, INK, MONTHS, MUTED, DateField, format_date, parse_date


class ReportWindow:
    def __init__(self, root, submit, *, preview=False):
        self.root = root
        self.submit = submit
        self.busy = False
        self.unpin_timer = None
        self.root.title("Отчёт по ТС — предпросмотр" if preview else "Финансовый отчёт по ТС")
        self.root.configure(background="white")
        self.root.resizable(False, False)
        families = set(font.families(root))
        self.font = next((f for f in ("Inter", "Roboto", "Segoe UI") if f in families), "TkDefaultFont")
        root.option_add("*TCombobox*Listbox.font", (self.font, 11))
        style = ttk.Style(root)
        style.theme_use("clam")
        style.configure("Month.TCombobox", padding=(10, 7), arrowsize=14,
                        bordercolor="#a9bbba", arrowcolor=ACCENT, background="#f7faf9")
        style.map("Month.TCombobox", fieldbackground=[("readonly", "white")],
                  foreground=[("readonly", INK)], selectbackground=[("readonly", "white")],
                  selectforeground=[("readonly", INK)], bordercolor=[("focus", ACCENT)])
        style.configure("Year.TSpinbox", padding=(10, 7), arrowsize=14, fieldbackground="white",
                        bordercolor="#a9bbba", foreground=INK, arrowcolor=ACCENT, background="#f7faf9")
        style.configure("Create.TButton", font=(self.font, 11, "bold"), padding=(12, 9),
                        background=ACCENT, foreground="white", borderwidth=0, focuscolor="white")
        style.map("Create.TButton", background=[("disabled", "#dce9e5"), ("pressed", "#094d42"),
                                               ("active", "#0d584d")],
                  foreground=[("disabled", "#415e57")])

        body = tk.Frame(root, bg="white", padx=26, pady=23)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        header = tk.Frame(body, bg="white")
        header.grid(row=0, column=0, sticky="ew")
        icon = tk.Canvas(header, width=42, height=42, bg="#e6f1ed", highlightthickness=0)
        icon.pack(side="left", padx=(0, 12))
        icon.create_polygon(13, 8, 25, 8, 31, 14, 31, 33, 13, 33, fill="white", outline=ACCENT, width=2)
        icon.create_line([25, 8, 25, 14, 31, 14], fill=ACCENT, width=2)
        for y in (19, 23, 27):
            icon.create_line(17, y, 27, y, fill=ACCENT)
        self.label(header, "Финансовый отчёт по ТС", 17, bold=True).pack(side="left")
        self.label(body, "При необходимости 1С попросит войти в браузере.", 10, color=MUTED).grid(
            row=1, column=0, sticky="w", pady=(12, 18))

        fields = tk.Frame(body, bg="white")
        fields.grid(row=2, column=0, sticky="ew")
        for col in (0, 1):
            fields.columnconfigure(col, weight=1, uniform="dates")
        self.label(fields, "С", 10, bold=True).grid(row=0, column=0, sticky="w", pady=(0, 5))
        self.label(fields, "По", 10, bold=True).grid(row=0, column=1, sticky="w", padx=(6, 0), pady=(0, 5))
        previous = date.today().replace(day=1) - timedelta(days=1)
        self.start_date = tk.StringVar(root, format_date(previous.replace(day=1)))
        self.end_date = tk.StringVar(root, format_date(previous))
        self.start_field = DateField(fields, self.start_date, self.font)
        self.end_field = DateField(fields, self.end_date, self.font)
        self.start_field.grid(row=1, column=0, sticky="ew", padx=(0, 6))
        self.end_field.grid(row=1, column=1, sticky="ew", padx=(6, 0))

        actions = tk.Frame(body, bg="white")
        actions.grid(row=3, column=0, sticky="ew", pady=(5, 12))
        actions.columnconfigure(0, weight=1)
        self.period_label = self.label(actions, "", 10, color=MUTED)
        self.period_label.grid(row=0, column=0, sticky="w")
        self.shortcut = tk.Button(
            actions, text="Выбрать месяц…", command=self.toggle_preset, font=(self.font, 10),
            bg="white", fg=ACCENT, activebackground="#e6f1ed", activeforeground=ACCENT,
            relief="flat", borderwidth=0, cursor="hand2", padx=3, pady=4,
        )
        self.shortcut.grid(row=0, column=1, sticky="e")

        self.preset = tk.Frame(body, bg="white")
        self.preset.columnconfigure(0, weight=1)
        self.month = tk.StringVar(root, MONTHS[previous.month - 1])
        self.year = tk.StringVar(root, str(previous.year))
        self.month_box = ttk.Combobox(self.preset, state="readonly", textvariable=self.month, width=10,
                                      style="Month.TCombobox", font=(self.font, 11), values=MONTHS)
        self.month_box.grid(row=0, column=0, sticky="ew")
        self.year_box = ttk.Spinbox(self.preset, from_=1, to=9999, width=5, textvariable=self.year,
                                    style="Year.TSpinbox", font=(self.font, 11))
        self.year_box.grid(row=0, column=1, padx=(8, 8))
        self.apply_button = ttk.Button(self.preset, text="Применить", command=self.apply_preset)
        self.apply_button.grid(row=0, column=2, sticky="e")
        self.companies = CompanyPicker(body, self)
        self.companies.grid(row=5, column=0, sticky="ew", pady=(1, 16))
        self.button = ttk.Button(body, text="Создать отчёт", style="Create.TButton", command=self.start)
        self.button.grid(row=6, column=0, sticky="ew")
        self.status = self.label(body, "Папка сохранения — рядом со скриптом", 10, color=MUTED)
        self.status.grid(row=7, column=0, sticky="w", pady=(10, 0))
        for variable in (self.start_date, self.end_date):
            variable.trace_add("write", self.refresh_period)
        for variable in (self.month, self.year):
            variable.trace_add("write", self.sync_preset)
        self.refresh_period()
        root.bind("<Return>", self.enter)

    def label(self, parent, text, size, *, bold=False, color=INK):
        return tk.Label(parent, text=text, anchor="w", bg="white", fg=color, padx=0, pady=0,
                        font=(self.font, size, "bold" if bold else "normal"))

    def period(self):
        first = parse_date(self.start_date.get())
        last = parse_date(self.end_date.get())
        if first is None or last is None or first > last:
            return None
        return first, last

    def refresh_period(self, *_):
        period = self.period()
        if self.preset.winfo_manager() and self.preset_start() is None:
            text = "Введите год четырьмя цифрами."
            period = None
        elif period:
            text = "Обе даты включительно"
        elif not parse_date(self.start_date.get()) or not parse_date(self.end_date.get()):
            text = "Введите даты как ДД.ММ.ГГГГ."
        else:
            text = "Начало позже окончания."
        self.period_label.configure(text=text, fg=MUTED if period else "#a1392b")
        selected = self.companies.selected()
        self.companies.hint.configure(text="" if selected else "Выберите хотя бы одну")
        self.button.configure(state="normal" if period and selected and not self.busy else "disabled")

    def toggle_preset(self):
        if self.busy:
            return
        if self.preset.winfo_manager():
            self.hide_preset()
            return
        selected = parse_date(self.start_date.get()) or date.today()
        self.month.set(MONTHS[selected.month - 1])
        self.year.set(f"{selected.year:04d}")
        self.preset.grid(row=4, column=0, sticky="ew", pady=(0, 12))
        self.shortcut.configure(text="Скрыть")
        self.month_box.focus_set()

    def hide_preset(self):
        self.preset.grid_remove()
        self.shortcut.configure(text="Выбрать месяц…")
        self.refresh_period()

    def preset_start(self):
        year = self.year.get().strip()
        if len(year) != 4 or not year.isascii() or not year.isdigit() or int(year) == 0:
            return None
        return date(int(year), MONTHS.index(self.month.get()) + 1, 1)

    def sync_preset(self, *_):
        if not self.preset.winfo_manager():
            return
        first = self.preset_start()
        if first is None:
            self.refresh_period()
            return
        self.start_date.set(format_date(first))
        self.end_date.set(format_date(first.replace(day=calendar.monthrange(first.year, first.month)[1])))

    def apply_preset(self):
        if self.busy:
            return
        if self.preset_start() is None:
            self.year_box.focus_set()
            return
        self.sync_preset()
        self.hide_preset()
        self.button.focus_set()

    def enter(self, event):
        if event.widget in (self.year_box, self.apply_button):
            self.apply_preset()
            return "break"
        if event.widget in (self.start_field.entry, self.end_field.entry, self.button):
            self.start()
            return "break"

    def start(self):
        period = self.period()
        if self.busy or period is None or self.button.instate(["disabled"]):
            return
        if self.unpin_timer is not None:
            self.root.after_cancel(self.unpin_timer)
            self.unpin()
        self.busy = True
        self.hide_preset()
        self.start_field.set_enabled(False)
        self.end_field.set_enabled(False)
        self.companies.set_enabled(False)
        self.shortcut.configure(state="disabled")
        self.refresh_period()
        self.submit(self, *period)

    def finish(self, text):
        self.busy = False
        self.start_field.set_enabled(True)
        self.end_field.set_enabled(True)
        self.companies.set_enabled(True)
        self.shortcut.configure(state="normal")
        self.status.configure(text=text)
        self.refresh_period()
        self.root.deiconify()
        self.root.attributes("-topmost", True)
        self.root.lift()
        self.unpin_timer = self.root.after(3000, self.unpin)

    def unpin(self):
        self.root.attributes("-topmost", False)
        self.unpin_timer = None
