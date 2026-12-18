"""Штатный запуск окна отчёта с фоновым сбором из 1С."""

import os
import tkinter as tk
from functools import partial
from pathlib import Path
from queue import Empty, SimpleQueue
from threading import Thread
from time import monotonic
from tkinter import messagebox

from .report_window import ACCENT, MUTED, ReportWindow


def create_root():
    if os.name == "nt":
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    return tk.Tk()


def submit_report(window, first, last, *, directory, collect):
    companies = window.companies.selected()
    events = SimpleQueue()
    status = window.status
    status.unbind("<Button-1>")
    status.unbind("<Return>")
    stage = "Подготовка к сбору…"
    started = monotonic()
    status.configure(text=stage, fg=MUTED, cursor="", takefocus=False,
                     wraplength=max(window.button.winfo_reqwidth(), window.button.winfo_width()), justify="left")

    def progress(text):
        events.put(("progress", text))

    def worker():
        try:
            path = collect(first, last, directory, progress=progress, companies=companies)
            events.put(("saved", path))
        except Exception as exc:
            events.put(("error", str(exc) or type(exc).__name__))

    def offer_file(path):
        def open_file(_event):
            try:
                os.startfile(path)
            except OSError as exc:
                messagebox.showerror("Не удалось открыть отчёт", str(exc), parent=window.root)
            return "break"

        window.finish(f"Открыть сохранённый отчёт\n{path}")
        status.configure(fg=ACCENT, cursor="hand2", takefocus=True)
        status.bind("<Button-1>", open_file)
        status.bind("<Return>", open_file)

    def poll():
        nonlocal stage, started
        while True:
            try:
                state, value = events.get_nowait()
            except Empty:
                seconds = int(monotonic() - started)
                text = stage if seconds < 3 else f"{stage} ({seconds} с)"
                if status.cget("text") != text:
                    status.configure(text=text)
                window.root.after(100, poll)
                return
            if state == "saved":
                offer_file(value)
                return
            if state == "error":
                window.finish(f"Сбор прерван. {value}\nДля повтора нажмите «Создать отчёт».")
                return
            if value != stage:
                stage = value
                started = monotonic()

    Thread(target=worker, name="collect-report", daemon=False).start()
    window.root.after(100, poll)


def run(directory: Path) -> int:
    from open_1c import collect_period

    root = create_root()
    window = ReportWindow(root, partial(submit_report, directory=directory, collect=collect_period))
    window.status.configure(text=f"Папка сохранения — {directory.name or directory}")
    root.mainloop()
    return 0
