"""Адрес веб-клиента хранится только в локальной конфигурации."""

import json
import os
import re
import sys
from pathlib import Path
from urllib.parse import urlsplit

from report_companies import ALPHA, BETA, COMPANIES, GAMMA


def read_origin(path: Path | None) -> str:
    try:
        origin = path.read_text(encoding="utf-8-sig").strip().removesuffix("/") if path else None
    except FileNotFoundError:
        origin = None
    if origin is None:
        # Зарезервированный домен для тестов и работы с готовыми выгрузками.
        return "https://one-c.example.invalid:8443"
    if not re.fullmatch(r"https://[a-zA-Z0-9.-]+(?::[0-9]{1,5})?", origin):
        raise ValueError("В one_c_origin.txt укажите только https://сервер и при необходимости порт.")
    if urlsplit(origin).port == 0:
        raise ValueError("Неверный порт в one_c_origin.txt.")
    return origin


def read_settings(path: Path | None):
    """Локальное соответствие псевдонимов публикациям и группам подразделений."""
    try:
        settings = json.loads(path.read_text(encoding="utf-8-sig")) if path else {}
    except FileNotFoundError:
        settings = {}
    if not isinstance(settings, dict) or settings.keys() - {"bases", "rent", "buyout"}:
        raise ValueError("Проверьте параметры one_c_local.json.")
    bases = settings.get("bases", {})
    if not isinstance(bases, dict) or bases.keys() - set(COMPANIES):
        raise ValueError("Неизвестная база в one_c_local.json.")
    names = {key: bases.get(key, key) for key in COMPANIES}
    if any(not isinstance(value, str) or not re.fullmatch(r"[a-zA-Z0-9_-]+", value) for value in names.values()):
        raise ValueError("В bases укажите только имена публикаций без адреса и пути.")
    if len(set(name.casefold() for name in names.values())) != len(names):
        raise ValueError("Имена публикаций должны различаться.")
    rent = settings.get("rent", ["Аренда 1", "Аренда 2", "Аренда 3", "Аренда 4"])
    buyout = settings.get("buyout", ["Выкуп", "Выкуп 2"])
    if not isinstance(rent, list) or not isinstance(buyout, list) or len(rent) != 4 or len(buyout) != 2:
        raise ValueError("Укажите четыре подразделения аренды и два подразделения выкупа.")
    units = rent + buyout
    if (any(not isinstance(unit, str) or not unit or unit != " ".join(unit.split())
            or re.search('[;"«»]', unit) for unit in units)
            or len({unit.casefold().replace("ё", "е") for unit in units}) != len(units)
            or any(unit.casefold() == "аренда" for unit in buyout)):
        raise ValueError("Проверьте названия и уникальность подразделений.")
    return names, tuple(rent), tuple(buyout)


# В режиме PyInstaller __file__ указывает внутрь временной распаковки.
CONFIG_DIR = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
DEMO = os.environ.get("FIN_REPORT_DEMO") == "1"
ORIGIN = read_origin(None if DEMO else CONFIG_DIR / "one_c_origin.txt")
BASES, RENT_UNITS, BUYOUT_UNITS = read_settings(None if DEMO else CONFIG_DIR / "one_c_local.json")
ALPHA_URL = f"{ORIGIN}/{BASES[ALPHA]}/ru/"
BETA_URL = f"{ORIGIN}/{BASES[BETA]}/"
GAMMA_URL = f"{ORIGIN}/{BASES[GAMMA]}/ru/"


def database_name(url: str) -> str:
    return {ALPHA_URL: ALPHA, BETA_URL: BETA, GAMMA_URL: GAMMA}.get(url, "1С")
