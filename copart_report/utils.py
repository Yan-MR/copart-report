from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

CENT = Decimal("0.01")
MONTH_NAMES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]


def normalize_header(value: Any) -> str:
    text = "" if value is None else str(value)
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower().strip()
    text = text.replace("º", "o").replace("°", "o")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_matricula(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).strip()
    if not text:
        return ""
    text = text.replace("\u00a0", " ").strip()
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    digits = re.sub(r"\D", "", text)
    if digits:
        return digits.lstrip("0") or "0"
    return text


def normalize_rubrica(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).strip().upper()
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    return re.sub(r"[^0-9A-Z]", "", text)


def money_to_decimal(value: Any) -> Decimal:
    if value is None or value == "":
        return Decimal("0.00")
    if isinstance(value, Decimal):
        return value.quantize(CENT, rounding=ROUND_HALF_UP)
    if isinstance(value, (int, float)):
        return Decimal(str(value)).quantize(CENT, rounding=ROUND_HALF_UP)

    text = str(value).strip()
    if not text:
        return Decimal("0.00")

    negative = text.startswith("(") and text.endswith(")")
    text = text.replace("R$", "").replace(" ", "").replace("\u00a0", "")
    text = text.strip("()")

    if "," in text:
        text = text.replace(".", "").replace(",", ".")

    try:
        amount = Decimal(text)
    except InvalidOperation:
        cleaned = re.sub(r"[^0-9.-]", "", text)
        amount = Decimal(cleaned or "0")

    if negative:
        amount = -amount
    return amount.quantize(CENT, rounding=ROUND_HALF_UP)


def parse_excel_date(value: Any) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return _excel_serial_date(value)
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = str(value).strip()
    if not text:
        return None

    if re.fullmatch(r"\d+(?:\.\d+)?", text):
        serial = float(text)
        if 1 <= serial <= 2_958_465:
            return _excel_serial_date(serial)

    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass

    return None


def _excel_serial_date(value: int | float) -> date:
    return (datetime(1899, 12, 30) + timedelta(days=float(value))).date()


def label_month(month: "MonthKeyLike") -> str:
    return f"{MONTH_NAMES[month.month - 1]}/{str(month.year)[-2:]}"


def parse_month_input(text: str) -> tuple[int, int]:
    value = text.strip().lower()
    if not value:
        raise ValueError("Informe um mes no formato MM/AAAA.")

    match = re.fullmatch(r"(\d{1,2})[/.-](\d{2}|\d{4})", value)
    if match:
        month = int(match.group(1))
        year = int(match.group(2))
        if year < 100:
            year += 2000
        _validate_month_year(month, year)
        return year, month

    match = re.fullmatch(r"(\d{4})[/.-](\d{1,2})", value)
    if match:
        year = int(match.group(1))
        month = int(match.group(2))
        _validate_month_year(month, year)
        return year, month

    names = {name: index + 1 for index, name in enumerate(MONTH_NAMES)}
    match = re.fullmatch(r"([a-z]{3})[/.-](\d{2}|\d{4})", value)
    if match and match.group(1) in names:
        month = names[match.group(1)]
        year = int(match.group(2))
        if year < 100:
            year += 2000
        return year, month

    raise ValueError("Use MM/AAAA, AAAA-MM ou mes/AA. Exemplo: 09/2025.")


def month_range(start: "MonthKeyLike", end: "MonthKeyLike") -> list["MonthKeyLike"]:
    from .models import MonthKey

    if (end.year, end.month) < (start.year, start.month):
        raise ValueError("O mes final nao pode ser anterior ao mes inicial.")

    months: list[MonthKey] = []
    year, month = start.year, start.month
    while (year, month) <= (end.year, end.month):
        months.append(MonthKey(year, month))
        month += 1
        if month == 13:
            month = 1
            year += 1
    return months


def default_output_path(output_dir: Path) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return output_dir / f"relatorio_copart_{stamp}.xlsx"


def _validate_month_year(month: int, year: int) -> None:
    if not 1 <= month <= 12:
        raise ValueError("Mes invalido.")
    if year < 1900:
        raise ValueError("Ano invalido.")


class MonthKeyLike:
    year: int
    month: int
