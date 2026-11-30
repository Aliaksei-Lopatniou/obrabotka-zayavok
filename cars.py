"""Автомобили для выезда: название и гос. номер (шаблоны/автомобили.xlsx)."""
import re
from dataclasses import dataclass
from pathlib import Path

import openpyxl

from materials import TEMPLATES_DIR

CARS_XLSX = TEMPLATES_DIR / "автомобили.xlsx"


@dataclass(frozen=True)
class Car:
    name: str
    number: str = ""

    @property
    def label(self) -> str:
        """Как показывается в списке выбора и в {%автомобиль_полностью%}."""
        return f"{self.name} {self.number}".strip()


def _clean(v) -> str:
    return " ".join(str(v or "").split())


def _norm(v) -> str:
    return re.sub(r"[^a-zа-яё]", "", str(v or "").lower().replace("ё", "е"))


def load_cars(path: Path = CARS_XLSX) -> list[Car]:
    """Первый лист. Колонки ищутся по заголовку: «название»/«марка»/«модель» и
    «номер»/«гос»; без заголовка — первая колонка название, вторая номер."""
    if not path.is_file():
        return []
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    finally:
        wb.close()

    cols = {"name": 0, "number": 1}
    start = 0
    for i, row in enumerate(rows[:20]):
        n = [_norm(v) for v in row]
        found = {}
        for c, t in enumerate(n):
            if any(k in t for k in ("назв", "марк", "модел", "автомоб")):
                found.setdefault("name", c)
            elif "номер" in t or "гос" in t:
                found.setdefault("number", c)
        if found:
            cols.update(found)
            start = i + 1
            break

    out: list[Car] = []
    for row in rows[start:]:
        get = lambda k: _clean(row[cols[k]]) if cols[k] < len(row) else ""  # noqa: E731
        car = Car(get("name"), get("number"))
        if car.name and all(c.label != car.label for c in out):
            out.append(car)
    return out


if __name__ == "__main__":
    for c in load_cars():
        print(c)
