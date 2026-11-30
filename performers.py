"""Исполнители работ: ФИО и должность, в т.ч. в дательном падеже (шаблоны/исполнители.xlsx)."""
import re
from dataclasses import dataclass
from pathlib import Path

import openpyxl

from materials import TEMPLATES_DIR

PERFORMERS_XLSX = TEMPLATES_DIR / "исполнители.xlsx"
PERFORMERS_TXT = TEMPLATES_DIR / "исполнители.txt"  # старый формат: только ФИО


@dataclass(frozen=True)
class Performer:
    fio: str
    position: str = ""
    fio_dp: str = ""        # дательный падеж: «Иванову И.И.»
    position_dp: str = ""   # «ведущему инженеру»


def _clean(v) -> str:
    return " ".join(str(v or "").split())


def _norm(v) -> str:
    return re.sub(r"[^a-zа-яё]", "", str(v or "").lower().replace("ё", "е"))


def _is_dative(h: str) -> bool:
    return any(k in h for k in ("дат", "дп", "кому"))


def load_performers_xlsx(path: Path = PERFORMERS_XLSX) -> list[Performer]:
    """Ищет строку заголовка с «ФИО»/«Должность» (по ним определяет колонки).
    Без заголовка колонки берутся по порядку: ФИО, должность, ФИО (дат.), должность (дат.)."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    finally:
        wb.close()

    cols = {"fio": 0, "position": 1, "fio_dp": 2, "position_dp": 3}
    start = 0
    for i, row in enumerate(rows[:20]):
        n = [_norm(v) for v in row]
        if not any("фио" in t or "фамил" in t for t in n):
            continue
        found = {}
        for c, t in enumerate(n):
            if "фио" in t or "фамил" in t:
                found.setdefault("fio_dp" if _is_dative(t) else "fio", c)
            elif "должн" in t:
                found.setdefault("position_dp" if _is_dative(t) else "position", c)
        cols.update(found)
        start = i + 1
        break

    out: list[Performer] = []
    for row in rows[start:]:
        get = lambda k: _clean(row[cols[k]]) if cols[k] < len(row) else ""  # noqa: E731
        fio = get("fio")
        if not fio or any(p.fio == fio for p in out):
            continue
        out.append(Performer(fio, get("position"), get("fio_dp"), get("position_dp")))
    return out


def load_performers_txt(path: Path = PERFORMERS_TXT) -> list[Performer]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp1251")  # файл сохранён «Блокнотом» в ANSI
    out: list[Performer] = []
    for line in text.splitlines():
        fio = _clean(line)
        if fio and all(p.fio != fio for p in out):
            out.append(Performer(fio))
    return out


def load_performers() -> list[Performer]:
    """Исполнители из исполнители.xlsx; если там пусто — из старого исполнители.txt."""
    if PERFORMERS_XLSX.is_file():
        items = load_performers_xlsx()
        if items:
            return items
    if PERFORMERS_TXT.is_file():
        return load_performers_txt()
    return []


if __name__ == "__main__":
    import sys

    items = load_performers_xlsx(Path(sys.argv[1])) if len(sys.argv) > 1 else load_performers()
    for p in items:
        print(p)
