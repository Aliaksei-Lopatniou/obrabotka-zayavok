"""Исполнители работ: ФИО и должность в именительном, дательном и творительном падежах
(шаблоны/исполнители.xlsx)."""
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
    fio_tp: str = ""        # творительный падеж: «Ивановым И.И.»
    position_tp: str = ""   # «ведущим инженером»
    fio_rp: str = ""        # родительный падеж: «Иванова И.И.»
    position_rp: str = ""   # «ведущего инженера»


def _clean(v) -> str:
    return " ".join(str(v or "").split())


def _norm(v) -> str:
    return re.sub(r"[^a-zа-яё]", "", str(v or "").lower().replace("ё", "е"))


def _case(h: str) -> str:
    """Суффикс падежа по заголовку колонки: «_dp» (дательный), «_rp» (родительный),
    «_tp» (творительный) или "" (именительный)."""
    if any(k in h for k in ("дат", "дп", "кому")):
        return "_dp"
    if any(k in h for k in ("род", "рп", "кого")):
        return "_rp"
    if any(k in h for k in ("твор", "тп", "кем")):
        return "_tp"
    return ""


def load_performers_xlsx(path: Path = PERFORMERS_XLSX) -> list[Performer]:
    """Ищет строку заголовка с «ФИО»/«Должность» (по ним определяет колонки).
    Падеж колонки — по заголовку: «ФИО дп», «должность рп», «ФИО тп»… Без заголовка
    колонки берутся по порядку: ФИО, должность, ФИО (дат.), должность (дат.)."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    finally:
        wb.close()

    cols: dict[str, int] = {"fio": 0, "position": 1, "fio_dp": 2, "position_dp": 3}
    start = 0
    for i, row in enumerate(rows[:20]):
        n = [_norm(v) for v in row]
        if not any("фио" in t or "фамил" in t for t in n):
            continue
        found = {}
        for c, t in enumerate(n):
            if "фио" in t or "фамил" in t:
                found.setdefault("fio" + _case(t), c)
            elif "должн" in t:
                found.setdefault("position" + _case(t), c)
        cols = found  # есть заголовок — берём только найденные колонки
        start = i + 1
        break

    out: list[Performer] = []
    for row in rows[start:]:
        get = lambda k: _clean(row[cols[k]]) if k in cols and cols[k] < len(row) else ""  # noqa: E731
        fio = get("fio")
        if not fio or any(p.fio == fio for p in out):
            continue
        out.append(Performer(fio, get("position"), get("fio_dp"), get("position_dp"),
                             get("fio_tp"), get("position_tp"), get("fio_rp"), get("position_rp")))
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
