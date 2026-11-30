"""Подстановка переменных {%имя%} в шаблоны Word и Excel (через сами Word/Excel)."""
import re
import shutil
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import pythoncom
import win32com.client

from materials import TEMPLATES_DIR
from performers import Performer

READY_DIR = TEMPLATES_DIR / "готовый отчет"
VAR_RE = re.compile(r"\{%\s*([^{}%]+?)\s*%\}")

WORD_EXT = {".doc", ".docx", ".docm", ".rtf"}
EXCEL_EXT = {".xls", ".xlsx", ".xlsm"}

# Поле заявки → имя переменной
FIELD_VARS: dict[str, str] = {
    "contract_date": "договор_дата",
    "contract_number": "договор_номер",
    "outgoing_number": "исх_номер",
    "outgoing_date": "исх_дата",
    "division": "подразделение",
    "address": "адрес",
    "equipment": "оборудование",
    "model": "модель",
    "inventory_number": "инвентарный_номер",
    "serial_number": "заводской_номер",
    "reason": "причина_вызова",
    "attachment": "приложение",
    "applicant_position": "заявитель_должность",
    "applicant_name": "заявитель_имя",
    "applicant_surname": "заявитель_фамилия",
    "applicant_phone": "заявитель_телефон",
    "email": "email",
    "contact_name": "контакт_имя",
    "contact_phone": "контакт_телефон",
    "replacement": "подменное_оборудование",
    "request_date": "дата_заявки",
    "signer_position": "подписант_должность",
    "signer_name": "подписант",
}

MAX_PERFORMERS = 10  # сколько нумерованных переменных исполнителей заполняется

# Части сведений об исполнителе: суффикс переменной → (описание, функция)
_PERSON_PARTS: dict[str, tuple[str, object]] = {
    "фио": ("ФИО (кто?): Иванов И.И.", lambda p: p.fio),
    "должность": ("должность (кто?): инженер", lambda p: p.position),
    "фио_дп": ("ФИО в дательном падеже (кому?): Иванову И.И.", lambda p: p.fio_dp),
    "должность_дп": ("должность в дательном падеже (кому?): инженеру", lambda p: p.position_dp),
}

PERFORMER_VARS: dict[str, str] = {
    **{f"исполнитель_{k}": f"Первый исполнитель — {d}" for k, (d, _) in _PERSON_PARTS.items()},
    **{f"исполнительN_{k}": f"Вместо N — номер исполнителя по порядку (1–{MAX_PERFORMERS}), "
                            f"например исполнитель2_{k}: {d}; нет такого — пусто"
       for k, (d, _) in _PERSON_PARTS.items()},
    "исполнители_фио": "Все исполнители через запятую: Иванов И.И., Петров П.П.",
    "исполнители_фио_дп": "Все в дательном падеже: Иванову И.И., Петрову П.П.",
    "исполнители_должность_фио": "Все с должностями: инженер Иванов И.И., техник Петров П.П.",
    "исполнители_должность_фио_дп": "Все с должностями в дательном падеже: "
                                    "инженеру Иванову И.И., технику Петрову П.П.",
    "исполнители_количество": "Число исполнителей: 2",
}

CAR_VARS: dict[str, str] = {
    "автомобиль": "Название автомобиля",
    "автомобиль_номер": "Гос. номер автомобиля",
    "автомобиль_полностью": "Название и гос. номер через пробел",
}

OTHER_VARS: dict[str, str] = {
    "вид_работ": "Вид работ: Установка / Переустановка / Ремонт",
    "дата_отчета": "Дата формирования отчёта, ДД.ММ.ГГГГ",
}

# Файл-инструкция по переменным: рядом с шаблонами, но не в «готовый отчет»
# (всё из «готовый отчет» копируется в каждый отчёт).
INSTRUCTION_FILE = TEMPLATES_DIR / "переменные для шаблонов.txt"


def var_key(name: str) -> str:
    return re.sub(r"\s+", "_", name.strip().lower().replace("ё", "е"))


def _tok(k: str) -> str:
    return "{%" + k + "%}"


def variable_groups() -> list[tuple[str, list[tuple[str, str]]]]:
    """[(группа, [(имя переменной, описание)])] — для справки и инструкции."""
    from request_parser import FIELDS
    titles = {f.key: f.title for f in FIELDS}
    return [
        ("Данные из заявки (распознаются из PDF, правятся в программе)",
         [(v, titles.get(k, k)) for k, v in FIELD_VARS.items()]),
        ("Исполнители (выбираются в программе, один или несколько; "
         "список — шаблоны\\исполнители.xlsx)",
         list(PERFORMER_VARS.items())),
        ("Автомобиль (выбирается в программе, список — шаблоны\\автомобили.xlsx)",
         list(CAR_VARS.items())),
        ("Прочее", list(OTHER_VARS.items())),
    ]


def variables_help() -> list[tuple[str, str]]:
    """(переменная, описание) — для справки в программе."""
    return [(_tok(k), d) for _, items in variable_groups() for k, d in items]


def build_values(data: dict[str, str], performers, work_type: str, car=None) -> dict:
    """performers — список исполнителей по порядку (или один Performer)."""
    if performers is None:
        people: list[Performer] = []
    elif isinstance(performers, Performer):
        people = [performers]
    else:
        people = [p for p in performers if p and p.fio]
    empty = Performer("")

    def joined(fn) -> str:
        return ", ".join(x for x in (" ".join(fn(p).split()) for p in people) if x)

    values = {
        "исполнители_фио": joined(lambda p: p.fio),
        "исполнители_фио_дп": joined(lambda p: p.fio_dp),
        "исполнители_должность_фио": joined(lambda p: f"{p.position} {p.fio}"),
        "исполнители_должность_фио_дп": joined(lambda p: f"{p.position_dp} {p.fio_dp}"),
        "исполнители_количество": str(len(people)) if people else "",
    }
    for k, (_, get) in _PERSON_PARTS.items():
        values[f"исполнитель_{k}"] = get(people[0] if people else empty)
        for n in range(1, MAX_PERFORMERS + 1):
            values[f"исполнитель{n}_{k}"] = get(people[n - 1] if n <= len(people) else empty)
    values.update({
        "автомобиль": car.name if car else "",
        "автомобиль_номер": car.number if car else "",
        "автомобиль_полностью": car.label if car else "",
        "вид_работ": work_type,
        "дата_отчета": date.today().strftime("%d.%m.%Y"),
    })
    for key, var in FIELD_VARS.items():
        values[var] = data.get(key, "")
    return {var_key(k): str(v or "") for k, v in values.items()}


def instruction_text(examples: dict[str, str] | None = None) -> str:
    """Текст инструкции по переменным. examples — значения для колонки «пример»."""
    lines = [
        "ПЕРЕМЕННЫЕ ДЛЯ ШАБЛОНОВ ОТЧЁТА",
        "=" * 60,
        "",
        "Как пользоваться",
        "-" * 60,
        "1. Шаблоны (Word .doc/.docx/.rtf и Excel .xls/.xlsx) кладутся в папку",
        f"   {READY_DIR}",
        "   Все файлы оттуда копируются в папку отчёта, переменные в них заменяются.",
        "2. Переменная пишется в фигурных скобках со знаком процента:",
        "   {%исполнитель_фио%}",
        "   Регистр букв и пробелы внутри скобок не важны, «ё» = «е».",
        "3. Значение вставляется тем же шрифтом, размером и начертанием,",
        "   каким набрана сама переменная. Оформляйте переменную так, как должен",
        "   выглядеть текст (например, жирным — будет жирным).",
        "4. Переменные работают в основном тексте, таблицах, колонтитулах и надписях",
        "   Word, в ячейках Excel (не в формулах). В Excel значение вставляется",
        "   текстом: «02.11.2026» и «0445» не превратятся в дату и число.",
        "5. Если части одной переменной оформлены по-разному, значение получит",
        "   оформление её первого символа. Красное подчёркивание Word не мешает.",
        "6. Если в шаблоне опечатка (переменной нет в этом списке), она останется",
        "   в документе как есть, а программа после формирования отчёта покажет",
        "   её в списке «Не заменены неизвестные переменные».",
        "7. Пустое значение (поле не заполнено) заменяется пустым местом.",
        "",
        "Падежи есть только у исполнителей: ФИО и должность в именительном (кто?)",
        "и в дательном (кому?) падеже — их берут из исполнители.xlsx.",
        "Остальные данные вставляются так, как записаны в программе.",
        "",
        "Несколько исполнителей",
        "-" * 60,
        "В заявке можно выбрать несколько исполнителей; их порядок задаётся в программе.",
        "  {%исполнитель_фио%}   — первый исполнитель (подходит, если он один);",
        "  {%исполнитель1_фио%}, {%исполнитель2_фио%}, … — по номеру: удобно для",
        "      таблицы, где каждому исполнителю своя строка. Строки для тех, кого",
        "      не выбрали, останутся пустыми;",
        "  {%исполнители_фио%}   — все сразу через запятую, для текста.",
        "",
    ]
    for title, items in variable_groups():
        lines += [title, "-" * 60]
        width = max(len(_tok(k)) for k, _ in items) + 2
        for k, desc in items:
            row = f"{_tok(k):<{width}}{desc}"
            ex = (examples or {}).get(k.replace("исполнительN_", "исполнитель1_"), "")
            if ex:
                ex = " / ".join(x.strip() for x in ex.splitlines() if x.strip())
                row += "\n" + " " * width + f"пример: {ex}"
            lines.append(row)
        lines.append("")
    lines += [
        "Особый шаблон",
        "-" * 60,
        "Файл, имя которого начинается с «отчет_о_работе» (Word), становится",
        "«отчет_о_выполненной_работе»: после «использованы материалы:» вставляются",
        "причина вызова и «Список использованных материалов прилагается.»,",
        "на отдельной странице — таблица «Использованные материалы».",
        "Переменные в нём тоже работают.",
    ]
    return "\n".join(lines) + "\n"


def write_instruction(path: Path = INSTRUCTION_FILE,
                      examples: dict[str, str] | None = None) -> Path:
    # utf-8 с BOM — «Блокнот» и Word откроют без кракозябр
    path.write_text(instruction_text(examples), encoding="utf-8-sig")
    return path


# ---------- Word ----------

def _word_stories(doc):
    """Все части документа: основной текст, колонтитулы, надписи, сноски."""
    for story in doc.StoryRanges:
        r = story
        while r is not None:
            yield r
            try:
                r = r.NextStoryRange
            except Exception:
                r = None


def replace_in_word(doc, values: dict[str, str]) -> set[str]:
    """Заменяет {%имя%} на значения. Вставленный текст получает шрифт и стиль
    самой переменной в шаблоне. Возвращает имена неизвестных переменных."""
    unknown: set[str] = set()
    for story in list(_word_stories(doc)):
        tokens = {m.group(0): var_key(m.group(1)) for m in VAR_RE.finditer(story.Text or "")}
        for token, key in tokens.items():
            if key not in values:
                unknown.add(key)
                continue
            value = values[key].replace("\r\n", "\n").replace("\n", "\v")  # \v — разрыв строки
            for _ in range(1000):
                r = story.Duplicate
                f = r.Find
                f.ClearFormatting()
                f.Text = token
                f.Forward = True
                f.Wrap = 0  # wdFindStop
                f.MatchCase = False
                f.MatchWildcards = False
                if not f.Execute():
                    break
                r.Text = value
    return unknown


# ---------- Excel ----------

_LOOKS_NUMERIC = re.compile(r"^[\d\s.,:/+\-]+$")


def replace_in_excel(wb, values: dict[str, str]) -> set[str]:
    """Заменяет {%имя%} в ячейках-константах. Формат ячейки сохраняется."""
    unknown: set[str] = set()

    def sub(m):
        key = var_key(m.group(1))
        if key not in values:
            unknown.add(key)
            return m.group(0)
        return values[key]

    for ws in wb.Worksheets:
        used = ws.UsedRange
        data = used.Formula
        if not isinstance(data, tuple):
            data = ((data,),)
        r0, c0 = used.Row, used.Column
        for i, row in enumerate(data):
            for j, v in enumerate(row):
                if not isinstance(v, str) or "{%" not in v or v.startswith("="):
                    continue
                new = VAR_RE.sub(sub, v)
                if new == v:
                    continue
                cell = ws.Cells(r0 + i, c0 + j)
                # Excel сам превратит «02.11.2026» в дату, «0445» в число — оставляем текстом
                cell.Value = "'" + new if _LOOKS_NUMERIC.match(new) else new
    return unknown


# ---------- папка шаблонов ----------

@dataclass
class RenderResult:
    files: list[Path] = field(default_factory=list)
    unknown: dict[str, set[str]] = field(default_factory=dict)  # файл → неизвестные переменные


class Office:
    """Ленивый запуск Word/Excel на всё время формирования отчёта."""

    def __init__(self) -> None:
        self._word = None
        self._excel = None

    def __enter__(self):
        pythoncom.CoInitialize()
        return self

    @property
    def word(self):
        if self._word is None:
            self._word = win32com.client.DispatchEx("Word.Application")
            self._word.Visible = False
            self._word.DisplayAlerts = 0
        return self._word

    @property
    def excel(self):
        if self._excel is None:
            self._excel = win32com.client.DispatchEx("Excel.Application")
            self._excel.Visible = False
            self._excel.DisplayAlerts = False
        return self._excel

    def __exit__(self, *exc):
        for app in (self._word, self._excel):
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
        self._word = self._excel = None
        pythoncom.CoUninitialize()
        return False


def render_file(office: Office, src: Path, dst: Path, values: dict[str, str]) -> set[str]:
    shutil.copyfile(src, dst)
    ext = dst.suffix.lower()
    if ext in WORD_EXT:
        doc = office.word.Documents.Open(str(dst), False, False, False)
        try:
            unknown = replace_in_word(doc, values)
            doc.Save()
        finally:
            doc.Close(False)
        return unknown
    if ext in EXCEL_EXT:
        wb = office.excel.Workbooks.Open(str(dst), 0)  # 0 — не обновлять связи
        try:
            unknown = replace_in_excel(wb, values)
            wb.Save()
        finally:
            wb.Close(False)
        return unknown
    return set()  # прочие файлы просто копируются


def template_files(src_dir: Path = READY_DIR) -> list[Path]:
    if not src_dir.is_dir():
        return []
    return sorted(p for p in src_dir.rglob("*")
                  if p.is_file() and not p.name.startswith("~$")
                  and p.name.lower() not in ("thumbs.db", "desktop.ini"))
