"""Подстановка переменных {%имя%} в шаблоны Word и Excel (через сами Word/Excel)."""
import re
import shutil
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import pythoncom
import win32com.client

from materials import TEMPLATES_DIR, Material, format_qty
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
    "vehicle": "машина",
    "task_number": "задание_номер",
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

# Падежи: суффикс переменной, суффикс поля Performer, вопрос, пример ФИО, пример должности
_CASES = [
    ("", "", "кто?", "Иванов И.И.", "инженер"),
    ("_дп", "_dp", "дательный падеж, кому?", "Иванову И.И.", "инженеру"),
    ("_рп", "_rp", "родительный падеж, кого?", "Иванова И.И.", "инженера"),
    ("_тп", "_tp", "творительный падеж, кем?", "Ивановым И.И.", "инженером"),
]

# Части сведений об исполнителе: суффикс переменной → (описание, функция)
_PERSON_PARTS: dict[str, tuple[str, object]] = {}
for _v, _f, _q, _fio, _pos in _CASES:
    _PERSON_PARTS["фио" + _v] = (f"ФИО ({_q}): {_fio}",
                                 lambda p, a="fio" + _f: getattr(p, a))
    _PERSON_PARTS["должность" + _v] = (f"должность ({_q}): {_pos}",
                                       lambda p, a="position" + _f: getattr(p, a))

PERFORMER_VARS: dict[str, str] = {
    **{f"исполнитель_{k}": f"Первый исполнитель — {d}" for k, (d, _) in _PERSON_PARTS.items()},
    **{f"исполнительN_{k}": f"Вместо N — номер исполнителя по порядку (1–{MAX_PERFORMERS}), "
                            f"например исполнитель2_{k}: {d}; нет такого — пусто"
       for k, (d, _) in _PERSON_PARTS.items()},
}
for _v, _f, _q, _fio, _pos in _CASES:
    PERFORMER_VARS["исполнители_фио" + _v] = (
        f"Все исполнители через запятую ({_q}): {_fio}, …")
    PERFORMER_VARS["исполнители_должность_фио" + _v] = (
        f"Все с должностями ({_q}): {_pos} {_fio}, …")
PERFORMER_VARS["исполнители_количество"] = "Число исполнителей: 2"

CAR_VARS: dict[str, str] = {
    "автомобиль": "Название автомобиля",
    "автомобиль_номер": "Гос. номер автомобиля",
    "автомобиль_полностью": "Название и гос. номер через пробел",
}

OTHER_VARS: dict[str, str] = {
    "вид_работ": "Вид работ: Установка / Переустановка / Ремонт",
    "дата_отчета": "Дата формирования отчёта, ДД.ММ.ГГГГ",
    "месяц": "Месяц формирования отчёта в родительном падеже: декабря",
    "месяц_им": "Месяц формирования отчёта в именительном падеже: декабрь",
    "месяц_номер": "Номер месяца: 12",
    "год": "Год формирования отчёта: 2026",
}

_MONTHS_GEN = ["января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа",
               "сентября", "октября", "ноября", "декабря"]
_MONTHS_NOM = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август",
               "сентябрь", "октябрь", "ноябрь", "декабрь"]

VAT_RATE = 0.20  # НДС в акте обследования

# Строки таблиц Word: строка, где стоит хоть одна такая переменная, повторяется
# для каждого материала (нет материалов — строка удаляется).
# Префикс → описание списка.
ROW_LISTS: dict[str, str] = {
    "материал": "все материалы заявки с количеством больше 0",
    "акт": "только материалы, выделенные серым в каталоге (оборудование для акта обследования)",
}
_ROW_PARTS: dict[str, str] = {
    "номер": "номер по порядку: 1, 2, 3…",
    "наименование": "наименование",
    "код": "код ТМЦ",
    "ед": "единица измерения",
    "количество": "количество: 1 / 0,2",
    "цена": "цена из каталога: 90,75",
    "стоимость": "количество × цена: 18,15",
}
ROW_VARS: dict[str, str] = {
    f"{prefix}_{part}": f"{d} ({ldesc})"
    for prefix, ldesc in ROW_LISTS.items() for part, d in _ROW_PARTS.items()
}
TOTAL_VARS: dict[str, str] = {}
for _prefix, _title in (("материалы", "всех материалов"), ("акт", "материалов акта")):
    TOTAL_VARS[f"{_prefix}_итого"] = f"Сумма стоимостей {_title} без НДС: 326,14"
    TOTAL_VARS[f"{_prefix}_ндс"] = f"НДС {int(VAT_RATE * 100)}% от суммы {_title}: 65,23"
    TOTAL_VARS[f"{_prefix}_итого_с_ндс"] = f"Сумма {_title} с НДС: 391,37"
TOTAL_VARS["акт_выявлено"] = ("Текст поля «Выявлено» (вкладка «Работы и материалы»), "
                              "каждая строка — с новой строки")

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
        ("Материалы — строки таблиц Word. Поставьте переменные в одну строку таблицы "
         "(строку-образец): она повторится для каждого материала, оформление сохранится. "
         "Если материалов нет, строка удаляется. В Excel не работают",
         list(ROW_VARS.items())),
        ("Материалы — итоги (суммы округляются до копеек)", list(TOTAL_VARS.items())),
        ("Прочее", list(OTHER_VARS.items())),
    ]


def variables_help() -> list[tuple[str, str]]:
    """(переменная, описание) — для справки в программе."""
    return [(_tok(k), d) for _, items in variable_groups() for k, d in items]


def money(x: float) -> str:
    return f"{x:.2f}".replace(".", ",")


def _material_rows(items: list[Material]) -> list[dict[str, str]]:
    return [{
        "номер": str(i),
        "наименование": m.name,
        "код": m.code,
        "ед": m.unit,
        "количество": format_qty(m.qty),
        "цена": money(m.price) if m.price else "",
        "стоимость": money(round(m.qty * m.price, 2)) if m.price else "",
    } for i, m in enumerate(items, 1)]


def _totals(items: list[Material]) -> tuple[str, str, str]:
    total = round(sum(round(m.qty * m.price, 2) for m in items), 2)
    vat = round(total * VAT_RATE, 2)
    return money(total), money(vat), money(round(total + vat, 2))


def material_totals(materials: list[Material] | None) -> dict[str, str]:
    """Итоги {%материалы_итого%}, {%акт_ндс%} и т.д."""
    used = [m for m in (materials or []) if m.qty > 0]
    out = {}
    for prefix, items in (("материалы", used), ("акт", [m for m in used if m.survey])):
        out[f"{prefix}_итого"], out[f"{prefix}_ндс"], out[f"{prefix}_итого_с_ндс"] = (
            _totals(items))
    return out


def build_rows(materials: list[Material] | None) -> dict[str, list[dict[str, str]]]:
    """Списки для строк-образцов: префикс → [{часть: значение}]."""
    used = [m for m in (materials or []) if m.qty > 0]
    return {"материал": _material_rows(used),
            "акт": _material_rows([m for m in used if m.survey])}


def build_values(data: dict[str, str], performers, work_type: str, car=None,
                 materials: list[Material] | None = None, findings: str = "") -> dict:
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

    values = {"исполнители_количество": str(len(people)) if people else ""}
    for v, f, *_ in _CASES:
        values["исполнители_фио" + v] = joined(lambda p, a="fio" + f: getattr(p, a))
        values["исполнители_должность_фио" + v] = joined(
            lambda p, f=f: f"{getattr(p, 'position' + f)} {getattr(p, 'fio' + f)}")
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
        "месяц": _MONTHS_GEN[date.today().month - 1],
        "месяц_им": _MONTHS_NOM[date.today().month - 1],
        "месяц_номер": date.today().strftime("%m"),
        "год": str(date.today().year),
    })
    values.update(material_totals(materials))
    values["акт_выявлено"] = "\n".join(x.rstrip() for x in findings.strip().splitlines())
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
        "8. Переменные можно ставить и в имя файла шаблона:",
        "   «акт к заданию №{%задание_номер%}.docx» → «акт к заданию №84.docx».",
        "",
        "Падежи есть только у исполнителей: именительный (кто?), дательный (_дп, кому?),",
        "родительный (_рп, кого?) и творительный (_тп, кем?). Их берут из колонок",
        "исполнители.xlsx с заголовками «фио дп», «должность рп», «фио тп» и т.п.",
        "Нет колонки — переменная будет пустой.",
        "Остальные данные вставляются так, как записаны в программе.",
        "",
        "Таблицы материалов (только Word)",
        "-" * 60,
        "Сделайте в таблице одну строку-образец с переменными {%материал_…%}",
        "(все материалы) или {%акт_…%} (только выделенные серым в каталоге",
        "«белинкасс материалы.xlsx» — оборудование для акта обследования).",
        "При формировании отчёта строка повторится для каждого материала с тем же",
        "оформлением; если материалов нет — строка удаляется. Шапку и итоги",
        "({%акт_итого%}, {%акт_ндс%}, {%акт_итого_с_ндс%}) ставьте в соседние строки.",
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


def _replace_in_range(rng, token: str, value: str) -> None:
    """Заменяет все вхождения token внутри rng, сохраняя оформление."""
    # каждая строка — отдельный абзац: перед разрывом строки (\v) Word растягивает
    # строку выровненного по ширине абзаца
    value = value.replace("\r\n", "\n").replace("\v", "\n").replace("\n", "\r")
    for _ in range(1000):
        r = rng.Duplicate
        f = r.Find
        f.ClearFormatting()
        f.Text = token
        f.Forward = True
        f.Wrap = 0  # wdFindStop: только внутри rng
        f.MatchCase = False
        f.MatchWildcards = False
        if not f.Execute():
            break
        r.Text = value


def _row_list(text: str) -> str | None:
    """Префикс списка, если в строке таблицы есть переменные строки-образца."""
    for m in VAR_RE.finditer(text):
        key = var_key(m.group(1))
        prefix = key.split("_", 1)[0]
        if prefix in ROW_LISTS and key in ROW_VARS:
            return prefix
    return None


def expand_word_rows(doc, rows: dict[str, list[dict[str, str]]]) -> None:
    """Размножает строки-образцы таблиц: одна строка на каждый материал списка."""
    for t in range(1, doc.Tables.Count + 1):
        table = doc.Tables(t)
        i = 1
        while True:
            try:
                count = table.Rows.Count
                if i > count:
                    break
                row = table.Rows(i)
                text = row.Range.Text
            except Exception:
                break  # таблица с вертикально объединёнными ячейками — строки недоступны
            prefix = _row_list(text)
            if prefix is None:
                i += 1
                continue
            items = rows.get(prefix, [])
            if not items:
                row.Delete()
                continue
            # копии строки-образца с тем же оформлением вставляем под ней
            for _ in range(len(items) - 1):
                end = table.Rows(i).Range.End
                doc.Range(end, end).FormattedText = table.Rows(i).Range.FormattedText
            for k, item in enumerate(items):
                rng = table.Rows(i + k).Range
                for m in {m.group(0): var_key(m.group(1))
                          for m in VAR_RE.finditer(rng.Text)}.items():
                    token, key = m
                    p, _, part = key.partition("_")
                    if p == prefix and part in item:
                        _replace_in_range(table.Rows(i + k).Range, token, item[part])
            i += len(items)


def replace_in_word(doc, values: dict[str, str],
                    rows: dict[str, list[dict[str, str]]] | None = None) -> set[str]:
    """Заменяет {%имя%} на значения. Вставленный текст получает шрифт и стиль
    самой переменной в шаблоне. Возвращает имена неизвестных переменных."""
    unknown: set[str] = set()
    expand_word_rows(doc, rows or {})
    for story in list(_word_stories(doc)):
        tokens = {m.group(0): var_key(m.group(1)) for m in VAR_RE.finditer(story.Text or "")}
        for token, key in tokens.items():
            if key not in values:
                unknown.add(key)
                continue
            _replace_in_range(story, token, values[key])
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


def render_file(office: Office, src: Path, dst: Path, values: dict[str, str],
                rows: dict[str, list[dict[str, str]]] | None = None) -> set[str]:
    shutil.copyfile(src, dst)
    ext = dst.suffix.lower()
    if ext in WORD_EXT:
        doc = office.word.Documents.Open(str(dst), False, False, False)
        try:
            unknown = replace_in_word(doc, values, rows)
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


_BAD_NAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def render_name(name: str, values: dict[str, str]) -> str:
    """Имя файла с подставленными переменными: «акт к заданию №{%задание_номер%}.docx»."""
    def sub(m):
        v = values.get(var_key(m.group(1)), "")
        return _BAD_NAME_CHARS.sub("-", " ".join(v.split()))
    out = VAR_RE.sub(sub, name)
    stem, dot, ext = out.rpartition(".")
    stem = re.sub(r"\s+", " ", stem).strip(" .№") if dot else out  # номера нет — без «№»
    return f"{stem}.{ext}" if dot and stem else out


def template_files(src_dir: Path = READY_DIR) -> list[Path]:
    if not src_dir.is_dir():
        return []
    return sorted(p for p in src_dir.rglob("*")
                  if p.is_file() and not p.name.startswith("~$")
                  and p.name.lower() not in ("thumbs.db", "desktop.ini"))
