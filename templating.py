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

PERFORMER_VARS: dict[str, str] = {
    "исполнитель_фио": "ФИО исполнителя",
    "исполнитель_должность": "Должность исполнителя",
    "исполнитель_фио_дп": "ФИО исполнителя в дательном падеже",
    "исполнитель_должность_дп": "Должность исполнителя в дательном падеже",
}

OTHER_VARS: dict[str, str] = {
    "вид_работ": "Вид работ: Установка / Переустановка / Ремонт",
    "дата_отчета": "Сегодняшняя дата, ДД.ММ.ГГГГ",
}


def var_key(name: str) -> str:
    return re.sub(r"\s+", "_", name.strip().lower().replace("ё", "е"))


def variables_help() -> list[tuple[str, str]]:
    """(переменная, описание) — для справки в программе."""
    from request_parser import FIELDS
    titles = {f.key: f.title for f in FIELDS}
    rows = [(k, d) for k, d in PERFORMER_VARS.items()]
    rows += [(k, d) for k, d in OTHER_VARS.items()]
    rows += [(v, titles.get(k, k)) for k, v in FIELD_VARS.items()]
    return [("{%" + k + "%}", d) for k, d in rows]


def build_values(data: dict[str, str], performer: Performer | None, work_type: str) -> dict:
    p = performer or Performer("")
    values = {
        "исполнитель_фио": p.fio,
        "исполнитель_должность": p.position,
        "исполнитель_фио_дп": p.fio_dp,
        "исполнитель_должность_дп": p.position_dp,
        "вид_работ": work_type,
        "дата_отчета": date.today().strftime("%d.%m.%Y"),
    }
    for key, var in FIELD_VARS.items():
        values[var] = data.get(key, "")
    return {var_key(k): str(v or "") for k, v in values.items()}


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
