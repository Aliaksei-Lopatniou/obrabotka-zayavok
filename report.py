"""Формирование комплекта отчётных документов по шаблонам.

* «Отчёт о выполненной работе» — причина вызова + вторая страница с таблицей материалов.
  Шаблон: шаблоны/готовый отчет/отчет_о_работе.doc(x), иначе шаблоны/отчет_о_работе.doc.
* Остальные файлы папки «шаблоны/готовый отчет» копируются с подстановкой переменных {%…%}.
"""
import re
import shutil
from dataclasses import replace
from pathlib import Path

from materials import Material, TEMPLATES_DIR, format_qty
from templating import (MAX_PERFORMERS, READY_DIR, WORD_EXT, Office, RenderResult, build_rows,
                        material_totals, render_file, render_name, replace_in_word,
                        template_files)

TEMPLATE = TEMPLATES_DIR / "отчет_о_работе.doc"
MAIN_STEM = "отчет_о_работе"
MAIN_OUT_STEM = "отчет_о_выполненной_работе"
PLACEHOLDER_AFTER = "использованы материалы:"
LEGACY_PERFORMER = "{{исполнитель}}"  # старая метка, равна {%исполнитель_фио%}
ATTACHMENT_NOTE = "Список использованных материалов прилагается."

# Если в акте есть элемент питания, делается второй экземпляр акта с ценой батарейки,
# по которой 1С выдаёт последнюю в пачке. Актом считается шаблон, имя которого
# начинается со слова «акт».
BATTERY_RE = re.compile(r"(?i)элемент\w*\s+питани|батаре|\bCR\d{4}")
BATTERY_LAST_PRICE = 6.95
SECOND_ACT_SUFFIX = " (2)"

# Константы Word
WD_FORMAT_DOCUMENT = 0  # .doc (Word 97–2003)
WD_FORMAT_PDF = 17
WD_PAGE_BREAK = 7
WD_ALIGN_LEFT, WD_ALIGN_CENTER, WD_ALIGN_RIGHT, WD_ALIGN_JUSTIFY = 0, 1, 2, 3
WD_CELL_ALIGN_VCENTER = 1
WD_LINE_SINGLE = 0
WD_LINE_EXACT = 4


class ReportError(Exception):
    pass


def _is_main_template(p: Path) -> bool:
    return p.suffix.lower() in WORD_EXT and p.stem.lower().startswith(MAIN_STEM)


def build_report_set(out_dir: str | Path, reason: str, materials: list[Material],
                     values: dict[str, str], pdf_copy: str | Path | None = None) -> RenderResult:
    """Создаёт в out_dir все документы отчёта. Возвращает список файлов и
    неизвестные переменные по файлам (опечатки в шаблонах)."""
    out_dir = Path(out_dir)
    files = template_files(READY_DIR)
    main = next((p for p in files if _is_main_template(p)), None)
    if main is None and TEMPLATE.is_file():
        main = TEMPLATE
    others = [p for p in files if p != main]
    if main is None and not others:
        raise ReportError(f"Нет шаблонов: ни папки «{READY_DIR}», ни файла {TEMPLATE.name}.")

    out_dir.mkdir(parents=True, exist_ok=True)
    rows = build_rows(materials)
    result = RenderResult()
    with Office() as office:
        if main is not None:
            dst = out_dir / f"{MAIN_OUT_STEM}{main.suffix}"
            _copy(main, dst)
            doc = office.word.Documents.Open(str(dst), False, False, False)
            try:
                _fill_reason(doc, reason)
                _append_materials_page(doc, materials, values.get("машина", ""),
                                       _signers(values))
                _replace_all(doc, LEGACY_PERFORMER, values.get("исполнитель_фио", ""))
                unknown = replace_in_word(doc, values, rows)
                doc.Save()
                if pdf_copy:
                    doc.ExportAsFixedFormat(str(pdf_copy), WD_FORMAT_PDF)
            finally:
                doc.Close(False)
            result.files.append(dst)
            if unknown:
                result.unknown[dst.name] = unknown

        battery = _battery_variant(materials)
        for src in others:
            rel = src.relative_to(READY_DIR)
            name = render_name(rel.name, values)
            jobs = [(name, values, rows)]
            if battery is not None and _is_act(src):
                b_values = {**values, **material_totals(battery)}
                stem, ext = Path(name).stem, Path(name).suffix
                jobs.append((stem + SECOND_ACT_SUFFIX + ext, b_values, build_rows(battery)))
            for out_name, vals, rws in jobs:
                dst = out_dir / rel.parent / out_name
                dst.parent.mkdir(parents=True, exist_ok=True)
                _copy(src, dst)
                unknown = render_file(office, src, dst, vals, rws)
                result.files.append(dst)
                if unknown:
                    result.unknown[str(dst.relative_to(out_dir))] = unknown
    return result


def _is_act(p: Path) -> bool:
    return p.suffix.lower() in WORD_EXT and p.stem.lower().startswith("акт")


def _battery_variant(materials: list[Material]) -> list[Material] | None:
    """Материалы для второго акта: у элемента питания из акта цена последней в пачке.
    None — элемента питания в акте нет."""
    if not any(m.survey and m.qty > 0 and BATTERY_RE.search(m.name) for m in materials):
        return None
    return [replace(m, price=BATTERY_LAST_PRICE) if m.survey and BATTERY_RE.search(m.name)
            else replace(m) for m in materials]


def _copy(src: Path, dst: Path) -> None:
    try:
        shutil.copyfile(src, dst)
    except PermissionError:
        raise ReportError(f"Файл занят (открыт в Word или Excel?):\n{dst}")


def _replace_all(doc, find: str, replace: str) -> None:
    """Заменяет текст во всём документе, сохраняя форматирование."""
    while True:
        rng = doc.Content
        f = rng.Find
        f.ClearFormatting()
        f.MatchCase = False
        f.MatchWildcards = False
        if not f.Execute(find):
            break
        rng.Text = replace  # rng сузился до найденного фрагмента


def _find_paragraph(doc, text: str):
    for i in range(1, doc.Paragraphs.Count + 1):
        p = doc.Paragraphs(i)
        if text.lower() in p.Range.Text.lower():
            return p
    return None


def _fill_reason(doc, reason: str) -> None:
    p = _find_paragraph(doc, PLACEHOLDER_AFTER)
    if p is None:
        raise ReportError(f"В шаблоне не найден текст «{PLACEHOLDER_AFTER}»")
    r = p.Range
    start = r.Start + r.Text.lower().index(PLACEHOLDER_AFTER) + len(PLACEHOLDER_AFTER)
    tail = doc.Range(start, r.End - 1)  # до знака конца абзаца
    body = " ".join(reason.split())
    tail.Text = f" {body} {ATTACHMENT_NOTE}" if body else f" {ATTACHMENT_NOTE}"


COPIES = 2  # сколько одинаковых листов с таблицей материалов
TOP_GAP = 36  # отступ над заголовком листа с материалами, пт


def _signers(values: dict[str, str]) -> list[tuple[str, str]]:
    """(должность, ФИО) исполнителей по порядку — для подписи под таблицей."""
    out = []
    for n in range(1, MAX_PERFORMERS + 1):
        fio = values.get(f"исполнитель{n}_фио", "")
        if fio:
            pos = values.get(f"исполнитель{n}_должность", "")
            out.append((pos[:1].upper() + pos[1:], fio))
    return out


def _append_materials_page(doc, materials: list[Material], vehicle: str = "",
                           signers: list[tuple[str, str]] | None = None) -> None:
    """Вторая страница: COPIES одинаковых блоков «машина — таблица — подпись»."""
    font_name = doc.Paragraphs(_find_index(doc, PLACEHOLDER_AFTER)).Range.Font.Name
    # Значения копируем сразу: COM-объект абзаца «съезжает» после вставок в документ.
    sig_par = _find_paragraph(doc, "Подпись ответственного лица")
    signature = None
    if sig_par is not None:
        signature = {
            "text": sig_par.Range.Text.rstrip("\r"),
            "font": sig_par.Range.Font.Name,
            "size": sig_par.Range.Font.Size,
            "align": sig_par.Alignment,
        }
    # подпись: исполнители, а если их нет — строка подписи с первой страницы
    if signers:
        sign_lines = [f"{pos}\t_______________\t{fio}" if pos else f"_______________\t{fio}"
                      for pos, fio in signers]
        sign_font, sign_size, sign_align = font_name, 12, WD_ALIGN_LEFT
    elif signature is not None:
        sign_lines = [signature["text"]]
        sign_font, sign_size, sign_align = signature["font"], signature["size"], signature["align"]
    else:
        sign_lines = []

    for copy in range(COPIES):  # каждая копия — на своём листе
        # отступ сверху — пустой строкой точной высоты: интервал «перед» над первым
        # абзацем страницы Word иногда не показывает
        gap = _new_last_paragraph(doc, "")
        _style_paragraph(gap, font_name, 12, bold=False, align=WD_ALIGN_LEFT, after=0)
        gap.ParagraphFormat.PageBreakBefore = True
        gap.ParagraphFormat.LineSpacingRule = WD_LINE_EXACT
        gap.ParagraphFormat.LineSpacing = TOP_GAP
        title = _new_last_paragraph(doc, "Использованные материалы")
        _style_paragraph(title, font_name, 14, bold=True, align=WD_ALIGN_CENTER, after=12)
        title.ParagraphFormat.LineSpacingRule = WD_LINE_SINGLE
        if vehicle:
            v = _new_last_paragraph(doc, vehicle)
            _style_paragraph(v, font_name, 12, bold=True, align=WD_ALIGN_CENTER, after=6)
        _add_materials_table(doc, materials, font_name)
        for k, line in enumerate(sign_lines):
            last = _new_last_paragraph(doc, line)
            _style_paragraph(last, sign_font, sign_size, bold=False, align=sign_align, after=0)
            last.ParagraphFormat.SpaceBefore = 18 if k == 0 else 6
            if signers:  # «должность ____ ФИО»: подчёркивание и ФИО — по позициям табуляции
                tabs = last.ParagraphFormat.TabStops
                tabs.ClearAll()
                tabs.Add(260)
                tabs.Add(400)


def _add_materials_table(doc, materials: list[Material], font_name: str) -> None:
    has_notes = any(m.note for m in materials)
    headers = ["№ п/п", "Наименование", "Код", "Ед. изм.", "Кол-во"]
    widths = [32, 245, 80, 55, 55]  # пт, в сумме ≈ ширине текста страницы
    if has_notes:
        headers.append("Примечание")
        widths = [28, 180, 75, 40, 45, 100]

    anchor = _new_last_paragraph(doc, "")
    _style_paragraph(anchor, font_name, 12, bold=False, align=WD_ALIGN_LEFT, after=0)
    rows = [headers] + [
        [str(i), m.name, m.code, m.unit, format_qty(m.qty)] + ([m.note] if has_notes else [])
        for i, m in enumerate(materials, 1)
    ]
    table = doc.Tables.Add(anchor, len(rows), len(headers))
    table.Borders.Enable = True
    table.Range.Font.Name = font_name
    table.Range.Font.Size = 11
    table.Range.Font.Bold = False
    table.Range.ParagraphFormat.SpaceAfter = 0
    table.Range.ParagraphFormat.SpaceBefore = 0
    table.Range.ParagraphFormat.FirstLineIndent = 0
    table.Range.ParagraphFormat.LineSpacingRule = WD_LINE_SINGLE
    table.Range.ParagraphFormat.PageBreakBefore = False
    table.TopPadding = table.BottomPadding = 1
    table.Rows.AllowBreakAcrossPages = False
    table.Rows(1).HeadingFormat = True  # шапка повторяется на следующих страницах
    for c, w in enumerate(widths, 1):
        table.Columns(c).Width = w

    for r, row in enumerate(rows, 1):
        for c, value in enumerate(row, 1):
            cell = table.Cell(r, c)
            cell.Range.Text = value
            cell.VerticalAlignment = WD_CELL_ALIGN_VCENTER
            name_col = headers[c - 1] in ("Наименование", "Примечание")
            cell.Range.ParagraphFormat.Alignment = (
                WD_ALIGN_LEFT if (name_col and r > 1) else WD_ALIGN_CENTER)
    header = table.Rows(1)
    header.Range.Font.Bold = True
    header.Shading.BackgroundPatternColor = 0xEEEEEE  # BGR, светло-серый


def _new_last_paragraph(doc, text: str):
    """Добавляет абзац в конец документа и возвращает его диапазон (без знака абзаца)."""
    doc.Content.InsertParagraphAfter()
    p = doc.Paragraphs(doc.Paragraphs.Count).Range
    p.InsertBefore(text)
    p = doc.Paragraphs(doc.Paragraphs.Count).Range
    return doc.Range(p.Start, p.End - 1) if text else p


def _find_index(doc, text: str) -> int:
    for i in range(1, doc.Paragraphs.Count + 1):
        if text.lower() in doc.Paragraphs(i).Range.Text.lower():
            return i
    return doc.Paragraphs.Count


def _style_paragraph(rng, font: str, size: float, bold: bool, align: int, after: float) -> None:
    rng.Font.Name = font
    rng.Font.Size = size
    rng.Font.Bold = bold
    pf = rng.ParagraphFormat
    pf.Alignment = align
    pf.FirstLineIndent = 0
    pf.LeftIndent = 0
    pf.SpaceBefore = 0
    pf.SpaceAfter = after
    pf.PageBreakBefore = False
