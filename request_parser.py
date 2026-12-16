"""Парсер заявки на выполнение работ (скан PDF фиксированной формы)."""
import re
from dataclasses import dataclass
from difflib import SequenceMatcher

from ocr import OcrLine, OcrPage, ocr_pdf


@dataclass(frozen=True)
class Field:
    key: str
    title: str
    multiline: bool = False


# Порядок полей = порядок в бланке и в окне программы.
FIELDS: list[Field] = [
    Field("contract_date", "Договор: дата"),
    Field("contract_number", "Договор: номер"),
    Field("outgoing_number", "Исх. номер заявки"),
    Field("outgoing_date", "Исх. дата заявки"),
    Field("division", "Наименование подразделения"),
    Field("address", "Адрес подразделения, местонахождение оборудования", True),
    Field("equipment", "Наименование оборудования", True),
    Field("model", "Марка и модель оборудования"),
    Field("inventory_number", "Инвентарный номер"),
    Field("serial_number", "Заводской №"),
    Field("reason", "Причина вызова (неисправность)", True),
    Field("attachment", "Приложение: СТС; серийный № РЭС; позывной", True),
    Field("vehicle", "Машина, на которую установлено оборудование (для отчёта)"),
    Field("task_number", "Номер задания (для имени акта; по умолчанию — исх. номер)"),
    Field("applicant_position", "Должность лица, подавшего заявку"),
    Field("applicant_name", "Имя, отчество лица, подавшего заявку"),
    Field("applicant_surname", "Фамилия составителя письма (внизу заявки)"),
    Field("applicant_phone", "Контактный телефон заявителя"),
    Field("email", "E-mail"),
    Field("contact_name", "Контактное лицо в подразделении"),
    Field("contact_phone", "Телефон контактного лица"),
    Field("replacement", "Потребность в подменном оборудовании"),
    Field("request_date", "Дата подачи заявки"),
    Field("signer_position", "Должность подписанта", True),
    Field("signer_name", "Подписант"),
]

# Подписи слева от полей бланка. Для одинаковых подписей берётся n-е вхождение.
ANCHORS: list[tuple[str, str]] = [
    ("division", "наименование подразделения"),
    ("address", "адрес подразделения"),
    ("equipment", "наименование оборудования"),
    ("model", "марка и модель"),
    ("inventory_number", "инвентарный номер"),
    ("serial_number", "заводской"),
    ("reason", "причина вызова"),
    ("applicant_position", "должность лица"),
    ("applicant_name", "имя отчество лица"),
    ("applicant_phone", "контактный телефон"),
    ("email", "email"),
    ("contact_name", "контактное лицо"),
    ("contact_phone", "контактный телефон"),
    ("replacement", "потребность в"),
    ("request_date", "дата подачи"),
]


def _norm(s: str) -> str:
    return re.sub(r"[^a-zа-яё0-9 ]", "", s.lower().replace("ё", "е")).strip()


def _matches(text: str, keyword: str) -> bool:
    t = _norm(text).replace(" ", "")
    k = keyword.replace(" ", "")
    if k in t:
        return True
    head = t[: len(k)]
    return len(head) >= len(k) * 0.8 and SequenceMatcher(None, head, k).ratio() >= 0.8


# ---------- типичные ошибки OCR ----------

# «№» распознаётся как N2, N9, лг2, У9, Jf2, Ne, Nº…: подчёркнутое «o» знака
# превращается в 2/9/e и приклеивается к номеру: «N211» = «№11», «N21» = «№1».
_NUM_SIGN = r"(?:N|Jf|лг|У|Y|Хе|Х)[29°оoeеºg]"
_CYR2LAT = str.maketrans("АВЕКМНОРСТХУаеорсху", "ABEKMHOPCTXYaeopcxy")
_GOOD_CHARS = re.compile(r"[\sA-Za-zА-Яа-яЁё0-9.,;:!?«»\"'()\[\]/\\№%+\-–—@_*&]")


def _fix_number_sign(s: str) -> str:
    # «№» перед латинским кодом (VIN): «N2Y39BS…», «М Y39BS…», «М: Z7X…»
    s = re.sub(r"(?:^|(?<=\s))(?:" + _NUM_SIGN + r"\s?|[МMN]:?\s)"
               r"(?=[A-Z0-9]{2}[A-Za-z0-9АВЕКМНОРСТХ]{8,})",
               "№ ", s)
    s = re.sub(r"(?<![A-Za-zА-Яа-я])" + _NUM_SIGN + r"(?=\s?[\dl])", "№", s)
    s = re.sub(r"(?<=№)l\b", "1", s)
    # одиночная «М»/«N»/«Хе» перед номером подразделения/договора
    s = re.sub(r"(?i)(управлени[ея]|договора от \S+)\s+(?:М|N|Хе|Ne)\s+(?=\d)", r"\1 №", s)
    s = re.sub(r"\bN\s+(?=\d)", "№ ", s)
    return s


def _bad_chars(s: str) -> int:
    """Сколько в строке символов, которых в бланке не бывает (ј, ü, •…)."""
    return sum(1 for ch in s if not _GOOD_CHARS.match(ch))


def _is_code_token(tok: str) -> bool:
    """Латинский код (DM4601-PM100E, SIP-DPI, RUT200): есть латиница и цифры либо
    только заглавные буквы; кириллица допускается лишь в виде «двойников» латиницы."""
    core = re.sub(r"[^\wА-Яа-яЁё]", "", tok)
    if len(core) < 2 or not re.search(r"[A-Za-z]", core):
        return False
    if re.search(r"[б-джзийлнптф-яёБГДЖЗИЙЛПФЦЧШЩЪЫЬЭЮЯ]", core):
        return False
    return bool(re.search(r"\d", core)) or core.replace("l", "I").translate(_CYR2LAT).isupper()


def _fix_code_token(tok: str) -> str:
    t = tok.translate(_CYR2LAT).replace("З", "3")
    t = re.sub(r"(?<=\d)l|l(?=\d)", "1", t)
    if not re.search(r"[a-km-z]", t):  # в словах вроде Glonass, CanLog «l» — буква l
        t = re.sub(r"(?<=[A-Z])l|l(?=[A-Z])", "I", t)
    t = re.sub(r"(?<=\d)O|O(?=\d)", "0", t)
    return t


_CODE_CHARS = re.compile(r"[A-Za-z0-9АВЕКМНОРСТХ()\-/+]+")


def _merge_code_parts(toks: list[str]) -> list[str]:
    """OCR рвёт коды пробелами: «DM460 1 -РМ 1 00Е» → «DM4601-PM100E».
    К коду с цифрами приклеиваются короткие обрывки (до 3 знаков) и части,
    начинающиеся с дефиса; «LTE Cat 4» не склеивается — в «Cat» нет цифр."""
    out: list[str] = []
    for t in toks:
        prev = out[-1] if out else ""
        core = t.rstrip(".,;:")
        if (prev and prev[-1] not in ".,;:" and _is_code_token(prev)
                and core and _CODE_CHARS.fullmatch(core)):
            short = len(core) <= 3 and re.search(r"\d", prev) and re.search(r"[\dOОlI()]", core)
            hyphen = ((core.startswith("-") and len(core) > 1) or prev.endswith("-")) \
                and _CODE_CHARS.fullmatch(prev)
            if short or hyphen:
                out[-1] = prev + t
                continue
        # «В34» кириллицей сразу после латинского слова — латинский код
        if prev and re.search(r"[A-Za-z]", prev) and re.fullmatch(r"[АВЕКМНОРСТХ]+\d[\w\-]*", core):
            t = t.translate(_CYR2LAT)
        out.append(t)
    return out


def _fix_vin(s: str) -> str:
    """VIN — 17 знаков без I, O, Q. OCR рвёт его пробелами и путает 1/I/l, 0/O."""
    toks = s.split(" ")
    out, i = [], 0
    while i < len(toks):
        for n in (3, 2, 1):
            part = toks[i:i + n]
            if len(part) < n:
                continue
            m = re.fullmatch(r"([A-Za-z0-9АВЕКМНОРСТХ]{17})([.,;:»)]*)", "".join(part))
            if not m:
                continue
            core = m.group(1)
            if len(re.findall(r"\d", core)) < 5 or not re.search(r"[A-Za-z]", core):
                continue
            vin = core.translate(_CYR2LAT).replace("l", "1").replace("i", "1").upper()
            vin = vin.replace("I", "1").replace("O", "0").replace("Q", "0")
            out.append(vin + m.group(2))
            i += n
            break
        else:
            out.append(toks[i])
            i += 1
    return " ".join(out)


def _normalize(s: str) -> str:
    """Общие исправления распознанного текста значения."""
    s = s.replace("()", "0").replace("•,", ";").replace("•", ";")
    s = re.sub(r"\s+", " ", s).strip(" [|]_")
    s = re.sub(r"(?<=\s)[\[|](?=[A-ZА-Я])", "I", s)  # «[Р-54» → «IP-54»
    s = _fix_number_sign(s)
    # цифры внутри русского слова: «Ба6ков»; «З» рядом с цифрами: «РУЗ2», «751З»
    s = re.sub(r"(?<=[а-яё])6(?=[а-яё])", "б", s)
    s = re.sub(r"(?<=[а-яё])0(?=[а-яё])", "о", s)
    s = re.sub(r"(?<=\d)З|З(?=\d)", "3", s)
    s = re.sub(r"\b([А-Я]) ([А-Я])(?=\s?\d)", r"\1\2", s)  # «Р У 1» → «РУ 1»
    toks = _merge_code_parts(s.split(" "))
    s = " ".join(_fix_code_token(t) if _is_code_token(t) else t for t in toks)
    s = _fix_vin(s)
    # после точки в конце длинного слова/кода — новое предложение (сокращения
    # «г.», «пр.», «ул.» короткие и не затрагиваются)
    return re.sub(r"(?<=[\w»]{5}\.) ([а-яё])", lambda m: " " + m.group(1).upper(), s)


def _join(lines: list[OcrLine]) -> str:
    out = ""
    for ln in lines:
        t = ln.text.strip()
        if not out:
            out = t
        elif out.endswith("-") and t[:1].islower():
            out = out[:-1] + t
        else:
            out += " " + t
    return re.sub(r"\s+", " ", out).strip()


def _clean_code(s: str) -> str:
    """Марка, номера: без пробелов, заглавные, кириллица-двойники → латиница;
    в группах цифр O/I → 0/1 (PM1OOE, PMIOOE → PM100E). Фразы («Согласно
    приложению к заявке») и списки через запятую не склеиваем."""
    if re.search(r"[а-яё]{3}", s):
        return s
    if "," in s:
        return ", ".join(_clean_code(p) for p in s.split(","))
    s = s.replace(" ", "").replace("l", "1").translate(_CYR2LAT).replace("З", "3").upper()

    def fix(m):
        g = m.group(0)
        if len(g) >= 3 or re.search(r"\d", g):
            return g.replace("O", "0").replace("I", "1")
        return g
    return re.sub(r"[0-9OI]{2,}", fix, s)


def _clean_phone(s: str) -> str:
    s = s.translate(str.maketrans("OoОоl", "00001"))
    return re.sub(r"[^\d+\-() ]", "", s).strip()


_CODE_TOKEN = re.compile(r"[A-Z0-9][A-Z0-9\-/]{7,}")


def _fix_codes(ru: str, en: str) -> str:
    """Русский OCR коверкает длинные латинские коды: берём их из английского OCR
    той же строки и заменяем ими самый похожий кусок русского текста."""
    ru_l = ru.translate(_CYR2LAT)
    for t in _CODE_TOKEN.findall(en):
        if not (re.search(r"\d", t) and re.search(r"[A-Z]", t)) or t in ru_l:
            continue
        head = re.escape(t[:5]).replace("1", "[1lI]").replace("0", "[0O]")
        best = None
        for m in re.finditer(head, ru_l):
            # кандидаты: от начала совпадения до конца каждого из следующих 1–3 «слов»
            tail = re.match(r"[A-Za-z0-9/\-]*(?: [A-Za-z0-9/\-]+){0,4}", ru_l[m.start():])
            words = tail.group(0).split(" ")
            for n in range(1, len(words) + 1):
                cand = " ".join(words[:n])
                if len(cand.replace(" ", "")) > len(t) + 1:
                    break
                r = SequenceMatcher(None, cand.replace(" ", ""), t).ratio()
                if best is None or r > best[0]:
                    best = (r, m.start(), m.start() + len(cand))
        if best and best[0] >= 0.7:
            ru = ru[:best[1]] + t + ru[best[2]:]
            ru_l = ru.translate(_CYR2LAT)
    return ru


# ---------- повторное распознавание ----------

def _size(s: str) -> int:
    return len(re.sub(r"\s", "", s))


def _reread(page: OcrPage, box, old: str) -> str:
    """Перечитывает фрагмент: берёт вариант без «чужих» символов и самый полный."""
    best = old
    for zoom in (1.0, 2.0):
        text = page.ocr_region(*box, zoom=zoom).replace("()", "0").strip()
        # берём вариант без «чужих» символов, а из равных — более полный (без учёта
        # пробелов: OCR часто рвёт пробелом коды); при равенстве остаётся прежний
        if text and (_bad_chars(text), -_size(text)) < (_bad_chars(best), -_size(best)):
            best = text
        if best and not _bad_chars(best):
            break
    if re.search(r"[A-Za-z]{2,}.*\d|\d.*[A-Za-z]{2,}", best):
        en = page.ocr_region(*box, zoom=1.0, lang="en-US").replace("()", "0")
        best = _fix_codes(best, en)
    return best


def _reread_rows(page: OcrPage, chunk: list[OcrLine]) -> list[OcrLine]:
    """На целой странице OCR иногда теряет слова (длинные латинские коды).
    Каждую строку значения вырезаем целиком и распознаём ещё раз."""
    rows: list[list[OcrLine]] = []
    for ln in sorted(chunk, key=lambda l: (l.y, l.x)):
        if rows and abs(rows[-1][0].y - ln.y) < ln.h * 0.6:
            rows[-1].append(ln)
        else:
            rows.append([ln])
    out = []
    for row in rows:
        row.sort(key=lambda l: l.x)
        old = " ".join(l.text.strip() for l in row)
        x0 = min(l.x for l in row)
        y0 = min(l.y for l in row)
        y1 = max(l.y + l.h for l in row)
        pad = max(4.0, (y1 - y0) * 0.2)
        text = _reread(page, (x0 - 15, y0 - pad, page.width * 0.97, y1 + pad), old)
        out.append(OcrLine(text, x0, y0, row[-1].x + row[-1].w - x0, y1 - y0))
    return out


def _numbers(text: str) -> list[str]:
    return re.findall(r"\d+", text.translate(str.maketrans("OОl", "001")))


def _parse_date_row(page: OcrPage, chunk: list[OcrLine], top: float, h: float,
                    mid: float) -> str:
    """Дата подачи — три клетки: число, месяц, год. Если клетка не распозналась,
    перечитываем каждую клетку отдельно."""
    nums = [n for v in sorted(chunk, key=lambda v: v.x) for n in _numbers(v.text)]
    if len(nums) < 3:
        y = min((v.y for v in chunk), default=top)
        lh = max((v.h for v in chunk), default=h)
        x0 = mid * 1.05
        x1 = page.width * 0.92
        w = (x1 - x0) / 3
        cells = []
        for i in range(3):
            text = page.ocr_region(x0 + i * w, y - lh * 0.4, x0 + (i + 1) * w, y + lh * 1.3,
                                   zoom=2.0)
            cells.append("".join(_numbers(text)))
        if all(cells):
            nums = cells
    if len(nums) >= 3:
        return f"{int(nums[0]):02d}.{int(nums[1]):02d}.{nums[-1]}"
    return " ".join(nums)


# ---------- приложение со списком СТС (заявки на установку) ----------

def _parse_attachment(page: OcrPage) -> list[tuple[str, str, str]]:
    """Таблица «№ | Марка и гос. номер СТС | Серийный номер РЭС | Позывной»."""
    lines = sorted(page.lines, key=lambda l: (l.y, l.x))
    hdr_serial = next((l for l in lines if _matches(l.text, "серийный номер")), None)
    hdr_call = next((l for l in lines if _matches(l.text, "позывной")), None)
    if hdr_serial is None or hdr_call is None:
        return []
    b1 = hdr_serial.x - 40                               # «марка» | «серийный»
    b2 = (hdr_serial.x + hdr_serial.w + hdr_call.x) / 2  # «серийный» | «позывной»
    body = [l for l in lines if l.y > hdr_serial.y + hdr_serial.h * 1.5]
    pp = next((l for l in lines if _norm(l.text).replace(" ", "") == "пп"), None)
    num_x = (pp.x + pp.w + 20) if pp else b1 * 0.25
    starts = [l for l in body if l.x < num_x and re.fullmatch(r"\d{1,3}", l.text.strip())]
    rows = []
    for i, st in enumerate(starts):
        top = st.y - st.h
        bottom = starts[i + 1].y - st.h if i + 1 < len(starts) else st.y + st.h * 3.5
        cell = [l for l in body if top <= l.y < bottom and l is not st and l.x >= num_x - 20]
        car = _normalize(_join([l for l in cell if l.x + l.w / 2 < b1]))
        serial = _clean_code(_join([l for l in cell if b1 <= l.x + l.w / 2 < b2]))
        call = _normalize(_join([l for l in cell if l.x + l.w / 2 >= b2]))
        rows.append((car, serial, call))
    return rows


# ---------- разбор ----------

def parse_pages(pages: list[OcrPage]) -> dict[str, str]:
    data = {f.key: "" for f in FIELDS}
    page = pages[0]
    for pg in pages:  # «()» — так OCR видит ноль
        pg.lines = [OcrLine(l.text.replace("()", "0"), l.x, l.y, l.w, l.h) for l in pg.lines]
    lines = sorted(page.lines, key=lambda l: (l.y, l.x))
    mid = page.width * 0.5
    tol = page.height * 0.006  # ~20 px при 300 dpi

    full_text = "\n".join(l.text for l in lines)

    # --- договор: цифры номера OCR иногда теряет — берём самый полный из вариантов ---
    contract_re = re.compile(
        r"от\s+(\d{1,2}[.,]\d{1,2}[.,]\d{4})\s*(.*?)\s*направляем", re.I | re.S
    )
    contract_line = next((l for l in lines if _matches(l.text, "на основании договора")), None)
    candidates = [full_text]
    if contract_line:
        box = (contract_line.x - 10, contract_line.y - 15,
               contract_line.x + contract_line.w + 10, contract_line.y + contract_line.h + 15)
        candidates += [page.ocr_region(*box, zoom=z) for z in (2.0, 1.0)]
    best_num = ""
    for text in candidates:
        m = contract_re.search(_fix_number_sign(text))
        if not m:
            continue
        if not data["contract_date"]:
            data["contract_date"] = m.group(1).replace(",", ".")
        num = re.search(r"(\d[\d\s]*)\s*/\s*([А-ЯA-Z]{1,3})", m.group(2))
        if num:
            cand = re.sub(r"\s+", "", num.group(1)) + "/" + num.group(2).replace("D", "Д")
        else:
            cand = m.group(2).replace("№", "").strip()
        if len(re.sub(r"\D", "", cand)) > len(re.sub(r"\D", "", best_num)):
            best_num = cand
    data["contract_number"] = best_num

    # --- исходящий номер/дата (рукописные, OCR обычно не справляется) ---
    for ln in lines:
        if ln.x < mid and ln.y < page.height * 0.25:
            m = re.search(r"(\d{2}[.,]\d{2}[.,]\d{4}).*?№\s*([\d\-/]+)", _fix_number_sign(ln.text))
            if m:
                data["outgoing_date"] = m.group(1).replace(",", ".")
                data["outgoing_number"] = m.group(2)

    # --- поля бланка по подписям слева ---
    labels = [l for l in lines if l.x + l.w < mid * 1.05 and l.x > page.width * 0.1]
    anchors: list[tuple[str, float, float]] = []
    used: set[int] = set()
    for key, kw in ANCHORS:
        for i, lb in enumerate(labels):
            if i not in used and _matches(lb.text, kw):
                used.add(i)
                anchors.append((key, lb.y, lb.h))
                break
    anchors.sort(key=lambda a: a[1])

    values = [l for l in lines if l.x >= mid]
    for idx, (key, top, h) in enumerate(anchors):
        if idx + 1 < len(anchors):
            bottom = anchors[idx + 1][1] - tol
        else:
            bottom = top + page.height * 0.03
        chunk = [v for v in values if top - tol <= v.y < bottom]

        if key == "request_date":
            data[key] = _parse_date_row(page, chunk, top, h, mid)
            continue

        if chunk:
            data[key] = _normalize(_join(_reread_rows(page, chunk)))
        else:
            # значение не нашлось — перечитываем строку справа от подписи
            box = (mid * 1.02, top - h * 0.4, page.width * 0.97, top + h * 1.4)
            data[key] = _normalize(_reread(page, box, ""))

    # --- подпись и исполнитель письма внизу ---
    date_y = next((y for k, y, _ in anchors if k == "request_date"), page.height * 0.75)
    bottom_left = [l for l in lines if l.y > date_y + page.height * 0.03 and l.x < mid]
    bottom_right = [l for l in lines if l.y > date_y + page.height * 0.03 and l.x >= mid]
    signer_pos = [l for l in bottom_left if not re.search(r"\d", l.text)]
    data["signer_position"] = _normalize(_join(signer_pos))
    data["signer_name"] = _normalize(_join(bottom_right))
    for l in bottom_left:
        m = re.match(r"^\s*[\dOОl]*\s*([А-ЯЁ][а-яё\-]+)\s+[\dOОl\s\-]{5,}$", l.text)
        if m:
            data["applicant_surname"] = m.group(1)

    # --- приложение со списком СТС (на следующих страницах) ---
    rows = []
    for pg in pages[1:]:
        rows += _parse_attachment(pg)
    if rows:
        data["attachment"] = "\n".join(
            f"{i}. " + "; ".join(x for x in r if x) for i, r in enumerate(rows, 1))
        data["vehicle"] = "; ".join(r[0] for r in rows if r[0])
        serials = [r[1] for r in rows if r[1]]
        if serials and re.search(r"(?i)приложени", data["serial_number"]):
            data["serial_number"] = ", ".join(serials)

    # --- модель из перечня оборудования (в заявках на установку отдельного поля нет) ---
    if not data["model"]:
        m = re.search(r"(?i)радиостанци\w*\s+\w+\s+([A-Z]{1,4}\d[\w\-]*)", data["equipment"])
        if m:
            data["model"] = m.group(1)

    data["task_number"] = data["outgoing_number"]

    # --- нормализация ---
    for k in ("model", "inventory_number", "serial_number"):
        data[k] = _clean_code(data[k])
    for k in ("applicant_phone", "contact_phone"):
        data[k] = _clean_phone(data[k])
    data["email"] = re.sub(r"^\W+|\W+$", "", data["email"].replace(" ", ""))

    return data


def parse_request(pdf_path: str) -> dict[str, str]:
    return parse_pages(ocr_pdf(pdf_path))


if __name__ == "__main__":
    import sys

    result = parse_request(sys.argv[1])
    for f in FIELDS:
        print(f"{f.title:45} | {result[f.key]}")
