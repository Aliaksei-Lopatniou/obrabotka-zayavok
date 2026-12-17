"""Материалы: склад (единый каталог) и стандартные перечни по видам работ."""
import json
import re
from dataclasses import asdict, dataclass, replace
from datetime import datetime
from pathlib import Path

import openpyxl

APP_DIR = Path(__file__).resolve().parent
TEMPLATES_DIR = APP_DIR / "шаблоны"
# Единый каталог материалов. Строки, залитые цветом (серым), — оборудование,
# которое кроме приложения попадает ещё и в акт технического обследования.
WAREHOUSE_FILE = TEMPLATES_DIR / "белинкасс материалы.xlsx"
SETTINGS_FILE = APP_DIR / "настройки.json"
# Журнал списаний с остатка «По данным бухгалтерского учета»
WRITE_OFF_LOG = APP_DIR / "данные" / "списания.txt"

# Виды работ. Стандартный перечень для каждого задаётся в программе («Настройки…»)
# из материалов каталога.
WORK_TYPES: tuple[str, ...] = ("Установка", "Переустановка", "Ремонт")


class MaterialsError(Exception):
    pass


@dataclass
class Material:
    name: str
    code: str
    unit: str
    qty: float
    note: str = ""
    step: float = 0.0  # шаг кнопок +/−
    price: float = 0.0  # цена со склада, руб. коп.
    survey: bool = False  # выделен в каталоге → идёт и в акт обследования
    stock: float | None = None  # остаток «По данным бухгалтерского учета: Количество»

    def __post_init__(self) -> None:
        # Дробные нормы (0,1 рулона, 0,04 бухты) меняются на свою же величину, остальные — на 1.
        if not self.step:
            self.step = self.qty if 0 < self.qty < 1 else 1.0

    @property
    def label(self) -> str:
        return f"{self.code} — {self.name}" if self.code else self.name


def format_qty(q: float) -> str:
    q = round(q, 4)
    return (f"{q:.4f}".rstrip("0").rstrip(".")).replace(".", ",") if q % 1 else str(int(q))


def _num(v) -> float | None:
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("\xa0", "").replace(" ", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _code(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def code_key(code: str) -> str:
    """Для сравнения кодов ТМЦ: «0000001670» и «1670» — один материал."""
    return code.strip().lstrip("0") or code.strip()


def _norm(v) -> str:
    """Текст заголовка без пробелов, переносов и знаков: «Единица\nизмерения» → «единицаизмерения»."""
    return re.sub(r"[^a-zа-яё0-9]", "", str(v or "").lower().replace("ё", "е"))


# ---------- склад ----------

def load_warehouse(path: Path = WAREHOUSE_FILE) -> list[Material]:
    """Читает выгрузку склада.

    Колонки ищутся по строке заголовка (Код ТМЦ / Товарно-материальные ценности /
    Единица измерения / Цена). Заголовок может стоять не в начале: строки с материалами
    и выше, и ниже него читаются по тем же колонкам.
    """
    if not path.is_file():
        return []
    # не read_only: нужна заливка ячеек
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        cells = [list(r) for ws in wb.worksheets for r in ws.iter_rows()]
    finally:
        wb.close()
    rows = [[c.value for c in r] for r in cells]

    cols = None
    header_rows: set[int] = set()
    for i, row in enumerate(rows):
        n = [_norm(v) for v in row]
        code_c = next((c for c, t in enumerate(n) if t.startswith("кодтмц")), None)
        name_c = next((c for c, t in enumerate(n) if t.startswith("товарноматериальн")), None)
        if code_c is None or name_c is None:
            continue
        unit_c = next((c for c, t in enumerate(n) if t.startswith("единица")), None)
        price_c = next((c for c, t in enumerate(n) if t.startswith("цена")), None)
        cols = (code_c, name_c, unit_c, price_c)
        stock_c, _ = _stock_columns(rows, i)
        header_rows.add(i)
        header_rows.add(i + 1)  # строка под-заголовков у объединённых ячеек
        break
    if cols is None:
        raise MaterialsError(
            f"В файле {path.name} не найдена строка заголовка с колонками "
            "«Код ТМЦ» и «Товарно-материальные ценности».")
    code_c, name_c, unit_c, price_c = cols

    items: dict[str, Material] = {}
    for i, row in enumerate(rows):
        if i in header_rows:
            continue
        get = lambda c: row[c] if c is not None and c < len(row) else None  # noqa: E731
        name = str(get(name_c) or "").strip()
        code = _code(get(code_c))
        # строки с номерами колонок «1 2 3», заголовки групп и итоги пропускаем
        if not name or not code or not re.search(r"[A-Za-zА-Яа-яЁё]", name):
            continue
        if _norm(name).startswith(("итого", "всего")):
            continue
        # «Единица измерения» может занимать две колонки (код + наименование) —
        # берём первую текстовую ячейку до колонки цены.
        unit = ""
        if unit_c is not None:
            end = price_c if price_c is not None and price_c > unit_c else unit_c + 2
            for c in range(unit_c, end):
                v = get(c)
                if v not in (None, "") and _num(v) is None:
                    unit = str(v).strip()
                    break
        price = _num(get(price_c)) or 0.0
        # выделенной считается строка, где залита хоть одна ячейка до колонки цены (обычно «№»)
        last = max(c for c in (code_c, name_c, unit_c, price_c) if c is not None)
        survey = any(_highlighted(cell) for cell in cells[i][:last + 1])
        stock = _num(get(stock_c)) if stock_c is not None else None
        if stock_c is not None and stock is None:
            stock = 0.0  # пустая ячейка остатка — нет на остатке
        items.setdefault(code_key(code), Material(name, code, unit, 0.0, price=price, step=1.0,
                                                  survey=survey, stock=stock))
    return list(items.values())


def _stock_columns(rows: list[list], header: int) -> tuple[int | None, int | None]:
    """Колонки «Количество» и «Стоимость» под заголовком «По данным бухгалтерского учета»
    (0-based). Под-заголовки — в той же или следующей строке."""
    top = [_norm(v) for v in rows[header]]
    start = next((c for c, t in enumerate(top) if t.startswith("поданнымбухгалтерск")), None)
    if start is None:
        return None, None
    qty_c = cost_c = None
    for r in (header + 1, header):
        if r >= len(rows):
            continue
        sub = [_norm(v) for v in rows[r]]
        for c in range(start, len(sub)):
            if qty_c is None and sub[c].startswith("количеств"):
                qty_c = c
            elif cost_c is None and sub[c].startswith("стоимост") and (qty_c is not None):
                cost_c = c
        if qty_c is not None:
            break
    return qty_c, cost_c


def stock_shortages(materials: list[Material],
                    warehouse: list[Material]) -> list[str]:
    """Строки предупреждений: чего не хватает на остатке и чего нет в каталоге."""
    by_code = {code_key(m.code): m for m in warehouse}
    out = []
    for m in materials:
        if m.qty <= 0:
            continue
        w = by_code.get(code_key(m.code)) if m.code else None
        if w is None:
            out.append(f"{m.name}: нет в каталоге — не будет списан")
        elif w.stock is not None and m.qty > w.stock + 1e-9:
            out.append(f"{w.code} {w.name}: нужно {format_qty(m.qty)} {w.unit}, "
                       f"на остатке {format_qty(w.stock)}")
    return out


def is_locked(path: Path = WAREHOUSE_FILE) -> bool:
    """Файл открыт в Excel (записать в него нельзя)."""
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


def write_off(excel, materials: list[Material], title: str,
              path: Path = WAREHOUSE_FILE) -> list[str]:
    """Вычитает количество материалов из «По данным бухгалтерского учета» (через Excel,
    оформление файла сохраняется). Стоимость уменьшается на количество × цену, при нуле
    остатка — обнуляется. Пишет журнал. Возвращает строки «было → стало»."""
    if not path.is_file():
        raise MaterialsError(f"Нет файла {path.name}")
    # строки и колонки — по свежему чтению файла
    wb_x = openpyxl.load_workbook(path, data_only=True)
    try:
        rows_by_sheet = {ws.title: [list(r) for r in ws.iter_rows(values_only=True)]
                         for ws in wb_x.worksheets}
    finally:
        wb_x.close()
    places: dict[str, tuple[str, int]] = {}  # код → (лист, строка 1-based)
    cols: dict[str, tuple[int, int | None]] = {}
    for sheet, rows in rows_by_sheet.items():
        header = None
        for i, row in enumerate(rows):
            n = [_norm(v) for v in row]
            if any(t.startswith("кодтмц") for t in n) and any(
                    t.startswith("товарноматериальн") for t in n):
                header = i
                code_c = next(c for c, t in enumerate(n) if t.startswith("кодтмц"))
                break
        if header is None:
            continue
        qty_c, cost_c = _stock_columns(rows, header)
        if qty_c is None:
            continue
        cols[sheet] = (qty_c, cost_c)
        for i, row in enumerate(rows):
            if i <= header + 1 or code_c >= len(row):
                continue
            code = _code(row[code_c])
            if code:
                places.setdefault(code_key(code), (sheet, i + 1))
    if not cols:
        raise MaterialsError(f"В файле {path.name} не найдена колонка «Количество» под "
                             "«По данным бухгалтерского учета».")

    wb = excel.Workbooks.Open(str(path), 0)
    try:
        if wb.ReadOnly:
            raise MaterialsError(f"Файл {path.name} открыт в Excel — закройте его.")
        log, out = [], []
        for m in materials:
            if m.qty <= 0 or not m.code or code_key(m.code) not in places:
                continue
            sheet, r = places[code_key(m.code)]
            qty_c, cost_c = cols[sheet]
            ws = wb.Worksheets(sheet)
            q_cell = ws.Cells(r, qty_c + 1)
            before = _num(q_cell.Value) or 0.0
            after = round(before - m.qty, 4)
            q_cell.Value = after
            if cost_c is not None:
                c_cell = ws.Cells(r, cost_c + 1)
                cost = _num(c_cell.Value) or 0.0
                c_cell.Value = 0 if after == 0 else round(cost - m.qty * m.price, 2)
            line = (f"{m.code} {m.name}: {format_qty(before)} − {format_qty(m.qty)} = "
                    f"{format_qty(after)} {m.unit}")
            out.append(line)
            log.append(f"{datetime.now():%d.%m.%Y %H:%M}\t{title}\t{m.code}\t{m.name}\t"
                       f"{format_qty(before)}\t{format_qty(m.qty)}\t{format_qty(after)}")
        wb.Save()
    finally:
        wb.Close(False)
    if log:
        WRITE_OFF_LOG.parent.mkdir(exist_ok=True)
        new = not WRITE_OFF_LOG.is_file()
        with open(WRITE_OFF_LOG, "a", encoding="utf-8-sig" if new else "utf-8") as f:
            if new:
                f.write("дата\tзаявка\tкод\tнаименование\tбыло\tсписано\tстало\n")
            f.write("\n".join(log) + "\n")
    return out


def _highlighted(cell) -> bool:
    """Ячейка залита цветом (не белым и не «нет заливки»)."""
    f = cell.fill
    if f is None or f.fill_type in (None, "none"):
        return False
    c = f.fgColor
    if c is None:
        return False
    if c.type == "rgb":
        return str(c.rgb).upper()[-6:] != "FFFFFF"
    if c.type == "theme":
        return not (c.theme == 0 and not c.tint)  # тема 0 без оттенка — белый
    if c.type == "indexed":
        return c.indexed not in (9, 64, 65)  # белый и системные «без цвета»
    return True


# ---------- настройки: стандартные перечни ----------

def _load_settings() -> dict:
    if SETTINGS_FILE.is_file():
        try:
            return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}
    return {}


def save_default_materials(defaults: dict[str, list[Material]]) -> None:
    data = _load_settings()
    data["defaults"] = {
        wt: [{"code": m.code, "name": m.name, "unit": m.unit, "qty": m.qty, "note": m.note}
             for m in items]
        for wt, items in defaults.items()
    }
    SETTINGS_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def default_materials(work_type: str, warehouse: list[Material] | None = None) -> list[Material]:
    """Стандартный перечень вида работ из настроек программы. Название, единица,
    цена и признак «в акт» уточняются по каталогу (по коду ТМЦ)."""
    saved = _load_settings().get("defaults", {}).get(work_type, [])
    items = [Material(d.get("name", ""), d.get("code", ""), d.get("unit", ""),
                      float(d.get("qty", 0)), d.get("note", "")) for d in saved]
    by_code = {code_key(m.code): m for m in (warehouse or [])}
    out = []
    for m in items:
        w = by_code.get(code_key(m.code))
        if w:
            m = replace(m, name=w.name, code=w.code, unit=w.unit or m.unit, price=w.price,
                        survey=w.survey, stock=w.stock)
        out.append(replace(m))
    return out


def catalog(warehouse: list[Material] | None = None) -> list[Material]:
    """Каталог для ручного добавления: материалы каталога по алфавиту."""
    return sorted(warehouse or [], key=lambda m: m.name.lower())


def as_dict(m: Material) -> dict:
    return asdict(m)


if __name__ == "__main__":
    import sys

    wh = load_warehouse(Path(sys.argv[1])) if len(sys.argv) > 1 else load_warehouse()
    print("склад:", len(wh))
    for m in wh:
        print(f"  {m.code:>12} | {m.unit:5} | {m.price:>10.2f} | {'АКТ' if m.survey else '   '} | {m.name}")
    for wt in WORK_TYPES:
        print(wt, len(default_materials(wt, wh)))
