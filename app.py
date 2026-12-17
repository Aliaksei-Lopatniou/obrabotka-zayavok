"""Окно обработки заявок: загрузка PDF, распознавание, правка полей, материалы, отчёт."""
import json
import os
import queue
import threading
import tkinter as tk
from dataclasses import asdict, dataclass, field, replace
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pymupdf

from materials import (WAREHOUSE_FILE, WORK_TYPES, Material, MaterialsError, catalog,
                       code_key, default_materials, format_qty, is_locked, load_warehouse,
                       stock_shortages, write_off)
from cars import CARS_XLSX, Car, load_cars
from performers import PERFORMERS_XLSX, Performer, load_performers
from report import ReportError, build_report_set
from request_parser import FIELDS, parse_request
from settings_window import SettingsWindow, VariablesWindow
from templating import Office, build_values

APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "данные"
PREVIEW_DPI = 110
DEFAULT_WORK_TYPE = "Установка"


@dataclass
class Request:
    pdf_path: Path
    data: dict[str, str] = field(default_factory=dict)
    work_type: str = DEFAULT_WORK_TYPE
    materials: list[Material] = field(default_factory=list)
    materials_edited: bool = False
    performers: list[str] = field(default_factory=list)  # ФИО по порядку
    car: str = ""  # Car.label
    findings: str = ""  # «По результатам обследования выявлено» для акта
    findings_edited: bool = False  # правили вручную — не пересобирать из материалов
    findings_offered: set = field(default_factory=set)  # коды, по которым строка уже была
    written_off: bool = False  # материалы уже списаны с остатка
    saved: bool = False

    @property
    def title(self) -> str:
        return self.pdf_path.stem


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Обработка заявок")
        self.geometry("1500x900")
        self.minsize(1000, 600)
        self.state("zoomed")  # на весь экран, чтобы нижняя панель не уходила под панель задач

        self.requests: list[Request] = []
        self.current: Request | None = None
        self.widgets: dict[str, tk.Widget] = {}
        self.preview_images: list[tk.PhotoImage] = []
        self.jobs: queue.Queue = queue.Queue()
        self.results: queue.Queue = queue.Queue()
        self._loading_form = False
        self.warehouse: list[Material] = []
        self.catalog: list[Material] = []
        self.performers: list[Performer] = []
        self.cars: list[Car] = []
        self._source_errors = self._load_sources()
        # новые заявки получают исполнителей предыдущей (обычно выезжает та же бригада)
        self.last_performers = [self.performers[0].fio] if len(self.performers) == 1 else []
        self.last_car = self.cars[0].label if len(self.cars) == 1 else ""

        self._build_ui()
        threading.Thread(target=self._worker, daemon=True).start()
        self.after(200, self._poll_results)
        if self._source_errors:
            self.after(300, lambda: messagebox.showwarning(
                "Справочники", "\n\n".join(self._source_errors)))

    # ---------- справочники: склад и исполнители ----------
    def _load_sources(self) -> list[str]:
        errors = []
        try:
            self.warehouse = load_warehouse()
        except (MaterialsError, OSError) as e:
            self.warehouse = []
            errors.append(f"Склад: {e}")
        self.catalog = catalog(self.warehouse)
        try:
            self.performers = load_performers()
        except OSError as e:
            self.performers = []
            errors.append(f"Исполнители: {e}")
        try:
            self.cars = load_cars()
        except OSError as e:
            self.cars = []
            errors.append(f"Автомобили: {e}")
        return errors

    def reload_sources(self) -> None:
        errors = self._load_sources()
        self.performer_combo.configure(values=[p.fio for p in self.performers])
        self.car_combo.configure(values=[c.label for c in self.cars])
        self._update_performer_hint()
        self._render_performers()  # должности и пометки «нет в списке» могли измениться
        self._update_car_hint()
        self._filter_catalog()
        self.status.set(f"Склад: {len(self.warehouse)} позиций, "
                        f"исполнителей: {len(self.performers)}, автомобилей: {len(self.cars)}")
        if errors:
            messagebox.showwarning("Справочники", "\n\n".join(errors))

    def _performer(self, fio: str) -> Performer | None:
        return next((p for p in self.performers if p.fio == fio), None)

    def _people(self, req: Request) -> list[Performer]:
        """Исполнители заявки по порядку; вписанные вручную — только с ФИО."""
        return [self._performer(n) or Performer(n) for n in req.performers]

    def _car(self, label: str) -> Car | None:
        """Автомобиль из списка; вписанный вручную текст — как название без номера."""
        label = " ".join(label.split())
        if not label:
            return None
        return next((c for c in self.cars if c.label == label), None) or Car(label)

    def open_settings(self) -> None:
        SettingsWindow(self)

    def open_variables(self) -> None:
        VariablesWindow(self)

    def example_values(self) -> dict[str, str]:
        """Значения переменных по выбранной заявке — примеры для инструкции."""
        req = self.current
        if req is None or not req.data:
            return {}
        return build_values(req.data, self._people(req), req.work_type, self._car(req.car),
                            req.materials, req.findings)

    # ---------- интерфейс ----------
    def _build_ui(self) -> None:
        style = ttk.Style(self)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        style.configure("Field.TLabel", font=("Segoe UI", 9, "bold"))
        style.configure("Small.TButton", padding=(2, 0), width=3)

        bar = ttk.Frame(self, padding=(8, 6))
        bar.pack(fill="x")
        ttk.Button(bar, text="Добавить заявку (PDF)…", command=self.add_files).pack(side="left")
        ttk.Button(bar, text="Сохранить", command=self.save_current).pack(side="left", padx=6)
        ttk.Button(bar, text="Распознать заново", command=self.reparse_current).pack(side="left")
        ttk.Button(bar, text="Сформировать отчёт…", command=self.make_report).pack(
            side="left", padx=6)
        ttk.Button(bar, text="Переменные", command=self.open_variables).pack(side="right")
        ttk.Button(bar, text="Настройки…", command=self.open_settings).pack(side="right", padx=6)
        self.status = tk.StringVar(value="Добавьте PDF-заявку")
        ttk.Label(bar, textvariable=self.status, foreground="#555").pack(side="left", padx=16)
        self.progress = ttk.Progressbar(bar, mode="indeterminate", length=160)

        panes = ttk.PanedWindow(self, orient="horizontal")
        panes.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        # список заявок
        left = ttk.Frame(panes)
        ttk.Label(left, text="Заявки", style="Field.TLabel").pack(anchor="w")
        self.listbox = tk.Listbox(left, activestyle="none", exportselection=False,
                                  font=("Segoe UI", 10))
        self.listbox.pack(fill="both", expand=True, pady=(4, 0))
        self.listbox.bind("<<ListboxSelect>>", self._on_select)
        panes.add(left, weight=1)

        # вкладки: данные заявки / работы и материалы
        self.tabs = ttk.Notebook(panes)
        self.form = self._scrollable(self.tabs, "Данные заявки")
        self._build_form()
        mat_tab = ttk.Frame(self.tabs, padding=(8, 8))
        self.tabs.add(mat_tab, text="Работы и материалы")
        self._build_materials_tab(mat_tab)
        panes.add(self.tabs, weight=3)

        # просмотр PDF
        right = ttk.Frame(panes)
        self.preview = tk.Canvas(right, background="#888", highlightthickness=0)
        pv_y = ttk.Scrollbar(right, orient="vertical", command=self.preview.yview)
        pv_x = ttk.Scrollbar(right, orient="horizontal", command=self.preview.xview)
        self.preview.configure(yscrollcommand=pv_y.set, xscrollcommand=pv_x.set)
        pv_y.pack(side="right", fill="y")
        pv_x.pack(side="bottom", fill="x")
        self.preview.pack(fill="both", expand=True)
        self._bind_wheel(self.preview, self.preview)
        panes.add(right, weight=3)

    def _scrollable(self, parent: tk.Widget, tab_title: str | None = None) -> ttk.Frame:
        """Прокручиваемая область; если указан tab_title — добавляется вкладкой."""
        outer = ttk.Frame(parent)
        canvas = tk.Canvas(outer, highlightthickness=0)
        scroll = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas, padding=(8, 0, 8, 8))
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        win = canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win, width=e.width))
        canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self._bind_wheel(canvas, inner)
        inner.canvas = canvas
        if tab_title:
            parent.add(outer, text=tab_title)
        else:
            outer.pack(fill="both", expand=True)
        return inner

    def _bind_wheel(self, canvas: tk.Canvas, area: tk.Widget) -> None:
        def wheel(e):
            canvas.yview_scroll(int(-e.delta / 120) * 3, "units")
        area.bind("<Enter>", lambda e: self.bind_all("<MouseWheel>", wheel))
        area.bind("<Leave>", lambda e: self.unbind_all("<MouseWheel>"))

    def _build_form(self) -> None:
        self.form.columnconfigure(0, weight=1)
        for row, f in enumerate(FIELDS):
            ttk.Label(self.form, text=f.title, style="Field.TLabel").grid(
                row=row * 2, column=0, sticky="w", pady=(8, 2))
            if f.multiline:
                w = tk.Text(self.form, height=4, wrap="word", font=("Segoe UI", 10),
                            relief="solid", borderwidth=1, undo=True)
                w.bind("<<Modified>>", lambda e, k=f.key: self._on_text_modified(e, k))
            else:
                var = tk.StringVar()
                var.trace_add("write", lambda *_, k=f.key, v=var: self._on_edit(k, v.get()))
                w = ttk.Entry(self.form, textvariable=var, font=("Segoe UI", 10))
                w.var = var
            w.grid(row=row * 2 + 1, column=0, sticky="ew")
            self.widgets[f.key] = w
        self._set_form_state("disabled")

    def _build_materials_tab(self, tab: ttk.Frame) -> None:
        who = ttk.Frame(tab)
        who.pack(fill="x", pady=(0, 8))
        ttk.Label(who, text="Исполнители:", style="Field.TLabel").pack(side="left", anchor="n")
        box = ttk.Frame(who)
        box.pack(side="left", fill="x", expand=True, padx=(10, 0))
        pick = ttk.Frame(box)
        pick.pack(fill="x")
        self.performer = tk.StringVar()
        self.performer_combo = ttk.Combobox(pick, textvariable=self.performer, width=30,
                                            values=[p.fio for p in self.performers])
        self.performer_combo.pack(side="left")
        # выбор из списка сразу добавляет; вписанное вручную — по Enter или кнопке
        self.performer_combo.bind("<<ComboboxSelected>>", lambda e: self._add_performer())
        self.performer_combo.bind("<Return>", lambda e: self._add_performer())
        self.performer.trace_add("write", lambda *_: self._update_performer_hint())
        self.performer_add_btn = ttk.Button(pick, text="Добавить", command=self._add_performer)
        self.performer_add_btn.pack(side="left", padx=6)
        self.performer_hint = tk.StringVar()
        self.performer_hint_label = ttk.Label(pick, textvariable=self.performer_hint)
        self.performer_hint_label.pack(side="left", padx=4)

        chosen = ttk.Frame(box)
        chosen.pack(fill="x", pady=(4, 0))
        self.performer_list = tk.Listbox(chosen, height=3, activestyle="none",
                                         exportselection=False, font=("Segoe UI", 10))
        self.performer_list.pack(side="left", fill="x", expand=True)
        self.performer_list.bind("<Delete>", lambda e: self._remove_performer())
        btns = ttk.Frame(chosen)
        btns.pack(side="left", padx=(6, 0), anchor="n")
        self.performer_btns = [
            ttk.Button(btns, text="▲", style="Small.TButton",
                       command=lambda: self._move_performer(-1)),
            ttk.Button(btns, text="▼", style="Small.TButton",
                       command=lambda: self._move_performer(+1)),
            ttk.Button(btns, text="Убрать", command=self._remove_performer),
        ]
        for b in self.performer_btns:
            b.pack(side="left", padx=1)
        self._update_performer_hint()

        car_row = ttk.Frame(tab)
        car_row.pack(fill="x", pady=(0, 8))
        ttk.Label(car_row, text="Автомобиль:", style="Field.TLabel").pack(side="left")
        self.car = tk.StringVar()
        self.car_combo = ttk.Combobox(car_row, textvariable=self.car, width=30,
                                      values=[c.label for c in self.cars])
        self.car_combo.pack(side="left", padx=(10, 0))
        self.car.trace_add("write", lambda *_: self._on_car())
        self.car_hint = tk.StringVar()
        self.car_hint_label = ttk.Label(car_row, textvariable=self.car_hint)
        self.car_hint_label.pack(side="left", padx=10)
        self._update_car_hint()

        top = ttk.Frame(tab)
        top.pack(fill="x")
        ttk.Label(top, text="Вид работ:", style="Field.TLabel").pack(side="left")
        self.work_type = tk.StringVar(value=DEFAULT_WORK_TYPE)
        self.work_buttons = []
        for wt in WORK_TYPES:
            b = ttk.Radiobutton(top, text=wt, value=wt, variable=self.work_type,
                                command=self._on_work_type)
            b.pack(side="left", padx=(10, 0))
            self.work_buttons.append(b)
        self.reset_btn = ttk.Button(top, text="Стандартный перечень",
                                    command=self._reset_materials)
        self.reset_btn.pack(side="right")

        self.mat_info = tk.StringVar()
        ttk.Label(tab, textvariable=self.mat_info, foreground="#a05000",
                  wraplength=600).pack(fill="x", pady=(6, 0))

        add = ttk.Frame(tab)
        add.pack(fill="x", side="bottom", pady=(8, 0))

        found = ttk.Frame(tab)
        found.pack(fill="x", side="bottom", pady=(8, 0))
        ttk.Label(found, text="Выявлено (для акта обследования, {%акт_выявлено%}):",
                  style="Field.TLabel").pack(anchor="w")
        ttk.Label(found, foreground="#555", text=(
            "Материалы, выделенные серым, идут в таблицу акта. При их добавлении сюда "
            "дописывается строка — поправьте формулировку при необходимости.")).pack(anchor="w")
        self.findings = tk.Text(found, height=4, wrap="word", font=("Segoe UI", 10),
                                relief="solid", borderwidth=1, undo=True)
        self.findings.pack(fill="x", pady=(2, 0))
        self.findings.bind("<<Modified>>", self._on_findings_modified)
        ttk.Label(add, text="Добавить материал:").pack(side="left")
        self.add_var = tk.StringVar()
        self.add_combo = ttk.Combobox(add, textvariable=self.add_var, height=20)
        self.add_combo.pack(side="left", fill="x", expand=True, padx=6)
        # поиск по коду или части названия прямо при наборе
        self.add_combo.bind("<KeyRelease>", lambda e: self._filter_catalog(e))
        self.add_combo.bind("<Return>", lambda e: self._add_material())
        self._filter_catalog()
        self.add_btn = ttk.Button(add, text="Добавить", command=self._add_material)
        self.add_btn.pack(side="left")

        holder = ttk.Frame(tab)
        holder.pack(fill="both", expand=True, pady=(8, 0))
        self.mat_frame = self._scrollable(holder)
        self._render_materials()

    def _set_form_state(self, state: str) -> None:
        for w in self.widgets.values():
            w.configure(state=state)
        for w in getattr(self, "work_buttons", []) + getattr(self, "performer_btns", []) + [
                getattr(self, "reset_btn", None), getattr(self, "add_btn", None),
                getattr(self, "add_combo", None), getattr(self, "performer_combo", None),
                getattr(self, "performer_add_btn", None), getattr(self, "performer_list", None),
                getattr(self, "car_combo", None), getattr(self, "findings", None)]:
            if w is not None:
                w.configure(state=state)

    # ---------- редактирование полей ----------
    def _on_edit(self, key: str, value: str) -> None:
        if self._loading_form or not self.current:
            return
        self.current.data[key] = value
        self._mark_dirty()

    def _on_text_modified(self, event, key: str) -> None:
        w = event.widget
        if w.edit_modified():
            w.edit_modified(False)
            self._on_edit(key, w.get("1.0", "end-1c"))

    def _mark_dirty(self) -> None:
        if self.current and self.current.saved:
            self.current.saved = False
            self._refresh_list()

    def _fill_form(self, req: Request | None) -> None:
        self._loading_form = True
        self._set_form_state("normal")
        for f in FIELDS:
            w = self.widgets[f.key]
            value = req.data.get(f.key, "") if req else ""
            if isinstance(w, tk.Text):
                w.delete("1.0", "end")
                w.insert("1.0", value)
                w.edit_modified(False)
                w.edit_reset()
            else:
                w.var.set(value)
        self.work_type.set(req.work_type if req else DEFAULT_WORK_TYPE)
        self.performer.set("")
        self.car.set(req.car if req else "")
        self._render_materials()
        self._render_performers()
        self._show_findings()
        if not req:
            self._set_form_state("disabled")
        self._loading_form = False

    # ---------- исполнители ----------
    def _render_performers(self, select: int | None = None) -> None:
        lb = self.performer_list
        state = lb.cget("state")
        lb.configure(state="normal")
        lb.delete(0, "end")
        names = self.current.performers if self.current else []
        for i, name in enumerate(names, 1):
            p = self._performer(name)
            extra = f" — {p.position}" if p and p.position else (
                "" if p else "  (нет в списке — должность и падежи не подставятся)")
            lb.insert("end", f"{i}. {name}{extra}")
            if not p:
                lb.itemconfigure(i - 1, foreground="#a05000")
        if select is not None and 0 <= select < len(names):
            lb.selection_set(select)
            lb.see(select)
        lb.configure(state=state)

    def _performers_changed(self, select: int | None = None) -> None:
        self.last_performers = list(self.current.performers)
        self._render_performers(select)
        self._mark_dirty()

    def _add_performer(self) -> None:
        req = self.current
        name = " ".join(self.performer.get().split())
        if not req or not name:
            return
        if name in req.performers:
            messagebox.showinfo("Исполнители", f"{name} уже есть в списке.")
        else:
            req.performers.append(name)
            self._performers_changed(len(req.performers) - 1)
        self.performer.set("")

    def _remove_performer(self) -> None:
        sel = self.performer_list.curselection()
        if not self.current or not sel:
            return
        del self.current.performers[sel[0]]
        self._performers_changed(min(sel[0], len(self.current.performers) - 1))

    def _move_performer(self, delta: int) -> None:
        sel = self.performer_list.curselection()
        if not self.current or not sel:
            return
        i, items = sel[0], self.current.performers
        if not 0 <= i + delta < len(items):
            return
        items[i], items[i + delta] = items[i + delta], items[i]
        self._performers_changed(i + delta)

    def _update_performer_hint(self) -> None:
        if not self.performers:
            self.performer_hint.set(f"Нет списка исполнителей (файл шаблоны\\{PERFORMERS_XLSX.name})")
            self.performer_hint_label.configure(foreground="#a05000")
            return
        name = " ".join(self.performer.get().split())
        p = self._performer(name)
        if p:
            self.performer_hint.set(p.position)
            self.performer_hint_label.configure(foreground="#555")
        elif name:
            self.performer_hint.set("нет в списке — Enter или «Добавить», "
                                    "должность и падежи не подставятся")
            self.performer_hint_label.configure(foreground="#a05000")
        else:
            self.performer_hint.set("")

    def _on_car(self) -> None:
        self._update_car_hint()
        if self._loading_form or not self.current:
            return
        label = " ".join(self.car.get().split())
        if label != self.current.car:
            self.current.car = label
            self.last_car = label
            self._mark_dirty()

    def _update_car_hint(self) -> None:
        label = " ".join(self.car.get().split())
        if not self.cars:
            self.car_hint.set(f"Нет списка автомобилей (файл шаблоны\\{CARS_XLSX.name})")
            self.car_hint_label.configure(foreground="#a05000")
        elif label and not any(c.label == label for c in self.cars):
            self.car_hint.set("нет в списке — подставится как название, без номера")
            self.car_hint_label.configure(foreground="#a05000")
        else:
            self.car_hint.set("")

    # ---------- материалы ----------
    def _on_work_type(self) -> None:
        req = self.current
        new = self.work_type.get()
        if not req or new == req.work_type:
            return
        if req.materials_edited and not messagebox.askyesno(
                "Вид работ", f"Заменить материалы стандартным перечнем «{new}»?\n"
                             "Ручные изменения количества будут потеряны."):
            self.work_type.set(req.work_type)
            return
        req.work_type = new
        req.materials = default_materials(new, self.warehouse)
        req.materials_edited = False
        self._mark_dirty()
        self._sync_findings()
        self._render_materials()

    def _reset_materials(self) -> None:
        req = self.current
        if not req:
            return
        if req.materials_edited and not messagebox.askyesno(
                "Стандартный перечень", "Вернуть стандартный перечень и количества?"):
            return
        req.materials = default_materials(req.work_type, self.warehouse)
        req.materials_edited = False
        self._mark_dirty()
        self._sync_findings()
        self._render_materials()

    def _materials_changed(self) -> None:
        if self.current:
            self.current.materials_edited = True
            self._mark_dirty()
            self._sync_findings()

    # ---------- «Выявлено» для акта обследования ----------
    @staticmethod
    def _finding_line(m: Material) -> str:
        return f"- неисправно: {m.name}."

    def _sync_findings(self) -> None:
        """Пока поле не правили вручную, оно собирается из серых материалов заявки.
        После ручной правки только дописываются строки для новых серых материалов."""
        req = self.current
        if req and self._build_findings(req):
            self._show_findings()

    def _build_findings(self, req: Request) -> bool:
        """Пересобирает req.findings. True — текст изменился."""
        survey = [m for m in req.materials if m.survey and m.qty > 0]
        if not req.findings_edited:
            text = "\n".join(self._finding_line(m) for m in survey)
        else:  # ручной текст не трогаем, только дописываем новые материалы
            text = req.findings.rstrip()
            for m in survey:
                if (code_key(m.code) or m.name) not in req.findings_offered:
                    text = (text + "\n" if text else "") + self._finding_line(m)
        req.findings_offered |= {code_key(m.code) or m.name for m in survey}
        changed = text != req.findings
        req.findings = text
        return changed

    def _show_findings(self) -> None:
        req = self.current
        w = self.findings
        state = w.cget("state")
        w.configure(state="normal")
        w.delete("1.0", "end")
        w.insert("1.0", req.findings if req else "")
        w.edit_modified(False)
        w.edit_reset()
        w.configure(state=state)

    def _on_findings_modified(self, event) -> None:
        w = event.widget
        if not w.edit_modified():
            return
        w.edit_modified(False)
        req = self.current
        text = w.get("1.0", "end-1c")
        if self._loading_form or not req or text == req.findings:
            return
        req.findings = text
        req.findings_edited = True
        self._mark_dirty()

    def _filter_catalog(self, event=None) -> None:
        if event is not None and event.keysym in ("Up", "Down", "Return", "Escape", "Tab"):
            return
        q = self.add_var.get().strip().lower()
        labels = [m.label for m in self.catalog
                  if not q or q in m.name.lower() or q in m.code.lower()]
        self.add_combo.configure(values=labels[:300])

    def _add_material(self) -> None:
        req = self.current
        text = self.add_var.get().strip()
        if not req or not text:
            return
        known = next((m for m in self.catalog if text in (m.label, m.name, m.code)), None)
        new = (replace(known, qty=1.0, step=1.0) if known
               else Material(text, "", "шт", 1))
        key = code_key(new.code) or new.name
        if any((code_key(m.code) or m.name) == key for m in req.materials):
            messagebox.showinfo("Материал", "Этот материал уже есть в списке.")
            return
        req.materials.append(new)
        self.add_var.set("")
        self._filter_catalog()
        self._materials_changed()
        self._render_materials()
        self.after(50, lambda: self.mat_frame.canvas.yview_moveto(1.0))

    def _remove_material(self, m: Material) -> None:
        self.current.materials.remove(m)
        self._materials_changed()
        self._render_materials()

    def _change_qty(self, m: Material, var: tk.StringVar, delta: int) -> None:
        m.qty = max(0.0, round(m.qty + delta * m.step, 4))
        var.set(format_qty(m.qty))
        self._materials_changed()
        self._update_stock_mark(m)

    def _typed_qty(self, m: Material, var: tk.StringVar) -> None:
        try:
            q = float(var.get().replace(",", ".").strip() or 0)
        except ValueError:
            return
        if q >= 0 and q != m.qty:
            m.qty = q
            self._materials_changed()
            self._update_stock_mark(m)

    def _render_materials(self) -> None:
        frame = self.mat_frame
        for w in frame.winfo_children():
            w.destroy()
        req = self.current
        items = req.materials if req else []
        wt = req.work_type if req else self.work_type.get()

        if req and not items and not req.materials_edited:
            self.mat_info.set(f"Для вида работ «{wt}» стандартный перечень пуст. "
                              "Задайте его в «Настройках» или добавьте материалы вручную.")
        else:
            self.mat_info.set("Материалы с количеством 0 в отчёт не попадут." if items else "")

        frame.columnconfigure(1, weight=1)
        self._stock_labels = {}
        for c, h in enumerate(["№", "Наименование", "Код", "Ед.", "Количество", "", "В акт",
                               "Остаток"]):
            ttk.Label(frame, text=h, style="Field.TLabel").grid(
                row=0, column=c, sticky="w", padx=4, pady=(0, 4))
        for i, m in enumerate(items, 1):
            ttk.Label(frame, text=str(i)).grid(row=i, column=0, sticky="nw", padx=4, pady=3)
            name = tk.Label(frame, text=m.name, wraplength=380, justify="left",
                            font=("Segoe UI", 9), anchor="w")
            if m.survey:  # как в каталоге — серым фоном
                name.configure(background="#d9d9d9")
            name.grid(row=i, column=1, sticky="we", padx=4, pady=3)
            ttk.Label(frame, text=m.code).grid(row=i, column=2, sticky="w", padx=4)
            ttk.Label(frame, text=m.unit).grid(row=i, column=3, sticky="w", padx=4)

            qty = ttk.Frame(frame)
            qty.grid(row=i, column=4, sticky="w", padx=4)
            var = tk.StringVar(value=format_qty(m.qty))
            ttk.Button(qty, text="−", style="Small.TButton",
                       command=lambda m=m, v=var: self._change_qty(m, v, -1)).pack(side="left")
            e = ttk.Entry(qty, textvariable=var, width=7, justify="center")
            e.pack(side="left", padx=2)
            var.trace_add("write", lambda *_, m=m, v=var: self._typed_qty(m, v))
            ttk.Button(qty, text="+", style="Small.TButton",
                       command=lambda m=m, v=var: self._change_qty(m, v, +1)).pack(side="left")

            ttk.Button(frame, text="✕", style="Small.TButton",
                       command=lambda m=m: self._remove_material(m)).grid(
                row=i, column=5, sticky="w", padx=4)
            if m.survey:
                ttk.Label(frame, text="акт").grid(row=i, column=6, sticky="w", padx=4)
            stock = ttk.Label(frame)
            stock.grid(row=i, column=7, sticky="w", padx=4)
            self._stock_labels[id(m)] = (stock, m)
            self._update_stock_mark(m)
        frame.canvas.yview_moveto(0)

    def _update_stock_mark(self, m: Material) -> None:
        """Остаток по бухучёту рядом с количеством; красным — если не хватает."""
        lbl = getattr(self, "_stock_labels", {}).get(id(m), (None,))[0]
        if lbl is None or not lbl.winfo_exists():
            return
        if m.stock is None:
            lbl.configure(text="—" if not m.code else "нет в каталоге", foreground="#888")
        elif m.qty > m.stock + 1e-9:
            lbl.configure(text=f"{format_qty(m.stock)} — не хватает!", foreground="#c00000")
        else:
            lbl.configure(text=format_qty(m.stock), foreground="")

    def _refresh_stock(self) -> None:
        """Перечитывает остатки после списания и обновляет их в заявках."""
        try:
            self.warehouse = load_warehouse()
        except Exception:
            return
        self.catalog = catalog(self.warehouse)
        by_code = {code_key(w.code): w for w in self.warehouse}
        for r in self.requests:
            for m in r.materials:
                w = by_code.get(code_key(m.code)) if m.code else None
                m.stock = w.stock if w else None
        self._render_materials()

    # ---------- список заявок ----------
    def _refresh_list(self) -> None:
        sel = self.listbox.curselection()
        self.listbox.delete(0, "end")
        for r in self.requests:
            mark = "" if r.saved else "  •"
            self.listbox.insert("end", r.title + mark)
        if sel:
            self.listbox.selection_set(sel[0])

    def _on_select(self, _event=None) -> None:
        sel = self.listbox.curselection()
        if not sel:
            return
        self.current = self.requests[sel[0]]
        self._fill_form(self.current)
        self._show_preview(self.current.pdf_path)

    def _select(self, req: Request) -> None:
        idx = self.requests.index(req)
        self.listbox.selection_clear(0, "end")
        self.listbox.selection_set(idx)
        self.listbox.see(idx)
        self._on_select()

    # ---------- просмотр ----------
    def _show_preview(self, path: Path) -> None:
        self.preview.delete("all")
        self.preview_images.clear()
        y = 10
        width = 0
        with pymupdf.open(path) as doc:
            for page in doc:
                pix = page.get_pixmap(dpi=PREVIEW_DPI)
                img = tk.PhotoImage(data=pix.tobytes("png"))
                self.preview_images.append(img)
                self.preview.create_image(10, y, image=img, anchor="nw")
                y += pix.height + 10
                width = max(width, pix.width)
        self.preview.configure(scrollregion=(0, 0, width + 20, y))
        self.preview.yview_moveto(0)

    # ---------- загрузка и распознавание ----------
    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Выберите заявки", filetypes=[("PDF", "*.pdf"), ("Все файлы", "*.*")])
        for p in paths:
            path = Path(p)
            if any(r.pdf_path == path for r in self.requests):
                continue
            req = Request(path, materials=default_materials(DEFAULT_WORK_TYPE, self.warehouse),
                          performers=list(self.last_performers), car=self.last_car)
            self._build_findings(req)
            self.requests.append(req)
            self._enqueue(req)
        self._refresh_list()

    def reparse_current(self) -> None:
        if not self.current:
            return
        if not messagebox.askyesno("Распознать заново",
                                   "Ручные правки полей этой заявки будут заменены. Продолжить?"):
            return
        self._enqueue(self.current)

    def _enqueue(self, req: Request) -> None:
        self.jobs.put(("parse", req))
        self._update_status()

    def _worker(self) -> None:
        while True:
            kind, payload = self.jobs.get()
            try:
                if kind == "parse":
                    self.results.put(("parse", payload, parse_request(str(payload.pdf_path)), None))
                else:  # отчёт, затем списание с остатка
                    result = build_report_set(**payload["report"])
                    notes, wo_error = [], None
                    if payload["write_off"]:
                        try:
                            with Office() as office:
                                notes = write_off(office.excel, payload["write_off"],
                                                  payload["title"])
                        except Exception as exc:
                            wo_error = exc
                    self.results.put(("report", payload, (result, notes, wo_error), None))
            except Exception as exc:  # показываем пользователю, не роняем поток
                self.results.put((kind, payload, None, exc))
            finally:
                self.jobs.task_done()

    def _poll_results(self) -> None:
        while not self.results.empty():
            kind, payload, data, error = self.results.get()
            if kind == "parse":
                self._on_parsed(payload, data, error)
            else:
                self._on_report(payload, data, error)
        self._update_status()
        self.after(200, self._poll_results)

    def _on_parsed(self, req: Request, data, error) -> None:
        if error:
            messagebox.showerror("Ошибка распознавания", f"{req.pdf_path.name}\n\n{error}")
            return
        req.data = data
        req.saved = False
        self._refresh_list()
        if self.current is req:
            self._fill_form(req)
        elif self.current is None:
            self._select(req)

    def _update_status(self) -> None:
        pending = self.jobs.unfinished_tasks
        if pending:
            self.status.set(f"Обработка… осталось задач: {pending}")
            if not self.progress.winfo_ismapped():
                self.progress.pack(side="left")
                self.progress.start(12)
        else:
            if self.progress.winfo_ismapped():
                self.progress.stop()
                self.progress.pack_forget()
            if not self.status.get().startswith(("Сохранено", "Отчёт")):
                self.status.set(f"Заявок: {len(self.requests)}" if self.requests
                                else "Добавьте PDF-заявку")

    # ---------- отчёт ----------
    def make_report(self) -> None:
        req = self.current
        if not req or not req.data:
            messagebox.showinfo("Отчёт", "Сначала добавьте и выберите заявку.")
            return
        if not req.performers:
            messagebox.showinfo("Отчёт", "Добавьте исполнителей на вкладке «Работы и материалы».")
            self.tabs.select(1)
            self.performer_combo.focus_set()
            return
        if not req.car and not messagebox.askyesno(
                "Отчёт", "Автомобиль не выбран — переменные {%автомобиль…%} останутся пустыми.\n"
                         "Сформировать отчёт без автомобиля?"):
            self.tabs.select(1)
            self.car_combo.focus_set()
            return
        used =[replace(m) for m in req.materials if m.qty > 0]
        if not used and not messagebox.askyesno(
                "Отчёт", "Список материалов пуст. Сформировать отчёт без материалов?"):
            return
        deduct = self._ask_write_off(req, used)
        if deduct is None:
            return
        parent = filedialog.askdirectory(
            title="Куда сохранить отчёт (будет создана папка «Отчёт …»)",
            initialdir=str(req.pdf_path.parent), mustexist=True)
        if not parent:
            return
        out_dir = Path(parent) / f"Отчёт {req.title}"
        if out_dir.exists() and any(out_dir.iterdir()) and not messagebox.askyesno(
                "Отчёт", f"Папка уже есть:\n{out_dir}\n\nПерезаписать документы в ней?"):
            return
        values = build_values(req.data, self._people(req), req.work_type, self._car(req.car),
                              used, req.findings)
        self.status.set("Отчёт: формирование…")
        self.jobs.put(("report", {
            "report": {"out_dir": out_dir, "reason": req.data.get("reason", ""),
                       "materials": used, "values": values},
            "write_off": used if deduct else None,
            "title": req.title,
            "req": req,
        }))
        self._update_status()

    def _ask_write_off(self, req: Request, used: list[Material]) -> bool | None:
        """Спрашивает о списании с остатка. True — списать, False — не списывать,
        None — отменить формирование отчёта."""
        if not used or not WAREHOUSE_FILE.is_file():
            return False
        name = WAREHOUSE_FILE.name
        if req.written_off:
            ans = messagebox.askyesnocancel(
                "Списание", "Материалы по этой заявке уже списаны с остатка.\n\n"
                            "Да — списать ещё раз, Нет — сформировать отчёт без списания.")
            if ans is None or ans is False:
                return ans
        try:
            fresh = load_warehouse()
        except Exception as exc:
            return False if messagebox.askyesno(
                "Списание", f"Не удалось прочитать {name}:\n{exc}\n\n"
                            "Сформировать отчёт без списания?") else None
        short = stock_shortages(used, fresh)
        if short and not messagebox.askyesno(
                "Не хватает на остатке",
                f"По данным бухгалтерского учета ({name}) не хватает:\n\n"
                + "\n".join(f"• {x}" for x in short)
                + "\n\nВсё равно сформировать отчёт и списать? Остаток уйдёт в минус.",
                icon="warning"):
            return None
        while is_locked():
            ans = messagebox.askyesnocancel(
                "Списание", f"Файл {name} открыт в Excel — списать в него нельзя.\n\n"
                            "Закройте файл и нажмите «Да».\n"
                            "«Нет» — сформировать отчёт без списания.", icon="warning")
            if ans is not True:
                return ans
        return True

    def _on_report(self, payload: dict, data, error) -> None:
        if error:
            msg = str(error) if isinstance(error, ReportError) else repr(error)
            self.status.set("Отчёт: ошибка")
            messagebox.showerror("Ошибка формирования отчёта", msg)
            return
        result, notes, wo_error = data
        out_dir = payload["report"]["out_dir"]
        self.status.set(f"Отчёт сохранён: {out_dir.name} ({len(result.files)} файл.)")
        text = f"Документы сохранены в папку:\n{out_dir}\n\n" + "\n".join(
            f"• {f.relative_to(out_dir)}" for f in result.files)
        if result.unknown:
            text += "\n\nНе заменены неизвестные переменные (опечатка в шаблоне?):\n" + "\n".join(
                f"• {name}: " + ", ".join("{%" + v + "%}" for v in sorted(vs))
                for name, vs in result.unknown.items())
        if payload["write_off"]:
            if wo_error is not None:
                msg = str(wo_error) if isinstance(wo_error, MaterialsError) else repr(wo_error)
                text += f"\n\nМАТЕРИАЛЫ НЕ СПИСАНЫ: {msg}"
            else:
                payload["req"].written_off = True
                text += "\n\nСписано с остатка:\n" + "\n".join(f"• {x}" for x in notes)
                self._refresh_stock()
        warn = bool(result.unknown) or wo_error is not None
        if messagebox.askyesno("Отчёт готов", text + "\n\nОткрыть папку?",
                               icon="warning" if warn else "info"):
            os.startfile(out_dir)

    # ---------- сохранение ----------
    def save_current(self) -> None:
        req = self.current
        if not req or not req.data:
            return
        DATA_DIR.mkdir(exist_ok=True)
        out = DATA_DIR / f"{req.title}.json"
        payload = {
            "source_pdf": str(req.pdf_path),
            "fields": req.data,
            "work_type": req.work_type,
            "performers": req.performers,
            "car": req.car,
            "findings": req.findings,
            "written_off": req.written_off,
            "materials": [asdict(m) for m in req.materials],
        }
        out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        req.saved = True
        self._refresh_list()
        self.status.set(f"Сохранено: {out.relative_to(APP_DIR)}")


if __name__ == "__main__":
    App().mainloop()
