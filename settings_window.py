"""Окна «Настройки» (стандартные перечни материалов) и «Переменные шаблонов»."""
import os
import tkinter as tk
from dataclasses import replace
from tkinter import messagebox, ttk

from materials import (WAREHOUSE_FILE, WORK_TYPES, Material, code_key, default_materials,
                       format_qty, save_default_materials)
from templating import READY_DIR, variables_help, write_instruction


class SettingsWindow(tk.Toplevel):
    """Стандартный перечень материалов для каждого вида работ: выбор со склада + количества."""

    def __init__(self, app) -> None:
        super().__init__(app)
        self.app = app
        self.title("Настройки — стандартные перечни материалов")
        self.geometry("1300x700")
        self.transient(app)
        self.grab_set()

        self.drafts: dict[str, list[Material]] = {
            wt: default_materials(wt, app.warehouse) for wt in WORK_TYPES}
        self.changed = False
        self.work_type = tk.StringVar(value=next(iter(WORK_TYPES)))
        self.source = app.warehouse or app.catalog

        self._build()
        self._fill_source()
        self._fill_defaults()
        self.protocol("WM_DELETE_WINDOW", self._cancel)

    # ---------- интерфейс ----------
    def _build(self) -> None:
        top = ttk.Frame(self, padding=(10, 8))
        top.pack(fill="x")
        ttk.Label(top, text="Вид работ:", style="Field.TLabel").pack(side="left")
        for wt in WORK_TYPES:
            ttk.Radiobutton(top, text=wt, value=wt, variable=self.work_type,
                            command=self._fill_defaults).pack(side="left", padx=(10, 0))

        bottom = ttk.Frame(self, padding=(10, 8))
        bottom.pack(fill="x", side="bottom")
        ttk.Button(bottom, text="Перечитать склад, исполнителей и автомобили",
                   command=self._reload).pack(side="left")
        ttk.Button(bottom, text="Отмена", command=self._cancel).pack(side="right")
        ttk.Button(bottom, text="Сохранить", command=self._save).pack(side="right", padx=6)

        panes = ttk.PanedWindow(self, orient="horizontal")
        panes.pack(fill="both", expand=True, padx=10)

        # склад
        left = ttk.LabelFrame(panes, text="Каталог материалов (серые — идут и в акт обследования)",
                              padding=6)
        self.src_info = tk.StringVar()
        ttk.Label(left, textvariable=self.src_info, foreground="#a05000",
                  wraplength=520).pack(fill="x")
        search = ttk.Frame(left)
        search.pack(fill="x", pady=(0, 4))
        ttk.Label(search, text="Поиск:").pack(side="left")
        self.query = tk.StringVar()
        self.query.trace_add("write", lambda *_: self._fill_source())
        ttk.Entry(search, textvariable=self.query).pack(side="left", fill="x", expand=True,
                                                        padx=6)
        self.src_tree = self._tree(left, [("code", "Код ТМЦ", 90), ("name", "Наименование", 330),
                                          ("unit", "Ед.", 50), ("price", "Цена", 70)])
        self.src_tree.bind("<Double-1>", lambda e: self._add())
        ttk.Button(left, text="Добавить в перечень →", command=self._add).pack(
            anchor="e", pady=(6, 0))
        panes.add(left, weight=1)

        # перечень
        right = ttk.LabelFrame(panes, text="Стандартный перечень", padding=6)
        self.right_frame = right
        self.dst_tree = self._tree(right, [("code", "Код ТМЦ", 90), ("name", "Наименование", 330),
                                           ("unit", "Ед.", 50), ("qty", "Кол-во", 70)])
        self.dst_tree.bind("<<TreeviewSelect>>", lambda e: self._on_pick())
        controls = ttk.Frame(right)
        controls.pack(fill="x", pady=(6, 0))
        ttk.Label(controls, text="Количество:").pack(side="left")
        ttk.Button(controls, text="−", style="Small.TButton",
                   command=lambda: self._step(-1)).pack(side="left", padx=(6, 0))
        self.qty = tk.StringVar()
        qty = ttk.Entry(controls, textvariable=self.qty, width=8, justify="center")
        qty.pack(side="left", padx=2)
        qty.bind("<Return>", lambda e: self._apply_qty())
        qty.bind("<FocusOut>", lambda e: self._apply_qty())
        ttk.Button(controls, text="+", style="Small.TButton",
                   command=lambda: self._step(+1)).pack(side="left")
        ttk.Button(controls, text="Удалить", command=self._remove).pack(side="right")
        ttk.Button(controls, text="▼", style="Small.TButton",
                   command=lambda: self._move(+1)).pack(side="right", padx=(0, 6))
        ttk.Button(controls, text="▲", style="Small.TButton",
                   command=lambda: self._move(-1)).pack(side="right", padx=2)
        panes.add(right, weight=1)

    def _tree(self, parent, columns) -> ttk.Treeview:
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(frame, columns=[c for c, _, _ in columns], show="headings",
                            selectmode="extended")
        for c, title, width in columns:
            tree.heading(c, text=title)
            tree.column(c, width=width, stretch=(c == "name"),
                        anchor="w" if c == "name" else "center")
        tree.tag_configure("survey", background="#d9d9d9")  # серые — идут и в акт
        sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        return tree

    # ---------- данные ----------
    @property
    def items(self) -> list[Material]:
        return self.drafts[self.work_type.get()]

    def _fill_source(self) -> None:
        if self.app.warehouse:
            self.src_info.set("")
        else:
            self.src_info.set(f"Каталог не загружен (файл шаблоны\\{WAREHOUSE_FILE.name} пуст "
                              "или не найден).")
        q = self.query.get().strip().lower()
        self.src_tree.delete(*self.src_tree.get_children())
        for i, m in enumerate(self.source):
            if q and q not in m.name.lower() and q not in m.code.lower():
                continue
            price = f"{m.price:.2f}".replace(".", ",") if m.price else ""
            self.src_tree.insert("", "end", iid=str(i), values=(m.code, m.name, m.unit, price),
                                 tags=("survey",) if m.survey else ())

    def _fill_defaults(self, select: int | None = None) -> None:
        self.right_frame.configure(text=f"Стандартный перечень: {self.work_type.get()}")
        self.dst_tree.delete(*self.dst_tree.get_children())
        for i, m in enumerate(self.items):
            self.dst_tree.insert("", "end", iid=str(i),
                                 values=(m.code, m.name, m.unit, format_qty(m.qty)),
                                 tags=("survey",) if m.survey else ())
        if select is not None and 0 <= select < len(self.items):
            self.dst_tree.selection_set(str(select))
            self.dst_tree.see(str(select))
        else:
            self.qty.set("")

    def _selected(self) -> int | None:
        sel = self.dst_tree.selection()
        return int(sel[0]) if sel else None

    def _on_pick(self) -> None:
        i = self._selected()
        self.qty.set(format_qty(self.items[i].qty) if i is not None else "")

    def _add(self) -> None:
        added = None
        have = {code_key(m.code) or m.name for m in self.items}
        for iid in self.src_tree.selection():
            m = self.source[int(iid)]
            if (code_key(m.code) or m.name) in have:
                continue
            self.items.append(replace(m, qty=1.0, step=1.0))
            added = len(self.items) - 1
        if added is None:
            if self.src_tree.selection():
                messagebox.showinfo("Перечень", "Выбранные материалы уже есть в перечне.",
                                    parent=self)
            return
        self.changed = True
        self._fill_defaults(select=added)

    def _remove(self) -> None:
        idx = sorted((int(i) for i in self.dst_tree.selection()), reverse=True)
        for i in idx:
            del self.items[i]
        if idx:
            self.changed = True
            self._fill_defaults()

    def _move(self, delta: int) -> None:
        i = self._selected()
        if i is None or not 0 <= i + delta < len(self.items):
            return
        items = self.items
        items[i], items[i + delta] = items[i + delta], items[i]
        self.changed = True
        self._fill_defaults(select=i + delta)

    def _step(self, delta: int) -> None:
        i = self._selected()
        if i is None:
            return
        m = self.items[i]
        m.qty = max(0.0, round(m.qty + delta * m.step, 4))
        self.changed = True
        self._fill_defaults(select=i)

    def _apply_qty(self) -> None:
        i = self._selected()
        if i is None:
            return
        try:
            q = float(self.qty.get().replace(",", ".").strip())
        except ValueError:
            return
        m = self.items[i]
        if q >= 0 and q != m.qty:
            m.qty = q
            if 0 < q < 1 and m.step >= 1:
                m.step = q
            self.changed = True
            self._fill_defaults(select=i)

    # ---------- кнопки ----------
    def _reload(self) -> None:
        self.app.reload_sources()
        self.source = self.app.warehouse or self.app.catalog
        self._fill_source()

    def _save(self) -> None:
        self._apply_qty()
        try:
            save_default_materials(self.drafts)
        except OSError as e:
            messagebox.showerror("Настройки", f"Не удалось сохранить настройки:\n{e}", parent=self)
            return
        self.app.status.set("Настройки сохранены")
        self.destroy()

    def _cancel(self) -> None:
        if self.changed and not messagebox.askyesno(
                "Настройки", "Закрыть без сохранения изменений?", parent=self):
            return
        self.destroy()


class VariablesWindow(tk.Toplevel):
    """Справка: какие переменные можно писать в шаблонах «готового отчёта»."""

    def __init__(self, app) -> None:
        super().__init__(app)
        self.title("Переменные шаблонов")
        self.geometry("720x620")
        self.transient(app)
        frame = ttk.Frame(self, padding=10)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, wraplength=680, justify="left", text=(
            "Впишите переменную в любой документ Word или Excel в папке\n"
            f"«{READY_DIR}».\n"
            "При формировании отчёта она заменится значением тем же шрифтом и стилем, "
            "каким оформлена сама переменная. Двойной щелчок — скопировать.")).pack(
            fill="x", pady=(0, 8))
        tree = ttk.Treeview(frame, columns=("var", "desc"), show="headings")
        tree.heading("var", text="Переменная")
        tree.heading("desc", text="Что подставляется")
        tree.column("var", width=260, stretch=False)
        tree.column("desc", width=420)
        for var, desc in variables_help():
            tree.insert("", "end", values=(var, desc))
        tree.pack(fill="both", expand=True)

        def copy(_e=None):
            sel = tree.selection()
            if sel:
                self.clipboard_clear()
                self.clipboard_append(tree.item(sel[0], "values")[0])
                self.title(f"Скопировано: {tree.item(sel[0], 'values')[0]}")
        tree.bind("<Double-1>", copy)

        def save():
            try:
                path = write_instruction(examples=app.example_values())
            except OSError as e:
                messagebox.showerror("Инструкция", f"Не удалось сохранить:\n{e}", parent=self)
                return
            if messagebox.askyesno("Инструкция", f"Сохранено:\n{path}\n\nОткрыть?",
                                   parent=self):
                os.startfile(path)
        ttk.Button(frame, text="Сохранить инструкцию в файл", command=save).pack(
            anchor="e", pady=(8, 0))
