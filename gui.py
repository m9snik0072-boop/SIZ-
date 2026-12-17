#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Автоматизация учёта СИЗ — оконная программа (tkinter).

Те же данные, что и в консольной версии: файл siz_data.json рядом
с программой. Управление мышью: вкладки, кнопки, таблицы.

Запуск:  python3 gui.py
Сборка exe:  py -m PyInstaller --onefile --windowed --name SIZ gui.py
"""

import csv
import json
import os
import sys
import tkinter as tk
from datetime import date, timedelta
from tkinter import filedialog, messagebox, ttk

if getattr(sys, "frozen", False):
    DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(sys.executable)),
                             "siz_data.json")
else:
    DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "siz_data.json")

BG = "#f4f6fb"
HEADER_BG = "#1e3a8a"
ACCENT = "#2563eb"
ACCENT_DARK = "#1d4ed8"
TAB_BG = "#e2e8f0"
HEAD_BG = "#dbe4f0"


# ------------------------------ хранение данных ------------------------------

def load_data() -> dict:
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError) as e:
            messagebox.showerror("Ошибка", f"Не удалось прочитать {DATA_FILE}:\n{e}")
    return {"next_id": 1, "employees": [], "items": [],
            "stock": {}, "receipts": [], "issues": []}


def save_data(data: dict) -> None:
    tmp = DATA_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, DATA_FILE)


def next_id(data: dict) -> int:
    nid = data.get("next_id", 1)
    data["next_id"] = nid + 1
    return nid


def add_months(d: date, months: int) -> date:
    year = d.year + (d.month - 1 + months) // 12
    month = (d.month - 1 + months) % 12 + 1
    day = min(d.day, [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)
                      else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1])
    return date(year, month, day)


def parse_date(s: str):
    s = (s or "").strip()
    if not s:
        return date.today()
    try:
        return date.fromisoformat(s)
    except ValueError:
        return None


# -------------------------------- приложение --------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Учёт СИЗ")
        self.geometry("980x600")
        self.minsize(860, 520)
        self.configure(bg=BG)
        self._setup_style()
        self.data = load_data()

        header = tk.Frame(self, bg=HEADER_BG, height=52)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="УЧЁТ СИЗ",
                 bg=HEADER_BG, fg="white",
                 font=("Segoe UI", 14, "bold")).pack(side="left", padx=(16, 8))
        tk.Label(header, text="средства индивидуальной защиты: склад, выдача, сроки носки",
                 bg=HEADER_BG, fg="#c7d5f0",
                 font=("Segoe UI", 10)).pack(side="left")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=10, pady=10)
        self.tab_emp = self._employees_tab(nb)
        self.tab_items = self._items_tab(nb)
        self.tab_stock = self._stock_tab(nb)
        self.tab_issue = self._issue_tab(nb)
        self.tab_reports = self._reports_tab(nb)
        self.refresh_all()

    def _setup_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(".", font=("Segoe UI", 10), background=BG)
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"),
                        padding=(18, 9))
        style.map("TNotebook.Tab",
                  background=[("selected", ACCENT), ("!selected", TAB_BG)],
                  foreground=[("selected", "white"), ("!selected", "#334155")])
        style.configure("Treeview", rowheight=27, font=("Segoe UI", 10),
                        fieldbackground="white", background="white")
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"),
                        background=HEAD_BG, foreground="#1e293b", padding=7)
        style.map("Treeview.Heading", background=[("active", HEAD_BG)])
        style.configure("TButton", padding=(12, 6))
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"),
                        background=ACCENT, foreground="white", padding=(16, 6))
        style.map("Accent.TButton",
                  background=[("active", ACCENT_DARK), ("disabled", "#93c5fd")],
                  foreground=[("active", "white"), ("disabled", "white")])
        style.configure("Danger.TButton", foreground="#b91c1c")
        style.configure("TLabelframe", background=BG)
        style.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"),
                        background=BG, foreground=HEADER_BG)
        style.configure("TLabel", background=BG)

    # ---------- утилиты ----------

    def employee_name(self, emp_id):
        e = next((x for x in self.data["employees"] if x["id"] == emp_id), None)
        return e["fio"] if e else f"№{emp_id}"

    def item(self, item_id):
        return next((x for x in self.data["items"] if x["id"] == item_id), None)

    def item_name(self, item_id):
        i = self.item(item_id)
        return i["name"] if i else f"№{item_id}"

    def refresh_all(self):
        self.refresh_employees()
        self.refresh_items()
        self.refresh_stock()
        self.refresh_issues()
        self.refresh_reports()

    @staticmethod
    def _tree(parent, columns, widths=()):
        frame = ttk.Frame(parent)
        tree = ttk.Treeview(frame, columns=[c for c, _ in columns],
                            show="headings", height=12)
        for (col, text), w in zip(columns, widths):
            tree.heading(col, text=text)
            tree.column(col, anchor="w", width=w or 120)
        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        tree.tag_configure("odd", background="#f4f7fc")
        tree.tag_configure("overdue", background="#ffd9d9")
        tree.tag_configure("soon", background="#fff2cc")
        return frame, tree

    @staticmethod
    def _labeled_entry(parent, label, default=""):
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=3)
        ttk.Label(row, text=label, width=24).pack(side="left")
        var = tk.StringVar(value=default)
        ttk.Entry(row, textvariable=var).pack(side="left", fill="x", expand=True)
        return var

    # ---------- сотрудники ----------

    def _employees_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="  Сотрудники  ")
        frame, self.tree_emp = self._tree(tab, [("id", "№"), ("fio", "ФИО"),
                                                ("pos", "Должность")],
                                          widths=[60, 380, 320])
        frame.pack(fill="both", expand=True, pady=(0, 10))
        form = ttk.LabelFrame(tab, text=" Новый сотрудник ")
        form.pack(fill="x")
        self.emp_fio = self._labeled_entry(form, "ФИО:")
        self.emp_pos = self._labeled_entry(form, "Должность:")
        btns = ttk.Frame(tab)
        btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="Добавить сотрудника", style="Accent.TButton",
                   command=self.add_employee).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Удалить выбранного", style="Danger.TButton",
                   command=self.del_employee).pack(side="left")
        return tab

    def refresh_employees(self):
        self.tree_emp.delete(*self.tree_emp.get_children())
        for n, e in enumerate(self.data["employees"]):
            tag = ("odd",) if n % 2 else ()
            self.tree_emp.insert("", "end", iid=str(e["id"]), tags=tag,
                                 values=(e["id"], e["fio"], e.get("position", "")))

    def add_employee(self):
        fio = self.emp_fio.get().strip()
        if not fio:
            messagebox.showwarning("Учёт СИЗ", "Введите ФИО.")
            return
        emp = {"id": next_id(self.data), "fio": fio,
               "position": self.emp_pos.get().strip()}
        self.data["employees"].append(emp)
        save_data(self.data)
        self.emp_fio.set("")
        self.emp_pos.set("")
        self.refresh_all()

    def del_employee(self):
        sel = self.tree_emp.selection()
        if not sel:
            messagebox.showwarning("Учёт СИЗ", "Выберите сотрудника в списке.")
            return
        emp_id = int(sel[0])
        emp = next((x for x in self.data["employees"] if x["id"] == emp_id), None)
        if not emp:
            return
        if any(i["employee_id"] == emp_id and not i.get("returned")
               for i in self.data["issues"]):
            messagebox.showwarning("Учёт СИЗ",
                                   "Нельзя удалить: за сотрудником числится невозвращённое СИЗ.")
            return
        if not messagebox.askyesno("Учёт СИЗ", f"Удалить сотрудника «{emp['fio']}»?"):
            return
        self.data["employees"].remove(emp)
        save_data(self.data)
        self.refresh_all()

    # ---------- номенклатура ----------

    def _items_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="  Номенклатура СИЗ  ")
        frame, self.tree_items = self._tree(
            tab, [("id", "№"), ("name", "Наименование"), ("sizes", "Размеры"),
                  ("unit", "Ед."), ("period", "Срок носки, мес"),
                  ("stock", "На складе")],
            widths=[50, 240, 160, 50, 110, 100])
        frame.pack(fill="both", expand=True, pady=(0, 10))
        form = ttk.LabelFrame(tab, text=" Новое СИЗ ")
        form.pack(fill="x")
        self.item_name_var = self._labeled_entry(form, "Наименование:")
        self.item_sizes = self._labeled_entry(
            form, "Размеры/ростовки (через запятую):",
            "например: 42, 44, 46-48")
        self.item_unit_var = self._labeled_entry(form, "Единица измерения:", "шт")
        self.item_period = self._labeled_entry(form, "Срок носки, месяцев:")
        btns = ttk.Frame(tab)
        btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="Добавить СИЗ", style="Accent.TButton",
                   command=self.add_item).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Удалить выбранное", style="Danger.TButton",
                   command=self.del_item).pack(side="left")
        return tab

    def refresh_items(self):
        self.tree_items.delete(*self.tree_items.get_children())
        for n, i in enumerate(self.data["items"]):
            tag = ("odd",) if n % 2 else ()
            self.tree_items.insert("", "end", iid=str(i["id"]), tags=tag,
                                   values=(i["id"], i["name"], i.get("sizes", ""),
                                           i["unit"], i["period_months"],
                                           self.data["stock"].get(str(i["id"]), 0)))

    def add_item(self):
        name = self.item_name_var.get().strip()
        if not name:
            messagebox.showwarning("Учёт СИЗ", "Введите наименование СИЗ.")
            return
        period = (self.item_period.get() or "").strip()
        if not period.isdigit() or int(period) < 1:
            messagebox.showwarning("Учёт СИЗ", "Срок носки — целое число месяцев, не меньше 1.")
            return
        item = {"id": next_id(self.data), "name": name,
                "sizes": self.item_sizes.get().strip(),
                "unit": self.item_unit_var.get().strip() or "шт",
                "period_months": int(period)}
        self.data["items"].append(item)
        save_data(self.data)
        self.item_name_var.set("")
        self.item_sizes.set("")
        self.item_period.set("")
        self.refresh_all()

    def del_item(self):
        sel = self.tree_items.selection()
        if not sel:
            messagebox.showwarning("Учёт СИЗ", "Выберите СИЗ в списке.")
            return
        item_id = int(sel[0])
        item = self.item(item_id)
        if not item:
            return
        if self.data["stock"].get(str(item_id), 0) > 0 or any(
                i["item_id"] == item_id and not i.get("returned")
                for i in self.data["issues"]):
            messagebox.showwarning("Учёт СИЗ",
                                   "Нельзя удалить: есть остаток на складе или невозвращённые выдачи.")
            return
        if not messagebox.askyesno("Учёт СИЗ", f"Удалить «{item['name']}»?"):
            return
        self.data["items"].remove(item)
        self.data["stock"].pop(str(item_id), None)
        save_data(self.data)
        self.refresh_all()

    # ---------- склад ----------

    def _stock_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="  Склад  ")
        frame, self.tree_stock = self._tree(
            tab, [("name", "Наименование"), ("sizes", "Размеры"),
                  ("unit", "Ед."), ("qty", "Остаток")],
            widths=[340, 200, 70, 120])
        frame.pack(fill="both", expand=True, pady=(0, 10))
        form = ttk.LabelFrame(tab, text=" Приход на склад ")
        form.pack(fill="x")
        row1 = ttk.Frame(form)
        row1.pack(fill="x", pady=3)
        ttk.Label(row1, text="СИЗ:", width=24).pack(side="left")
        self.stock_item = ttk.Combobox(row1, state="readonly")
        self.stock_item.pack(side="left", fill="x", expand=True)
        row2 = ttk.Frame(form)
        row2.pack(fill="x", pady=3)
        ttk.Label(row2, text="Количество:", width=24).pack(side="left")
        self.stock_qty = ttk.Entry(row2, width=12)
        self.stock_qty.pack(side="left", padx=(0, 16))
        ttk.Label(row2, text="Дата поступления (ГГГГ-ММ-ДД):").pack(side="left")
        self.stock_date = ttk.Entry(row2, width=14)
        self.stock_date.insert(0, date.today().isoformat())
        self.stock_date.pack(side="left", padx=(8, 0))
        btns = ttk.Frame(tab)
        btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="Оприходовать", style="Accent.TButton",
                   command=self.add_receipt).pack(side="left")
        return tab

    def refresh_stock(self):
        self.tree_stock.delete(*self.tree_stock.get_children())
        choices = []
        for n, i in enumerate(self.data["items"]):
            qty = self.data["stock"].get(str(i["id"]), 0)
            tag = ("odd",) if n % 2 else ()
            self.tree_stock.insert("", "end", iid=str(i["id"]), tags=tag,
                                   values=(i["name"], i.get("sizes", ""),
                                           i["unit"], qty))
            choices.append(f"№{i['id']} {i['name']} ({i['unit']})")
        self.stock_item["values"] = choices
        if choices and self.stock_item.current() == -1:
            self.stock_item.current(0)

    def add_receipt(self):
        sel = self.stock_item.current()
        if sel < 0 or not self.data["items"]:
            messagebox.showwarning("Учёт СИЗ", "Сначала добавьте СИЗ на вкладке «Номенклатура».")
            return
        item = self.data["items"][sel]
        qty = (self.stock_qty.get() or "").strip()
        if not qty.isdigit() or int(qty) < 1:
            messagebox.showwarning("Учёт СИЗ", "Количество — целое число, не меньше 1.")
            return
        when = parse_date(self.stock_date.get())
        if when is None:
            messagebox.showwarning("Учёт СИЗ", "Дата в формате ГГГГ-ММ-ДД, например 2026-06-15.")
            return
        key = str(item["id"])
        self.data["stock"][key] = self.data["stock"].get(key, 0) + int(qty)
        self.data["receipts"].append({"id": next_id(self.data), "item_id": item["id"],
                                      "qty": int(qty), "date": when.isoformat()})
        save_data(self.data)
        self.stock_qty.delete(0, "end")
        self.stock_date.delete(0, "end")
        self.stock_date.insert(0, date.today().isoformat())
        self.refresh_all()
        messagebox.showinfo("Учёт СИЗ",
                            f"Оприходовано {qty} {item['unit']} «{item['name']}».")

    # ---------- выдача ----------

    def _issue_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="  Выдача и возврат  ")
        frame, self.tree_issues = self._tree(
            tab, [("emp", "Сотрудник"), ("item", "СИЗ"), ("size", "Размер"),
                  ("qty", "Кол-во"), ("date", "Выдано"), ("due", "Замена до"),
                  ("state", "Статус")],
            widths=[180, 170, 90, 60, 100, 100, 130])
        frame.pack(fill="both", expand=True, pady=(0, 10))
        form = ttk.LabelFrame(tab, text=" Оформить выдачу ")
        form.pack(fill="x")
        row1 = ttk.Frame(form)
        row1.pack(fill="x", pady=3)
        ttk.Label(row1, text="Сотрудник:", width=18).pack(side="left")
        self.issue_emp = ttk.Combobox(row1, state="readonly")
        self.issue_emp.pack(side="left", fill="x", expand=True, padx=(0, 12))
        ttk.Label(row1, text="СИЗ:", width=8).pack(side="left")
        self.issue_item = ttk.Combobox(row1, state="readonly")
        self.issue_item.pack(side="left", fill="x", expand=True)
        row2 = ttk.Frame(form)
        row2.pack(fill="x", pady=3)
        ttk.Label(row2, text="Размер (если есть):", width=18).pack(side="left")
        self.issue_size = ttk.Combobox(row2, width=12)
        self.issue_size.pack(side="left", padx=(0, 16))
        ttk.Label(row2, text="Количество:").pack(side="left")
        self.issue_qty = ttk.Entry(row2, width=8)
        self.issue_qty.pack(side="left", padx=(8, 16))
        ttk.Label(row2, text="Дата выдачи (ГГГГ-ММ-ДД):").pack(side="left")
        self.issue_date = ttk.Entry(row2, width=14)
        self.issue_date.insert(0, date.today().isoformat())
        self.issue_date.pack(side="left", padx=(8, 0))
        self.issue_item.bind("<<ComboboxSelected>>", lambda e: self.update_issue_sizes())
        btns = ttk.Frame(tab)
        btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="Выдать", style="Accent.TButton",
                   command=self.do_issue).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Вернуть выбранное на склад", style="Danger.TButton",
                   command=self.do_return).pack(side="left")
        return tab

    def update_issue_sizes(self):
        sel = self.issue_item.current()
        sizes = ""
        if 0 <= sel < len(self.data["items"]):
            sizes = self.data["items"][sel].get("sizes", "")
        self.issue_size["values"] = [s.strip() for s in sizes.split(",") if s.strip()]
        self.issue_size.set("")

    def refresh_issues(self):
        self.tree_issues.delete(*self.tree_issues.get_children())
        today = date.today()
        soon = today + timedelta(days=30)
        for n, i in enumerate(self.data["issues"]):
            if i.get("returned"):
                continue
            due = parse_date(i.get("due", ""))
            if due and due < today:
                tag, state = ("overdue", f"ПРОСРОЧЕНО с {i['due']}")
            elif due and due <= soon:
                tag, state = ("soon", f"заменить до {i['due']}")
            else:
                tag = ("odd",) if n % 2 else ()
                state = f"срок {i['due']}"
            self.tree_issues.insert("", "end", iid=str(i["id"]), tags=(tag,),
                                    values=(self.employee_name(i["employee_id"]),
                                            self.item_name(i["item_id"]),
                                            i.get("size", ""), i["qty"],
                                            i["date"], i.get("due", "?"), state))
        emp_choices = [f"№{e['id']} {e['fio']}" for e in self.data["employees"]]
        self.issue_emp["values"] = emp_choices
        if emp_choices and self.issue_emp.current() == -1:
            self.issue_emp.current(0)
        item_choices = []
        for it in self.data["items"]:
            qty = self.data["stock"].get(str(it["id"]), 0)
            item_choices.append(f"№{it['id']} {it['name']} — на складе: {qty} {it['unit']}")
        self.issue_item["values"] = item_choices
        if item_choices and self.issue_item.current() == -1:
            self.issue_item.current(0)
        self.update_issue_sizes()

    def do_issue(self):
        if not self.data["employees"]:
            messagebox.showwarning("Учёт СИЗ", "Сначала добавьте сотрудников.")
            return
        if not self.data["items"]:
            messagebox.showwarning("Учёт СИЗ", "Сначала добавьте СИЗ в номенклатуру.")
            return
        emp_sel, item_sel = self.issue_emp.current(), self.issue_item.current()
        if emp_sel < 0 or item_sel < 0:
            messagebox.showwarning("Учёт СИЗ", "Выберите сотрудника и СИЗ в списках.")
            return
        emp, item = self.data["employees"][emp_sel], self.data["items"][item_sel]
        qty = (self.issue_qty.get() or "").strip()
        if not qty.isdigit() or int(qty) < 1:
            messagebox.showwarning("Учёт СИЗ", "Количество — целое число, не меньше 1.")
            return
        qty = int(qty)
        key = str(item["id"])
        available = self.data["stock"].get(key, 0)
        if qty > available:
            messagebox.showwarning("Учёт СИЗ",
                                   f"Недостаточно на складе: {available} {item['unit']}.\n"
                                   f"Оформите приход на вкладке «Склад».")
            return
        when = parse_date(self.issue_date.get())
        if when is None:
            messagebox.showwarning("Учёт СИЗ", "Дата в формате ГГГГ-ММ-ДД, например 2026-06-15.")
            return
        due = add_months(when, item["period_months"])
        self.data["stock"][key] = available - qty
        self.data["issues"].append({"id": next_id(self.data), "employee_id": emp["id"],
                                    "item_id": item["id"], "size": self.issue_size.get().strip(),
                                    "qty": qty,
                                    "date": when.isoformat(), "due": due.isoformat(),
                                    "returned": False})
        save_data(self.data)
        self.issue_qty.delete(0, "end")
        self.issue_size.set("")
        self.issue_date.delete(0, "end")
        self.issue_date.insert(0, date.today().isoformat())
        self.refresh_all()
        messagebox.showinfo("Учёт СИЗ",
                            f"Выдано {emp['fio']}: {item['name']} x{qty}.\n"
                            f"Следующая выдача (замена) не позднее {due.isoformat()}.")

    def do_return(self):
        sel = self.tree_issues.selection()
        if not sel:
            messagebox.showwarning("Учёт СИЗ",
                                   "Выберите выдачу в списке (строку с сотрудником).")
            return
        issue_id = int(sel[0])
        rec = next((i for i in self.data["issues"]
                    if i["id"] == issue_id and not i.get("returned")), None)
        if not rec:
            return
        size = f" (размер {rec['size']})" if rec.get("size") else ""
        if not messagebox.askyesno(
                "Учёт СИЗ",
                f"Оформить возврат на склад:\n"
                f"{self.employee_name(rec['employee_id'])} — "
                f"{self.item_name(rec['item_id'])}{size} x{rec['qty']}?"):
            return
        key = str(rec["item_id"])
        self.data["stock"][key] = self.data["stock"].get(key, 0) + rec["qty"]
        rec["returned"] = True
        rec["return_date"] = date.today().isoformat()
        save_data(self.data)
        self.refresh_all()
        messagebox.showinfo("Учёт СИЗ", "Возврат оформлен, СИЗ возвращено на склад.")

    # ---------- отчёты ----------

    def _reports_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="  Отчёты  ")
        btns = ttk.Frame(tab)
        btns.pack(fill="x", pady=(0, 8))
        ttk.Button(btns, text="Остатки на складе",
                   command=self.report_stock).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Замена СИЗ (сроки носки)",
                   command=self.report_replacement).pack(side="left", padx=(0, 6))
        ttk.Label(btns, text="Ведомость по сотруднику:").pack(side="left", padx=(0, 4))
        self.report_emp = ttk.Combobox(btns, state="readonly", width=26)
        self.report_emp.pack(side="left", padx=(0, 4))
        ttk.Button(btns, text="Показать",
                   command=self.report_employee).pack(side="left")
        ttk.Button(btns, text="Сохранить отчёт в CSV", style="Accent.TButton",
                   command=self.export_csv).pack(side="right")
        frame, self.tree_report = self._tree(
            tab, [("c1", "Информация"), ("c2", "Данные 1"), ("c3", "Данные 2"),
                  ("c4", "Данные 3")],
            widths=[300, 210, 170, 150])
        frame.pack(fill="both", expand=True)
        return tab

    def refresh_reports(self):
        choices = [f"№{e['id']} {e['fio']}" for e in self.data["employees"]]
        self.report_emp["values"] = choices
        if choices and self.report_emp.current() == -1:
            self.report_emp.current(0)
        self.report_stock()

    def _report_header(self, columns):
        self.tree_report.delete(*self.tree_report.get_children())
        for col, text in columns:
            self.tree_report.heading(col, text=text)

    def report_stock(self):
        self._report_header([("c1", "Наименование"), ("c2", "Размеры"),
                             ("c3", "Остаток"), ("c4", "")])
        for i in self.data["items"]:
            qty = self.data["stock"].get(str(i["id"]), 0)
            note = "нет в наличии" if qty == 0 else ""
            self.tree_report.insert("", "end",
                                    values=(i["name"], i.get("sizes", ""),
                                            f"{qty} {i['unit']}", note))

    def report_replacement(self):
        self._report_header([("c1", "Статус"), ("c2", "Сотрудник"),
                             ("c3", "СИЗ"), ("c4", "Кол-во")])
        today = date.today()
        soon = today + timedelta(days=30)
        rows = []
        for i in self.data["issues"]:
            if i.get("returned"):
                continue
            due = parse_date(i.get("due", ""))
            if not due:
                continue
            size = i.get("size", "")
            siz = self.item_name(i["item_id"]) + (f" ({size})" if size else "")
            emp = self.employee_name(i["employee_id"])
            if due < today:
                rows.append((due, f"ПРОСРОЧЕНО с {i['due']}", "overdue", emp, siz, i["qty"]))
            elif due <= soon:
                rows.append((due, f"заменить до {i['due']}", "soon", emp, siz, i["qty"]))
            else:
                rows.append((due, f"срок {i['due']}", "", emp, siz, i["qty"]))
        if not rows:
            self.tree_report.insert("", "end", values=("Активных выдач нет.", "", "", ""))
            return
        for _, status, tag, emp, siz, qty in sorted(rows):
            self.tree_report.insert("", "end", tags=(tag,),
                                    values=(status, emp, siz, f"x{qty}"))

    def report_employee(self):
        sel = self.report_emp.current()
        if sel < 0 or not self.data["employees"]:
            messagebox.showwarning("Учёт СИЗ", "Выберите сотрудника в списке.")
            return
        emp = self.data["employees"][sel]
        rows = [i for i in self.data["issues"] if i["employee_id"] == emp["id"]]
        self._report_header([("c1", "Дата выдачи"), ("c2", "СИЗ"),
                             ("c3", "Замена до"), ("c4", "Состояние")])
        pos = f", {emp['position']}" if emp.get("position") else ""
        self.tree_report.insert("", "end", values=(f"Сотрудник: {emp['fio']}{pos}", "", "", ""))
        if not rows:
            self.tree_report.insert("", "end", values=("Выдач не было.", "", "", ""))
            return
        for i in sorted(rows, key=lambda x: x["date"]):
            size = i.get("size", "")
            item = self.item_name(i["item_id"]) + (f" ({size})" if size else "")
            state = ("возвращено " + i.get("return_date", "")
                     if i.get("returned") else "на руках")
            self.tree_report.insert("", "end",
                                    values=(i["date"], item,
                                            f"x{i['qty']}, до {i.get('due', '?')}", state))

    def export_csv(self):
        children = self.tree_report.get_children()
        if not children:
            messagebox.showinfo("Учёт СИЗ", "Отчёт пуст — нечего сохранять.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV для Excel", "*.csv")],
            initialfile="отчёт_СИЗ.csv")
        if not path:
            return
        headers = [self.tree_report.heading(c)["text"]
                   for c in self.tree_report["columns"]]
        rows = [headers]
        for iid in children:
            rows.append([str(v) for v in self.tree_report.item(iid, "values")])
        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f, delimiter=";").writerows(rows)
        except OSError as e:
            messagebox.showerror("Учёт СИЗ", f"Не удалось сохранить файл:\n{e}")
            return
        messagebox.showinfo("Учёт СИЗ", f"Отчёт сохранён:\n{path}")


if __name__ == "__main__":
    app = App()
    app.mainloop()
