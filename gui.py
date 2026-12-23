#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Автоматизация учёта СИЗ — оконная программа (tkinter).

Данные: файл siz_data.json рядом с программой. Вкладки: сотрудники,
номенклатура, нормы выдачи по должностям, склад, выдача и возврат, отчёты.
Импорт сотрудников, СИЗ и норм из Excel (.xlsx) или CSV.

Запуск:  python3 gui.py
Сборка exe:  py -m PyInstaller --onefile --windowed --name SIZ gui.py
"""

import csv
import json
import os
import subprocess
import sys
import webbrowser
import zipfile
import tkinter as tk
import tkinter.font as tkfont
from datetime import date, datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    import openpyxl
except ImportError:
    openpyxl = None

if getattr(sys, "frozen", False):
    DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(sys.executable)),
                             "siz_data.json")
else:
    DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "siz_data.json")

BG = "#f4f6fb"
HEADER_BG = "#009F4F"
ACCENT = "#009F4F"
ACCENT_DARK = "#005038"
TAB_BG = "#e2e8f0"
HEAD_BG = "#d9f2e4"
OK_BG = "#dcfce7"
WARN_BG = "#fff2cc"
BAD_BG = "#ffd9d9"


# ------------------------------ хранение данных ------------------------------

def load_data() -> dict:
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, encoding="utf-8") as f:
                data = json.load(f)
        except (json.JSONDecodeError, OSError) as e:
            messagebox.showerror("Ошибка", f"Не удалось прочитать {DATA_FILE}:\n{e}")
            data = {}
    else:
        data = {}
    data.setdefault("next_id", 1)
    data.setdefault("employees", [])
    data.setdefault("items", [])
    data.setdefault("norms", [])
    data.setdefault("stock", {})
    data.setdefault("receipts", [])
    data.setdefault("issues", [])
    data.setdefault("statements", [])
    return data


def save_data(data: dict) -> None:
    tmp = DATA_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, DATA_FILE)


def next_id(data: dict) -> int:
    nid = data.get("next_id", 1)
    data["next_id"] = nid + 1
    return nid


def parse_qty(s):
    """Число (можно дробное, запятая или точка) или None, если некорректно."""
    s = (s or "").strip().replace(",", ".")
    if not s:
        return None
    try:
        v = float(s)
    except ValueError:
        return None
    return round(v, 2) if v >= 0 else None


def fmt_qty(v):
    return f"{float(v):.2f}"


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


def fmt_date(s: str) -> str:
    """'2027-02-01' -> '01.02.2027' (формат ДД.ММ.ГГГГ для показа)."""
    try:
        return date.fromisoformat((s or "").strip()).strftime("%d.%m.%Y")
    except ValueError:
        return s or ""


def _qty_short(v):
    """1.00 -> 1, 2.50 -> 2.5, 0.05 -> 0.05 (для ячеек ведомости)."""
    s = fmt_qty(v).rstrip("0").rstrip(".")
    return s or "0"


def short_fio(fio: str) -> str:
    """'Иванов Иван Иванович' -> 'Иванов И.И.' (фамилия + инициалы)."""
    parts = (fio or "").strip().split()
    if not parts:
        return ""
    fam = parts[0]
    inits = ""
    for p in parts[1:]:
        inits += p if p.endswith(".") else f"{p[0].upper()}."
    return f"{fam} {inits}".strip()


def statement_matrix(data, pairs):
    """Матрица ведомости из строк (emp_id, item_id, qty): строки — сотрудники
    (по алфавиту), столбцы — СИЗ в порядке номенклатуры. В ячейке — сумма
    по всем строкам этой пары. Возвращаются (список СИЗ, строки-списки)."""
    emps = {e["id"]: e for e in data["employees"]}
    items_by_id = {i["id"]: i for i in data["items"]}
    order = {i["id"]: n for n, i in enumerate(data["items"])}
    cells = {}
    for emp_id, item_id, qty in pairs:
        if emp_id not in emps or item_id not in items_by_id:
            continue
        key = (emp_id, item_id)
        cells[key] = round(cells.get(key, 0) + qty, 2)
    item_ids = sorted({it for _, it, _ in pairs if it in items_by_id},
                      key=lambda x: order[x])
    emp_ids = sorted({e for e, it, _ in pairs
                      if e in emps and it in items_by_id},
                     key=lambda x: emps[x]["fio"].lower())
    items = [items_by_id[x] for x in item_ids]
    rows = []
    for num, eid in enumerate(emp_ids, start=1):
        e = emps[eid]
        row = [num, short_fio(e["fio"]), e.get("tab", ""), e.get("position", "")]
        for it in item_ids:
            row.append(cells.get((eid, it)))
        rows.append(row)
    return items, rows


DOCX_XMLHDR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

DOCX_CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-'
    'package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.'
    'openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '</Types>')

DOCX_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
    'relationships"><Relationship Id="rId1" Type="http://schemas.'
    'openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="word/document.xml"/></Relationships>')

DOCX_EMPTY_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
    'relationships"/>')


def _x(s):
    """Экранирование текста для XML."""
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def _docx_run(text, size=22, bold=False):
    rpr = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
    if bold:
        rpr += "<w:b/>"
    rpr += f'<w:sz w:val="{size}"/>'
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{_x(text)}</w:t></w:r>'


def _docx_p(text="", size=22, bold=False, center=False, after=0):
    jc = '<w:jc w:val="center"/>' if center else ""
    sp = f'<w:spacing w:after="{after}"/>' if after else ""
    ppr = f"<w:pPr>{sp}{jc}</w:pPr>" if (sp or jc) else ""
    run = _docx_run(text, size=size, bold=bold) if text else ""
    return f"<w:p>{ppr}{run}</w:p>"


def _docx_cell(paras, width, shade="", valign="center", direction=""):
    shd = (f'<w:shd w:val="clear" w:color="auto" w:fill="{shade}"/>'
           if shade else "")
    dir_xml = f'<w:textDirection w:val="{direction}"/>' if direction else ""
    return (f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{shd}'
            f'{dir_xml}<w:vAlign w:val="{valign}"/></w:tcPr>{paras}</w:tc>')


def _docx_sign_line(label, fio):
    """Строка подписи: подпись и ФИО одной строкой у правого края."""
    ppr = ('<w:pPr><w:spacing w:before="240"/>'
           '<w:jc w:val="right"/></w:pPr>')
    text = f"{label} ____________________ {short_fio(fio)}" if fio \
        else f"{label} ____________________"
    return f"<w:p>{ppr}{_docx_run(text)}</w:p>"


def _write_statement_docx(path, items, rows, title, period, deps, made_by,
                          checked_by):
    """Собирает vedomost.docx (родной формат Word) без внешних модулей."""
    num_w, fio_w, tab_w, pos_w, sign_w = 620, 2600, 900, 2500, 1500
    item_w = max(700, (15138 - num_w - fio_w - tab_w - pos_w - sign_w)
                 // max(len(items), 1))
    borders = ('<w:tblBorders>' + "".join(
        f'<w:{s} w:val="single" w:sz="4" w:color="000000"/>'
        for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
        + '</w:tblBorders>')
    tblpr = f'<w:tblPr><w:tblW w:w="0" w:type="auto"/>{borders}</w:tblPr>'
    widths = [num_w, fio_w, tab_w, pos_w] + [item_w] * len(items) + [sign_w]
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
    hdr = (_docx_cell(_docx_p("№ п/п", center=True), num_w, shade="EEEEEE")
           + _docx_cell(_docx_p("Ф И О", center=True), fio_w, shade="EEEEEE")
           + _docx_cell(_docx_p("Таб. №", center=True), tab_w, shade="EEEEEE")
           + _docx_cell(_docx_p("Должность", center=True), pos_w, shade="EEEEEE"))
    for it in items:
        paras = (_docx_p(it["name"], size=18)
                 + _docx_p(f'({it["unit"]})', size=14))
        hdr += _docx_cell(paras, item_w, shade="EEEEEE")
    hdr += _docx_cell(_docx_p("Подпись в получении", center=True, size=18),
                      sign_w, shade="EEEEEE")
    trs = [f"<w:tr><w:trPr><w:tblHeader/></w:trPr>{hdr}</w:tr>"]
    for row in rows:
        cells = (_docx_cell(_docx_p(str(row[0]), center=True), num_w)
                 + _docx_cell(_docx_p(row[1]), fio_w)
                 + _docx_cell(_docx_p(str(row[2])), tab_w)
                 + _docx_cell(_docx_p(str(row[3])), pos_w))
        for v in row[4:]:
            cells += _docx_cell(_docx_p(_qty_short(v) if v else "", center=True),
                                item_w)
        cells += _docx_cell(_docx_p(""), sign_w)
        trs.append(f"<w:tr>{cells}</w:tr>")
    head = _docx_p(title, size=26, bold=True, center=True, after=60)
    if period:
        head += _docx_p(period, center=True, after=(60 if deps else 120))
    if deps:
        head += _docx_p(f"Подразделения: {deps}", center=True, after=120)
    body = (head
            + f'<w:tbl>{tblpr}<w:tblGrid>{grid}</w:tblGrid>{"".join(trs)}</w:tbl>'
            + _docx_p("", after=120)
            + _docx_sign_line("Составил:", made_by)
            + _docx_sign_line("Проверил: Представитель ООТ", checked_by))
    sect = ('<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
            '<w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="850" '
            'w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>')
    document = (DOCX_XMLHDR
                + '<w:document xmlns:w="http://schemas.openxmlformats.org/'
                'wordprocessingml/2006/main">'
                + f"<w:body>{body}{sect}</w:body></w:document>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", DOCX_CONTENT_TYPES)
        z.writestr("_rels/.rels", DOCX_RELS)
        z.writestr("word/_rels/document.xml.rels", DOCX_EMPTY_RELS)
        z.writestr("word/document.xml", document)


def _write_sign_registry(path, stitle, period, deps, entries):
    """Реестр подписания ведомости пропуском. entries — список кортежей
    (фамилия с инициалами, таб. №, подразделение, дата-время подписания)."""
    num_w, fio_w, tab_w, dep_w, time_w, sign_w = (620, 3000, 1000, 3000,
                                                  3400, 2300)
    borders = ('<w:tblBorders>' + "".join(
        f'<w:{s} w:val="single" w:sz="4" w:color="000000"/>'
        for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
        + '</w:tblBorders>')
    tblpr = f'<w:tblPr><w:tblW w:w="0" w:type="auto"/>{borders}</w:tblPr>'
    widths = [num_w, fio_w, tab_w, dep_w, time_w, sign_w]
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
    hdr = (_docx_cell(_docx_p("№ п/п", center=True), num_w, shade="EEEEEE")
           + _docx_cell(_docx_p("Ф И О", center=True), fio_w, shade="EEEEEE")
           + _docx_cell(_docx_p("Таб. №", center=True), tab_w, shade="EEEEEE")
           + _docx_cell(_docx_p("Подразделение", center=True), dep_w,
                        shade="EEEEEE")
           + _docx_cell(_docx_p("Дата и время подписания пропуском",
                                center=True, size=18), time_w, shade="EEEEEE")
           + _docx_cell(_docx_p("Личная подпись", center=True, size=18),
                        sign_w, shade="EEEEEE"))
    trs = [f"<w:tr><w:trPr><w:tblHeader/></w:trPr>{hdr}</w:tr>"]
    for n, (fio, tabn, dep, when) in enumerate(entries, start=1):
        trs.append(f"<w:tr>{_docx_cell(_docx_p(str(n), center=True), num_w)}"
                   f"{_docx_cell(_docx_p(fio), fio_w)}"
                   f"{_docx_cell(_docx_p(str(tabn)), tab_w)}"
                   f"{_docx_cell(_docx_p(str(dep)), dep_w)}"
                   f"{_docx_cell(_docx_p(when, center=True), time_w)}"
                   f"{_docx_cell(_docx_p(''), sign_w)}</w:tr>")
    head = (_docx_p("Реестр подписания ведомости", size=26, bold=True,
                    center=True, after=60)
            + _docx_p(f'к ведомости «{stitle}»', center=True,
                      after=(60 if (period or deps) else 120)))
    if period:
        head += _docx_p(period, center=True, after=(60 if deps else 120))
    if deps:
        head += _docx_p(f"Подразделения: {deps}", center=True, after=120)
    body = (head
            + f'<w:tbl>{tblpr}<w:tblGrid>{grid}</w:tblGrid>{"".join(trs)}</w:tbl>'
            + _docx_p("", after=120)
            + _docx_sign_line("Составил:", ""))
    sect = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="850" '
            'w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>')
    document = (DOCX_XMLHDR
                + '<w:document xmlns:w="http://schemas.openxmlformats.org/'
                'wordprocessingml/2006/main">'
                + f"<w:body>{body}{sect}</w:body></w:document>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", DOCX_CONTENT_TYPES)
        z.writestr("_rels/.rels", DOCX_RELS)
        z.writestr("word/_rels/document.xml.rels", DOCX_EMPTY_RELS)
        z.writestr("word/document.xml", document)


def _open_statement_file(path):
    """Открывает файл в Word (напрямую, минуя ассоциации); иначе —
    системной программой по умолчанию; в крайнем случае — в браузере."""
    if sys.platform == "win32":
        word = None
        try:
            import winreg
            with winreg.OpenKey(
                    winreg.HKEY_LOCAL_MACHINE,
                    r"SOFTWARE\Microsoft\Windows\CurrentVersion"
                    r"\App Paths\Winword.exe") as k:
                word = winreg.QueryValue(k, None)
        except (ImportError, OSError):
            word = None
        if not word or not os.path.exists(word):
            word = None
            pf = os.environ.get("ProgramW6432") or os.environ.get(
                "ProgramFiles", r"C:\Program Files")
            pf86 = os.environ.get("ProgramFiles(x86)", pf)
            for base in (pf, pf86):
                for sub in (("Microsoft Office", "root", "Office16"),
                            ("Microsoft Office", "Office16"),
                            ("Microsoft Office", "root", "Office15"),
                            ("Microsoft Office", "Office15"),
                            ("Microsoft Office", "Office14")):
                    cand = os.path.join(base, *sub, "WINWORD.EXE")
                    if os.path.exists(cand):
                        word = cand
                        break
                if word:
                    break
        if word:
            try:
                subprocess.Popen([word, path])
                return
            except OSError:
                pass
        try:
            os.startfile(path)
            return
        except OSError:
            pass
    webbrowser.open(Path(path).as_uri())


def _enable_max_box(win):
    """Включает стандартные кнопки заголовка «свернуть/развернуть» у
    диалогового окна (у Toplevel в Windows они по умолчанию отключены)."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        user32 = ctypes.windll.user32
        hwnd = user32.GetParent(win.winfo_id())
        if not hwnd:
            return
        GWL_STYLE = -16
        WS_MINIMIZEBOX, WS_MAXIMIZEBOX = 0x00020000, 0x00010000
        style = user32.GetWindowLongW(hwnd, GWL_STYLE)
        user32.SetWindowLongW(hwnd, GWL_STYLE,
                              style | WS_MINIMIZEBOX | WS_MAXIMIZEBOX)
        SWP_FRAMECHANGED, SWP_NOSIZE = 0x0020, 0x0001
        SWP_NOMOVE, SWP_NOZORDER = 0x0002, 0x0004
        user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0,
                            SWP_FRAMECHANGED | SWP_NOSIZE | SWP_NOMOVE
                            | SWP_NOZORDER)
    except Exception:
        pass

# ------------------------------ импорт таблиц ------------------------------

def _h(v):
    return ("" if v is None else str(v)).strip().lower()


def _col(headers, *keys):
    for i, h in enumerate(headers):
        hl = _h(h)
        if any(k in hl for k in keys):
            return i
    return None


def _cell(row, i):
    if i is None or i >= len(row):
        return ""
    v = row[i]
    return "" if v is None else str(v).strip()


def _read_tables(path):
    """Читает файл в список таблиц (имя, строки). Первая строка — заголовки."""
    tables = []
    if path.lower().endswith(".csv"):
        text = None
        for enc in ("utf-8-sig", "cp1251"):
            try:
                text = open(path, encoding=enc).read()
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise RuntimeError("Не удалось определить кодировку CSV-файла.")
        lines = [ln for ln in text.splitlines() if ln.strip()]
        if not lines:
            return tables
        delim = ";" if lines[0].count(";") >= lines[0].count(",") else ","
        tables.append(("CSV", list(csv.reader(lines, delimiter=delim))))
        return tables
    if openpyxl is None:
        raise RuntimeError(
            "Для чтения Excel установите модуль openpyxl:\n\n"
            "pip install openpyxl\n\n"
            "(после установки пересоберите exe). Либо сохраните таблицу в CSV.")
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)
                if any(c is not None and str(c).strip() for c in r)]
        if rows:
            tables.append((ws.title, rows))
    return tables


def _classify(headers):
    pos = _col(headers, "должност")
    name = _col(headers, "наименован", "сиз", "средство")
    fio = _col(headers, "фио", "ф.и.о", "сотрудник")
    if pos is not None and name is not None:
        return "norms"
    if fio is not None:
        return "employees"
    if name is not None:
        return "items"
    return None


# -------------------------------- приложение --------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Учёт СИЗ")
        self.geometry("1020x640")
        self.minsize(900, 560)
        self.configure(bg=BG)
        self._setup_style()
        self.data = load_data()

        header = tk.Frame(self, bg=HEADER_BG, height=52)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="УЧЁТ СИЗ",
                 bg=HEADER_BG, fg="white",
                 font=("Segoe UI", 14, "bold")).pack(side="left", padx=(16, 8))
        tk.Label(header, text="склад, выдача по нормам должности, сроки носки",
                 bg=HEADER_BG, fg="#d9f2e4",
                 font=("Segoe UI", 10)).pack(side="left")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=10, pady=10)
        self.tab_emp = self._employees_tab(nb)
        self.tab_items = self._items_tab(nb)
        self.tab_norms = self._norms_tab(nb)
        self.tab_stock = self._stock_tab(nb)
        self.tab_issue = self._issue_tab(nb)
        self.tab_reports = self._reports_tab(nb)
        self.refresh_all()

    def _setup_style(self):
        style = ttk.Style(self)
        self._style = style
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
                  background=[("active", ACCENT_DARK), ("disabled", "#8fd6b0")],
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

    def norm_period_for(self, position, item_id):
        pos = (position or "").strip().lower()
        for n in self.data["norms"]:
            if n["item_id"] == item_id and (n.get("position") or "").strip().lower() == pos:
                return n.get("period_months")
        return None

    def norm_items_for(self, position):
        """id СИЗ по нормам должности; None — если норм для должности нет."""
        pos = (position or "").strip().lower()
        if not pos:
            return None
        ids = {n["item_id"] for n in self.data["norms"]
               if (n.get("position") or "").strip().lower() == pos}
        return ids or None

    def positions(self):
        seen, out = set(), []
        for e in self.data["employees"]:
            p = (e.get("position") or "").strip()
            if p and p.lower() not in seen:
                seen.add(p.lower())
                out.append(p)
        for n in self.data["norms"]:
            p = (n.get("position") or "").strip()
            if p and p.lower() not in seen:
                seen.add(p.lower())
                out.append(p)
        return out

    def departments(self):
        seen, out = set(), []
        for e in self.data["employees"]:
            d = (e.get("dep") or "").strip()
            if d and d.lower() not in seen:
                seen.add(d.lower())
                out.append(d)
        return out

    def sorted_employees(self):
        return sorted(self.data["employees"], key=lambda x: x["fio"].lower())

    def refresh_all(self):
        self.refresh_employees()
        self.refresh_items()
        self.refresh_norms()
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
        tree.tag_configure("overdue", background=BAD_BG)
        tree.tag_configure("soon", background=WARN_BG)
        tree.tag_configure("norm", background=OK_BG)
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
        search_row = ttk.Frame(tab)
        search_row.pack(fill="x", pady=(0, 6))
        ttk.Label(search_row, text="Поиск:", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, 8))
        self.emp_search = tk.StringVar()
        self.emp_search.trace_add("write", lambda *a: self.refresh_employees())
        ttk.Entry(search_row, textvariable=self.emp_search).pack(
            side="left", fill="x", expand=True)
        frame, self.tree_emp = self._tree(tab, [("id", "№"), ("fio", "ФИО"),
                                                ("tab", "Таб. №"),
                                                ("pos", "Должность"),
                                                ("dep", "Подразделение"),
                                                ("card", "№ пропуска")],
                                          widths=[60, 280, 90, 200, 200, 140])
        btns = ttk.Frame(tab)
        btns.pack(side="bottom", fill="x", pady=(8, 0))
        self.emp_form = ttk.LabelFrame(tab, text=" Новый сотрудник ")
        self.emp_form.pack(side="bottom", fill="x")
        frame.pack(fill="both", expand=True, pady=(0, 10))
        self.emp_fio = self._labeled_entry(self.emp_form, "ФИО:")
        self.emp_tab = self._labeled_entry(self.emp_form, "Таб. №:")
        self.emp_pos = self._labeled_entry(self.emp_form, "Должность:")
        self.emp_dep = self._labeled_entry(self.emp_form, "Подразделение (цех, отдел):")
        self.emp_card = self._labeled_entry(self.emp_form, "№ пропуска (карта СКУД):")
        self.editing_emp_id = None
        self.emp_save_btn = ttk.Button(btns, text="Добавить сотрудника",
                                       style="Accent.TButton",
                                       command=self.save_employee)
        self.emp_save_btn.pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Редактировать выбранного",
                   command=self.start_edit_employee).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Удалить выбранного", style="Danger.TButton",
                   command=self.del_employee).pack(side="left")
        ttk.Button(btns, text="Импорт из Excel/CSV", style="Accent.TButton",
                   command=self.import_tables).pack(side="right")
        self.tree_emp.bind("<Double-1>", lambda e: self.start_edit_employee())
        return tab

    def refresh_employees(self):
        self.tree_emp.delete(*self.tree_emp.get_children())
        query = self.emp_search.get().strip().lower()
        ids, tabs = [], []
        for n, e in enumerate(sorted(self.data["employees"],
                                     key=lambda x: x["fio"].lower())):
            if query and query not in e["fio"].lower() \
                    and query not in (e.get("position") or "").lower() \
                    and query not in (e.get("dep") or "").lower() \
                    and query not in (e.get("tab") or "").lower():
                continue
            tag = ("odd",) if n % 2 else ()
            ids.append(e["id"])
            tabs.append(e.get("tab", ""))
            self.tree_emp.insert("", "end", iid=str(e["id"]), tags=tag,
                                 values=(e["id"], e["fio"], e.get("tab", ""),
                                         e.get("position", ""), e.get("dep", ""),
                                         e.get("card", "")))
        self._fit_column(self.tree_emp, "id", "№", ids)
        self._fit_column(self.tree_emp, "tab", "Таб. №", tabs)

    @staticmethod
    def _fit_column(tree, col, heading, values):
        """Ширина столбца по самому широкому тексту; переносы строк учитываются."""
        try:
            f = tkfont.Font(font=("Segoe UI", 10))
            fh = tkfont.Font(font=("Segoe UI", 10, "bold"))
            head_w = max((fh.measure(ln) for ln in str(heading).split("\n")),
                         default=0)
            val_w = max((f.measure(ln) for v in values for ln in str(v).split("\n")),
                        default=0)
            w = max(head_w, val_w) + 20
            tree.column(col, width=w, minwidth=w, stretch=False)
        except tk.TclError:
            pass

    def save_employee(self):
        fio = self.emp_fio.get().strip()
        tabn = self.emp_tab.get().strip()
        pos = self.emp_pos.get().strip()
        dep = self.emp_dep.get().strip()
        card = self.emp_card.get().strip()
        if not fio:
            messagebox.showwarning("Учёт СИЗ", "Введите ФИО.")
            return
        if not tabn:
            messagebox.showwarning("Учёт СИЗ", "Укажите табельный номер.")
            return
        if not pos:
            messagebox.showwarning("Учёт СИЗ", "Укажите должность — она нужна для норм выдачи.")
            return
        if not dep:
            messagebox.showwarning("Учёт СИЗ", "Укажите подразделение.")
            return
        if card:
            me = self.editing_emp_id if self.editing_emp_id is not None else -1
            dup = next((e for e in self.data["employees"]
                        if (e.get("card") or "").strip() == card
                        and e.get("id") != me), None)
            if dup is not None:
                messagebox.showwarning(
                    "Учёт СИЗ",
                    f"Пропуск №{card} уже привязан к сотруднику "
                    f"«{dup['fio']}». У одного пропуска может быть только "
                    f"один владелец.")
                return
        fields = {"fio": fio, "tab": tabn, "position": pos, "dep": dep,
                  "card": card}
        if self.editing_emp_id is not None:
            emp = next((x for x in self.data["employees"]
                        if x["id"] == self.editing_emp_id), None)
            if emp is None:
                self.reset_emp_form()
                return
            emp.update(fields)
            save_data(self.data)
            self.reset_emp_form()
            self.refresh_all()
            return
        emp = {"id": next_id(self.data), **fields}
        self.data["employees"].append(emp)
        save_data(self.data)
        self.emp_fio.set("")
        self.emp_tab.set("")
        self.emp_pos.set("")
        self.emp_dep.set("")
        self.emp_card.set("")
        self.refresh_all()

    def start_edit_employee(self):
        sel = self.tree_emp.selection()
        if not sel:
            messagebox.showwarning("Учёт СИЗ",
                                   "Выберите сотрудника в списке (или дважды кликните по строке).")
            return
        emp = next((x for x in self.data["employees"] if x["id"] == int(sel[0])), None)
        if not emp:
            return
        self.editing_emp_id = emp["id"]
        self.emp_fio.set(emp["fio"])
        self.emp_tab.set(emp.get("tab", ""))
        self.emp_pos.set(emp.get("position", ""))
        self.emp_dep.set(emp.get("dep", ""))
        self.emp_card.set(emp.get("card", ""))
        self.emp_form.config(text=f" Редактирование: {emp['fio']} ")
        self.emp_save_btn.config(text="Сохранить изменения")

    def reset_emp_form(self):
        self.editing_emp_id = None
        self.emp_fio.set("")
        self.emp_tab.set("")
        self.emp_pos.set("")
        self.emp_dep.set("")
        self.emp_card.set("")
        self.emp_form.config(text=" Новый сотрудник ")
        self.emp_save_btn.config(text="Добавить сотрудника")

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
        if self.editing_emp_id == emp_id:
            self.reset_emp_form()
        save_data(self.data)
        self.refresh_all()

    # ---------- номенклатура ----------

    def _items_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="  Номенклатура СИЗ  ")
        search_row = ttk.Frame(tab)
        search_row.pack(fill="x", pady=(0, 6))
        ttk.Label(search_row, text="Поиск:", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, 8))
        self.item_search = tk.StringVar()
        self.item_search.trace_add("write", lambda *a: self.refresh_items())
        ttk.Entry(search_row, textvariable=self.item_search).pack(
            side="left", fill="x", expand=True)
        frame, self.tree_items = self._tree(
            tab, [("id", "№"), ("name", "Наименование"),
                  ("qty", "Количество"), ("unit", "Единица измерения"),
                  ("wh", "Склад")],
            widths=[60, 190, 110, 90, 140])
        btns = ttk.Frame(tab)
        btns.pack(side="bottom", fill="x", pady=(8, 0))
        form = ttk.LabelFrame(tab, text=" Новое СИЗ ")
        self.item_form = form
        form.pack(side="bottom", fill="x")
        frame.pack(fill="both", expand=True, pady=(0, 10))
        self.item_name_var = self._labeled_entry(form, "Наименование:")
        self.item_unit_var = self._labeled_entry(form, "Единица измерения:", "шт")
        self.item_qty = self._labeled_entry(form, "Количество (необязательно):")
        self.item_wh = self._labeled_entry(form, "Склад (необязательно):")
        self.editing_item_id = None
        self.item_save_btn = ttk.Button(btns, text="Добавить СИЗ",
                                        style="Accent.TButton",
                                        command=self.save_item)
        self.item_save_btn.pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Редактировать выбранное",
                   command=self.start_edit_item).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Удалить выбранное", style="Danger.TButton",
                   command=self.del_item).pack(side="left")
        ttk.Button(btns, text="Импорт из Excel/CSV", style="Accent.TButton",
                   command=self.import_tables).pack(side="right")
        self.tree_items.bind("<Double-1>", lambda e: self.start_edit_item())
        return tab

    def refresh_items(self):
        self.tree_items.delete(*self.tree_items.get_children())
        query = self.item_search.get().strip().lower()
        f = tkfont.Font(font=("Segoe UI", 10))
        try:
            cap = self.winfo_fpixels("20c")
        except tk.TclError:
            cap = 756
        try:
            floor = self.winfo_fpixels("12c")
        except tk.TclError:
            floor = 454
        nums, qtys, units, whs = [], [], [], []
        name_w, wh_w = 0, 0
        num = 0
        for i in self.data["items"]:
            qty = self.data["stock"].get(str(i["id"]), 0)
            wh = i.get("wh", "")
            if query and query not in i["name"].lower() \
                    and query not in (i.get("unit") or "").lower() \
                    and query not in fmt_qty(qty) \
                    and query not in wh.lower():
                continue
            num += 1
            name_w = max(name_w, min(f.measure(i["name"]) + 20, cap))
            wh_w = max(wh_w, min(f.measure(wh) + 20, cap))
            tag = ("odd",) if (num - 1) % 2 else ()
            nums.append(num)
            qtys.append(qty)
            units.append(i["unit"])
            whs.append(wh)
            self.tree_items.insert("", "end", iid=str(i["id"]), tags=tag,
                                   values=(num, i["name"], fmt_qty(qty), i["unit"], wh))
        self._fit_column(self.tree_items, "id", "№", nums)
        self._fit_column(self.tree_items, "qty", "Количество", qtys)
        self._fit_column(self.tree_items, "unit", "Единица измерения", units)
        try:
            fh = tkfont.Font(font=("Segoe UI", 10, "bold"))
            wh_w = max(wh_w, fh.measure("Склад") + 20)
            width = int(max(name_w, floor))
            self.tree_items.column("name", width=width,
                                   minwidth=width, stretch=False)
            width = int(max(wh_w, floor))
            self.tree_items.column("wh", width=width,
                                   minwidth=width, stretch=False)
        except tk.TclError:
            pass

    def save_item(self):
        name = self.item_name_var.get().strip()
        unit = self.item_unit_var.get().strip()
        qty_txt = self.item_qty.get().strip()
        wh = self.item_wh.get().strip()
        if not name:
            messagebox.showwarning("Учёт СИЗ", "Введите наименование СИЗ.")
            return
        if not unit:
            messagebox.showwarning("Учёт СИЗ", "Укажите единицу измерения.")
            return
        qty = parse_qty(qty_txt)
        if qty_txt and qty is None:
            messagebox.showwarning("Учёт СИЗ",
                                   "Количество — число (можно оставить пустым).")
            return
        if self.editing_item_id is not None:
            item = next((x for x in self.data["items"]
                         if x["id"] == self.editing_item_id), None)
            if item is None:
                self.reset_item_form()
                return
            item["name"] = name
            item["unit"] = unit
            item["wh"] = wh
            self.data["stock"][str(item["id"])] = qty if qty_txt else 0
            save_data(self.data)
            self.reset_item_form()
            self.refresh_all()
            return
        item = {"id": next_id(self.data), "name": name, "unit": unit,
                "wh": wh, "period_months": 12}
        self.data["items"].append(item)
        if qty_txt:
            self.data["stock"][str(item["id"])] = qty
        save_data(self.data)
        self.reset_item_form()
        self.refresh_all()

    def start_edit_item(self):
        sel = self.tree_items.selection()
        if not sel:
            messagebox.showwarning("Учёт СИЗ",
                                   "Выберите СИЗ в списке (или дважды кликните по строке).")
            return
        item = next((x for x in self.data["items"] if x["id"] == int(sel[0])), None)
        if not item:
            return
        self.editing_item_id = item["id"]
        self.item_name_var.set(item["name"])
        self.item_unit_var.set(item["unit"])
        self.item_qty.set(fmt_qty(self.data["stock"].get(str(item["id"]), 0)))
        self.item_wh.set(item.get("wh", ""))
        self.item_form.config(text=f" Редактирование: {item['name']} ")
        self.item_save_btn.config(text="Сохранить изменения")

    def reset_item_form(self):
        self.editing_item_id = None
        self.item_name_var.set("")
        self.item_unit_var.set("шт")
        self.item_qty.set("")
        self.item_wh.set("")
        self.item_form.config(text=" Новое СИЗ ")
        self.item_save_btn.config(text="Добавить СИЗ")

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
        self.data["norms"] = [n for n in self.data["norms"] if n["item_id"] != item_id]
        save_data(self.data)
        self.refresh_all()

    # ---------- нормы выдачи ----------

    def _norms_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="  Нормы выдачи  ")
        frame, self.tree_norms = self._tree(
            tab, [("pos", "Должность"), ("item", "СИЗ"),
                  ("period", "Срок носки, мес")],
            widths=[260, 400, 180])
        btns = ttk.Frame(tab)
        btns.pack(side="bottom", fill="x", pady=(8, 0))
        form = ttk.LabelFrame(tab, text=" Добавить норму (что положено должности) ")
        form.pack(side="bottom", fill="x")
        frame.pack(fill="both", expand=True, pady=(0, 10))
        row1 = ttk.Frame(form)
        row1.pack(fill="x", pady=3)
        ttk.Label(row1, text="Должность:", width=24).pack(side="left")
        self.norm_pos = ttk.Combobox(row1)
        self.norm_pos.pack(side="left", fill="x", expand=True)
        row2 = ttk.Frame(form)
        row2.pack(fill="x", pady=3)
        ttk.Label(row2, text="СИЗ:", width=24).pack(side="left")
        self.norm_item = ttk.Combobox(row2, state="readonly")
        self.norm_item.pack(side="left", fill="x", expand=True)
        row3 = ttk.Frame(form)
        row3.pack(fill="x", pady=3)
        ttk.Label(row3, text="Свой срок носки, мес:", width=24).pack(side="left")
        self.norm_period = ttk.Entry(row3, width=10)
        self.norm_period.pack(side="left")
        ttk.Label(row3, text=" (необязательно; иначе срок из номенклатуры)").pack(side="left")
        ttk.Button(btns, text="Добавить норму", style="Accent.TButton",
                   command=self.add_norm).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Удалить выбранную", style="Danger.TButton",
                   command=self.del_norm).pack(side="left")
        ttk.Button(btns, text="Импорт из Excel/CSV", style="Accent.TButton",
                   command=self.import_tables).pack(side="right")
        return tab

    def refresh_norms(self):
        self.tree_norms.delete(*self.tree_norms.get_children())
        for n, norm in enumerate(self.data["norms"]):
            item = self.item(norm["item_id"])
            period = norm.get("period_months")
            if period:
                period_text = str(period)
            elif item:
                period_text = f"по номенклатуре ({item['period_months']})"
            else:
                period_text = "—"
            tag = ("odd",) if n % 2 else ()
            self.tree_norms.insert("", "end", iid=str(norm["id"]), tags=tag,
                                   values=(norm.get("position", ""),
                                           self.item_name(norm["item_id"]),
                                           period_text))
        self.norm_pos["values"] = self.positions()
        item_choices = [f"№{i['id']} {i['name']}" for i in self.data["items"]]
        self.norm_item["values"] = item_choices
        if item_choices and self.norm_item.current() == -1:
            self.norm_item.current(0)

    def add_norm(self):
        pos = self.norm_pos.get().strip()
        if not pos:
            messagebox.showwarning("Учёт СИЗ", "Введите или выберите должность.")
            return
        item_sel = self.norm_item.current()
        if item_sel < 0 or not self.data["items"]:
            messagebox.showwarning("Учёт СИЗ", "Выберите СИЗ (сначала заполните номенклатуру).")
            return
        item = self.data["items"][item_sel]
        period = (self.norm_period.get() or "").strip()
        period = int(period) if period.isdigit() and int(period) > 0 else None
        if any(n["item_id"] == item["id"]
               and (n.get("position") or "").strip().lower() == pos.lower()
               for n in self.data["norms"]):
            messagebox.showwarning("Учёт СИЗ",
                                   "Такая норма уже есть (должность + СИЗ).")
            return
        self.data["norms"].append({"id": next_id(self.data), "position": pos,
                                   "item_id": item["id"],
                                   "period_months": period})
        save_data(self.data)
        self.norm_period.delete(0, "end")
        self.refresh_all()

    def del_norm(self):
        sel = self.tree_norms.selection()
        if not sel:
            messagebox.showwarning("Учёт СИЗ", "Выберите норму в списке.")
            return
        norm_id = int(sel[0])
        norm = next((x for x in self.data["norms"] if x["id"] == norm_id), None)
        if not norm:
            return
        if not messagebox.askyesno("Учёт СИЗ",
                                   f"Удалить норму: «{norm.get('position', '')}» — "
                                   f"{self.item_name(norm['item_id'])}?"):
            return
        self.data["norms"].remove(norm)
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
        btns = ttk.Frame(tab)
        btns.pack(side="bottom", fill="x", pady=(8, 0))
        form = ttk.LabelFrame(tab, text=" Приход на склад ")
        form.pack(side="bottom", fill="x")
        frame.pack(fill="both", expand=True, pady=(0, 10))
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
                                           i["unit"], fmt_qty(qty)))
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
        qty = parse_qty(self.stock_qty.get())
        if qty is None or qty < 0.01:
            messagebox.showwarning("Учёт СИЗ",
                                   "Количество — число больше нуля (можно дробное, до 2 знаков).")
            return
        when = parse_date(self.stock_date.get())
        if when is None:
            messagebox.showwarning("Учёт СИЗ", "Дата в формате ГГГГ-ММ-ДД, например 2026-06-15.")
            return
        key = str(item["id"])
        self.data["stock"][key] = round(self.data["stock"].get(key, 0) + qty, 2)
        self.data["receipts"].append({"id": next_id(self.data), "item_id": item["id"],
                                      "qty": qty, "date": when.isoformat()})
        save_data(self.data)
        self.stock_qty.delete(0, "end")
        self.stock_date.delete(0, "end")
        self.stock_date.insert(0, date.today().isoformat())
        self.refresh_all()
        messagebox.showinfo("Учёт СИЗ",
                            f"Оприходовано {fmt_qty(qty)} {item['unit']} «{item['name']}».")

    # ---------- выдача ----------

    def _issue_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="  Выдача и возврат  ")
        frame, self.tree_issues = self._tree(
            tab, [("emp", "Сотрудник"), ("item", "СИЗ"), ("size", "Размер"),
                  ("qty", "Кол-во"), ("date", "Выдано"), ("due", "Замена до"),
                  ("state", "Статус")],
            widths=[170, 160, 80, 55, 95, 95, 125])
        btns = ttk.Frame(tab)
        btns.pack(side="bottom", fill="x", pady=(8, 0))
        form = ttk.LabelFrame(tab, text=" Оформить выдачу ")
        form.pack(side="bottom", fill="x")
        self.issue_filter_label = tk.Label(
            tab, text="", bg=BG, fg=HEADER_BG, anchor="w",
            font=("Segoe UI", 10, "bold"))
        self.issue_filter_label.pack(side="bottom", fill="x", pady=(0, 4))
        frame.pack(fill="both", expand=True, pady=(0, 8))
        row1 = ttk.Frame(form)
        row1.pack(fill="x", pady=3)
        ttk.Label(row1, text="Сотрудник:", width=18).pack(side="left")
        self.issue_emp = ttk.Combobox(row1, state="readonly")
        self.issue_emp.pack(side="left", fill="x", expand=True, padx=(0, 12))
        ttk.Label(row1, text="СИЗ (по нормам):", width=16).pack(side="left")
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
        self.issue_emp.bind("<<ComboboxSelected>>", lambda e: self.update_issue_filter())
        ttk.Button(btns, text="Выдать", style="Accent.TButton",
                   command=self.do_issue).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Вернуть выбранное на склад", style="Danger.TButton",
                   command=self.do_return).pack(side="left")
        return tab

    def update_issue_sizes(self):
        sel = self.issue_item.current()
        sizes = ""
        if 0 <= sel < len(self._issue_allowed_items()):
            sizes = self._issue_allowed_items()[sel].get("sizes", "")
        self.issue_size["values"] = [s.strip() for s in sizes.split(",") if s.strip()]
        self.issue_size.set("")

    def _issue_allowed_items(self):
        emps = self.sorted_employees()
        sel = self.issue_emp.current()
        pos = ""
        if 0 <= sel < len(emps):
            pos = emps[sel].get("position", "")
        ids = self.norm_items_for(pos)
        if ids is None:
            return self.data["items"]
        return [i for i in self.data["items"] if i["id"] in ids]

    def update_issue_filter(self):
        emps = self.sorted_employees()
        sel = self.issue_emp.current()
        pos = ""
        if 0 <= sel < len(emps):
            pos = emps[sel].get("position", "")
        allowed = self._issue_allowed_items()
        if self.norm_items_for(pos) is None:
            note = (f"Должность: {pos or '—'}. Нормы для должности не заданы — "
                    f"показаны все СИЗ ({len(allowed)}).")
        else:
            note = (f"Должность: {pos}. По нормам положено {len(allowed)} "
                    f"из {len(self.data['items'])} позиций — в списке только они.")
        self.issue_filter_label.config(text=note)
        choices = [f"№{i['id']} {i['name']} — на складе: "
                   f"{fmt_qty(self.data['stock'].get(str(i['id']), 0))} {i['unit']}"
                   for i in allowed]
        self.issue_item["values"] = choices
        if choices:
            self.issue_item.current(0)
        else:
            self.issue_item.set("")
        self.update_issue_sizes()

    def refresh_issues(self):
        self.tree_issues.delete(*self.tree_issues.get_children())
        today = date.today()
        soon = today + timedelta(days=30)
        for n, i in enumerate(self.data["issues"]):
            if i.get("returned"):
                continue
            due = parse_date(i.get("due", ""))
            if due and due < today:
                tag, state = ("overdue", f"ПРОСРОЧЕНО с {fmt_date(i['due'])}")
            elif due and due <= soon:
                tag, state = ("soon", f"заменить до {fmt_date(i['due'])}")
            else:
                tag = ("odd",) if n % 2 else ()
                state = f"срок {fmt_date(i['due'])}"
            self.tree_issues.insert("", "end", iid=str(i["id"]), tags=(tag,),
                                    values=(self.employee_name(i["employee_id"]),
                                            self.item_name(i["item_id"]),
                                            i.get("size", ""), fmt_qty(i["qty"]),
                                            fmt_date(i["date"]),
                                            fmt_date(i.get("due", "")), state))
        emp_choices = [e["fio"] for e in self.sorted_employees()]
        self.issue_emp["values"] = emp_choices
        if emp_choices and self.issue_emp.current() == -1:
            self.issue_emp.current(0)
        self.update_issue_filter()

    def do_issue(self):
        if not self.data["employees"]:
            messagebox.showwarning("Учёт СИЗ", "Сначала добавьте сотрудников.")
            return
        if not self.data["items"]:
            messagebox.showwarning("Учёт СИЗ", "Сначала добавьте СИЗ в номенклатуру.")
            return
        emp_sel = self.issue_emp.current()
        if emp_sel < 0:
            messagebox.showwarning("Учёт СИЗ", "Выберите сотрудника.")
            return
        emp = self.sorted_employees()[emp_sel]
        allowed = self._issue_allowed_items()
        item_sel = self.issue_item.current()
        if item_sel < 0 or not allowed:
            messagebox.showwarning(
                "Учёт СИЗ",
                "Для этой должности нормами не предусмотрено ни одного СИЗ.\n"
                "Добавьте нормы на вкладке «Нормы выдачи».")
            return
        item = allowed[item_sel]
        qty = parse_qty(self.issue_qty.get())
        if qty is None or qty < 0.01:
            messagebox.showwarning("Учёт СИЗ",
                                   "Количество — число больше нуля (можно дробное, до 2 знаков).")
            return
        key = str(item["id"])
        available = self.data["stock"].get(key, 0)
        if qty > available + 1e-9:
            messagebox.showwarning("Учёт СИЗ",
                                   f"Недостаточно на складе: {available} {item['unit']}.\n"
                                   f"Оформите приход на вкладке «Склад».")
            return
        when = parse_date(self.issue_date.get())
        if when is None:
            messagebox.showwarning("Учёт СИЗ", "Дата в формате ГГГГ-ММ-ДД, например 2026-06-15.")
            return
        period = self.norm_period_for(emp.get("position", ""), item["id"]) \
            or item["period_months"]
        due = add_months(when, period)
        self.data["stock"][key] = round(available - qty, 2)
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
                            f"Выдано {emp['fio']}: {item['name']} x{fmt_qty(qty)}.\n"
                            f"Следующая выдача (замена) не позднее {fmt_date(due.isoformat())}.")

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
                f"{self.item_name(rec['item_id'])}{size} x{fmt_qty(rec['qty'])}?"):
            return
        key = str(rec["item_id"])
        self.data["stock"][key] = round(self.data["stock"].get(key, 0) + rec["qty"], 2)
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
        ttk.Button(btns, text="Нормы по должностям",
                   command=self.report_norms).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Ведомость на подпись (печать)",
                   style="Accent.TButton",
                   command=self.open_statement_dialog).pack(side="left", padx=(0, 6))
        ttk.Label(btns, text="Ведомость:").pack(side="left", padx=(0, 4))
        self.report_emp = ttk.Combobox(btns, state="readonly", width=24)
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
        choices = [e["fio"] for e in
                   sorted(self.data["employees"], key=lambda x: x["fio"].lower())]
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
                                            f"{fmt_qty(qty)} {i['unit']}", note))

    def report_norms(self):
        self._report_header([("c1", "Должность"), ("c2", "СИЗ"),
                             ("c3", "Срок носки, мес"), ("c4", "")])
        if not self.data["norms"]:
            self.tree_report.insert("", "end",
                                    values=("Нормы не заданы.", "", "", ""))
            return
        for norm in sorted(self.data["norms"],
                           key=lambda x: (x.get("position", "").lower(),
                                          self.item_name(x["item_id"]).lower())):
            item = self.item(norm["item_id"])
            period = norm.get("period_months") or (item["period_months"] if item else "")
            self.tree_report.insert("", "end",
                                    values=(norm.get("position", ""),
                                            self.item_name(norm["item_id"]),
                                            period, ""))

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
                rows.append((due, f"ПРОСРОЧЕНО с {fmt_date(i['due'])}", "overdue", emp, siz, fmt_qty(i["qty"])))
            elif due <= soon:
                rows.append((due, f"заменить до {fmt_date(i['due'])}", "soon", emp, siz, fmt_qty(i["qty"])))
            else:
                rows.append((due, f"срок {fmt_date(i['due'])}", "", emp, siz, fmt_qty(i["qty"])))
        if not rows:
            self.tree_report.insert("", "end", values=("Активных выдач нет.", "", "", ""))
            return
        for _, status, tag, emp, siz, qty in sorted(rows):
            self.tree_report.insert("", "end", tags=(tag,),
                                    values=(status, emp, siz, f"x{qty}"))

    def report_employee(self):
        emps = self.sorted_employees()
        sel = self.report_emp.current()
        if sel < 0 or not emps:
            messagebox.showwarning("Учёт СИЗ", "Выберите сотрудника в списке.")
            return
        emp = emps[sel]
        rows = [i for i in self.data["issues"] if i["employee_id"] == emp["id"]]
        self._report_header([("c1", "Дата выдачи"), ("c2", "СИЗ"),
                             ("c3", "Замена до"), ("c4", "Состояние")])
        pos = f", {emp['position']}" if emp.get("position") else ""
        if emp.get("dep"):
            pos += f", {emp['dep']}"
        self.tree_report.insert("", "end", values=(f"Сотрудник: {emp['fio']}{pos}", "", "", ""))
        if not rows:
            self.tree_report.insert("", "end", values=("Выдач не было.", "", "", ""))
            return
        for i in sorted(rows, key=lambda x: x["date"]):
            size = i.get("size", "")
            item = self.item_name(i["item_id"]) + (f" ({size})" if size else "")
            state = ("возвращено " + fmt_date(i.get("return_date", ""))
                     if i.get("returned") else "на руках")
            self.tree_report.insert("", "end",
                                    values=(fmt_date(i["date"]), item,
                                            f"x{fmt_qty(i['qty'])}, до {fmt_date(i.get('due', ''))}", state))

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

    # ---------- ведомость на подпись ----------

    @staticmethod
    def _stm_saved_label(s):
        """Название сохранённой ведомости в списке образцов."""
        return (f"{s.get('title', 'Ведомость')} — от {fmt_date(s['date'])} — "
                f"{'; '.join(s.get('deps', [])) or 'без подразделений'} — "
                f"сотрудников: {len({r[0] for r in s['rows']})}, "
                f"строк: {len(s['rows'])}")

    def open_statement_dialog(self):
        if not self.data["employees"] or not self.data["items"]:
            messagebox.showwarning("Учёт СИЗ",
                                   "Нужны сотрудники и номенклатура СИЗ.")
            return
        win = tk.Toplevel(self)
        win.title("Ведомость на подпись")
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = int(sw * 0.6), int(sh * 0.6)
        win.geometry(f"{w}x{h}+{(sw - w) // 2}+{max((sh - h) // 4, 0)}")
        win.minsize(700, 620)
        win.resizable(True, True)
        win.configure(bg=BG)
        # transient() не используем: в Windows он убирает кнопки
        # «свернуть/развернуть» из заголовка диалогового окна.
        # Модальность (нельзя щёлкать главное окно, пока открыта ведомость)
        # обеспечивает grab_set.
        win.grab_set()
        win.focus_set()
        win.update_idletasks()
        _enable_max_box(win)
        self.stm_rows = []
        self.stm_lbs = {}
        self.stm_lb_owner = {}
        self.stm_signed = {}
        self.stm_emp_all = [e["fio"] for e in self.sorted_employees()]
        self.stm_item_all = [i["name"] for i in self.data["items"]]
        self.stm_saved = list(reversed(self.data.get("statements", [])))
        saved_frm = ttk.LabelFrame(
            win, text=" Прошлая ведомость — загрузить как образец ")
        saved_frm.pack(fill="x", padx=12, pady=(12, 6))
        self.stm_saved_cb = ttk.Combobox(saved_frm, state="readonly")
        self.stm_saved_cb["values"] = [self._stm_saved_label(s)
                                       for s in self.stm_saved]
        self.stm_saved_cb.pack(side="left", fill="x", expand=True, padx=(10, 8))
        ttk.Button(saved_frm, text="Загрузить", style="Accent.TButton",
                   command=self.stm_load_saved).pack(side="left", padx=(0, 8))
        ttk.Button(saved_frm, text="Удалить выбранную", style="Danger.TButton",
                   command=self.stm_del_saved).pack(side="left", padx=(0, 10))
        head_frm = ttk.LabelFrame(win, text=" Шапка ведомости ")
        head_frm.pack(fill="x", padx=12, pady=(6, 6))
        row_h1 = ttk.Frame(head_frm)
        row_h1.pack(fill="x", pady=(6, 3))
        ttk.Label(row_h1, text="Заголовок:").pack(side="left", padx=(10, 4))
        self.stm_title_var = tk.StringVar(value="Ведомость на выдачу перчаток")
        ttk.Entry(row_h1, textvariable=self.stm_title_var).pack(
            side="left", fill="x", expand=True, padx=(0, 10))
        row_h2 = ttk.Frame(head_frm)
        row_h2.pack(fill="x", pady=3)
        ttk.Label(row_h2, text="Период: за").pack(side="left", padx=(10, 4))
        self.stm_month = ttk.Combobox(row_h2, state="readonly", width=12)
        self.stm_month["values"] = ["Январь", "Февраль", "Март", "Апрель",
                                    "Май", "Июнь", "Июль", "Август",
                                    "Сентябрь", "Октябрь", "Ноябрь",
                                    "Декабрь"]
        self.stm_month.current(date.today().month - 1)
        self.stm_month.pack(side="left", padx=(0, 4))
        ttk.Label(row_h2, text="год:").pack(side="left", padx=(0, 4))
        self.stm_year = ttk.Combobox(row_h2, state="readonly", width=7)
        self.stm_year["values"] = [str(y) for y in
                                   range(date.today().year - 2,
                                         date.today().year + 3)]
        self.stm_year.current(2)
        self.stm_year.pack(side="left")
        row_h3 = ttk.Frame(head_frm)
        row_h3.pack(fill="x", pady=3)
        ttk.Label(row_h3, text="Составил (ФИО):").pack(side="left", padx=(10, 4))
        made_wrap = ttk.Frame(row_h3)
        made_wrap.pack(side="left", fill="x", expand=True, padx=(0, 12))
        self.stm_made_by = ttk.Combobox(made_wrap)
        self.stm_made_by.pack(fill="x")
        self.stm_made_var = tk.StringVar()
        self.stm_made_by.configure(textvariable=self.stm_made_var)
        self._stm_attach(made_wrap, self.stm_made_by, self.stm_made_var,
                         self.stm_emp_all)
        ttk.Label(row_h3, text="Проверил — ООТ (ФИО):").pack(side="left", padx=(0, 4))
        checked_wrap = ttk.Frame(row_h3)
        checked_wrap.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.stm_checked_by = ttk.Combobox(checked_wrap)
        self.stm_checked_by.pack(fill="x")
        self.stm_checked_var = tk.StringVar()
        self.stm_checked_by.configure(textvariable=self.stm_checked_var)
        self._stm_attach(checked_wrap, self.stm_checked_by, self.stm_checked_var,
                         self.stm_emp_all)
        row_h4 = ttk.Frame(head_frm)
        row_h4.pack(fill="x", pady=3)
        ttk.Label(row_h4, text="Подразделение:").pack(side="left", padx=(10, 4))
        dep_wrap = ttk.Frame(row_h4)
        dep_wrap.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.stm_dep = ttk.Combobox(dep_wrap)
        self.stm_dep.pack(fill="x")
        self.stm_dep_var = tk.StringVar()
        self.stm_dep.configure(textvariable=self.stm_dep_var)
        self.stm_dep_all = self.departments()
        self._stm_attach(dep_wrap, self.stm_dep, self.stm_dep_var,
                         self.stm_dep_all)
        ttk.Button(row_h4, text="Добавить подразделение", style="Accent.TButton",
                   command=self.stm_add_dep).pack(side="left", padx=(0, 10))
        row_h5 = ttk.Frame(head_frm)
        row_h5.pack(fill="x", pady=(3, 6))
        self.stm_deps = []
        self.stm_deps_label = tk.Label(row_h5, text="Подразделения в ведомости: —",
                                       bg=BG, fg=HEADER_BG, anchor="w",
                                       font=("Segoe UI", 10, "bold"))
        self.stm_deps_label.pack(side="left", fill="x", expand=True, padx=(10, 4))
        ttk.Button(row_h5, text="Очистить список",
                   command=self.stm_clear_deps).pack(side="left", padx=(0, 10))
        top = ttk.LabelFrame(
            win, text=" 1. Сотрудник — выберите из списка или начните вводить ФИО ")
        top.pack(fill="x", padx=12, pady=(12, 6))
        emp_wrap = ttk.Frame(top)
        emp_wrap.pack(fill="x", padx=10, pady=8)
        self.stm_emp = ttk.Combobox(emp_wrap)
        self.stm_emp.pack(fill="x")
        self.stm_emp_var = tk.StringVar()
        self.stm_emp.configure(textvariable=self.stm_emp_var)
        self._stm_attach(emp_wrap, self.stm_emp, self.stm_emp_var, self.stm_emp_all)
        mid = ttk.LabelFrame(
            win, text=" 2. СИЗ к выдаче — начните вводить название, количество ")
        mid.pack(fill="x", padx=12, pady=6)
        ttk.Label(mid, text="СИЗ:").pack(side="left", padx=(10, 4))
        item_wrap = ttk.Frame(mid)
        item_wrap.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.stm_item = ttk.Combobox(item_wrap)
        self.stm_item.pack(fill="x")
        self.stm_item_var = tk.StringVar()
        self.stm_item.configure(textvariable=self.stm_item_var)
        self._stm_attach(item_wrap, self.stm_item, self.stm_item_var, self.stm_item_all)
        ttk.Label(mid, text="Кол-во:").pack(side="left", padx=(0, 4))
        self.stm_qty = ttk.Entry(mid, width=8)
        self.stm_qty.insert(0, "1")
        self.stm_qty.pack(side="left", padx=(0, 8))
        ttk.Button(mid, text="Добавить в ведомость", style="Accent.TButton",
                   command=self.stm_add_row).pack(side="left", padx=(0, 10))
        frame, self.stm_tree = self._tree(
            win, [("emp", "Ф И О"), ("item", "СИЗ"), ("qty", "Кол-во"),
                  ("sign", "Подписано")],
            widths=[270, 340, 70, 160])
        btns = ttk.Frame(win)
        btns.pack(side="bottom", fill="x", padx=12, pady=(0, 12))
        sign_frm = ttk.LabelFrame(
            win, text=" 4. Подписание пропуском: приложите пропуск к "
                      "считывателю — его номер появится в поле сам ")
        sign_frm.pack(side="bottom", fill="x", padx=12, pady=(0, 6))
        row_s = ttk.Frame(sign_frm)
        row_s.pack(fill="x", padx=10, pady=8)
        ttk.Label(row_s, text="№ пропуска:").pack(side="left", padx=(0, 4))
        self.stm_card_var = tk.StringVar()
        self.stm_card_entry = ttk.Entry(row_s, textvariable=self.stm_card_var,
                                        width=20)
        self.stm_card_entry.pack(side="left", padx=(0, 8))
        self.stm_card_entry.bind("<Return>", lambda e: self.stm_sign_card())
        ttk.Button(row_s, text="Подписать", style="Accent.TButton",
                   command=self.stm_sign_card).pack(side="left", padx=(0, 12))
        self.stm_sign_progress = tk.Label(
            row_s, text="Подписали: 0 из 0", bg=BG, fg=HEADER_BG,
            font=("Segoe UI", 10, "bold"))
        self.stm_sign_progress.pack(side="left")
        copy_frm = ttk.LabelFrame(
            win, text=" 3. Копировать выдачу: выделите строку сотрудника-образца, "
                      "выберите ФИО и нажмите «Скопировать» ")
        copy_frm.pack(side="bottom", fill="x", padx=12, pady=(0, 6))
        ttk.Label(copy_frm, text="Кому (ФИО):").pack(side="left", padx=(10, 4))
        self.stm_copy_to = ttk.Combobox(copy_frm, state="readonly")
        self.stm_copy_to["values"] = self.stm_emp_all
        self.stm_copy_to.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ttk.Button(copy_frm, text="Скопировать все его СИЗ",
                   style="Accent.TButton",
                   command=self.stm_copy_rows).pack(side="left", padx=(0, 10))
        frame.pack(fill="both", expand=True, padx=12, pady=6)
        ttk.Button(btns, text="Удалить выбранную строку", style="Danger.TButton",
                   command=self.stm_del_row).pack(side="left")
        self.stm_wo_btn = ttk.Button(
            btns, text="Списать со склада по ведомости",
            style="Accent.TButton", command=self.stm_write_off)
        self.stm_wo_btn.pack(side="left", padx=(8, 0))
        ttk.Button(btns, text="Реестр подписаний (Word)",
                   command=self.stm_registry).pack(side="right", padx=(0, 8))
        ttk.Button(btns, text="Сформировать и открыть для печати",
                   style="Accent.TButton",
                   command=self.generate_statement).pack(side="right")
        win.bind("<Button-1>", lambda e: self._stm_hide_popup())
        win.after(200, lambda: _enable_max_box(win))

    def _stm_attach(self, parent, combo, var, all_values):
        """Список-подсказка прямо в форме под полем: отдельное окно не
        создаётся, фокус остаётся в поле — клавиатура не перехватывается."""
        lb = tk.Listbox(parent, exportselection=False, activestyle="none",
                        highlightthickness=1, borderwidth=1, relief="solid",
                        font=("Segoe UI", 10))
        lb.bind("<Button-1>", lambda e: "break")
        lb.bind("<ButtonRelease-1>", self._stm_pick)
        self.stm_lbs[str(combo)] = lb
        self.stm_lb_owner[str(lb)] = (var, combo)
        var.trace_add(
            "write", lambda *a: self._stm_update_popup(var, combo, all_values))
        combo.bind("<Escape>", lambda e: self._stm_hide_popup())

    def _stm_update_popup(self, var, combo, all_values):
        """Живой поиск: подсказка появляется при вводе, без стрелочки."""
        query = var.get().strip().lower()
        if not query:
            combo["values"] = all_values
            self._stm_hide_popup()
            return
        filtered = [v for v in all_values if query in v.lower()]
        combo["values"] = filtered
        if query in {v.lower() for v in all_values}:
            self._stm_hide_popup()
            return
        self._stm_show_popup(combo, var, filtered)

    def _stm_show_popup(self, combo, var, values):
        lb = self.stm_lbs[str(combo)]
        if not values:
            self._stm_hide_popup()
            return
        lb.delete(0, "end")
        for v in values:
            lb.insert("end", v)
        lb.configure(height=min(len(values), 6))
        lb.pack(fill="x")
        self.stm_active_var = var

    def _stm_hide_popup(self, event=None):
        for lb in self.stm_lbs.values():
            lb.pack_forget()

    def _stm_pick(self, event):
        lb = event.widget
        idx = lb.nearest(event.y)
        if idx < 0:
            return
        value = lb.get(idx)
        var, combo = self.stm_lb_owner[str(lb)]
        self._stm_hide_popup()
        var.set(value)
        combo.focus_set()

    def _stm_match(self, text, objects, name_field):
        """Точное совпадение или единственное частичное — иначе None."""
        t = (text or "").strip().lower()
        if not t:
            return None
        exact = [o for o in objects if o[name_field].strip().lower() == t]
        if exact:
            return exact[0]
        part = [o for o in objects if t in o[name_field].strip().lower()]
        return part[0] if len(part) == 1 else None

    def _stm_match_str(self, text, values):
        """То же для простых строк (подразделения)."""
        t = (text or "").strip().lower()
        if not t:
            return None
        exact = [v for v in values if v.strip().lower() == t]
        if exact:
            return exact[0]
        part = [v for v in values if t in v.strip().lower()]
        return part[0] if len(part) == 1 else None

    def stm_add_dep(self):
        dep = self._stm_match_str(self.stm_dep_var.get(), self.stm_dep_all)
        if dep is None:
            messagebox.showwarning(
                "Учёт СИЗ",
                "Подразделение не найдено (или совпадений несколько). "
                "Начните вводить название и выберите подходящее из списка.")
            return
        if dep in self.stm_deps:
            messagebox.showwarning("Учёт СИЗ",
                                   "Это подразделение уже добавлено.")
            return
        self.stm_deps.append(dep)
        self._stm_deps_refresh()
        self.stm_dep_var.set("")

    def _stm_deps_refresh(self):
        text = "; ".join(self.stm_deps) if self.stm_deps else "—"
        self.stm_deps_label.config(
            text=f"Подразделения в ведомости: {text}")

    def stm_clear_deps(self):
        self.stm_deps = []
        self._stm_deps_refresh()

    def stm_add_row(self):
        emp = self._stm_match(self.stm_emp_var.get(),
                              self.data["employees"], "fio")
        if emp is None:
            messagebox.showwarning(
                "Учёт СИЗ",
                "Сотрудник не найден (или совпадений несколько). Начните "
                "вводить ФИО и выберите подходящее из появившегося списка.")
            return
        item = self._stm_match(self.stm_item_var.get(),
                               self.data["items"], "name")
        if item is None:
            messagebox.showwarning(
                "Учёт СИЗ",
                "СИЗ не найдено (или совпадений несколько). Начните вводить "
                "название и выберите подходящее из появившегося списка.")
            return
        qty_txt = self.stm_qty.get().strip()
        qty = parse_qty(qty_txt) if qty_txt else 1.0
        if qty is None or qty <= 0:
            messagebox.showwarning(
                "Учёт СИЗ",
                "Количество — число больше нуля (можно дробное, до 2 знаков).")
            return
        self.stm_rows.append((emp["id"], item["id"], qty))
        self._stm_redraw()
        self.stm_item_var.set("")
        self.stm_qty.delete(0, "end")
        self.stm_qty.insert(0, "1")

    def _stm_del_saved_refresh(self):
        self.stm_saved_cb.set("")
        self.stm_saved_cb["values"] = [self._stm_saved_label(s)
                                       for s in self.stm_saved]

    def stm_del_saved(self):
        sel = self.stm_saved_cb.current()
        if sel < 0 or sel >= len(self.stm_saved):
            messagebox.showwarning("Учёт СИЗ",
                                   "Выберите ведомость в списке.")
            return
        saved = self.stm_saved[sel]
        n_rows = len(saved.get("rows", []))
        if not messagebox.askyesno(
                "Учёт СИЗ",
                f"Удалить ведомость от {fmt_date(saved.get('date', ''))} "
                f"({n_rows} строк) из программы?\n"
                f"Восстановить её будет нельзя."):
            return
        if saved in self.data.get("statements", []):
            self.data["statements"].remove(saved)
        del self.stm_saved[sel]
        self._stm_del_saved_refresh()
        save_data(self.data)
        messagebox.showinfo("Учёт СИЗ", "Ведомость удалена из программы.")

    def stm_load_saved(self):
        sel = self.stm_saved_cb.current()
        if sel < 0 or sel >= len(self.stm_saved):
            messagebox.showwarning("Учёт СИЗ",
                                   "Выберите прошлую ведомость в списке.")
            return
        saved = self.stm_saved[sel]
        emp_ids = {e["id"] for e in self.data["employees"]}
        item_ids = {i["id"] for i in self.data["items"]}
        self.stm_rows = []
        self.stm_tree.delete(*self.stm_tree.get_children())
        added = 0
        for emp_id, item_id, qty in saved["rows"]:
            if emp_id not in emp_ids or item_id not in item_ids:
                continue
            self.stm_rows.append((emp_id, item_id, qty))
            added += 1
        self._stm_redraw()
        if "title" in saved:
            self.stm_title_var.set(saved["title"] or "Ведомость на выдачу перчаток")
        if saved.get("month"):
            self.stm_month.set(saved["month"])
        if saved.get("year"):
            self.stm_year.set(saved["year"])
        self.stm_made_var.set(saved.get("made_by", "") or "")
        self.stm_checked_var.set(saved.get("checked_by", "") or "")
        self.stm_deps = [d for d in saved.get("deps", []) if d]
        self._stm_deps_refresh()
        messagebox.showinfo(
            "Учёт СИЗ",
            f"Загружена ведомость от {fmt_date(saved['date'])}: строк {added}.\n"
            f"Можно менять (копировать другим сотрудникам, убирать, "
            f"добавлять) и сформировать заново.")

    def stm_del_row(self):
        sel = self.stm_tree.selection()
        if not sel:
            messagebox.showwarning("Учёт СИЗ", "Выберите строку ведомости.")
            return
        idx = self.stm_tree.index(sel[0])
        del self.stm_rows[idx]
        self._stm_redraw()

    def stm_copy_rows(self):
        sel = self.stm_tree.selection()
        if not sel:
            messagebox.showwarning(
                "Учёт СИЗ",
                "Сначала выделите в списке строку сотрудника, чью выдачу "
                "копируем (образец).")
            return
        src_id = self.stm_rows[self.stm_tree.index(sel[0])][0]
        target_name = self.stm_copy_to.get().strip()
        target = next((e for e in self.data["employees"]
                       if e["fio"] == target_name), None)
        if target is None:
            messagebox.showwarning("Учёт СИЗ", "Выберите ФИО, кому скопировать.")
            return
        if target["id"] == src_id:
            messagebox.showwarning("Учёт СИЗ",
                                   "Это тот же сотрудник — выберите другого.")
            return
        src_fio = self.employee_name(src_id)
        added = 0
        for emp_id, item_id, qty in list(self.stm_rows):
            if emp_id != src_id:
                continue
            self.stm_rows.append((target["id"], item_id, qty))
            added += 1
        if added:
            self._stm_redraw()
            messagebox.showinfo("Учёт СИЗ",
                                f"Скопировано {added} поз. с {src_fio} "
                                f"на {target['fio']}.")
        else:
            messagebox.showwarning("Учёт СИЗ",
                                   f"У {src_fio} нет строк СИЗ в ведомости.")

    def stm_write_off(self):
        """Акт списания: списывает с остатков склада количество, выданное
        по ведомости, и создаёт записи выдач (сроки замены). При нехватке
        на складе списание не выполняется."""
        if not self.stm_rows:
            messagebox.showwarning(
                "Учёт СИЗ",
                "Ведомость пуста — сначала добавьте строки: сотрудник + СИЗ.")
            return
        need = {}
        for _emp_id, item_id, qty in self.stm_rows:
            need[item_id] = round(need.get(item_id, 0) + qty, 2)
        shortages = []
        for item_id, qty in need.items():
            item = self.item(item_id)
            avail = self.data["stock"].get(str(item_id), 0)
            if qty > avail + 1e-9:
                shortages.append(
                    f"• {item['name']}: нужно {fmt_qty(qty)}, "
                    f"на складе {fmt_qty(avail)} {item['unit']}")
        if shortages:
            messagebox.showwarning(
                "Учёт СИЗ",
                "На складе не хватает:\n\n" + "\n".join(shortages)
                + "\n\nСписание НЕ выполнено. Оформите приход на вкладке "
                "«Склад» и повторите.")
            return
        today = date.today()
        written = []
        for item_id, qty in need.items():
            item = self.item(item_id)
            key = str(item_id)
            self.data["stock"][key] = round(self.data["stock"][key] - qty, 2)
            written.append(f"• {item['name']}: {fmt_qty(qty)} {item['unit']}")
        emps = {e["id"]: e for e in self.data["employees"]}
        for emp_id, item_id, qty in self.stm_rows:
            item = self.item(item_id)
            emp = emps.get(emp_id)
            if emp is None:
                continue
            period = self.norm_period_for(emp.get("position", ""), item_id) \
                or item["period_months"]
            due = add_months(today, period)
            self.data["issues"].append(
                {"id": next_id(self.data), "employee_id": emp_id,
                 "item_id": item_id, "size": "", "qty": qty,
                 "date": today.isoformat(), "due": due.isoformat(),
                 "returned": False})
        save_data(self.data)
        self.refresh_all()
        self.stm_wo_btn.config(state="disabled")
        messagebox.showinfo(
            "Учёт СИЗ",
            "Списано со склада:\n" + "\n".join(written)
            + "\n\nЗаписи выдач созданы (вкладка «Выдача и возврат»), "
            "сроки замены проставлены. Повторное списание по этой "
            "ведомости заблокировано.")

    def _stm_redraw(self):
        """Перерисовывает строки ведомости с отметками подписания."""
        self.stm_tree.delete(*self.stm_tree.get_children())
        for emp_id, item_id, qty in self.stm_rows:
            self.stm_tree.insert("", "end",
                                 values=(self.employee_name(emp_id),
                                         self.item_name(item_id),
                                         _qty_short(qty),
                                         self.stm_signed.get(emp_id, "")))
        total = len({r[0] for r in self.stm_rows})
        done = len(self.stm_signed)
        self.stm_sign_progress.config(text=f"Подписали: {done} из {total}")

    def _stm_find_by_card(self, card):
        """Сотрудник по номеру пропуска или None."""
        c = (card or "").strip()
        if not c:
            return None
        return next((e for e in self.data["employees"]
                     if (e.get("card") or "").strip() == c), None)

    def stm_sign_card(self):
        """Сотрудник приложил пропуск: помечаем его строки подписанными."""
        card = self.stm_card_var.get().strip()
        self.stm_card_var.set("")
        if not card:
            return
        emp = self._stm_find_by_card(card)
        if emp is None:
            messagebox.showwarning(
                "Учёт СИЗ",
                f"Пропуск №{card} не привязан ни к одному сотруднику.\n"
                f"Привяжите его на вкладке «Сотрудники» — поле "
                f"«№ пропуска (карта СКУД)».")
            return
        if emp["id"] in self.stm_signed:
            messagebox.showinfo(
                "Учёт СИЗ",
                f"{emp['fio']} уже подписал(а) — "
                f"{self.stm_signed[emp['id']]}.")
            return
        rows = [r for r in self.stm_rows if r[0] == emp["id"]]
        if not rows:
            messagebox.showwarning(
                "Учёт СИЗ",
                f"{emp['fio']} нет в этой ведомости — подписывать нечего.")
            return
        self.stm_signed[emp["id"]] = datetime.now().strftime("%d.%m.%Y %H:%M")
        self._stm_redraw()
        total = len({r[0] for r in self.stm_rows})
        done = len(self.stm_signed)
        if done >= total:
            messagebox.showinfo(
                "Учёт СИЗ",
                f"{emp['fio']} — подписано (строк: {len(rows)}).\n"
                f"Все подписали: {done} из {total}. Можно формировать "
                f"реестр подписаний.")
        else:
            messagebox.showinfo(
                "Учёт СИЗ",
                f"{emp['fio']} — подписано (строк: {len(rows)}).\n"
                f"Подписали: {done} из {total} — передайте считыватель "
                f"следующему.")

    def stm_registry(self):
        """Реестр подписания ведомости — отдельный документ Word."""
        if not self.stm_rows:
            messagebox.showwarning(
                "Учёт СИЗ",
                "Ведомость пуста — подписывать нечего.")
            return
        title = self.stm_title_var.get().strip() or "Ведомость на выдачу СИЗ"
        month = self.stm_month.get().strip()
        year = self.stm_year.get().strip()
        period = (f"за {month.lower()} {year} г."
                  if month or year else "")
        deps = "; ".join(self.stm_deps)
        emps = {e["id"]: e for e in self.data["employees"]}
        entries = []
        for eid in sorted({r[0] for r in self.stm_rows if r[0] in emps},
                          key=lambda x: emps[x]["fio"].lower()):
            e = emps[eid]
            entries.append((short_fio(e["fio"]), e.get("tab", ""),
                            e.get("dep", ""),
                            self.stm_signed.get(eid, "не подписан")))
        path = os.path.join(os.path.dirname(DATA_FILE), "reestr_podpisej.docx")
        _write_sign_registry(path, title, period, deps, entries)
        _open_statement_file(path)
        signed = len(self.stm_signed)
        total = len(entries)
        messagebox.showinfo(
            "Учёт СИЗ",
            f"Реестр подписаний готов: подписали {signed} из {total}.\n"
            f"Неподписанные в реестре помечены «не подписан» — распечатайте "
            f"его заново, когда все приложат пропуска.\n"
            f"Если Word не открылся, файл лежит рядом с программой:\n"
            f"{path}")

    def generate_statement(self):
        if not self.stm_rows:
            messagebox.showwarning(
                "Учёт СИЗ",
                "Добавьте хотя бы одну строку: сотрудник + СИЗ.")
            return
        title = self.stm_title_var.get().strip() or "Ведомость на выдачу СИЗ"
        month = self.stm_month.get().strip()
        year = self.stm_year.get().strip()
        period = (f"за {month.lower()} {year} г."
                  if month or year else "")
        made_txt = self.stm_made_var.get().strip()
        made_emp = self._stm_match(made_txt, self.data["employees"], "fio")
        made_by = made_emp["fio"] if made_emp else made_txt
        checked_txt = self.stm_checked_var.get().strip()
        checked_emp = self._stm_match(checked_txt, self.data["employees"], "fio")
        checked_by = checked_emp["fio"] if checked_emp else checked_txt
        deps = "; ".join(self.stm_deps)
        items, rows = statement_matrix(self.data, self.stm_rows)
        path = os.path.join(os.path.dirname(DATA_FILE), "vedomost.docx")
        self.data["statements"].append(
            {"id": next_id(self.data), "date": date.today().isoformat(),
             "rows": [[e, i, q] for e, i, q in self.stm_rows],
             "title": title, "month": month, "year": year,
             "deps": list(self.stm_deps),
             "made_by": made_by, "checked_by": checked_by})
        save_data(self.data)
        _write_statement_docx(path, items, rows, title, period, deps, made_by,
                              checked_by)
        _open_statement_file(path)
        messagebox.showinfo(
            "Учёт СИЗ",
            f"Ведомость готова: сотрудников {len(rows)}, позиций {len(items)}.\n"
            f"Она открылась в Word — проверьте и распечатайте (Ctrl+P).\n"
            f"Ведомость сохранена в программе — её можно загрузить как "
            f"образец при следующей выдаче.\n"
            f"Если Word не открылся, файл лежит рядом с программой:\n"
            f"{path}\n(открывается также в LibreOffice/WordPad)")

    # ---------- импорт из Excel/CSV ----------

    def import_tables(self):
        path = filedialog.askopenfilename(
            title="Выберите файл Excel или CSV",
            filetypes=[("Excel или CSV", "*.xlsx *.xlsm *.csv"),
                       ("Все файлы", "*.*")])
        if not path:
            return
        try:
            tables = _read_tables(path)
        except RuntimeError as e:
            messagebox.showwarning("Учёт СИЗ", str(e))
            return
        except Exception as e:
            messagebox.showerror("Учёт СИЗ", f"Не удалось прочитать файл:\n{e}")
            return
        stats = {"employees": 0, "updated": 0, "items": 0, "norms": 0, "skipped": 0}
        for sheet, rows in tables:
            if len(rows) < 2:
                continue
            headers = rows[0]
            kind = _classify(headers)
            if kind == "employees":
                self._import_employees(headers, rows, stats)
            elif kind == "items":
                self._import_items(headers, rows, stats)
            elif kind == "norms":
                self._import_norms(headers, rows, stats)
            else:
                stats["skipped"] += len(rows) - 1
        save_data(self.data)
        self.refresh_all()
        if not any(stats.values()):
            messagebox.showwarning(
                "Учёт СИЗ",
                "Не удалось распознать таблицы.\n\nОжидаемые заголовки:\n"
                "• Сотрудники: ФИО, Таб. №, Должность, Подразделение\n"
                "• Номенклатура: Наименование, Ед., Количество, Склад\n"
                "• Нормы: Должность, СИЗ, Срок носки\n\n"
                "(в Excel каждый тип — на отдельном листе)")
            return
        messagebox.showinfo(
            "Учёт СИЗ",
            f"Импорт завершён:\n"
            f"• сотрудников добавлено: {stats['employees']}\n"
            f"• сотрудников обновлено: {stats['updated']}\n"
            f"• СИЗ добавлено: {stats['items']}\n"
            f"• норм добавлено: {stats['norms']}\n"
            f"• пропущено (дубли/нераспознано): {stats['skipped']}")

    def _import_employees(self, headers, rows, stats):
        """Синхронизация: совпадение по ФИО — данные обновляются из файла,
        сотрудники, которых нет в файле, остаются без изменений."""
        fio_i = _col(headers, "фио", "ф.и.о", "сотрудник")
        tab_i = _col(headers, "таб")
        pos_i = _col(headers, "должност")
        dep_i = _col(headers, "подраздел", "отдел", "цех", "служб")
        card_i = _col(headers, "пропуск", "карт", "карта")
        by_fio = {e["fio"].strip().lower(): e for e in self.data["employees"]}
        seen = set()
        for row in rows[1:]:
            fio = _cell(row, fio_i)
            if not fio:
                continue
            tabn = _cell(row, tab_i)
            pos = _cell(row, pos_i)
            dep = _cell(row, dep_i)
            card = _cell(row, card_i)
            key = fio.strip().lower()
            if key in seen:
                stats["skipped"] += 1
                continue
            seen.add(key)
            emp = by_fio.get(key)
            if emp is not None:
                changed = False
                for field, value in (("tab", tabn), ("position", pos),
                                     ("dep", dep), ("card", card)):
                    if value and value != (emp.get(field) or ""):
                        emp[field] = value
                        changed = True
                if changed:
                    stats["updated"] += 1
                else:
                    stats["skipped"] += 1
                continue
            emp = {"id": next_id(self.data), "fio": fio, "tab": tabn,
                   "position": pos, "dep": dep, "card": card}
            self.data["employees"].append(emp)
            by_fio[key] = emp
            stats["employees"] += 1

    def _import_items(self, headers, rows, stats):
        name_i = _col(headers, "наименован", "сиз", "средство")
        sizes_i = _col(headers, "размер", "рост")
        unit_i = _col(headers, "ед", "единиц")
        period_i = _col(headers, "срок")
        wh_i = _col(headers, "склад")
        qty_i = _col(headers, "количеств", "остаток")
        known = {i["name"].strip().lower() for i in self.data["items"]}
        for row in rows[1:]:
            name = _cell(row, name_i)
            if not name:
                continue
            if name.lower() in known:
                stats["skipped"] += 1
                continue
            known.add(name.lower())
            period = _cell(row, period_i).replace(",", ".").split(".")[0]
            item = {"id": next_id(self.data), "name": name,
                    "sizes": _cell(row, sizes_i),
                    "unit": _cell(row, unit_i) or "шт",
                    "wh": _cell(row, wh_i),
                    "period_months": int(period) if period.isdigit() and int(period) > 0 else 12}
            self.data["items"].append(item)
            qty = parse_qty(_cell(row, qty_i))
            if qty is not None and qty > 0:
                self.data["stock"][str(item["id"])] = qty
            stats["items"] += 1

    def _import_norms(self, headers, rows, stats):
        pos_i = _col(headers, "должност")
        name_i = _col(headers, "наименован", "сиз", "средство")
        period_i = _col(headers, "срок")
        known = {(n.get("position", "").strip().lower(), n["item_id"])
                 for n in self.data["norms"]}
        for row in rows[1:]:
            pos = _cell(row, pos_i)
            name = _cell(row, name_i)
            if not pos or not name:
                continue
            item = next((i for i in self.data["items"]
                         if i["name"].strip().lower() == name.lower()), None)
            if item is None:
                period = _cell(row, period_i).replace(",", ".").split(".")[0]
                item = {"id": next_id(self.data), "name": name, "sizes": "",
                        "unit": "шт",
                        "period_months": int(period) if period.isdigit() and int(period) > 0 else 12}
                self.data["items"].append(item)
            if (pos.lower(), item["id"]) in known:
                stats["skipped"] += 1
                continue
            known.add((pos.lower(), item["id"]))
            period = _cell(row, period_i).replace(",", ".").split(".")[0]
            self.data["norms"].append({
                "id": next_id(self.data), "position": pos, "item_id": item["id"],
                "period_months": int(period) if period.isdigit() and int(period) > 0 else None})
            stats["norms"] += 1


if __name__ == "__main__":
    app = App()
    app.mainloop()
