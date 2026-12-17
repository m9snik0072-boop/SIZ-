#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Автоматизация учёта СИЗ — консольная программа.

Ведёт учёт: сотрудники, номенклатура СИЗ, склад (приход/остатки),
выдача СИЗ со сроками носки и отчёты о необходимости замены.

Данные хранятся в файле siz_data.json рядом с программой.
Требуется только Python 3.8+ (стандартная библиотека).

Запуск:  python3 main.py
"""

import json
import os
import sys
from datetime import date, timedelta

if getattr(sys, "frozen", False):
    DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(sys.executable)),
                             "siz_data.json")
else:
    DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "siz_data.json")


def add_months(d: date, months: int) -> date:
    """Дата + N месяцев (день 29..31 корректно сжимается)."""
    year = d.year + (d.month - 1 + months) // 12
    month = (d.month - 1 + months) % 12 + 1
    day = min(d.day, [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)
                      else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1])
    return date(year, month, day)


def parse_date(s: str, default=None):
    s = s.strip()
    if not s and default is not None:
        return default
    try:
        return date.fromisoformat(s)
    except ValueError:
        return None


def load_data() -> dict:
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError) as e:
            print(f"Не удалось прочитать файл данных: {e}")
            print("Будет создан новый файл. Резервная копия старого: siz_data.json.bak")
            try:
                os.replace(DATA_FILE, DATA_FILE + ".bak")
            except OSError:
                pass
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


def input_int(prompt: str, min_value: int = 0) -> int:
    while True:
        s = input(prompt).strip()
        if s.isdigit() and int(s) >= min_value:
            return int(s)
        print(f"Введите целое число не меньше {min_value}.")


def input_date(prompt: str) -> date:
    today = date.today()
    while True:
        d = parse_date(input(f"{prompt} [{today.isoformat()}]: "), today)
        if d is not None:
            return d
        print("Формат даты: ГГГГ-ММ-ДД, например 2025-06-15.")


# ----------------------------- сотрудники -----------------------------

def find_employee(data: dict, emp_id: int):
    return next((e for e in data["employees"] if e["id"] == emp_id), None)


def employees_menu(data: dict) -> None:
    while True:
        print("\n--- Сотрудники ---")
        print("1. Добавить  2. Список  3. Удалить  0. Назад")
        choice = input("> ").strip()
        if choice == "1":
            fio = input("ФИО: ").strip()
            if not fio:
                print("ФИО не может быть пустым.")
                continue
            position = input("Должность: ").strip()
            emp = {"id": next_id(data), "fio": fio, "position": position}
            data["employees"].append(emp)
            save_data(data)
            print(f"Добавлен сотрудник №{emp['id']}: {fio}")
        elif choice == "2":
            if not data["employees"]:
                print("Сотрудников нет.")
            for e in data["employees"]:
                pos = f", {e['position']}" if e.get("position") else ""
                print(f"  №{e['id']:>4}  {e['fio']}{pos}")
        elif choice == "3":
            emp_id = input_int("Номер сотрудника для удаления: ", 1)
            emp = find_employee(data, emp_id)
            if not emp:
                print("Сотрудник не найден.")
                continue
            has_issues = any(i["employee_id"] == emp_id and not i.get("returned")
                             for i in data["issues"])
            if has_issues:
                print("Нельзя удалить: за сотрудником числится невозвращённое СИЗ.")
                continue
            data["employees"].remove(emp)
            save_data(data)
            print("Удалён:", emp["fio"])
        elif choice == "0":
            return


# ----------------------------- номенклатура -----------------------------

def find_item(data: dict, item_id: int):
    return next((i for i in data["items"] if i["id"] == item_id), None)


def items_menu(data: dict) -> None:
    while True:
        print("\n--- Номенклатура СИЗ ---")
        print("1. Добавить  2. Список  3. Удалить  0. Назад")
        choice = input("> ").strip()
        if choice == "1":
            name = input("Наименование (например, Каска защитная): ").strip()
            if not name:
                print("Наименование не может быть пустым.")
                continue
            unit = input("Единица измерения [шт]: ").strip() or "шт"
            period = input_int("Срок носки, месяцев: ", 1)
            item = {"id": next_id(data), "name": name,
                    "unit": unit, "period_months": period}
            data["items"].append(item)
            save_data(data)
            print(f"Добавлено СИЗ №{item['id']}: {name}, срок носки {period} мес.")
        elif choice == "2":
            if not data["items"]:
                print("Номенклатура пуста.")
            for i in data["items"]:
                qty = data["stock"].get(str(i["id"]), 0)
                print(f"  №{i['id']:>4}  {i['name']} ({i['unit']}), "
                      f"срок носки {i['period_months']} мес., на складе: {qty} {i['unit']}")
        elif choice == "3":
            item_id = input_int("Номер СИЗ для удаления: ", 1)
            item = find_item(data, item_id)
            if not item:
                print("СИЗ не найдено.")
                continue
            if data["stock"].get(str(item_id), 0) > 0 or any(
                    i["item_id"] == item_id and not i.get("returned")
                    for i in data["issues"]):
                print("Нельзя удалить: есть остаток на складе или невозвращённые выдачи.")
                continue
            data["items"].remove(item)
            data["stock"].pop(str(item_id), None)
            save_data(data)
            print("Удалено:", item["name"])
        elif choice == "0":
            return


# -------------------------------- склад --------------------------------

def receipts_menu(data: dict) -> None:
    print("\n--- Приход на склад ---")
    item_id = input_int("Номер СИЗ: ", 1)
    item = find_item(data, item_id)
    if not item:
        print("СИЗ не найдено. Сначала добавьте его в номенклатуре.")
        return
    qty = input_int(f"Количество ({item['unit']}): ", 1)
    when = input_date("Дата поступления")
    key = str(item_id)
    data["stock"][key] = data["stock"].get(key, 0) + qty
    data["receipts"].append({"id": next_id(data), "item_id": item_id,
                             "qty": qty, "date": when.isoformat()})
    save_data(data)
    print(f"Оприходовано {qty} {item['unit']} «{item['name']}». "
          f"Остаток: {data['stock'][key]}.")


def stock_report(data: dict) -> None:
    print("\n--- Остатки на складе ---")
    if not data["items"]:
        print("Номенклатура пуста.")
        return
    for i in data["items"]:
        qty = data["stock"].get(str(i["id"]), 0)
        mark = "" if qty > 0 else "  <-- нет в наличии"
        print(f"  {i['name']}: {qty} {i['unit']}{mark}")


# -------------------------------- выдача --------------------------------

def issue_siz(data: dict) -> None:
    print("\n--- Выдача СИЗ ---")
    if not data["employees"]:
        print("Сначала добавьте сотрудников.")
        return
    if not data["items"]:
        print("Сначала добавьте СИЗ в номенклатуру.")
        return
    emp_id = input_int("Номер сотрудника: ", 1)
    emp = find_employee(data, emp_id)
    if not emp:
        print("Сотрудник не найден.")
        return
    item_id = input_int("Номер СИЗ: ", 1)
    item = find_item(data, item_id)
    if not item:
        print("СИЗ не найдено.")
        return
    qty = input_int(f"Количество ({item['unit']}): ", 1)
    key = str(item_id)
    available = data["stock"].get(key, 0)
    if qty > available:
        print(f"Недостаточно на складе: {available} {item['unit']}. "
              f"Оформите приход.")
        return
    when = input_date("Дата выдачи")
    due = add_months(when, item["period_months"])
    data["stock"][key] = available - qty
    data["issues"].append({"id": next_id(data), "employee_id": emp_id,
                           "item_id": item_id, "qty": qty,
                           "date": when.isoformat(), "due": due.isoformat(),
                           "returned": False})
    save_data(data)
    print(f"Выдано {emp['fio']}: {item['name']} x{qty} от {when.isoformat()}. "
          f"Следующая выдача (замена) не позднее {due.isoformat()}.")


def return_siz(data: dict) -> None:
    print("\n--- Возврат СИЗ ---")
    open_issues = [i for i in data["issues"] if not i.get("returned")]
    if not open_issues:
        print("Невозвращённых выдач нет.")
        return
    for i in open_issues:
        emp = find_employee(data, i["employee_id"])
        item = find_item(data, i["item_id"])
        emp_fio = emp["fio"] if emp else f"№{i['employee_id']}"
        item_name = item["name"] if item else f"№{i['item_id']}"
        print(f"  №{i['id']:>4}  {emp_fio}: {item_name} x{i['qty']} "
              f"от {i['date']}")
    issue_id = input_int("Номер выдачи для возврата (0 — отмена): ")
    rec = next((i for i in open_issues if i["id"] == issue_id), None)
    if not rec:
        print("Отменено: выдача не найдена.")
        return
    key = str(rec["item_id"])
    data["stock"][key] = data["stock"].get(key, 0) + rec["qty"]
    rec["returned"] = True
    rec["return_date"] = date.today().isoformat()
    save_data(data)
    print("Возврат оформлен, СИЗ возвращено на склад.")


# -------------------------------- отчёты --------------------------------

def replacement_report(data: dict) -> None:
    """Кто и когда обязан получить СИЗ повторно."""
    print("\n--- Замена СИЗ (сроки носки) ---")
    today = date.today()
    soon = today + timedelta(days=30)
    rows = []
    for i in data["issues"]:
        if i.get("returned"):
            continue
        due = parse_date(i.get("due", ""))
        emp = find_employee(data, i["employee_id"])
        item = find_item(data, i["item_id"])
        if not due:
            continue
        emp_fio = emp["fio"] if emp else f"№{i['employee_id']}"
        item_name = item["name"] if item else f"№{i['item_id']}"
        if due < today:
            status = f"ПРОСРОЧЕНО с {due.isoformat()}"
        elif due <= soon:
            status = f"заменить до {due.isoformat()}"
        else:
            status = f"срок {due.isoformat()}"
        rows.append((due, emp_fio, item_name, i["qty"], status))
    if not rows:
        print("Активных выдач нет.")
        return
    for due, emp_fio, item_name, qty, status in sorted(rows):
        print(f"  {status:<32} {emp_fio}: {item_name} x{qty}")


def employee_report(data: dict) -> None:
    print("\n--- Ведомость по сотруднику ---")
    emp_id = input_int("Номер сотрудника: ", 1)
    emp = find_employee(data, emp_id)
    if not emp:
        print("Сотрудник не найден.")
        return
    rows = [i for i in data["issues"] if i["employee_id"] == emp_id]
    print(f"Сотрудник: {emp['fio']}"
          + (f", {emp['position']}" if emp.get("position") else ""))
    if not rows:
        print("  Выдач не было.")
        return
    for i in sorted(rows, key=lambda x: x["date"]):
        item = find_item(data, i["item_id"])
        item_name = item["name"] if item else f"№{i['item_id']}"
        state = "возвращено " + i.get("return_date", "") if i.get("returned") \
            else "на руках"
        print(f"  {i['date']}  {item_name} x{i['qty']}  "
              f"(замена до {i.get('due', '?')}) — {state}")


def reports_menu(data: dict) -> None:
    while True:
        print("\n--- Отчёты ---")
        print("1. Остатки на складе  2. Замена СИЗ  3. Ведомость по сотруднику  0. Назад")
        choice = input("> ").strip()
        if choice == "1":
            stock_report(data)
        elif choice == "2":
            replacement_report(data)
        elif choice == "3":
            employee_report(data)
        elif choice == "0":
            return


# --------------------------------- меню ---------------------------------

MENU = """
================ Учёт СИЗ ================
1. Сотрудники
2. Номенклатура СИЗ
3. Склад: приход и остатки
4. Выдача СИЗ
5. Возврат СИЗ
6. Отчёты
0. Выход
"""


def main() -> None:
    data = load_data()
    print("Автоматизация учёта СИЗ. Данные:", DATA_FILE)
    while True:
        print(MENU)
        choice = input("Выберите пункт: ").strip()
        if choice == "1":
            employees_menu(data)
        elif choice == "2":
            items_menu(data)
        elif choice == "3":
            print("\n--- Склад ---")
            print("1. Оформить приход  2. Остатки  0. Назад")
            sub = input("> ").strip()
            if sub == "1":
                receipts_menu(data)
            elif sub == "2":
                stock_report(data)
        elif choice == "4":
            issue_siz(data)
        elif choice == "5":
            return_siz(data)
        elif choice == "6":
            reports_menu(data)
        elif choice == "0":
            save_data(data)
            print("Данные сохранены. До встречи!")
            return


if __name__ == "__main__":
    try:
        main()
    except (KeyboardInterrupt, EOFError):
        print("\nПрервано. Данные сохранены.")
        sys.exit(0)
