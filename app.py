#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
График дежурств.
Составляет график на календарный месяц с максимальной равномерностью
(в целом и по категориям: четверги, пятницы, субботы, воскресенья, будни)
и экспортирует результат в Excel.
Проект: ~/PycharmProjects/Guard_duty
"""

import calendar
import datetime
import json
import os
import random
import sys

import tkinter as tk

# Windows: DPI-aware, чтобы размеры окна и экрана совпадали при масштабе 125-150%
import ctypes
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
from tkinter import ttk, messagebox, filedialog

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
except ImportError:
    Workbook = None

MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
          "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
WEEKDAYS_FULL = ["понедельник", "вторник", "среда", "четверг",
                 "пятница", "суббота", "воскресенье"]
CAT_LABELS = ["Чт", "Пт", "Сб", "Вс", "Будни"]
CAT_FULL = ["Четверги", "Пятницы", "Субботы", "Воскресенья", "Будни (Пн-Ср)"]


# Категория дня: 0=Чт, 1=Пт, 2=Сб, 3=Вс, 4=будни (Пн, Вт, Ср)
def cat_of_weekday(wd):
    return {3: 0, 4: 1, 5: 2, 6: 3}.get(wd, 4)


def app_dir():
    if getattr(sys, "frozen", False):          # запущено из собранного файла
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


CONFIG_PATH = os.path.join(app_dir(), "duty_data.json")


# ---------------------------------------------------------------- алгоритм --
def build_schedule(employees, year, month, absences=None):
    """Распределяет все дни месяца по сотрудникам с максимальной равномерностью.
    employees: список {"name": str, "counts": [чт, пт, сб, вс, будни]}
    Возвращает список (дата, имя).
    """
    n = len(employees)
    if n == 0:
        return []
    ndays = calendar.monthrange(year, month)[1]
    days = [datetime.date(year, month, d) for d in range(1, ndays + 1)]

    per_cat_days = [0] * 5
    for d in days:
        per_cat_days[cat_of_weekday(d.weekday())] += 1

    total_existing = sum(sum(e["counts"]) for e in employees)
    target_total = (total_existing + ndays) / n
    cat_existing = [sum(e["counts"][c] for e in employees) for c in range(5)]
    target_cat = [(cat_existing[c] + per_cat_days[c]) / n for c in range(5)]

    cat = {e["name"]: list(e["counts"]) for e in employees}
    total = {e["name"]: sum(e["counts"]) for e in employees}

    def is_absent(name, d):
        for a in absences:
            if a["name"] == name and a["start"] <= d.isoformat() <= a["end"]:
                return True
        return False

    schedule = []
    prev = None
    for d in days:
        c = cat_of_weekday(d.weekday())
        candidates = [e for e in employees
                      if not is_absent(e["name"], d) and e["name"] != prev]
        if not candidates:
            available = [e for e in employees if not is_absent(e["name"], d)]
            if not available:
                # все отсутствуют - день остаётся пустым
                schedule.append((d, ""))
                prev = None
                continue
            # вчерашний дежурный - единственный доступный: правило нарушить придётся
            candidates = available
        best, best_cost = None, None
        for e in candidates:
            name = e["name"]
            # чем меньше накоплено относительно целевого уровня - тем выше приоритет
            cost = (total[name] + 1) / (target_total + 1e-9)
            cost += (cat[name][c] + 1) / (target_cat[c] + 1e-9)
            cost += random.random() * 1e-6   # снимает ничьи, результат живой
            if best_cost is None or cost < best_cost:
                best, best_cost = name, cost
        cat[best][c] += 1
        total[best] += 1
        schedule.append((d, best))
        prev = best
    return schedule


# ------------------------------------------------------------------ экспорт --
WD_ABBR = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]


WD_ABBR = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]


WD_ABBR = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]


WD_ABBR = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
COUNT_HEADERS = ["Четверг", "Пятница", "Суббота", "Воскресение", "Будни"]


def export_excel(path, year, month, schedule, employees, final):
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    thin = Side(style="thin", color="A6A6A6")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9E2F3")
    weekend_fill = PatternFill("solid", fgColor="FFF2CC")
    weekend_head = PatternFill("solid", fgColor="FFD966")
    count_fill = PatternFill("solid", fgColor="E2EFDA")
    bold = Font(bold=True)
    small = Font(size=8)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_al = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ndays = calendar.monthrange(year, month)[1]

    # день -> список дежурных
    duty_by_day = {}
    for d, name in schedule:
        duty_by_day.setdefault(d.day, []).append(name)

    # Подсчёт дежурств сотрудника по категориям месяца (Чт/Пт/Сб/Вс/будни)
    cat_counts = {e["name"]: [0] * 5 for e in employees}
    for d, name in schedule:
        wd = calendar.weekday(year, month, d.day)
        cat_counts[name][cat_of_weekday(wd)] += 1

    ws = wb.active
    ws.title = "График"
    last_col = ndays + 6   # дни месяца + 5 итоговых колонок

    # Заголовок над всей таблицей
    title = ws.cell(row=1, column=1,
                    value="График дежурств - {} {}".format(MONTHS[month - 1], year))
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    title.font = Font(bold=True, size=13)
    title.alignment = Alignment(horizontal="center", vertical="center")

    # Строка 2: числа месяца + шапки итоговых колонок
    name_head = ws.cell(row=2, column=1, value="ФИО")
    name_head.font = bold
    name_head.fill = header_fill
    name_head.border = border
    name_head.alignment = center
    for d in range(1, ndays + 1):
        wd = calendar.weekday(year, month, d)
        head = ws.cell(row=2, column=d + 1, value=d)
        head.font = bold
        head.border = border
        head.alignment = center
        head.fill = weekend_head if wd >= 5 else header_fill
        ws.column_dimensions[get_column_letter(d + 1)].width = 5.5
    for i, text in enumerate(COUNT_HEADERS):
        col = ndays + 2 + i
        head = ws.cell(row=2, column=col, value=text)
        head.font = bold
        head.fill = count_fill
        head.border = border
        head.alignment = center
        ws.column_dimensions[get_column_letter(col)].width = 11

    # Строка 3: дни недели (под итоговыми колонками - пусто, но в рамках)
    for d in range(1, ndays + 1):
        wd = calendar.weekday(year, month, d)
        cell = ws.cell(row=3, column=d + 1, value=WD_ABBR[wd])
        cell.border = border
        cell.alignment = center
        cell.font = small
        if wd >= 5:
            cell.fill = weekend_fill
    for i in range(len(COUNT_HEADERS)):
        cell = ws.cell(row=3, column=ndays + 2 + i)
        cell.border = border
        cell.fill = count_fill

    # Строки сотрудников: "Х" в дежурном дне, справа - подсчёт по категориям
    for r, e in enumerate(employees, 4):
        cell = ws.cell(row=r, column=1, value=e["name"])
        cell.border = border
        cell.alignment = left_al
        for d in range(1, ndays + 1):
            wd = calendar.weekday(year, month, d)
            cell = ws.cell(row=r, column=d + 1)
            cell.border = border
            cell.alignment = center
            cell.font = small
            if wd >= 5:
                cell.fill = weekend_fill
            cell.value = "Х" if e["name"] in duty_by_day.get(d, []) else None
        for i in range(5):
            cell = ws.cell(row=r, column=ndays + 2 + i,
                           value=cat_counts[e["name"]][i])
            cell.border = border
            cell.alignment = center
            cell.fill = count_fill
        ws.row_dimensions[r].height = 45

    ws.column_dimensions["A"].width = 28
    ws.freeze_panes = "B4"

    # Лист 2: сводка по сотрудникам
    ws2 = wb.create_sheet("Сводка")
    headers = ["ФИО"] + CAT_FULL + ["Всего"]
    for col, text in enumerate(headers, 1):
        cell = ws2.cell(row=1, column=col, value=text)
        cell.font, cell.fill, cell.border, cell.alignment = bold, header_fill, border, center
    for r, e in enumerate(employees, 2):
        row = [e["name"]] + final.get(e["name"], e["counts"][:])
        row.append(sum(final.get(e["name"], e["counts"])))
        for col, value in enumerate(row, 1):
            cell = ws2.cell(row=r, column=col, value=value)
            cell.border = border
            if col > 1:
                cell.alignment = center
    for col, width in zip("ABCDEFG", (30, 11, 11, 11, 14, 14, 10)):
        ws2.column_dimensions[col].width = width
    wb.save(path)

# ---------------------------------------------------------------------- GUI --
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("График дежурств")
        self.employees = []      # [{"name": str, "counts": [5 int]}]
        self.schedule = None
        self.final_counts = {}
        self.absences = []
        self._build_ui()
        self._load_config()
        self._fit_window()

    def _fit_window(self):
        """Подгоняет окно под фактический размер содержимого (не больше экрана)."""
        self.update_idletasks()
        w = min(self.winfo_reqwidth() + 4, self.winfo_screenwidth() - 40)
        h = min(self.winfo_reqheight() + 4, self.winfo_screenheight() - 80)
        self.geometry("{}x{}+{}+{}".format(
            w, h,
            max(0, (self.winfo_screenwidth() - w) // 2),
            max(0, (self.winfo_screenheight() - h) // 2)))
        self.minsize(w, h)

    # --- интерфейс ---
    def _build_ui(self):
        style = ttk.Style()
        style.configure("Treeview", rowheight=30, font=("DejaVu Sans", 11))
        style.configure("Treeview.Heading", font=("DejaVu Sans", 11, "bold"))
        # кнопки пакуются первыми со стороны низа, чтобы pack не обрезал их при нехватке места
        bottom = ttk.Frame(self, padding=6)
        bottom.pack(side="bottom", fill="x")
        ttk.Button(bottom, text="Составить график", command=self._build).pack(side="left")
        ttk.Button(bottom, text="Экспорт в Excel", command=self._export).pack(side="left", padx=8)
        top = ttk.Frame(self, padding=6)
        top.pack(fill="x")
        ttk.Label(top, text="Месяц:").pack(side="left")
        self.month_box = ttk.Combobox(top, values=MONTHS, state="readonly", width=10)
        self.month_box.current(datetime.date.today().month - 1)
        self.month_box.pack(side="left", padx=(4, 12))
        ttk.Label(top, text="Год:").pack(side="left")
        self.year_spin = tk.Spinbox(top, from_=2020, to=2100, width=6)
        self.year_spin.delete(0, "end"); self.year_spin.insert(0, str(datetime.date.today().year))
        self.year_spin.pack(side="left", padx=(4, 0))

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, padx=6, pady=6)

        # левая часть: сотрудники
        left = ttk.LabelFrame(body, text="Сотрудники и уже отработанные дежурства", padding=6)
        left.pack(side="left", fill="both", expand=True)

        self.emp_tree = ttk.Treeview(left, columns=("name",) + tuple(CAT_LABELS),
                                     show="headings", height=10)
        self.emp_tree.heading("name", text="ФИО")
        for c in CAT_LABELS:
            self.emp_tree.heading(c, text=c)
            self.emp_tree.column(c, width=55, anchor="center", stretch=False)
        self.emp_tree.column("name", width=190)
        self.emp_tree.pack(fill="both", expand=True)
        self.emp_tree.bind("<<TreeviewSelect>>", self._on_select_employee)

        form = ttk.Frame(left)
        form.pack(fill="x", pady=(8, 0))
        ttk.Label(form, text="ФИО:").grid(row=0, column=0, sticky="w")
        self.name_entry = ttk.Entry(form, width=24)
        self.name_entry.grid(row=1, column=0, sticky="we", padx=(0, 8))
        self.cat_entries = []
        for i, label in enumerate(CAT_LABELS):
            ttk.Label(form, text=label).grid(row=0, column=i + 1)
            ent = ttk.Entry(form, width=6, justify="center")
            ent.insert(0, "0")
            ent.grid(row=1, column=i + 1, padx=2)
            self.cat_entries.append(ent)
        form.columnconfigure(0, weight=1)

        btns = ttk.Frame(left)
        btns.pack(fill="x", pady=(8, 0))
        ttk.Button(btns, text="Добавить / Обновить", command=self._add_or_update).pack(side="left", padx=2)
        ttk.Button(btns, text="Удалить выбранных", command=self._delete_selected).pack(side="left", padx=2)

        # блок учёта отсутствий (отпуск, болезнь и т.п.)
        absf = ttk.LabelFrame(left, text="Отсутствия (отпуск, болезнь и т.п.)", padding=6)
        absf.pack(fill="x", pady=(8, 0))
        ttk.Label(absf, text="Сотрудник:").grid(row=0, column=0, sticky="w")
        self.abs_person = ttk.Combobox(absf, state="readonly", width=20)
        self.abs_person.grid(row=0, column=1, sticky="we", padx=4)
        ttk.Label(absf, text="Причина:").grid(row=0, column=2, sticky="w")
        self.abs_reason = ttk.Combobox(absf, values=("Отпуск", "Болен", "Командировка", "Другое"), width=12)
        self.abs_reason.grid(row=0, column=3, sticky="we", padx=4)
        ttk.Label(absf, text="С:").grid(row=1, column=0, sticky="w")
        self.abs_start = ttk.Entry(absf, width=10, justify="center")
        self.abs_start.grid(row=1, column=1, sticky="w", padx=4)
        ttk.Label(absf, text="По:").grid(row=1, column=2, sticky="w")
        self.abs_end = ttk.Entry(absf, width=10, justify="center")
        self.abs_end.grid(row=1, column=3, sticky="w", padx=4)
        self.abs_start.insert(0, datetime.date.today().strftime("%d.%m.%Y"))
        self.abs_end.insert(0, datetime.date.today().strftime("%d.%m.%Y"))
        ttk.Button(absf, text="Добавить отсутствие", command=self._add_absence).grid(row=1, column=4, padx=4)
        absf.columnconfigure(1, weight=1)
        self.abs_tree = ttk.Treeview(absf, columns=("name", "reason", "start", "end"),
                                     show="headings", height=4)
        for col, text, w in (("name", "ФИО", 150), ("reason", "Причина", 95),
                             ("start", "С", 80), ("end", "По", 80)):
            self.abs_tree.heading(col, text=text)
            self.abs_tree.column(col, width=w, anchor="w" if col in ("name", "reason") else "center")
        self.abs_tree.grid(row=2, column=0, columnspan=5, sticky="we", pady=(6, 0))
        ttk.Button(absf, text="Удалить выбранное", command=self._delete_absence).grid(
            row=3, column=0, columnspan=5, sticky="w", pady=(4, 0))

        # правая часть: результат
        right = ttk.LabelFrame(body, text="График", padding=6)
        right.pack(side="left", fill="both", expand=True, padx=(8, 0))

        self.sched_tree = ttk.Treeview(right, columns=("date", "wd", "name"),
                                       show="headings", height=11)
        for col, text, w in (("date", "Дата", 90), ("wd", "День", 100), ("name", "Дежурный", 160)):
            self.sched_tree.heading(col, text=text)
            self.sched_tree.column(col, width=w, anchor="center" if col != "name" else "w")
        self.sched_tree.pack(fill="both", expand=True)

        self.stats_tree = ttk.Treeview(right, columns=("name",) + tuple(CAT_LABELS) + ("total",),
                                       show="headings", height=4)
        for col, text in (("name", "Итог: ФИО"),) + tuple((c, c) for c in CAT_LABELS) + (("total", "Всего"),):
            self.stats_tree.heading(col, text=text)
            self.stats_tree.column(col, width=60 if col != "name" else 160,
                                   anchor="center" if col != "name" else "w")
        self.stats_tree.pack(fill="x", pady=(8, 0))


    # --- данные сотрудников ---
    def _on_select_employee(self, _event=None):
        sel = self.emp_tree.selection()
        if not sel:
            return
        values = self.emp_tree.item(sel[0])["values"]
        self.name_entry.delete(0, "end"); self.name_entry.insert(0, values[0])
        for i, ent in enumerate(self.cat_entries):
            ent.delete(0, "end"); ent.insert(0, str(values[i + 1]))

    def _read_form(self):
        name = self.name_entry.get().strip()
        if not name:
            messagebox.showwarning("Внимание", "Введите ФИО сотрудника.")
            return None
        counts = []
        for ent in self.cat_entries:
            try:
                v = int(ent.get().strip() or "0")
            except ValueError:
                messagebox.showwarning("Внимание", "Счётчики дежурств должны быть целыми числами.")
                return None
            if v < 0:
                messagebox.showwarning("Внимание", "Счётчики не могут быть отрицательными.")
                return None
            counts.append(v)
        return {"name": name, "counts": counts}

    def _add_or_update(self):
        data = self._read_form()
        if not data:
            return
        # Обновляем только если сотрудник с таким ФИО уже есть в таблице,
        # во всех остальных случаях добавляем новую строку.
        existing = None
        for item in self.emp_tree.get_children():
            if str(self.emp_tree.item(item)["values"][0]).lower() == data["name"].lower():
                existing = item
                break
        if existing is not None:
            self.emp_tree.item(existing, values=(data["name"], *data["counts"]))
        else:
            self.emp_tree.selection_remove(*self.emp_tree.selection())
            self.emp_tree.insert("", "end", values=(data["name"], *data["counts"]))
            # при добавлении нового сотрудника очищаем строку ввода
            self.name_entry.delete(0, "end")
        self._sync_from_tree()
        self._save_config()

    def _delete_selected(self):
        for item in self.emp_tree.selection():
            self.emp_tree.delete(item)
        self._sync_from_tree()
        self._save_config()

    def _sync_from_tree(self):
        self.employees = []
        for item in self.emp_tree.get_children():
            v = self.emp_tree.item(item)["values"]
            self.employees.append({"name": str(v[0]),
                                   "counts": [int(x) for x in v[1:6]]})
        self._refresh_absence_names()

    # --- график ---
    def _get_month(self):
        return MONTHS.index(self.month_box.get()) + 1, int(self.year_spin.get())

    def _build(self):
        self._sync_from_tree()
        if len(self.employees) < 1:
            messagebox.showwarning("Внимание", "Добавьте хотя бы одного сотрудника.")
            return
        month, year = self._get_month()
        self.schedule = build_schedule(self.employees, year, month, self.absences)
        self.sched_tree.delete(*self.sched_tree.get_children())
        for d, name in self.schedule:
            self.sched_tree.insert("", "end",
                                   values=(d.strftime("%d.%m"), WEEKDAYS_FULL[d.weekday()], name or "—"))
        empty_days = [d for d, name in self.schedule if not name]
        if empty_days:
            messagebox.showwarning(
                "Внимание",
                "Нет доступных сотрудников на даты:\n" +
                ", ".join(d.strftime("%d.%m") for d in empty_days))
        self.final_counts = {e["name"]: list(e["counts"]) for e in self.employees}
        for d, name in self.schedule:
            if not name:
                continue
            c = cat_of_weekday(d.weekday())
            self.final_counts[name][c] += 1
        self.stats_tree.delete(*self.stats_tree.get_children())
        for name, counts in self.final_counts.items():
            self.stats_tree.insert("", "end", values=(name, *counts, sum(counts)))
        self._save_config()

    def _export(self):
        if not self.schedule:
            messagebox.showwarning("Внимание", "Сначала составьте график.")
            return
        if Workbook is None:
            messagebox.showerror("Ошибка", "Не установлена библиотека openpyxl.")
            return
        month, year = self._get_month()
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile="График_{}_{}.xlsx".format(MONTHS[month - 1], year),
            filetypes=[("Книга Excel", "*.xlsx")])
        if not path:
            return
        try:
            export_excel(path, year, month, self.schedule, self.employees, self.final_counts)
        except PermissionError:
            messagebox.showerror("Ошибка", "Файл открыт в Excel - закройте его и повторите экспорт.")
            return
        messagebox.showinfo("Готово", "Файл сохранён:\n" + path)

    # --- отсутствия ---
    def _refresh_absence_names(self):
        self.abs_person["values"] = [e["name"] for e in self.employees]
        if self.employees and not self.abs_person.get():
            self.abs_person.current(0)

    def _sync_absences_tree(self):
        self.abs_tree.delete(*self.abs_tree.get_children())
        for a in self.absences:
            self.abs_tree.insert("", "end",
                                 values=(a["name"], a["reason"], a["start"], a["end"]))

    def _add_absence(self):
        name = self.abs_person.get().strip()
        if not name:
            messagebox.showwarning("Внимание", "Выберите сотрудника из списка.")
            return
        reason = self.abs_reason.get().strip() or "Без причины"
        try:
            start = datetime.datetime.strptime(self.abs_start.get().strip(), "%d.%m.%Y").date()
            end = datetime.datetime.strptime(self.abs_end.get().strip(), "%d.%m.%Y").date()
        except ValueError:
            messagebox.showwarning("Внимание", "Даты вводите в формате дд.мм.гггг, например 01.05.2025.")
            return
        if end < start:
            messagebox.showwarning("Внимание", "Дата окончания раньше даты начала.")
            return
        self.absences.append({"name": name, "reason": reason,
                              "start": start.isoformat(), "end": end.isoformat()})
        self._sync_absences_tree()
        self._save_config()

    def _delete_absence(self):
        sel = self.abs_tree.selection()
        if not sel:
            messagebox.showwarning("Внимание", "Выберите запись в таблице отсутствий.")
            return
        del self.absences[self.abs_tree.index(sel[0])]
        self._sync_absences_tree()
        self._save_config()

    # --- сохранение данных ---
    def _save_config(self):
        try:
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump({"employees": self.employees, "absences": self.absences},
                          f, ensure_ascii=False, indent=2)
        except OSError:
            pass

    def _load_config(self):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and "employees" in data:
                self.employees = data["employees"]
                self.absences = data.get("absences", [])
            else:
                self.employees = data   # старый формат: просто список сотрудников
        except (OSError, ValueError, KeyError):
            pass
        for e in self.employees:
            self.emp_tree.insert("", "end", values=(e["name"], *e["counts"]))
        self._sync_absences_tree()
        self._refresh_absence_names()


if __name__ == "__main__":
    App().mainloop()
