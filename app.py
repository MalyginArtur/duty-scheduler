#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
График дежурств с настраиваемыми типами дежурств.

Возможности:
- типы дежурств настраиваются: старт с одного типа "Х", можно добавлять
  ("Добавить дежурство") и удалять типы;
- обозначение "-" в счётчике = нет данных. Тип, у которого "-" у всех сотрудников,
  не рассчитывается и не отображается. Сотрудник с "-" по типу не накапливает
  счётчик и ставится в последнюю очередь;
- в каждый день назначается один сотрудник на каждый активный тип, все они -
  разные люди;
- сотрудник не ставится два дня подряд ни в один тип (в крайнем случае -
  с предупреждением, приоритет - не оставлять дыр);
- минимум сотрудников: 2 на каждый активный тип (1 тип -> 2, 2 типа -> 4, 3 -> 6);
- учёт отсутствий (отпуск, болезнь и т.п.) - отсутствующие не назначаются;
- экспорт в Excel.

Проект: ~/PycharmProjects/Guard_duty
"""

import calendar
import datetime
import json
import os
import random
import sys

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

# Windows: DPI-aware, чтобы размеры окна и экрана совпадали при масштабе 125-150%
import ctypes
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    Workbook = None

MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
          "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
WEEKDAYS_FULL = ["понедельник", "вторник", "среда", "четверг",
                 "пятница", "суббота", "воскресенье"]
WD_ABBR = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
DEFAULT_TYPES = ["Х"]
DASHES = ("-", "—", "–")
CAT_LABELS = ["Чт", "Пт", "Сб", "Вс", "Будни"]
CAT_FULL = ["Четверги", "Пятницы", "Субботы", "Воскресенья", "Будни (Пн-Ср)"]


def cat_of_weekday(wd):
    """Категория дня: 0=Чт, 1=Пт, 2=Сб, 3=Вс, 4=будни (Пн-Ср)."""
    return {3: 0, 4: 1, 5: 2, 6: 3}.get(wd, 4)


def app_dir():
    if getattr(sys, "frozen", False):          # запущено из собранного файла
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


CONFIG_PATH = os.path.join(app_dir(), "duty_data.json")


# ---------------------------------------------------------------- алгоритм --
def is_dash(v):
    """Счётчик '-'/пусто = нет данных."""
    return str(v).strip() in DASHES


def parse_count(text):
    """Число из поля ввода; '-' -> '-', пусто -> 0, некорректно -> None."""
    s = text.strip()
    if s in DASHES:
        return "-"
    try:
        v = int(s or "0")
    except ValueError:
        return None
    return v if v >= 0 else None


def active_types(employees, types):
    """Типы, у которых хотя бы у одного сотрудника стоит число (не '-')."""
    res = []
    for i, t in enumerate(types):
        for e in employees:
            c = e["counts"][i] if i < len(e["counts"]) else "-"
            if not is_dash(c):
                res.append(t)
                break
    return res


def min_employees_error(n_people, n_types):
    """Сообщение об ошибке, если сотрудников меньше минимума; иначе None."""
    need = 2 * n_types
    if n_people < need:
        return ("Недостаточно сотрудников: при {} тип(е/ах) дежурств нужно минимум "
                "{} сотрудников, сейчас - {}. Добавьте сотрудников или удалите "
                "лишние типы (тип с '-' у всех не учитывается)."
                ).format(n_types, need, n_people)
    return None


def build_schedule(employees, year, month, types, absences=None):
    """Распределяет дни месяца по активным типам дежурств.

    Возвращает (schedule, warnings):
      schedule - список (дата, {тип: ФИО или ""});
      warnings - список строк-предупреждений (пустые дни, нарушения правил).
    """
    absences = absences or []
    warnings = []
    act = active_types(employees, types)
    if not act:
        return [], ["Нет ни одного активного типа дежурств: заполните хотя бы "
                    "один счётчик числом (не '-') у кого-нибудь из сотрудников."]

    err = min_employees_error(len(employees), len(act))
    if err:
        return [], [err]

    idx = {t: types.index(t) for t in act}
    ndays = calendar.monthrange(year, month)[1]
    days = [datetime.date(year, month, d) for d in range(1, ndays + 1)]

    # целевые уровни по каждому типу: считаются только по тем, у кого есть данные
    targets = []
    for t in act:
        pool = [e for e in employees if not is_dash(e["counts"][idx[t]])]
        existing = sum(int(e["counts"][idx[t]]) for e in pool)
        targets.append((existing + len(days)) / max(1, len(pool)))

    # текущие счётчики: у сотрудника с "-" по типу счётчик не растёт
    cnt = {}
    for e in employees:
        cnt[e["name"]] = [int(e["counts"][idx[t]]) if not is_dash(e["counts"][idx[t]])
                          else 0 for t in act]
    dash_flag = {e["name"]: [is_dash(e["counts"][idx[t]]) for t in act]
                 for e in employees}

    def is_absent(name, d):
        for a in absences:
            if a.get("name") == name and a.get("start", "") <= d.isoformat() <= a.get("end", ""):
                return True
        return False

    schedule = []
    prev = set()          # кто дежурил вчера (в любом типе)
    empty_days, prev_broken, reuse_broken = [], [], []

    for d in days:
        available = [e for e in employees if not is_absent(e["name"], d)]
        assigned = {}
        used = set()
        for ti, t in enumerate(act):
            # приоритет ограничений: разные люди -> не два дня подряд -> назначить
            cands = [e for e in available
                     if e["name"] not in used and e["name"] not in prev]
            relax = None
            if not cands:
                cands = [e for e in available if e["name"] not in used]
                if cands:
                    relax = "prev"          # нарушаем "не два подряд"
                else:
                    cands = list(available)  # один человек на два типа
                    relax = "reuse"
            if not cands:
                assigned[t] = ""
                if d not in empty_days:
                    empty_days.append(d)
                continue
            best, best_cost = None, None
            for e in cands:
                name = e["name"]
                cost = (cnt[name][ti] + 1) / (targets[ti] + 1e-9)
                if dash_flag[name][ti]:
                    cost += 100.0           # "нет данных" - в последнюю очередь
                if relax == "prev" and name in prev:
                    cost += 0.01            # если уж нарушать - то вынужденно
                cost += random.random() * 1e-6   # снимает ничьи, результат живой
                if best_cost is None or cost < best_cost:
                    best, best_cost = name, cost
            assigned[t] = best
            used.add(best)
            if relax == "prev" and best in prev:
                prev_broken.append(d)
            elif relax == "reuse":
                reuse_broken.append(d)
            if not dash_flag[best][ti]:
                cnt[best][ti] += 1
        prev = {v for v in assigned.values() if v}
        schedule.append((d, assigned))

    if empty_days:
        warnings.append("Нет доступных сотрудников на даты: " +
                        ", ".join(d.strftime("%d.%m") for d in empty_days))
    if prev_broken:
        warnings.append("Пришлось ставить сотрудника два дня подряд (не хватало "
                        "людей) на даты: " +
                        ", ".join(d.strftime("%d.%m") for d in prev_broken))
    if reuse_broken:
        warnings.append("Одному сотруднику пришлось назначить два типа в один день "
                        "на даты: " + ", ".join(d.strftime("%d.%m") for d in reuse_broken))
    return schedule, warnings


# ------------------------------------------------------------------ экспорт --
def export_excel(path, year, month, schedule, employees, act, final_matrix):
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

    # день -> {ФИО: [типы]}
    by_day = {d: {} for d in range(1, ndays + 1)}
    for d, assigned in schedule:
        for t, nm in assigned.items():
            if nm:
                by_day[d.day].setdefault(nm, []).append(t)

    ws = wb.active
    ws.title = "График"
    last_col = ndays + 1 + len(act) + 1

    title = ws.cell(row=1, column=1,
                    value="График дежурств - {} {}".format(MONTHS[month - 1], year))
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    title.font = Font(bold=True, size=13)
    title.alignment = Alignment(horizontal="center", vertical="center")

    # строка 2: ФИО, числа месяца, шапки типов и "Всего"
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
    for i, t in enumerate(act):
        col = ndays + 2 + i
        head = ws.cell(row=2, column=col, value=t)
        head.font = bold
        head.fill = count_fill
        head.border = border
        head.alignment = center
        ws.column_dimensions[get_column_letter(col)].width = 8
    head = ws.cell(row=2, column=ndays + 2 + len(act), value="Всего")
    head.font = bold
    head.fill = count_fill
    head.border = border
    head.alignment = center
    ws.column_dimensions[get_column_letter(ndays + 2 + len(act))].width = 9

    # строка 3: дни недели
    for d in range(1, ndays + 1):
        wd = calendar.weekday(year, month, d)
        cell = ws.cell(row=3, column=d + 1, value=WD_ABBR[wd])
        cell.border = border
        cell.alignment = center
        cell.font = small
        if wd >= 5:
            cell.fill = weekend_fill
    for i in range(len(act) + 1):
        cell = ws.cell(row=3, column=ndays + 2 + i)
        cell.border = border
        cell.fill = count_fill

    # строки сотрудников: отметки типов в дни дежурств + итоги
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
            marks = by_day.get(d, {}).get(e["name"])
            cell.value = "+".join(marks) if marks else None
        totals = [sum(final_matrix.get(e["name"], {}).get(t, [0] * 5)) for t in act]
        for i, t in enumerate(act):
            cell = ws.cell(row=r, column=ndays + 2 + i, value=totals[i])
            cell.border = border
            cell.alignment = center
            cell.fill = count_fill
        cell = ws.cell(row=r, column=ndays + 2 + len(act), value=sum(totals))
        cell.border = border
        cell.alignment = center
        cell.fill = count_fill
        ws.row_dimensions[r].height = 45

    ws.column_dimensions["A"].width = 28
    ws.freeze_panes = "B4"

    # лист 2: сводка с разбивкой по типам и дням недели
    ws2 = wb.create_sheet("Сводка")
    headers = ["ФИО"]
    for t in act:
        headers += ["{}: {}".format(t, c) for c in CAT_LABELS] + ["{}: итог".format(t)]
    headers.append("Всего")
    for col, text in enumerate(headers, 1):
        cell = ws2.cell(row=1, column=col, value=text)
        cell.font, cell.fill, cell.border, cell.alignment = bold, header_fill, border, center
    for r, e in enumerate(employees, 2):
        row = [e["name"]]
        tot = 0
        for t in act:
            vals = list(final_matrix.get(e["name"], {}).get(t, [0] * 5))
            row += vals + [sum(vals)]
            tot += sum(vals)
        row.append(tot)
        for col, value in enumerate(row, 1):
            cell = ws2.cell(row=r, column=col, value=value)
            cell.border = border
            if col > 1:
                cell.alignment = center
    for i in range(len(headers)):
        ws2.column_dimensions[get_column_letter(i + 1)].width = \
            28 if i == 0 else (8 if (i - 1) % 6 != 5 else 10)
    wb.save(path)


# ---------------------------------------------------------------------- GUI --
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("График дежурств")
        self.types = list(DEFAULT_TYPES)   # ["Х", "М1", ...]
        self.employees = []                # [{"name": str, "counts": [число или "-"]}]
        self.schedule = None               # [(дата, {тип: ФИО или ""})]
        self.final_matrix = {}             # {ФИО: {тип: [чт, пт, сб, вс, будни]}}
        self.absences = []
        self.stats = {}                    # {тип: {ФИО: [чт, пт, сб, вс, будни]}}
        self._act = []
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

        self.emp_tree = ttk.Treeview(left, columns=("name",), show="headings", height=8)
        self.emp_tree.heading("name", text="ФИО")
        self.emp_tree.column("name", width=190)
        self.emp_tree.pack(fill="both", expand=True)
        self.emp_tree.bind("<<TreeviewSelect>>", self._on_select_employee)

        self.form_frame = ttk.Frame(left)
        self.form_frame.pack(fill="x", pady=(8, 0))

        btns = ttk.Frame(left)
        btns.pack(fill="x", pady=(8, 0))
        ttk.Button(btns, text="Добавить / Обновить", command=self._add_or_update).pack(side="left", padx=2)
        ttk.Button(btns, text="Удалить выбранных", command=self._delete_selected).pack(side="left", padx=2)

        # управление типами дежурств
        tmf = ttk.LabelFrame(left, text="Типы дежурств", padding=6)
        tmf.pack(fill="x", pady=(8, 0))
        ttk.Button(tmf, text="Добавить дежурство", command=self._add_type).pack(side="left")
        ttk.Label(tmf, text="Удалить тип:").pack(side="left", padx=(10, 4))
        self.type_box = ttk.Combobox(tmf, state="readonly", width=8)
        self.type_box.pack(side="left")
        ttk.Button(tmf, text="Удалить", command=self._del_type).pack(side="left", padx=6)
        ttk.Button(tmf, text="Ввод статистики", command=self._open_stats).pack(side="left", padx=(12, 0))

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
                                     show="headings", height=3)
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

        self.sched_tree = ttk.Treeview(right, columns=("date", "wd"), show="headings", height=11)
        self.sched_tree.heading("date", text="Дата")
        self.sched_tree.column("date", width=80, anchor="center")
        self.sched_tree.heading("wd", text="День")
        self.sched_tree.column("wd", width=100, anchor="center")
        self.sched_tree.pack(fill="both", expand=True)

        self.stats_tree = ttk.Treeview(right, columns=("name", "total"), show="headings", height=4)
        self.stats_tree.heading("name", text="Итог: ФИО")
        self.stats_tree.column("name", width=160, anchor="w")
        self.stats_tree.heading("total", text="Всего")
        self.stats_tree.column("total", width=60, anchor="center")
        self.stats_tree.pack(fill="x", pady=(8, 0))

    def _refresh_type_ui(self):
        """Перестраивает колонки/форму/список типов под текущий список типов."""
        cols = ("name",) + tuple(self.types)
        self.emp_tree.configure(columns=cols)
        self.emp_tree.heading("name", text="ФИО")
        self.emp_tree.column("name", width=180)
        for t in self.types:
            self.emp_tree.heading(t, text=t)
            self.emp_tree.column(t, width=48, anchor="center", stretch=False)
        self._reload_emp_tree()

        # форма ввода заново (число полей = числу типов)
        for w in self.form_frame.winfo_children():
            w.destroy()
        ttk.Label(self.form_frame, text="ФИО:").grid(row=0, column=0, sticky="w")
        self.name_entry = ttk.Entry(self.form_frame, width=22)
        self.name_entry.grid(row=1, column=0, sticky="we", padx=(0, 8))
        self.cat_entries = []
        for i, t in enumerate(self.types):
            ttk.Label(self.form_frame, text=t).grid(row=0, column=i + 1)
            ent = ttk.Entry(self.form_frame, width=6, justify="center")
            ent.insert(0, "0")
            ent.grid(row=1, column=i + 1, padx=2)
            self.cat_entries.append(ent)
        self.form_frame.columnconfigure(0, weight=1)

        self.type_box["values"] = tuple(self.types)
        if self.types:
            self.type_box.current(len(self.types) - 1)
        else:
            self.type_box.set("")

    def _reload_emp_tree(self):
        sel_names = set()
        for item in self.emp_tree.selection():
            sel_names.add(str(self.emp_tree.item(item)["values"][0]))
        self.emp_tree.delete(*self.emp_tree.get_children())
        for e in self.employees:
            counts = list(e["counts"]) + [0] * (len(self.types) - len(e["counts"]))
            self.emp_tree.insert("", "end", values=(e["name"], *counts),
                                 open=False)
        # восстановить выделение
        for item in self.emp_tree.get_children():
            if str(self.emp_tree.item(item)["values"][0]) in sel_names:
                self.emp_tree.selection_add(item)

    # --- типы дежурств ---
    def _add_type(self):
        t = simpledialog.askstring("Новый тип дежурства",
                                   "Обозначение типа (например, М1 или Н):",
                                   parent=self)
        if t is None:
            return
        t = t.strip()
        if not t:
            messagebox.showwarning("Внимание", "Введите обозначение типа.")
            return
        if t in self.types:
            messagebox.showwarning("Внимание", "Такой тип уже есть.")
            return
        self.types.append(t)
        for e in self.employees:
            e["counts"].append(0)     # новый тип сразу активен, баланс с нуля
        self.stats.setdefault(t, {})
        self._refresh_type_ui()
        self._refresh_absence_names()
        self._save_config()

    def _del_type(self):
        if not self.types:
            return
        t = self.type_box.get()
        if not t:
            return
        if not messagebox.askyesno(
                "Удаление типа",
                "Удалить тип «{}»? Счётчики этого типа будут потеряны.".format(t)):
            return
        i = self.types.index(t)
        self.types.pop(i)
        for e in self.employees:
            if i < len(e["counts"]):
                del e["counts"][i]
        self.stats.pop(t, None)
        self._refresh_type_ui()
        self._refresh_absence_names()
        self._save_config()

    # --- ввод статистики по типам и дням недели ---
    def _open_stats(self):
        if not self.employees:
            messagebox.showwarning("Внимание", "Сначала добавьте сотрудников.")
            return
        self._sync_from_tree()
        win = tk.Toplevel(self)
        win.title("Ввод статистики")
        win.transient(self)
        nb = ttk.Notebook(win, padding=4)
        nb.pack(fill="both", expand=True)
        self._stats_pending = {}
        for t in self.types:
            tab = ttk.Frame(nb, padding=4)
            nb.add(tab, text=t)
            cols = ("name", "Чт", "Пт", "Сб", "Вс", "Будни", "итог")
            tree = ttk.Treeview(tab, columns=cols, show="headings", height=12)
            for c, txt, w in (("name", "ФИО", 180), ("Чт", "Чт", 50), ("Пт", "Пт", 50),
                              ("Сб", "Сб", 50), ("Вс", "Вс", 50),
                              ("Будни", "Будни", 62), ("итог", "Итог", 62)):
                tree.heading(c, text=txt)
                tree.column(c, width=w, anchor="w" if c == "name" else "center",
                            stretch=(c == "name"))
            tree.pack(fill="both", expand=True)
            tab_data = self.stats.setdefault(t, {})
            ti = self.types.index(t)
            for e in self.employees:
                vals = list(tab_data.get(e["name"], [0] * 5))
                vals = (vals + [0] * 5)[:5]
                cnt = e["counts"][ti] if ti < len(e["counts"]) else 0
                tree.insert("", "end", iid=e["name"],
                            values=(e["name"], *vals, cnt))
            tree.bind("<Double-1>",
                      lambda ev, tr=tree, tp=t: self._stats_edit(tr, ev, tp))
        fr = ttk.Frame(win, padding=6)
        fr.pack(fill="x")
        ttk.Button(fr, text="Сохранить",
                   command=lambda: self._save_stats(win)).pack(side="left")
        ttk.Button(fr, text="Отмена", command=win.destroy).pack(side="left", padx=8)
        win.grab_set()

    def _stats_edit(self, tree, event, t):
        row = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row or col in ("", "#1"):
            return
        try:
            ci = int(col[1:])
        except ValueError:
            return
        if ci < 2 or ci > 6:      # редактируются только категории дня
            return
        col_id = tree["columns"][ci - 1]
        box = tree.bbox(row, col_id)
        if not box:
            return
        x, y, w, h = box
        entry = ttk.Entry(tree, justify="center")
        entry.place(x=x, y=y, width=w, height=h)
        entry.insert(0, tree.set(row, col_id))
        entry.focus_set()
        done = [False]

        def commit(_event=None):
            if done[0]:
                return
            done[0] = True
            v = parse_count(entry.get())
            if v is None:
                v = tree.set(row, col_id)   # некорректный ввод - оставляем как было
            tree.set(row, col_id, str(v))
            vals = [tree.set(row, c) for c in ("Чт", "Пт", "Сб", "Вс", "Будни")]
            self._stats_pending[(t, row)] = vals
            total = sum(int(v) for v in vals if not is_dash(v))
            tree.set(row, "итог", str(total))
            entry.destroy()

        entry.bind("<Return>", commit)
        entry.bind("<FocusOut>", commit)

    def _save_stats(self, win):
        for (t, name), vals in self._stats_pending.items():
            self.stats.setdefault(t, {})[name] = list(vals)
            if t not in self.types:
                continue
            idx = self.types.index(t)
            numeric = [int(v) for v in vals if not is_dash(v)]
            total = "-" if all(is_dash(v) for v in vals) else sum(numeric)
            for e in self.employees:
                if e["name"] == name and idx < len(e["counts"]):
                    e["counts"][idx] = total
        self._stats_pending = {}
        self._reload_emp_tree()
        self._save_config()
        win.destroy()

    # --- данные сотрудников ---
    def _on_select_employee(self, _event=None):
        sel = self.emp_tree.selection()
        if not sel:
            return
        values = self.emp_tree.item(sel[0])["values"]
        self.name_entry.delete(0, "end"); self.name_entry.insert(0, values[0])
        for i, ent in enumerate(self.cat_entries):
            raw = str(values[i + 1]) if i + 1 < len(values) else "0"
            ent.delete(0, "end"); ent.insert(0, raw)

    def _read_form(self):
        name = self.name_entry.get().strip()
        if not name:
            messagebox.showwarning("Внимание", "Введите ФИО сотрудника.")
            return None
        counts = []
        for ent in self.cat_entries:
            v = parse_count(ent.get())
            if v is None:
                messagebox.showwarning(
                    "Внимание",
                    "Счётчики - целые числа либо \"-\" (нет данных).")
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
            counts = []
            for i in range(len(self.types)):
                raw = str(v[i + 1]) if i + 1 < len(v) else "0"
                counts.append(_count_from(raw))
            self.employees.append({"name": str(v[0]), "counts": counts})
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
        self.schedule, warnings = build_schedule(self.employees, year, month,
                                                 self.types, self.absences)
        self._act = active_types(self.employees, self.types)
        if not self.schedule:
            messagebox.showerror("Ошибка", "\n".join(warnings) or "Не удалось построить график.")
            return

        # настройка колонок графика под активные типы
        cols = ("date", "wd") + tuple(self._act)
        self.sched_tree.configure(columns=cols)
        self.sched_tree.heading("date", text="Дата")
        self.sched_tree.column("date", width=80, anchor="center")
        self.sched_tree.heading("wd", text="День")
        self.sched_tree.column("wd", width=100, anchor="center")
        for t in self._act:
            self.sched_tree.heading(t, text=t)
            self.sched_tree.column(t, width=110, anchor="w")

        self.sched_tree.delete(*self.sched_tree.get_children())
        for d, assigned in self.schedule:
            self.sched_tree.insert("", "end",
                                   values=(d.strftime("%d.%m"),
                                           WEEKDAYS_FULL[d.weekday()],
                                           *[assigned.get(t) or "—" for t in self._act]))

        # итоги: по каждому активному типу с разбивкой по дням недели
        self.final_matrix = {e["name"]: {t: [0] * 5 for t in self._act}
                             for e in self.employees}
        for e in self.employees:
            for t in self._act:
                stored = self.stats.get(t, {}).get(e["name"])
                if stored:
                    self.final_matrix[e["name"]][t] = [
                        int(v) if not is_dash(v) else 0
                        for v in (list(stored) + [0] * 5)[:5]]
        for d, assigned in self.schedule:
            for t in self._act:
                nm = assigned.get(t)
                if nm:
                    self.final_matrix[nm][t][cat_of_weekday(d.weekday())] += 1

        cols = ("name",)
        for t in self._act:
            cols += tuple("{}:{}".format(t, c) for c in CAT_LABELS) + ("{}:Σ".format(t),)
        cols += ("total",)
        self.stats_tree.configure(columns=cols)
        self.stats_tree.heading("name", text="Итог: ФИО")
        self.stats_tree.column("name", width=140, anchor="w")
        for cid in cols[1:-1]:
            self.stats_tree.heading(cid, text=cid)
            self.stats_tree.column(cid, width=46, anchor="center", stretch=False)
        self.stats_tree.heading("total", text="Всего")
        self.stats_tree.column("total", width=52, anchor="center", stretch=False)

        self.stats_tree.delete(*self.stats_tree.get_children())
        for e in self.employees:
            row = [e["name"]]
            tot = 0
            for t in self._act:
                vals = self.final_matrix[e["name"]][t]
                row += vals + [sum(vals)]
                tot += sum(vals)
            row.append(tot)
            self.stats_tree.insert("", "end", values=row)

        if warnings:
            messagebox.showwarning("Замечания", "\n".join(warnings))
        self._save_config()

    def _counts_of(self, name):
        for e in self.employees:
            if e["name"] == name:
                return e["counts"]
        return []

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
            export_excel(path, year, month, self.schedule, self.employees,
                         self._act, self.final_matrix)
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
                json.dump({"types": self.types,
                           "employees": self.employees,
                           "absences": self.absences,
                           "stats": self.stats},
                          f, ensure_ascii=False, indent=2)
        except OSError:
            pass

    def _load_config(self):
        data = None
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, ValueError):
            data = None
        if isinstance(data, dict) and "employees" in data:
            self.employees = data["employees"]
            self.absences = data.get("absences", [])
            if isinstance(data.get("types"), list) and data["types"]:
                self.types = [str(t) for t in data["types"]]
            else:
                self.types = list(DEFAULT_TYPES)
        elif isinstance(data, list):
            self.employees = data          # совсем старый формат
            self.absences = []
            self.types = list(DEFAULT_TYPES)
        st = data.get("stats") if isinstance(data, dict) else None
        self.stats = {t: v for t, v in st.items()
                      if t in self.types and isinstance(v, dict)} \
            if isinstance(st, dict) else {}
        # выравнивание счётчиков и миграция старой 5-категорийной модели
        for e in self.employees:
            c = e.get("counts", [])
            if len(c) != len(self.types):
                if len(c) == 5 and self.types == DEFAULT_TYPES:
                    # старые категории (Чт, Пт, Сб, Вс, будни) -> сумма в "Х"
                    e["counts"] = [sum(int(x) for x in c if not is_dash(x))]
                else:
                    e["counts"] = (list(c) + [0] * len(self.types))[:len(self.types)]
        self._refresh_type_ui()
        self._sync_absences_tree()
        self._refresh_absence_names()


def _count_from(raw):
    s = str(raw).strip()
    if s in DASHES:
        return "-"
    try:
        v = int(s or "0")
    except ValueError:
        v = 0
    return max(0, v)


if __name__ == "__main__":
    App().mainloop()