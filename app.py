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
def export_excel(path, year, month, schedule, employees, act, final_counts,
                 absences=None, stats_matrix=None):
    wb = Workbook()
    thin = Side(style="thin", color="A6A6A6")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9E2F3")
    weekend_fill = PatternFill("solid", fgColor="FFF2CC")
    weekend_head = PatternFill("solid", fgColor="FFD966")
    count_fill = PatternFill("solid", fgColor="E2EFDA")
    absence_fill = PatternFill("solid", fgColor="F8CBAD")
    absence_font = Font(size=8, italic=True, color="9C0006")
    absence_fill = PatternFill("solid", fgColor="F8CBAD")
    absence_font = Font(size=8, italic=True, color="9C0006")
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

    # периоды отсутствий сотрудника в пределах месяца: (день_с, день_по, причина)
    def absence_spans(name):
        res = []
        m0 = datetime.date(year, month, 1)
        m1 = datetime.date(year, month, ndays)
        for a in (absences or []):
            if a.get("name") != name:
                continue
            try:
                sd = datetime.date.fromisoformat(a.get("start", ""))
                ed = datetime.date.fromisoformat(a.get("end", ""))
            except ValueError:
                continue
            a1, b1 = max(sd, m0), min(ed, m1)
            if a1 <= b1:
                res.append((a1.day, b1.day, a.get("reason") or "Отсутствует"))
        res.sort()
        return res

    # периоды отсутствий сотрудника в пределах месяца: (день_с, день_по, причина)
    def absence_spans(name):
        res = []
        m0 = datetime.date(year, month, 1)
        m1 = datetime.date(year, month, ndays)
        for a in (absences or []):
            if a.get("name") != name:
                continue
            try:
                sd = datetime.date.fromisoformat(a.get("start", ""))
                ed = datetime.date.fromisoformat(a.get("end", ""))
            except ValueError:
                continue
            a1, b1 = max(sd, m0), min(ed, m1)
            if a1 <= b1:
                res.append((a1.day, b1.day, a.get("reason") or "Отсутствует"))
        res.sort()
        return res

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
        spans = absence_spans(e["name"])
        covered = set()
        for ds, de, _reason in spans:
            covered.update(range(ds, de + 1))
        # сначала объединяем ячейки периода и ставим причину - иначе openpyxl
        # сбросит стили объединённых ячеек при merge
        used_to = 0
        for ds, de, reason in spans:
            if ds <= used_to:
                continue
            if de > ds:
                ws.merge_cells(start_row=r, start_column=ds + 1,
                               end_row=r, end_column=de + 1)
            ws.cell(row=r, column=ds + 1).value = reason
            used_to = de
        # затем стили: дни в периоде отсутствия подсвечиваются, шрифт причины -
        # курсивом на первой ячейке периода
        for d in range(1, ndays + 1):
            wd = calendar.weekday(year, month, d)
            cell = ws.cell(row=r, column=d + 1)
            cell.border = border
            cell.alignment = center
            cell.font = absence_font if d in covered else small
            if d in covered:
                cell.fill = absence_fill
            elif wd >= 5:
                cell.fill = weekend_fill
            if d not in covered:
                marks = by_day.get(d, {}).get(e["name"])
                cell.value = "+".join(marks) if marks else None
        for i, t in enumerate(act):
            cell = ws.cell(row=r, column=ndays + 2 + i,
                           value=final_counts.get(e["name"], [0] * len(act))[i])
            cell.border = border
            cell.alignment = center
            cell.fill = count_fill
        cell = ws.cell(row=r, column=ndays + 2 + len(act),
                       value=sum(final_counts.get(e["name"], [0] * len(act))))
        cell.border = border
        cell.alignment = center
        cell.fill = count_fill
        ws.row_dimensions[r].height = 45

    ws.column_dimensions["A"].width = 28
    ws.freeze_panes = "B4"

    # лист 2: сводка - разбивка по категориям дней (статистика + месяц)
    ws2 = wb.create_sheet("Сводка")
    headers, cells = ["ФИО"], []
    for ti, t in enumerate(act):
        for c in STAT_CATS:
            headers.append("{}:{}".format(t, c))
            cells.append((ti, c))
        headers.append("{}:Σ".format(t))
        cells.append((ti, None))
    headers.append("Всего")
    for col, text in enumerate(headers, 1):
        cell = ws2.cell(row=1, column=col, value=text)
        cell.font, cell.fill, cell.border, cell.alignment = bold, header_fill, border, center
    for r, e in enumerate(employees, 2):
        mrow = (stats_matrix or {}).get(e["name"], {})
        row, total, any_num = [e["name"]], 0, False
        for ti, t in enumerate(act):
            vals = list(mrow.get(t, [0] * len(STAT_CATS)))[:len(STAT_CATS)]
            vals += ["-"] * (len(STAT_CATS) - len(vals))
            row.extend(vals)
            nums = [int(v) for v in vals if isinstance(v, int)]
            s = sum(nums) if nums else "-"
            row.append(s)
            if nums:
                total += s
                any_num = True
        row.append(total)
        for col, value in enumerate(row, 1):
            cell = ws2.cell(row=r, column=col, value=value)
            cell.border = border
            if col > 1:
                cell.alignment = center
    for i in range(len(headers)):
        ws2.column_dimensions[get_column_letter(i + 1)].width = 30 if i == 0 else 9
    wb.save(path)


# ------------------------------------------------------------- статистика --
STAT_CATS = ["Чт", "Пт", "Сб", "Вс", "Будни"]


def cat_of_wd(wd):
    """Категория дня недели: Пн-Ср -> Будни, далее Чт, Пт, Сб, Вс."""
    return ["Будни", "Будни", "Будни", "Чт", "Пт", "Сб", "Вс"][wd]


def stats_sum_row(vals):
    """Сумма чисел по категории; '-', если чисел нет."""
    nums = [int(v) for v in vals if isinstance(v, int)]
    return sum(nums) if nums else "-"


def final_matrix(employees, act, schedule):
    """{ФИО: {тип: [Чт, Пт, Сб, Вс, Будни]}}: введённая статистика плюс
    назначения построенного месяца по категориям дней недели."""
    adds = {}
    for e in employees:
        adds[e["name"]] = {t: {c: 0 for c in STAT_CATS} for t in act}
    for d, assigned in schedule:
        c = cat_of_wd(d.weekday())
        for t in act:
            nm = assigned.get(t)
            if nm and nm in adds:
                adds[nm][t][c] += 1
    matrix = {}
    for e in employees:
        st = e.get("stats") if isinstance(e.get("stats"), dict) else {}
        row = {}
        for t in act:
            base = st.get(t) if isinstance(st.get(t), dict) else {}
            vals = []
            for c in STAT_CATS:
                b = base.get(c, 0)
                a = adds[e["name"]][t][c]
                vals.append(0 if is_dash(b) else int(b) + a)
            row[t] = vals
        matrix[e["name"]] = row
    return matrix


# ---------------------------------------------------------------------- GUI --
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("График дежурств")
        self.types = list(DEFAULT_TYPES)   # ["Х", "М1", ...]
        self.employees = []                # [{"name": str, "counts": [число или "-"]}]
        self.schedule = None               # [(дата, {тип: ФИО или ""})]
        self.final_counts = {}
        self.absences = []
        self._act = []
        self._built = None               # (год, месяц) построенного графика
        self._final_matrix = None        # итоговая матрица по категориям дней
        self._stats_trees = {}           # деревья окна "Ввод статистики"               # (год, месяц) построенного графика
        self._built = None               # (год, месяц) построенного графика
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

    def _center_dialog(self, win):
        """Размер и позиция диалогового окна: по центру главного окна."""
        win.update_idletasks()
        w = min(win.winfo_reqwidth() + 4, self.winfo_screenwidth() - 40)
        h = win.winfo_reqheight() + 4
        win.geometry("{}x{}+{}+{}".format(
            w, h,
            max(0, self.winfo_rootx() + (self.winfo_width() - w) // 2),
            max(0, self.winfo_rooty() + (self.winfo_height() - h) // 2)))

    def _msg(self, title, text):
        """Широкое окно оповещения (примерно вдвое шире стандартного messagebox)."""
        win = tk.Toplevel(self)
        win.title(title)
        win.transient(self)
        win.resizable(False, False)
        frm = ttk.Frame(win, padding=14)
        frm.pack(fill="both", expand=True)
        tk.Label(frm, text=text, justify="left", wraplength=640,
                 font=("DejaVu Sans", 11)).pack(anchor="w")
        btn = ttk.Button(frm, text="OK", command=win.destroy)
        btn.pack(pady=(12, 0))
        btn.focus_set()
        self._center_dialog(win)
        win.grab_set()
        win.wait_window()

    def _ask(self, title, text):
        """Широкий диалог Да/Нет; возвращает True/False."""
        win = tk.Toplevel(self)
        win.title(title)
        win.transient(self)
        win.resizable(False, False)
        frm = ttk.Frame(win, padding=14)
        frm.pack(fill="both", expand=True)
        tk.Label(frm, text=text, justify="left", wraplength=640,
                 font=("DejaVu Sans", 11)).pack(anchor="w")
        row = ttk.Frame(frm)
        row.pack(pady=(12, 0))
        result = {"v": False}

        def _yes():
            result["v"] = True
            win.destroy()

        ttk.Button(row, text="Да", command=_yes).pack(side="left", padx=6)
        ttk.Button(row, text="Нет", command=win.destroy).pack(side="left", padx=6)
        self._center_dialog(win)
        win.grab_set()
        win.wait_window()
        return result["v"]

    def _center_dialog(self, win):
        """Размер и позиция диалогового окна: по центру главного окна."""
        win.update_idletasks()
        w = min(win.winfo_reqwidth() + 4, self.winfo_screenwidth() - 40)
        h = win.winfo_reqheight() + 4
        win.geometry("{}x{}+{}+{}".format(
            w, h,
            max(0, self.winfo_rootx() + (self.winfo_width() - w) // 2),
            max(0, self.winfo_rooty() + (self.winfo_height() - h) // 2)))

    def _msg(self, title, text):
        """Широкое окно оповещения (примерно вдвое шире стандартного messagebox)."""
        win = tk.Toplevel(self)
        win.title(title)
        win.transient(self)
        win.resizable(False, False)
        frm = ttk.Frame(win, padding=14)
        frm.pack(fill="both", expand=True)
        tk.Label(frm, text=text, justify="left", wraplength=640,
                 font=("DejaVu Sans", 11)).pack(anchor="w")
        btn = ttk.Button(frm, text="OK", command=win.destroy)
        btn.pack(pady=(12, 0))
        btn.focus_set()
        self._center_dialog(win)
        win.grab_set()
        win.wait_window()

    def _ask(self, title, text):
        """Широкий диалог Да/Нет; возвращает True/False."""
        win = tk.Toplevel(self)
        win.title(title)
        win.transient(self)
        win.resizable(False, False)
        frm = ttk.Frame(win, padding=14)
        frm.pack(fill="both", expand=True)
        tk.Label(frm, text=text, justify="left", wraplength=640,
                 font=("DejaVu Sans", 11)).pack(anchor="w")
        row = ttk.Frame(frm)
        row.pack(pady=(12, 0))
        result = {"v": False}

        def _yes():
            result["v"] = True
            win.destroy()

        ttk.Button(row, text="Да", command=_yes).pack(side="left", padx=6)
        ttk.Button(row, text="Нет", command=win.destroy).pack(side="left", padx=6)
        self._center_dialog(win)
        win.grab_set()
        win.wait_window()
        return result["v"]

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
        ttk.Button(tmf, text="Ввод статистики", command=self._open_stats).pack(side="left", padx=(10, 0))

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
            self._msg("Внимание", "Введите обозначение типа.")
            return
        if t in self.types:
            self._msg("Внимание", "Такой тип уже есть.")
            return
        self.types.append(t)
        for e in self.employees:
            e["counts"].append(0)     # новый тип сразу активен, баланс с нуля
        self._refresh_type_ui()
        self._refresh_absence_names()
        self._save_config()
        if self.schedule:
            self._build()

    def _del_type(self):
        if not self.types:
            return
        t = self.type_box.get()
        if not t:
            return
        if not self._ask(
                "Удаление типа",
                "Удалить тип «{}»? Счётчики этого типа будут потеряны.".format(t)):
            return
        i = self.types.index(t)
        self.types.pop(i)
        for e in self.employees:
            if i < len(e["counts"]):
                del e["counts"][i]
        self._refresh_type_ui()
        self._refresh_absence_names()
        self._save_config()
        if self.schedule:
            self._build()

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
            self._msg("Внимание", "Введите ФИО сотрудника.")
            return None
        counts = []
        for ent in self.cat_entries:
            v = parse_count(ent.get())
            if v is None:
                self._msg(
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
        old_stats = {e["name"]: e.get("stats", {}) for e in self.employees}
        self.employees = []
        for item in self.emp_tree.get_children():
            v = self.emp_tree.item(item)["values"]
            counts = []
            for i in range(len(self.types)):
                raw = str(v[i + 1]) if i + 1 < len(v) else "0"
                counts.append(_count_from(raw))
            self.employees.append({"name": str(v[0]), "counts": counts,
                                   "stats": old_stats.get(str(v[0]), {})})
        self._refresh_absence_names()

    # --- график ---
    def _year_error(self):
        text = "Введите год числом от 2020 до 2100."
        if hasattr(self, "_msg"):
            self._msg("Ошибка", text)
        else:
            self._msg("Ошибка", text)

    def _get_month(self):
        """(месяц, год) или None, если год введён некорректно."""
        try:
            year = int(self.year_spin.get().strip())
        except ValueError:
            self._year_error()
            return None
        if not 2020 <= year <= 2100:
            self._year_error()
            return None
        return MONTHS.index(self.month_box.get()) + 1, year

    def _build(self):
        self._sync_from_tree()
        if len(self.employees) < 1:
            self._msg("Внимание", "Добавьте хотя бы одного сотрудника.")
            return
        res = self._get_month()
        if not res:
            return
        month, year = res
        self.schedule, warnings = build_schedule(self.employees, year, month,
                                                 self.types, self.absences)
        self._act = active_types(self.employees, self.types)
        self._built = (year, month)
        self._built = (year, month)
        if not self.schedule:
            self._msg("Ошибка", "\n".join(warnings) or "Не удалось построить график.")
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

        # итоги
        self.final_counts = {e["name"]: [0] * len(self._act) for e in self.employees}
        for d, assigned in self.schedule:
            for ti, t in enumerate(self._act):
                nm = assigned.get(t)
                if nm:
                    self.final_counts[nm][ti] += 1
        self._final_matrix = final_matrix(self.employees, self._act, self.schedule)

        ids, heads = ["name"], ["Итог: ФИО"]
        for ti, t in enumerate(self._act):
            for c in STAT_CATS:
                ids.append("s{}_{}".format(ti, c))
                heads.append("{}:{}".format(t, c))
            ids.append("s{}_sum".format(ti))
            heads.append("{}:Σ".format(t))
        ids.append("total")
        heads.append("Всего")
        self.stats_tree.configure(columns=tuple(ids), show="headings")
        for cid, text in zip(ids, heads):
            self.stats_tree.heading(cid, text=text)
            self.stats_tree.column(cid, width=220 if cid == "name" else 55,
                                   anchor="w" if cid == "name" else "center")

        self.stats_tree.delete(*self.stats_tree.get_children())
        for e in self.employees:
            row = [e["name"]]
            total, any_num = 0, False
            mrow = self._final_matrix.get(e["name"], {})
            for t in self._act:
                vals = list(mrow.get(t, [0] * len(STAT_CATS)))[:len(STAT_CATS)]
                vals += ["-"] * (len(STAT_CATS) - len(vals))
                row.extend(vals)
                s = stats_sum_row(vals)
                row.append(s)
                if isinstance(s, int):
                    total += s
                    any_num = True
            row.append(total)
            self.stats_tree.insert("", "end", values=tuple(row))

        if warnings:
            self._msg("Замечания", "\n".join(warnings))
        self._save_config()

    def _export(self):
        if not self.schedule:
            self._msg("Внимание", "Сначала составьте график.")
            return
        if Workbook is None:
            self._msg("Ошибка", "Не установлена библиотека openpyxl.")
            return
        if self._built:
            year, month = self._built
        else:
            res = self._get_month()
            if not res:
                return
            month, year = res
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile="График_{}_{}.xlsx".format(MONTHS[month - 1], year),
            filetypes=[("Книга Excel", "*.xlsx")], confirmoverwrite=False)
        if not path:
            return
        if os.path.exists(path) and not self._ask(
                "Замена файла",
                "Файл\n{}\nуже существует. Заменить его?".format(path)):
            return
        try:
            export_excel(path, year, month, self.schedule, self.employees,
                         self._act, self.final_counts, self.absences,
                         self._final_matrix)
        except PermissionError:
            self._msg("Ошибка", "Файл открыт в Excel - закройте его и повторите экспорт.")
            return
        self._msg("Готово", "Файл сохранён:\n" + path)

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
            self._msg("Внимание", "Выберите сотрудника из списка.")
            return
        reason = self.abs_reason.get().strip() or "Без причины"
        try:
            start = datetime.datetime.strptime(self.abs_start.get().strip(), "%d.%m.%Y").date()
            end = datetime.datetime.strptime(self.abs_end.get().strip(), "%d.%m.%Y").date()
        except ValueError:
            self._msg("Внимание", "Даты вводите в формате дд.мм.гггг, например 01.05.2025.")
            return
        if end < start:
            self._msg("Внимание", "Дата окончания раньше даты начала.")
            return
        month, year = self._get_month()
        m_start = datetime.date(year, month, 1)
        m_end = datetime.date(year, month, calendar.monthrange(year, month)[1])
        if end < m_start or start > m_end:
            self._msg(
                "Внимание",
                "Период отсутствия не пересекается с выбранным месяцем "
                "({} {}) - на его график он не повлияет.".format(MONTHS[month - 1], year))
        dup = any(a["name"] == name and a["reason"] == reason
                  and a["start"] == start.isoformat() and a["end"] == end.isoformat()
                  for a in self.absences)
        if dup:
            self._msg("Внимание", "Такое отсутствие уже добавлено.")
            return
        self.absences.append({"name": name, "reason": reason,
                              "start": start.isoformat(), "end": end.isoformat()})
        self._sync_absences_tree()
        self._save_config()
        if self.schedule is not None:      # график уже строился - пересобираем
            self._build()

    def _delete_absence(self):
        sel = self.abs_tree.selection()
        if not sel:
            self._msg("Внимание", "Выберите запись в таблице отсутствий.")
            return
        del self.absences[self.abs_tree.index(sel[0])]
        self._sync_absences_tree()
        self._save_config()
        if self.schedule is not None:      # график уже строился - пересобираем
            self._build()

    # --- сохранение данных ---
    # --- ввод статистики ---
    def _open_stats(self):
        if not self.employees:
            self._msg("Внимание", "Сначала добавьте сотрудников.")
            return
        self._sync_from_tree()
        win = tk.Toplevel(self)
        win.title("Ввод статистики")
        win.transient(self)
        nb = ttk.Notebook(win)
        nb.pack(fill="both", expand=True, padx=8, pady=8)
        self._stats_trees = {}
        for t in self.types:
            frame = ttk.Frame(nb, padding=8)
            nb.add(frame, text=t)
            cols = ("name",) + tuple(STAT_CATS) + ("sum",)
            tree = ttk.Treeview(frame, columns=cols, show="headings",
                                height=max(6, min(14, len(self.employees))))
            tree.heading("name", text="ФИО")
            tree.column("name", width=210, anchor="w")
            for c in STAT_CATS:
                tree.heading(c, text=c)
                tree.column(c, width=70, anchor="center", stretch=False)
            tree.heading("sum", text="Сумма")
            tree.column("sum", width=70, anchor="center", stretch=False)
            tree.pack(fill="both", expand=True)
            tree.bind("<Double-1>",
                      lambda ev, tr=tree: self._stats_edit(ev, tr))
            for e in self.employees:
                st = e.get("stats", {}).get(t)
                vals = [st.get(c, 0) if isinstance(st, dict) else 0
                        for c in STAT_CATS]
                vals = [0 if is_dash(v) else v for v in vals]
                tree.insert("", "end",
                            values=(e["name"], *vals, stats_sum_row(vals)))
            ttk.Label(frame, wraplength=520, justify="left",
                      text="Двойной клик по ячейке - ввод числа или \"-\" (нет данных); "
                           "Enter или клик в сторону - записать. После «Сохранить статистику» "
                           "сумма по типу попадёт в счётчик сотрудника."
                      ).pack(anchor="w", pady=(6, 0))
            self._stats_trees[t] = tree
        btnf = ttk.Frame(win, padding=(8, 0, 8, 8))
        btnf.pack(fill="x")
        ttk.Button(btnf, text="Сохранить статистику",
                   command=lambda: self._save_stats(win)).pack(side="left")
        ttk.Button(btnf, text="Закрыть", command=win.destroy).pack(side="left", padx=8)
        win.grab_set()

    def _stats_edit(self, event, tree):
        item = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not item or not col.startswith("#"):
            return
        k = int(col[1:])
        if not 2 <= k <= 1 + len(STAT_CATS):
            return
        ci = k - 2
        b = tree.bbox(item, col)
        if not b:
            return
        x, y, w, h = b
        cur = str(tree.item(item)["values"][ci + 1])
        ent = tk.Entry(tree, justify="center")
        ent.place(x=x, y=y, width=w, height=h)
        ent.insert(0, "" if is_dash(cur) else cur)
        ent.focus_set()

        def commit(_ev=None):
            raw = ent.get().strip()
            if raw in DASHES or raw == "":
                v = "-"
            else:
                try:
                    v = int(raw)
                except ValueError:
                    self._msg("Внимание", "Введите целое число или \"-\" (нет данных).")
                    ent.destroy()
                    return
            vals = list(tree.item(item)["values"])
            vals[ci + 1] = v
            vals[1 + len(STAT_CATS)] = stats_sum_row(vals[1:1 + len(STAT_CATS)])
            tree.item(item, values=vals)
            ent.destroy()

        ent.bind("<Return>", commit)
        ent.bind("<FocusOut>", commit)

    def _save_stats(self, win=None):
        by_name = {e["name"]: e for e in self.employees}
        for t, tree in self._stats_trees.items():
            if t not in self.types:
                continue
            i = self.types.index(t)
            for item in tree.get_children():
                v = tree.item(item)["values"]
                name = str(v[0])
                if name not in by_name:
                    continue
                stats = {c: str(v[ci + 1]) for ci, c in enumerate(STAT_CATS)}
                e = by_name[name]
                e.setdefault("stats", {})[t] = stats
                e["counts"][i] = stats_sum_row(list(stats.values()))
        self._refresh_type_ui()
        self._save_config()
        if win:
            win.destroy()
        if self.schedule:
            self._build()

    def _save_config(self):
        try:
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump({"types": self.types,
                           "employees": self.employees,
                           "absences": self.absences},
                          f, ensure_ascii=False, indent=2)
            self._save_warned = False
        except OSError as ex:
            # сообщаем один раз, чтобы не заваливать пользователя окнами
            if not getattr(self, "_save_warned", False):
                self._save_warned = True
                self._msg("Ошибка сохранения",
                          "Не удалось сохранить данные в файл:\n{}\n{}\n\n"
                          "Проверьте права доступа к папке. Пока программа не закрыта, "
                          "данные хранятся в памяти.".format(CONFIG_PATH, ex))

    def _load_config(self):
        data = None
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, ValueError):
            data = None
        if isinstance(data, dict) and isinstance(data.get("employees"), list):
            self.absences = data.get("absences") if isinstance(data.get("absences"), list) else []
            if isinstance(data.get("types"), list) and data["types"]:
                self.types = [str(t) for t in data["types"]]
            else:
                self.types = list(DEFAULT_TYPES)
        elif isinstance(data, list):
            data = {"employees": data}       # совсем старый формат
            self.absences = []
            self.types = list(DEFAULT_TYPES)
        else:
            data = {"employees": []}
        clean = []
        for e in data["employees"]:
            if not isinstance(e, dict):
                continue
            name = e.get("name")
            if not isinstance(name, str) or not name.strip():
                continue
            counts = e.get("counts")
            if not isinstance(counts, list):
                counts = []
            raw_stats = e.get("stats") if isinstance(e.get("stats"), dict) else {}
            stats = {}
            for tname, tvals in raw_stats.items():
                if isinstance(tvals, dict):
                    stats[tname] = {c: (0 if is_dash(v) else v)
                                    for c, v in tvals.items()}
            clean.append({"name": name.strip(), "counts": counts, "stats": stats})
        self.employees = clean
        ok_abs, known = [], {e["name"] for e in self.employees}
        for a in self.absences:
            if not isinstance(a, dict) or a.get("name") not in known:
                continue
            try:
                sd = datetime.date.fromisoformat(str(a.get("start", "")))
                ed = datetime.date.fromisoformat(str(a.get("end", "")))
            except ValueError:
                continue
            ok_abs.append({"name": a["name"],
                           "reason": str(a.get("reason") or "Без причины"),
                           "start": sd.isoformat(), "end": ed.isoformat()})
        self.absences = ok_abs
        for e in self.employees:
            c = e["counts"]
            if len(c) != len(self.types):
                if len(c) == 5 and self.types == DEFAULT_TYPES:
                    try:
                        e["counts"] = [sum(int(x) for x in c if not is_dash(x))]
                    except (TypeError, ValueError):
                        e["counts"] = [0]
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
