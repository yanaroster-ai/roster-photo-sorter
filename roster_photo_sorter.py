# -*- coding: utf-8 -*-
import csv
import re
import shutil
import sys
import traceback
from collections import defaultdict
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import load_workbook

APP_TITLE = "ROSTER PHOTO SORTER"
RAW_EXTENSIONS = {
    ".arw", ".srf", ".sr2", ".cr2", ".cr3", ".crw", ".nef", ".nrw",
    ".dng", ".raf", ".rw2", ".orf", ".pef", ".srw", ".3fr", ".fff",
    ".iiq", ".kdc", ".dcr", ".mos", ".mrw", ".x3f", ".rwl", ".cap",
    ".eip"
}
PHOTO_ID_RE = re.compile(r"^YR_(\d{5})$", re.IGNORECASE)


def normalize_header(value):
    return re.sub(r"\s+", " ", str(value or "").strip().lower().replace("ё", "е"))


def parse_ids(value, field_name, row_number, errors, max_count=None):
    if value is None or str(value).strip() == "":
        return []
    if isinstance(value, bool):
        errors.append(f"Строка {row_number}, {field_name}: логическое значение вместо номера фото.")
        return []
    # Excel may return a numeric cell as int or float.
    if isinstance(value, int):
        tokens = [str(value)]
    elif isinstance(value, float) and value.is_integer():
        tokens = [str(int(value))]
    else:
        raw = str(value).strip()
        if "," in raw or ";" in raw:
            errors.append(f"Строка {row_number}, {field_name}: используйте пробелы между ID, без запятых и точек с запятой.")
            return []
        tokens = raw.split()

    result = []
    for token in tokens:
        if not token.isdigit():
            errors.append(f"Строка {row_number}, {field_name}: «{token}» — ID должен содержать только цифры.")
            continue
        number = int(token)
        if number < 0 or number > 99999:
            errors.append(f"Строка {row_number}, {field_name}: ID {token} вне диапазона 0–99999.")
            continue
        result.append(f"{number:05d}")
    if max_count is not None and len(result) > max_count:
        errors.append(f"Строка {row_number}, {field_name}: указано {len(result)} фото, максимум {max_count}.")
    return result


def locate_columns(ws, errors):
    header_row = None
    headers = {}
    # Find the header row in the first 20 rows, rather than assuming it is always row 1.
    for r in range(1, min(ws.max_row, 20) + 1):
        row_map = {}
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if val is not None:
                row_map[normalize_header(val)] = c
        if "фамилия, имя" in row_map and "обложка" in row_map and "виньетка" in row_map:
            header_row, headers = r, row_map
            break
    if header_row is None:
        raise ValueError("Не найдена строка заголовков. Нужны столбцы «Фамилия, имя», «Обложка», «Виньетка».")
    name_col = headers["фамилия, имя"]
    cover_col = headers["обложка"]
    vignette_col = headers["виньетка"]
    spreads = []
    for norm, col in headers.items():
        m = re.fullmatch(r"разворот\s*(\d+)", norm)
        if m:
            spreads.append((int(m.group(1)), col, f"Разворот {int(m.group(1)):02d}"))
    spreads.sort(key=lambda x: x[0])
    if not spreads:
        errors.append("В таблице не найдено ни одного столбца «Разворот NN».")
    return header_row, name_col, cover_col, vignette_col, spreads


def scan_sources(source_dir):
    found = defaultdict(list)
    for path in source_dir.rglob("*"):
        if not path.is_file() or path.suffix.lower() not in RAW_EXTENSIONS:
            continue
        match = PHOTO_ID_RE.fullmatch(path.stem)
        if match:
            found[match.group(1)].append(path)
    return found


def run_sort(excel_path, source_dir, destination_dir, progress_cb):
    errors = []
    copied = 0
    skipped_existing = 0
    requested = 0
    wb = load_workbook(excel_path, read_only=True, data_only=True)
    if "Заказы" in wb.sheetnames:
        ws = wb["Заказы"]
    else:
        ws = wb.active
        errors.append(f"Лист «Заказы» не найден. Использован активный лист «{ws.title}».")
    header_row, name_col, cover_col, vignette_col, spreads = locate_columns(ws, errors)

    jobs = defaultdict(set)
    for row_idx in range(header_row + 1, ws.max_row + 1):
        name = ws.cell(row_idx, name_col).value
        cover = parse_ids(ws.cell(row_idx, cover_col).value, "Обложка", row_idx, errors, 1)
        vignette = parse_ids(ws.cell(row_idx, vignette_col).value, "Виньетка", row_idx, errors, 1)
        for photo_id in cover:
            jobs["Обложки"].add(photo_id)
        for photo_id in vignette:
            jobs["Виньетки"].add(photo_id)
        for _, col, folder in spreads:
            ids = parse_ids(ws.cell(row_idx, col).value, folder, row_idx, errors, 4)
            for photo_id in ids:
                jobs[folder].add(photo_id)
        if not name and (cover or vignette):
            errors.append(f"Строка {row_idx}: заполнены фотографии, но не указано имя ученика.")

    if not any(jobs.values()):
        raise ValueError("В таблице не найдено ни одного ID фотографии для сортировки.")

    progress_cb("Сканирование исходных RAW-файлов…")
    source_index = scan_sources(source_dir)
    destination_dir.mkdir(parents=True, exist_ok=True)

    for folder in sorted(jobs.keys(), key=lambda x: (0 if x == "Обложки" else 1 if x == "Виньетки" else 2, x)):
        target_dir = destination_dir / folder
        target_dir.mkdir(parents=True, exist_ok=True)
        for photo_id in sorted(jobs[folder]):
            requested += 1
            matches = source_index.get(photo_id, [])
            if not matches:
                errors.append(f"{folder}: не найден RAW-файл YR_{photo_id}.")
                continue
            if len(matches) > 1:
                names = ", ".join(p.name for p in matches)
                errors.append(f"{folder}: неоднозначное совпадение ID {photo_id}: {names}. Файл не скопирован.")
                continue
            src = matches[0]
            dst = target_dir / src.name
            if dst.exists():
                skipped_existing += 1
                continue
            try:
                shutil.copy2(src, dst)
                copied += 1
            except Exception as exc:
                errors.append(f"{folder}: ошибка копирования {src.name}: {exc}")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_csv = destination_dir / f"Отчет_сортировки_{timestamp}.csv"
    with report_csv.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow(["Сообщение"])
        for item in errors:
            writer.writerow([item])

    report_txt = destination_dir / f"Отчет_сортировки_{timestamp}.txt"
    with report_txt.open("w", encoding="utf-8") as f:
        f.write("ROSTER PHOTO SORTER\n")
        f.write(f"Дата: {datetime.now():%d.%m.%Y %H:%M:%S}\n")
        f.write(f"Найдено заданий (уникальных ID по папкам): {requested}\n")
        f.write(f"Скопировано файлов: {copied}\n")
        f.write(f"Уже существовало, пропущено без перезаписи: {skipped_existing}\n")
        f.write(f"Замечаний: {len(errors)}\n\n")
        if errors:
            f.write("\n".join(f"- {e}" for e in errors))
        else:
            f.write("Ошибок и замечаний нет.\n")
    wb.close()
    return copied, skipped_existing, errors, report_txt, report_csv


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("760x510")
        self.minsize(680, 460)
        self.configure(bg="#f4f1ec")
        self.excel = tk.StringVar()
        self.source = tk.StringVar()
        self.destination = tk.StringVar()
        self._build()

    def _build(self):
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        style.configure("TLabel", background="#f4f1ec", font=("Segoe UI", 10))
        style.configure("Title.TLabel", font=("Segoe UI", 18, "bold"), foreground="#34302c")
        style.configure("Hint.TLabel", foreground="#68615a", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI", 10), padding=7)
        outer = ttk.Frame(self, padding=22)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text="ROSTER PHOTO SORTER", style="Title.TLabel").pack(anchor="w")
        ttk.Label(outer, text="Автоматическая сортировка RAW-фотографий по заказам из Excel", style="Hint.TLabel").pack(anchor="w", pady=(3, 18))
        self._path_row(outer, "1. Excel-файл заказов (.xlsx)", self.excel, self.pick_excel, "Выбрать Excel")
        self._path_row(outer, "2. Папка с исходными RAW-файлами", self.source, self.pick_source, "Выбрать папку")
        self._path_row(outer, "3. Папка для результата", self.destination, self.pick_destination, "Выбрать папку")
        ttk.Separator(outer).pack(fill="x", pady=16)
        ttk.Label(outer, text="Исходные файлы не перемещаются и не переименовываются. Программа только копирует фотографии.", wraplength=680).pack(anchor="w")
        self.progress = ttk.Progressbar(outer, mode="indeterminate")
        self.progress.pack(fill="x", pady=(18, 8))
        self.status = tk.StringVar(value="Выберите Excel и обе папки.")
        ttk.Label(outer, textvariable=self.status, style="Hint.TLabel").pack(anchor="w")
        self.start_btn = ttk.Button(outer, text="НАЧАТЬ СОРТИРОВКУ", command=self.start)
        self.start_btn.pack(anchor="e", pady=(18, 0), ipadx=14, ipady=5)

    def _path_row(self, parent, label, variable, command, button_text):
        frame = ttk.Frame(parent)
        frame.pack(fill="x", pady=7)
        ttk.Label(frame, text=label).pack(anchor="w")
        line = ttk.Frame(frame)
        line.pack(fill="x", pady=(4, 0))
        entry = ttk.Entry(line, textvariable=variable)
        entry.pack(side="left", fill="x", expand=True, ipady=5)
        ttk.Button(line, text=button_text, command=command).pack(side="left", padx=(8, 0))

    def pick_excel(self):
        p = filedialog.askopenfilename(title="Выберите Excel с заказами", filetypes=[("Excel", "*.xlsx")])
        if p: self.excel.set(p)

    def pick_source(self):
        p = filedialog.askdirectory(title="Выберите папку с исходными RAW-файлами")
        if p: self.source.set(p)

    def pick_destination(self):
        p = filedialog.askdirectory(title="Выберите папку для результата")
        if p: self.destination.set(p)

    def start(self):
        excel = Path(self.excel.get())
        source = Path(self.source.get())
        destination = Path(self.destination.get())
        if not excel.is_file() or excel.suffix.lower() != ".xlsx":
            messagebox.showwarning("Проверьте Excel", "Выберите существующий файл .xlsx.")
            return
        if not source.is_dir():
            messagebox.showwarning("Проверьте исходную папку", "Выберите существующую папку с RAW-файлами.")
            return
        if not self.destination.get().strip():
            messagebox.showwarning("Проверьте папку результата", "Выберите папку для результата.")
            return
        if destination.resolve() == source.resolve() or source.resolve() in destination.resolve().parents:
            messagebox.showwarning("Неверная папка", "Папка результата не должна совпадать с исходной или находиться внутри неё.")
            return
        self.start_btn.configure(state="disabled")
        self.progress.start(12)
        self.status.set("Сортировка выполняется. Не закрывайте программу…")
        self.update_idletasks()
        try:
            copied, skipped, errors, report_txt, report_csv = run_sort(
                excel, source, destination, lambda msg: self.status.set(msg)
            )
            self.progress.stop()
            self.start_btn.configure(state="normal")
            self.status.set("Готово.")
            summary = (
                f"Сортировка завершена.\n\nСкопировано: {copied}\n"
                f"Уже существовало: {skipped}\nЗамечаний: {len(errors)}\n\n"
                f"Отчёты сохранены в папке результата:\n{report_txt.name}\n{report_csv.name}"
            )
            if errors:
                summary += "\n\nПроверьте отчёт: часть фотографий могла отсутствовать или иметь неоднозначный ID."
            messagebox.showinfo("Готово", summary)
        except Exception as exc:
            self.progress.stop()
            self.start_btn.configure(state="normal")
            self.status.set("Возникла ошибка.")
            details = f"{exc}\n\n{traceback.format_exc()}"
            messagebox.showerror("Ошибка сортировки", details)


if __name__ == "__main__":
    try:
        App().mainloop()
    except Exception as exc:
        messagebox.showerror(APP_TITLE, str(exc))
