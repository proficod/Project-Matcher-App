#!/usr/bin/env python3
import os
import re
import pandas as pd
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

# --- опционально rapidfuzz (быстрее/точнее), иначе difflib ---
USE_RAPID = True
try:
    from rapidfuzz import process, fuzz
except Exception:
    import difflib
    USE_RAPID = False


def normalize(s):
    if pd.isna(s):
        return ""
    s = str(s).lower()
    s = re.sub(r"[^\w\s]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def pick_column(df: pd.DataFrame):
    # эвристика: максимум уникальных значений и средняя длина строки
    candidates = []
    for c in df.columns:
        s = df[c]
        uniq = s.dropna().astype(str).nunique()
        avg_len = s.dropna().astype(str).map(len).mean() if s.dropna().size else 0
        candidates.append(((uniq, avg_len), c))
    candidates.sort(reverse=True)
    return candidates[0][1]


def get_sheet_names(path: str):
    try:
        xf = pd.ExcelFile(path)
        return xf.sheet_names
    except Exception as e:
        raise RuntimeError(f"Не удалось прочитать листы из файла:\n{path}\n\n{e}")


def read_projects(path, sheet_name=None, col_name=None):
    # читаем конкретный лист; если не задан — первый
    df = pd.read_excel(path, sheet_name=sheet_name)
    if isinstance(df, dict):
        # если sheet_name не задан и вернулся dict листов — берём первый
        first = list(df.keys())[0]
        df = df[first]
    if col_name and col_name in df.columns:
        chosen = col_name
        series = df[chosen]
    else:
        chosen = pick_column(df)
        series = df[chosen]
    series = series.dropna().astype(str)
    out = pd.DataFrame({"original": series})
    out["norm"] = out["original"].map(normalize)
    out = out.drop_duplicates(subset=["norm"]).reset_index(drop=True)
    return out, list(df.columns), chosen


def fuzzy_match(df1, df2, threshold=90, topn=1, label1="From_File1", label2="From_File2"):
    names1 = df1["norm"].tolist()
    names2 = df2["norm"].tolist()
    orig2_map = dict(zip(df2["norm"], df2["original"]))
    rows = []

    if USE_RAPID:
        for i, q in enumerate(names1):
            if not q:
                continue
            candidates = process.extract(q, names2, scorer=fuzz.token_set_ratio, limit=max(topn, 50))
            kept = [(cand, score) for cand, score, _ in candidates if score >= threshold][:topn]
            for cand, score in kept:
                rows.append({
                    label1: df1.loc[i, "original"],
                    label2: orig2_map.get(cand, cand),
                    "Similarity": float(score),
                })
    else:
        for i, q in enumerate(names1):
            if not q:
                continue
            candidates = difflib.get_close_matches(q, names2, n=max(topn, 50), cutoff=threshold/100.0)
            for cand in candidates[:topn]:
                score = difflib.SequenceMatcher(a=q, b=cand).ratio() * 100
                if score >= threshold:
                    rows.append({
                        label1: df1.loc[i, "original"],
                        label2: orig2_map.get(cand, cand),
                        "Similarity": float(round(score, 2)),
                    })

    return pd.DataFrame(rows)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Project Matcher (Excel)")
        self.geometry("820x560")

        self.file1 = tk.StringVar()
        self.file2 = tk.StringVar()
        self.sheet1 = tk.StringVar(value="")
        self.sheet2 = tk.StringVar(value="")
        self.columns1 = []
        self.columns2 = []
        self.sheets1 = []
        self.sheets2 = []
        self.col1 = tk.StringVar(value="")
        self.col2 = tk.StringVar(value="")
        self.threshold = tk.StringVar(value="90")
        self.topn = tk.StringVar(value="1")
        self.bidirectional = tk.BooleanVar(value=False)
        self.outpath = tk.StringVar(value=str(Path.home() / "Desktop" / "result.xlsx"))

        # ---- Файлы ----
        tk.Label(self, text="Первый файл (например, Tableau.xlsx):").pack(anchor="w", padx=12, pady=(12, 2))
        f1row = tk.Frame(self); f1row.pack(fill="x", padx=12)
        tk.Entry(f1row, textvariable=self.file1).pack(side="left", fill="x", expand=True)
        tk.Button(f1row, text="Выбрать…", command=self.browse_file1).pack(side="left", padx=6)

        tk.Label(self, text="Второй файл (например, Pipedrive.xlsx):").pack(anchor="w", padx=12, pady=(12, 2))
        f2row = tk.Frame(self); f2row.pack(fill="x", padx=12)
        tk.Entry(f2row, textvariable=self.file2).pack(side="left", fill="x", expand=True)
        tk.Button(f2row, text="Выбрать…", command=self.browse_file2).pack(side="left", padx=6)

        # ---- Листы ----
        sheetrow = tk.Frame(self); sheetrow.pack(fill="x", padx=12, pady=(10, 0))
        tk.Button(sheetrow, text="Определить листы", command=self.load_sheets).pack(side="left")

        self.sheets_frame = tk.Frame(self); self.sheets_frame.pack(fill="x", padx=12, pady=(8, 0))
        self.om_sheet1 = None
        self.om_sheet2 = None

        # ---- Колонки ----
        colbtnrow = tk.Frame(self); colbtnrow.pack(fill="x", padx=12, pady=(10, 0))
        tk.Button(colbtnrow, text="Определить колонки (из выбранных листов)", command=self.load_columns).pack(side="left")

        self.cols_frame = tk.Frame(self); self.cols_frame.pack(fill="x", padx=12, pady=(8, 0))
        self.om_col1 = None
        self.om_col2 = None

        # ---- Параметры ----
        thrrow = tk.Frame(self); thrrow.pack(fill="x", padx=12, pady=(12, 2))
        tk.Label(thrrow, text="Минимальный % похожести:").pack(side="left")
        tk.Entry(thrrow, width=6, textvariable=self.threshold).pack(side="left", padx=8)

        topnrow = tk.Frame(self); topnrow.pack(fill="x", padx=12, pady=(2, 2))
        tk.Label(topnrow, text="Top N похожих для каждого названия:").pack(side="left")
        tk.Entry(topnrow, width=6, textvariable=self.topn).pack(side="left", padx=8)

        tk.Checkbutton(self, text="Двусторонний поиск (и из файла 2 по файлу 1)",
                       variable=self.bidirectional).pack(anchor="w", padx=12, pady=(2, 8))

        # ---- Вывод ----
        tk.Label(self, text="Куда сохранить результат (.xlsx):").pack(anchor="w", padx=12, pady=(6, 2))
        outrow = tk.Frame(self); outrow.pack(fill="x", padx=12)
        tk.Entry(outrow, textvariable=self.outpath).pack(side="left", fill="x", expand=True)
        tk.Button(outrow, text="Выбрать…", command=self.browse_save).pack(side="left", padx=6)

        # ---- Кнопки ----
        btns = tk.Frame(self); btns.pack(pady=16)
        tk.Button(btns, text="Сопоставить", command=self.run).pack(side="left", padx=8)
        tk.Button(btns, text="Выход", command=self.destroy).pack(side="left", padx=8)

        # ---- Статус ----
        self.status = tk.StringVar(value=f"Метод похожести: {'rapidfuzz' if USE_RAPID else 'difflib'}")
        tk.Label(self, textvariable=self.status, fg="gray").pack(pady=(0, 8))

    # --------- GUI helpers ----------
    def browse_file1(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.file1.set(path)

    def browse_file2(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.file2.set(path)

    def browse_save(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile="result.xlsx"
        )
        if path:
            self.outpath.set(path)

    def _refresh_optionmenu(self, parent, var, options, existing_widget, row, label_text):
        if existing_widget:
            existing_widget.destroy()
        tk.Label(parent, text=label_text).grid(row=row, column=0, sticky="w", pady=(0, 6))
        om = tk.OptionMenu(parent, var, *options)
        om.grid(row=row, column=1, sticky="we", padx=6, pady=(0, 6))
        return om

    # --------- Load sheets ----------
    def load_sheets(self):
        f1 = self.file1.get().strip()
        f2 = self.file2.get().strip()
        if not f1 or not f2:
            messagebox.showerror("Ошибка", "Сначала выбери оба файла.")
            return
        try:
            self.sheets1 = get_sheet_names(f1)
            self.sheets2 = get_sheet_names(f2)
            if not self.sheets1 or not self.sheets2:
                raise RuntimeError("Не найдены листы в одном из файлов.")
            self.sheet1.set(self.sheets1[0])
            self.sheet2.set(self.sheets2[0])

            # Обновляем выпадающие списки листов
            self.om_sheet1 = self._refresh_optionmenu(
                self.sheets_frame, self.sheet1, self.sheets1, self.om_sheet1, 0, "Лист файла 1:"
            )
            self.om_sheet2 = self._refresh_optionmenu(
                self.sheets_frame, self.sheet2, self.sheets2, self.om_sheet2, 1, "Лист файла 2:"
            )
            self.status.set("Листы загружены. Выбери нужные и нажми «Определить колонки».")
        except Exception as e:
            messagebox.showerror("Ошибка чтения листов", str(e))

    # --------- Load columns ----------
    def load_columns(self):
        f1 = self.file1.get().strip()
        f2 = self.file2.get().strip()
        sh1 = self.sheet1.get().strip() or None
        sh2 = self.sheet2.get().strip() or None
        if not f1 or not f2:
            messagebox.showerror("Ошибка", "Сначала выбери оба файла.")
            return
        try:
            df1 = pd.read_excel(f1, sheet_name=sh1)
            if isinstance(df1, dict):  # на случай None и множественных листов
                df1 = df1[list(df1.keys())[0]]
            df2 = pd.read_excel(f2, sheet_name=sh2)
            if isinstance(df2, dict):
                df2 = df2[list(df2.keys())[0]]

            self.columns1 = list(df1.columns)
            self.columns2 = list(df2.columns)

            auto1 = pick_column(df1)
            auto2 = pick_column(df2)
            self.col1.set(auto1)
            self.col2.set(auto2)

            self.om_col1 = self._refresh_optionmenu(
                self.cols_frame, self.col1, self.columns1, self.om_col1, 0, "Колонка файла 1:"
            )
            self.om_col2 = self._refresh_optionmenu(
                self.cols_frame, self.col2, self.columns2, self.om_col2, 1, "Колонка файла 2:"
            )
            self.status.set(f"Колонки загружены. По умолчанию: 1) {auto1} | 2) {auto2}")
        except Exception as e:
            messagebox.showerror("Ошибка чтения колонок", str(e))

    # --------- Main run ----------
    def run(self):
        try:
            f1 = self.file1.get().strip()
            f2 = self.file2.get().strip()
            sh1 = self.sheet1.get().strip() or None
            sh2 = self.sheet2.get().strip() or None
            chosen1 = self.col1.get().strip() or None
            chosen2 = self.col2.get().strip() or None
            thr = int(self.threshold.get())
            topn = int(self.topn.get())
            bi = self.bidirectional.get()
            out = self.outpath.get().strip()

            if not f1 or not f2:
                messagebox.showerror("Ошибка", "Укажи оба входных файла.")
                return
            if not os.path.exists(f1) or not os.path.exists(f2):
                messagebox.showerror("Ошибка", "Один из файлов не найден.")
                return
            if not (0 <= thr <= 100):
                messagebox.showerror("Ошибка", "Порог должен быть в диапазоне 0–100.")
                return
            if topn < 1:
                messagebox.showerror("Ошибка", "Top N должен быть ≥ 1.")
                return

            self.status.set("Чтение и подготовка данных…")
            self.update_idletasks()

            t1, cols1, auto1 = read_projects(f1, sheet_name=sh1, col_name=chosen1)
            t2, cols2, auto2 = read_projects(f2, sheet_name=sh2, col_name=chosen2)

            if not chosen1: chosen1 = auto1
            if not chosen2: chosen2 = auto2

            self.status.set(f"Листы: 1) {sh1 or '(первый)'} | 2) {sh2 or '(первый)'}; "f"Колонки: 1) {chosen1} | 2) {chosen2}. Поиск совпадений…")
            self.update_idletasks()

            # Точные совпадения
            exact = t1.merge(t2, on="norm", suffixes=("_file1", "_file2"))
            exact = exact.rename(columns={
                "original_file1": "From_File1",
                "original_file2": "From_File2"
            })[["From_File1", "From_File2"]]

            # Похожие совпадения (вперёд)
            fuzzy_fwd = fuzzy_match(t1, t2, threshold=thr, topn=topn,
                                    label1="From_File1", label2="From_File2")

            # Похожие совпадения (назад), если включено
            if bi:
                fuzzy_bwd = fuzzy_match(t2, t1, threshold=thr, topn=topn,
                                        label1="From_File2", label2="From_File1")
            else:
                fuzzy_bwd = pd.DataFrame(columns=["From_File2", "From_File1", "Similarity"])

            self.status.set("Сохранение результата…")
            self.update_idletasks()

            with pd.ExcelWriter(out, engine="openpyxl") as w:
                exact.to_excel(w, index=False, sheet_name="Exact_Matches")
                fuzzy_fwd.to_excel(w, index=False, sheet_name="Fuzzy_File1_to_File2")
                if bi:
                    fuzzy_bwd.to_excel(w, index=False, sheet_name="Fuzzy_File2_to_File1")

            self.status.set(f"Готово: {out}")
            messagebox.showinfo("Успех", f"Результат сохранён:\n{out}")

        except Exception as e:
            messagebox.showerror("Ошибка", str(e))
            self.status.set("Произошла ошибка")


if __name__ == "__main__":
    app = App()
    app.mainloop()