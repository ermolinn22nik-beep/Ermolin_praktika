# -*- coding: utf-8 -*-
"""
Телефонный справочник.
Объединяет 3 файла, чистит данные, исправляет пол по отчеству,
извлекает номера из текстовых сообщений, считает статистику.
"""

import os
import re
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import pandas as pd

# ---------- ПУТИ К ФАЙЛАМ ----------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")

FILE_FIO = os.path.join(DATA_DIR, "Данные (ФИО) (1).xlsx")
FILE_PHONE = os.path.join(DATA_DIR, "Данные (ID, phone) (1).xlsx")
FILE_MSG = os.path.join(DATA_DIR, "Текстовые сообщения (1) (1).xlsx")


# ---------- НОРМАЛИЗАЦИЯ ТЕЛЕФОНА ----------
def normalize_phone(p):
    """Возвращает (нормализованный номер или None, статус)."""
    if p is None or (isinstance(p, float) and pd.isna(p)):
        return None, "пусто"
    d = re.sub(r"\D", "", str(p))
    if not d:
        return None, "пусто"
    if len(d) == 10:
        d = "7" + d
    if len(d) == 11 and d[0] == "8":
        d = "7" + d[1:]
    if len(d) == 11 and d[0] == "7":
        # подозрительные: 777... и т.п.
        if d.startswith("777"):
            return d, "подозрительный"
        return d, "ok"
    return None, f"некорректный (цифр: {len(d)})"


# ---------- ИСПРАВЛЕНИЕ ПОЛА ----------
def fix_gender(fio, gender):
    """Возвращает (пол, группа)."""
    fio = "" if pd.isna(fio) else str(fio).strip()
    if " и " in fio.lower():
        return "—", "Семья"
    parts = fio.split()
    # отчество
    if len(parts) >= 3:
        otch = parts[2].lower()
        if otch.endswith(("ович", "евич", "ич")):
            return "М", "Мужчины"
        if otch.endswith(("овна", "евна", "ична", "инична")):
            return "Ж", "Женщины"
    # фамилия
    if parts:
        fam = parts[0].lower()
        if fam.endswith(("ова", "ева", "ина", "ына", "ская")):
            return "Ж", "Женщины"
    # имя на -а/-я
    if len(parts) >= 2 and parts[1].lower().endswith(("а", "я")):
        return "Ж", "Женщины"
    # оставляем исходный
    g = "" if pd.isna(gender) else str(gender).strip().upper()
    if g in ("М", "M"):
        return "М", "Мужчины"
    if g in ("Ж", "F"):
        return "Ж", "Женщины"
    return "—", "Не определено"


# ---------- ИЗВЛЕЧЕНИЕ НОМЕРОВ ИЗ ТЕКСТА ----------
PHONE_RE = re.compile(r"(?:\+?7|8)?[\s\-\(\)]*\d[\d\s\-\(\)]{8,14}\d")


def extract_phones(text):
    if pd.isna(text):
        return []
    res = []
    for m in PHONE_RE.finditer(str(text)):
        n, st = normalize_phone(m.group(0))
        if n:
            res.append(n)
    return list(dict.fromkeys(res))


# ---------- ЗАГРУЗКА И ОБЪЕДИНЕНИЕ ----------
def load_data():
    df_fio = pd.read_excel(FILE_FIO)
    df_phone = pd.read_excel(FILE_PHONE)
    df_msg = pd.read_excel(FILE_MSG)

    # приводим ID к int
    for df in (df_fio, df_phone):
        df["ID"] = pd.to_numeric(df["ID"], errors="coerce")

    # --- ФИО: убираем пустые ФИО и дубли ---
    df_fio = df_fio.dropna(subset=["ID", "ФИО"])
    df_fio["ФИО"] = df_fio["ФИО"].astype(str).str.strip()
    df_fio = df_fio[df_fio["ФИО"] != ""]

    # исправляем пол и группу
    fixed = df_fio.apply(lambda r: fix_gender(r["ФИО"], r.get("Пол")), axis=1)
    df_fio["Пол_испр"] = [x[0] for x in fixed]
    df_fio["Группа"] = [x[1] for x in fixed]

    # схлопываем дубли ФИО: берём первую запись, но дату — самую позднюю (1990 > 1970)
    df_fio["Дата рождения"] = pd.to_datetime(df_fio["Дата рождения"], errors="coerce")
    df_fio = df_fio.sort_values("Дата рождения", ascending=False)
    df_fio = df_fio.drop_duplicates(subset=["ФИО"], keep="first")

    # --- ТЕЛЕФОНЫ ---
    df_phone["Номер телефона"] = df_phone["Номер телефона"].astype(str)
    norm = df_phone["Номер телефона"].apply(normalize_phone)
    df_phone["Телефон"] = [x[0] for x in norm]
    df_phone["Статус номера"] = [x[1] for x in norm]
    df_phone = df_phone.dropna(subset=["ID"])
    # объединяем несколько номеров на один ID
    phones_by_id = df_phone.groupby("ID").agg({
        "Телефон": lambda s: ", ".join([x for x in s.dropna().astype(str).unique()]),
        "Статус номера": lambda s: ", ".join(sorted(set(s.dropna().astype(str)))),
    }).reset_index()

    # --- ТЕКСТОВЫЕ СООБЩЕНИЯ ---
    msg_col = df_msg.columns[0]
    df_msg[msg_col] = df_msg[msg_col].astype(str)
    # словарь номер -> комментарий
    phone_to_msg = {}
    for text in df_msg[msg_col]:
        for ph in extract_phones(text):
            phone_to_msg.setdefault(ph, []).append(text.strip())

    # --- ОБЪЕДИНЕНИЕ ---
    df = df_fio.merge(phones_by_id, on="ID", how="left")

    # комментарий и флаг "просил удалить"
    def find_comment(phone_str):
        if pd.isna(phone_str) or not phone_str:
            return "", "Нет"
        for ph in str(phone_str).split(","):
            ph = ph.strip()
            if ph in phone_to_msg:
                return " | ".join(phone_to_msg[ph])[:300], "Да"
        return "", "Нет"

    comments = df["Телефон"].apply(find_comment)
    df["Комментарий"] = [c[0] for c in comments]
    df["Просил удалить"] = [c[1] for c in comments]

    # возраст
    today = pd.Timestamp.today()
    df["Возраст"] = df["Дата рождения"].apply(
        lambda d: int((today - d).days // 365) if pd.notna(d) else None
    )

    # возрастная группа
    def age_group(a):
        if a is None or pd.isna(a):
            return "Неизвестно"
        a = int(a)
        if a < 18: return "до 18"
        if a <= 25: return "18–25"
        if a <= 35: return "26–35"
        if a <= 45: return "36–45"
        if a <= 55: return "46–55"
        if a <= 65: return "56–65"
        return "66+"

    df["Возрастная группа"] = df["Возраст"].apply(age_group)

    # чистим служебные колонки
    df = df.rename(columns={"Пол_испр": "Пол"})
    df = df[["ID", "ФИО", "Пол", "Дата рождения", "Возраст",
             "Возрастная группа", "Телефон", "Статус номера",
             "Группа", "Комментарий", "Просил удалить"]]
    df["Дата рождения"] = df["Дата рождения"].dt.strftime("%Y-%m-%d")
    df = df.fillna("")
    return df


# ---------- ИНТЕРФЕЙС ----------
class App(tk.Tk):
    def __init__(self, df):
        super().__init__()
        self.df = df
        self.title("Телефонный справочник")
        self.geometry("1200x650")

        ico = os.path.join(BASE_DIR, "phone.ico")
        if os.path.exists(ico):
            try:
                self.iconbitmap(ico)
            except Exception:
                pass

        # ---- верхняя панель ----
        top = tk.Frame(self)
        top.pack(fill="x", padx=8, pady=6)

        tk.Label(top, text="Поиск:").pack(side="left")
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self.refresh())
        tk.Entry(top, textvariable=self.search_var, width=30).pack(side="left", padx=4)

        tk.Label(top, text="Группа:").pack(side="left", padx=(12, 0))
        self.group_var = tk.StringVar(value="Все")
        ttk.Combobox(top, textvariable=self.group_var, width=14,
                     values=["Все", "Мужчины", "Женщины", "Семья", "Не определено"]
                     ).pack(side="left", padx=4)
        self.group_var.trace_add("write", lambda *_: self.refresh())

        tk.Label(top, text="Удаление:").pack(side="left", padx=(12, 0))
        self.del_var = tk.StringVar(value="Все")
        ttk.Combobox(top, textvariable=self.del_var, width=8,
                     values=["Все", "Да", "Нет"]).pack(side="left", padx=4)
        self.del_var.trace_add("write", lambda *_: self.refresh())

        tk.Button(top, text="Статистика", command=self.show_stats).pack(side="left", padx=(12, 0))
        tk.Button(top, text="Экспорт в Excel", command=self.export).pack(side="left", padx=4)

        # ---- таблица ----
        cols = list(df.columns)
        self.tree = ttk.Treeview(self, columns=cols, show="headings")
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=120, anchor="w")
        self.tree.column("ФИО", width=260)
        self.tree.column("Комментарий", width=300)
        self.tree.column("Телефон", width=140)

        vsb = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        vsb.pack(side="right", fill="y", pady=8)

        self.refresh()

    def refresh(self):
        q = self.search_var.get().lower().strip()
        g = self.group_var.get()
        d = self.del_var.get()

        data = self.df
        if q:
            mask = data.apply(lambda r: q in str(r).lower(), axis=1)
            data = data[mask]
        if g != "Все":
            data = data[data["Группа"] == g]
        if d != "Все":
            data = data[data["Просил удалить"] == d]

        self.tree.delete(*self.tree.get_children())
        for _, row in data.iterrows():
            self.tree.insert("", "end", values=[row[c] for c in data.columns])

    def show_stats(self):
        win = tk.Toplevel(self)
        win.title("Статистика")
        win.geometry("500x500")

        tk.Label(win, text="По возрастным группам", font=("Arial", 11, "bold")).pack(pady=6)
        age = self.df["Возрастная группа"].value_counts()
        txt = tk.Text(win, height=10, width=50)
        txt.pack(padx=8)
        for k, v in age.items():
            txt.insert("end", f"{k}: {v}\n")

        tk.Label(win, text="По классификации", font=("Arial", 11, "bold")).pack(pady=6)
        grp = self.df["Группа"].value_counts()
        txt2 = tk.Text(win, height=8, width=50)
        txt2.pack(padx=8)
        for k, v in grp.items():
            txt2.insert("end", f"{k}: {v}\n")

    def export(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="справочник.xlsx",
        )
        if path:
            self.df.to_excel(path, index=False)
            messagebox.showinfo("Готово", f"Сохранено: {path}")


def main():
    df = load_data()
    app = App(df)
    app.mainloop()


if __name__ == "__main__":
    main()