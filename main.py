from __future__ import annotations

import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path

from docx import Document
from analyzer import analyze_document, format_report
from formatter import PROFILES, format_document


BG = "#F3F6FB"
PANEL = "#FFFFFF"
NAV = "#17243A"
NAV_MUTED = "#AAB8CC"
TEXT = "#1D2A3B"
MUTED = "#718096"
ACCENT = "#3978D4"
ACCENT_DARK = "#2863B5"
SUCCESS = "#16845B"
WARNING = "#C47A16"
BORDER = "#E2E8F0"


class DocumentFormatterApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DocStyle — оформление документов")
        self.geometry("1120x760")
        self.minsize(980, 660)
        self.configure(bg=BG)
        self.current_path: Path | None = None
        self.last_report = []
        self.profile_var = tk.StringVar(value="Методические указания МИРЭА")
        self._setup_styles()
        self._build_ui()

    def _setup_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TCombobox", padding=8, fieldbackground="white",
                        background="white", foreground=TEXT)
        style.configure("Treeview", background="white", fieldbackground="white",
                        foreground=TEXT, rowheight=32, borderwidth=0,
                        font=("Segoe UI", 10))
        style.configure("Treeview.Heading", background="#F5F7FA",
                        foreground="#526174", font=("Segoe UI", 9, "bold"),
                        relief="flat", padding=8)
        style.map("Treeview", background=[("selected", "#E7F0FF")],
                  foreground=[("selected", TEXT)])

    def _build_ui(self):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        sidebar = tk.Frame(self, bg=NAV, width=235)
        sidebar.grid(row=0, column=0, sticky="ns")
        sidebar.grid_propagate(False)

        brand = tk.Frame(sidebar, bg=NAV)
        brand.pack(fill="x", padx=22, pady=(26, 34))
        logo = tk.Canvas(brand, width=38, height=38, bg=NAV, highlightthickness=0)
        logo.pack(side="left")
        logo.create_rounded_rectangle = None
        logo.create_rectangle(7, 4, 29, 33, outline="#8BB8FF", width=2, fill="")
        logo.create_line(12, 12, 24, 12, fill="#8BB8FF", width=2)
        logo.create_line(12, 18, 24, 18, fill="#8BB8FF", width=2)
        logo.create_line(12, 24, 21, 24, fill="#8BB8FF", width=2)
        brand_text = tk.Frame(brand, bg=NAV)
        brand_text.pack(side="left", padx=10)
        tk.Label(brand_text, text="DocStyle", bg=NAV, fg="white",
                 font=("Segoe UI", 17, "bold")).pack(anchor="w")
        tk.Label(brand_text, text="DOCUMENT TOOLS", bg=NAV, fg=NAV_MUTED,
                 font=("Segoe UI", 7, "bold")).pack(anchor="w")

        tk.Label(sidebar, text="РАБОЧЕЕ ПРОСТРАНСТВО", bg=NAV, fg="#7F91AA",
                 font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=22, pady=(0, 12))
        self._nav_item(sidebar, "▣", "Оформление", active=True)
        self._nav_item(sidebar, "✓", "Проверка")
        self._nav_item(sidebar, "▤", "Отчёт")
        tk.Frame(sidebar, bg="#2B3A51", height=1).pack(fill="x", padx=20, pady=22)
        tk.Label(sidebar, text="ПРОФИЛЬ", bg=NAV, fg="#7F91AA",
                 font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=22, pady=(0, 10))
        tk.Label(sidebar, text="DOCX · локальная обработка", bg=NAV,
                 fg=NAV_MUTED, font=("Segoe UI", 9)).pack(anchor="w", padx=22)
        bottom = tk.Frame(sidebar, bg=NAV)
        bottom.pack(side="bottom", fill="x", padx=22, pady=22)
        tk.Label(bottom, text="Версия 1.0.0", bg=NAV, fg="#7F91AA",
                 font=("Segoe UI", 9)).pack(anchor="w")
        tk.Label(bottom, text="Файлы остаются на вашем компьютере",
                 bg=NAV, fg="#7F91AA", font=("Segoe UI", 8),
                 wraplength=185, justify="left").pack(anchor="w", pady=(5, 0))

        main = tk.Frame(self, bg=BG)
        main.grid(row=0, column=1, sticky="nsew", padx=30, pady=26)
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(4, weight=1)

        header = tk.Frame(main, bg=BG)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 22))
        tk.Label(header, text="Оформление документа", bg=BG, fg=TEXT,
                 font=("Segoe UI", 23, "bold")).pack(anchor="w")
        tk.Label(header, text="Проверьте параметры и приведите DOCX к выбранным требованиям.",
                 bg=BG, fg=MUTED, font=("Segoe UI", 10)).pack(anchor="w", pady=(5, 0))

        self.file_card = tk.Frame(main, bg=PANEL, highlightbackground=BORDER,
                                  highlightthickness=1)
        self.file_card.grid(row=1, column=0, sticky="ew", pady=(0, 15))
        self.file_card.grid_columnconfigure(0, weight=1)
        file_inner = tk.Frame(self.file_card, bg=PANEL)
        file_inner.pack(fill="x", padx=20, pady=18)
        left = tk.Frame(file_inner, bg=PANEL)
        left.pack(side="left", fill="x", expand=True)
        tk.Label(left, text="ИСХОДНЫЙ ФАЙЛ", bg=PANEL, fg=MUTED,
                 font=("Segoe UI", 8, "bold")).pack(anchor="w")
        self.file_name = tk.Label(left, text="Документ не выбран", bg=PANEL,
                                  fg=TEXT, font=("Segoe UI", 12, "bold"))
        self.file_name.pack(anchor="w", pady=(5, 2))
        self.file_detail = tk.Label(left, text="Выберите документ формата .docx",
                                    bg=PANEL, fg=MUTED, font=("Segoe UI", 9))
        self.file_detail.pack(anchor="w")
        self.choose_btn = tk.Button(file_inner, text="Выбрать DOCX",
                                    command=self.choose_file, bg="#EAF1FC",
                                    fg=ACCENT_DARK, activebackground="#DCE9FC",
                                    activeforeground=ACCENT_DARK, relief="flat",
                                    bd=0, padx=18, pady=11,
                                    font=("Segoe UI", 9, "bold"), cursor="hand2")
        self.choose_btn.pack(side="right", padx=(15, 0))

        profile_card = tk.Frame(main, bg=PANEL, highlightbackground=BORDER,
                                highlightthickness=1)
        profile_card.grid(row=2, column=0, sticky="ew", pady=(0, 15))
        profile_inner = tk.Frame(profile_card, bg=PANEL)
        profile_inner.pack(fill="x", padx=20, pady=16)
        tk.Label(profile_inner, text="ПРОФИЛЬ ОФОРМЛЕНИЯ", bg=PANEL,
                 fg=MUTED, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        row = tk.Frame(profile_inner, bg=PANEL)
        row.pack(fill="x", pady=(8, 0))
        self.profile_box = ttk.Combobox(row, textvariable=self.profile_var,
                                        values=list(PROFILES.keys()),
                                        state="readonly", width=36)
        self.profile_box.pack(side="left")
        tk.Label(row, text="Профиль задаёт шрифт, интервалы, поля и отступы.",
                 bg=PANEL, fg=MUTED, font=("Segoe UI", 9)).pack(side="left", padx=14)

        actions = tk.Frame(main, bg=BG)
        actions.grid(row=3, column=0, sticky="ew", pady=(0, 15))
        self.check_btn = tk.Button(actions, text="Проверить документ",
                                   command=self.check_document, bg="#FFFFFF",
                                   fg=TEXT, activebackground="#F4F7FB",
                                   relief="flat", highlightbackground=BORDER,
                                   highlightthickness=1, padx=17, pady=12,
                                   font=("Segoe UI", 9, "bold"), cursor="hand2")
        self.check_btn.pack(side="left")
        self.format_btn = tk.Button(actions, text="Применить оформление",
                                    command=self.apply_format, bg=ACCENT,
                                    fg="white", activebackground=ACCENT_DARK,
                                    activeforeground="white", relief="flat",
                                    padx=20, pady=12, font=("Segoe UI", 9, "bold"),
                                    cursor="hand2")
        self.format_btn.pack(side="left", padx=10)
        self.status = tk.Label(actions, text="Ожидание файла", bg=BG, fg=MUTED,
                               font=("Segoe UI", 9))
        self.status.pack(side="right")

        results = tk.Frame(main, bg=PANEL, highlightbackground=BORDER,
                           highlightthickness=1)
        results.grid(row=4, column=0, sticky="nsew")
        results.grid_columnconfigure(0, weight=1)
        results.grid_rowconfigure(1, weight=1)
        result_header = tk.Frame(results, bg=PANEL)
        result_header.grid(row=0, column=0, sticky="ew", padx=20, pady=(16, 10))
        tk.Label(result_header, text="Результаты проверки", bg=PANEL, fg=TEXT,
                 font=("Segoe UI", 13, "bold")).pack(side="left")
        self.summary = tk.Label(result_header, text="Пока нет данных", bg=PANEL,
                                fg=MUTED, font=("Segoe UI", 9))
        self.summary.pack(side="right")

        columns = ("status", "parameter", "actual", "expected")
        self.tree = ttk.Treeview(results, columns=columns, show="headings",
                                 selectmode="browse")
        self.tree.heading("status", text="СТАТУС")
        self.tree.heading("parameter", text="ПАРАМЕТР")
        self.tree.heading("actual", text="ТЕКУЩЕЕ ЗНАЧЕНИЕ")
        self.tree.heading("expected", text="ТРЕБУЕТСЯ")
        self.tree.column("status", width=95, anchor="center")
        self.tree.column("parameter", width=230)
        self.tree.column("actual", width=240)
        self.tree.column("expected", width=240)
        self.tree.grid(row=1, column=0, sticky="nsew", padx=15, pady=(0, 10))
        self.tree.tag_configure("ok", foreground=SUCCESS)
        self.tree.tag_configure("issue", foreground=WARNING)
        self.tree.tag_configure("info", foreground=MUTED)

        footer = tk.Frame(results, bg="#F8FAFD")
        footer.grid(row=2, column=0, sticky="ew")
        tk.Label(footer, text="Проверка носит технический характер: профиль не заменяет требования вашей кафедры.",
                 bg="#F8FAFD", fg=MUTED, font=("Segoe UI", 8)).pack(anchor="w", padx=18, pady=10)

    def _nav_item(self, parent, symbol, label, active=False):
        frame = tk.Frame(parent, bg="#263B59" if active else NAV)
        frame.pack(fill="x", padx=12, pady=3)
        tk.Label(frame, text=symbol, bg=frame["bg"],
                 fg="#9FC4FF" if active else NAV_MUTED,
                 font=("Segoe UI", 13), width=3).pack(side="left", padx=(8, 0), pady=10)
        tk.Label(frame, text=label, bg=frame["bg"],
                 fg="white" if active else NAV_MUTED,
                 font=("Segoe UI", 10, "bold" if active else "normal")).pack(side="left", pady=10)

    def choose_file(self):
        filename = filedialog.askopenfilename(
            title="Выберите документ Word",
            filetypes=[("Документы Word", "*.docx")])
        if not filename:
            return
        self.current_path = Path(filename)
        self.file_name.config(text=self.current_path.name)
        size = self.current_path.stat().st_size / 1024
        self.file_detail.config(text=f"{self.current_path.parent} · {size:.1f} КБ")
        self.status.config(text="Файл загружен", fg=SUCCESS)
        self._clear_results()

    def _clear_results(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.summary.config(text="Проверка ещё не выполнялась")

    def check_document(self):
        if not self._ensure_file():
            return
        try:
            doc = Document(str(self.current_path))
            self.last_report = analyze_document(doc, self.profile_var.get())
            self._show_report(self.last_report)
            issues = sum(1 for x in self.last_report if x["status"] == "Нужно исправить")
            self.status.config(text="Проверка завершена", fg=SUCCESS)
            self.summary.config(text=f"Параметров: {len(self.last_report)} · замечаний: {issues}")
        except Exception as exc:
            messagebox.showerror("Не удалось проверить файл",
                                 f"Файл не удалось прочитать.\n\n{exc}")

    def _show_report(self, report):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for item in report:
            tag = "ok" if item["status"] == "Соответствует" else "issue"
            self.tree.insert("", "end",
                             values=(item["status"], item["parameter"],
                                     item["actual"], item["expected"]), tags=(tag,))

    def apply_format(self):
        if not self._ensure_file():
            return
        output = filedialog.asksaveasfilename(
            title="Сохранить оформленный документ",
            initialfile=f"{self.current_path.stem}_оформленный.docx",
            defaultextension=".docx",
            filetypes=[("Документы Word", "*.docx")])
        if not output:
            return
        try:
            doc = Document(str(self.current_path))
            format_document(doc, self.profile_var.get())
            doc.save(output)
            self.status.config(text="Оформленная копия сохранена", fg=SUCCESS)
            messagebox.showinfo("Готово",
                                f"Оформленная копия сохранена:\n{output}\n\n"
                                "Исходный файл не изменён.")
            self.current_path = Path(output)
            self.file_name.config(text=self.current_path.name)
            self.file_detail.config(text=str(self.current_path.parent))
            self.check_document()
        except Exception as exc:
            messagebox.showerror("Ошибка форматирования",
                                 f"Не удалось сохранить документ.\n\n{exc}")

    def _ensure_file(self):
        if not self.current_path:
            messagebox.showwarning("Нет документа", "Сначала выберите файл DOCX.")
            return False
        if not self.current_path.exists():
            messagebox.showerror("Файл не найден", "Выбранный файл больше не существует.")
            return False
        if self.current_path.suffix.lower() != ".docx":
            messagebox.showwarning("Неверный формат", "Поддерживаются только файлы .docx.")
            return False
        return True


if __name__ == "__main__":
    app = DocumentFormatterApp()
    app.mainloop()
