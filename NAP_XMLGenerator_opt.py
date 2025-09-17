#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
НАП XML Генератор - пълна версия (CSV и Excel вход)

- Поддържа CSV и Excel (xls/xlsx) като вход
- Всички останали функции остават същите
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import xml.etree.ElementTree as ET
from pathlib import Path
import threading
from datetime import datetime
import json
import xml.dom.minidom as minidom
import re
import platform
import subprocess
import sys
import traceback

DEFAULT_CONFIG_FILE = "nap_config.json"
DEFAULT_OUTPUT_FOLDER = "xml_output"


def open_folder_cross_platform(path: Path):
    try:
        if platform.system() == "Windows":
            subprocess.run(["explorer", str(path)], check=False)
        elif platform.system() == "Darwin":
            subprocess.run(["open", str(path)], check=False)
        else:
            subprocess.run(["xdg-open", str(path)], check=False)
    except Exception:
        pass


def safe_print_exc():
    print(traceback.format_exc(), file=sys.stderr)


class NAPXMLGenerator:
    def __init__(self, eik: str, output_folder: str | Path = DEFAULT_OUTPUT_FOLDER):
        self.eik = str(eik).strip()
        self._validate_eik(self.eik)

        self.output_folder = Path(output_folder).expanduser().resolve()
        self.counters: dict[int, int] = {1: 1, 2: 1, 3: 1}
        self._file_pattern = re.compile(rf"^ETZ{re.escape(self.eik)}_(\d)(\d{{4}})\.xml$", re.IGNORECASE)
        self._init_counters_from_existing_files()

    def _init_counters_from_existing_files(self):
        try:
            if not self.output_folder.exists():
                return
            for p in self.output_folder.iterdir():
                if not p.is_file():
                    continue
                m = self._file_pattern.match(p.name)
                if not m:
                    continue
                doc_type = int(m.group(1))
                number = int(m.group(2))
                if number + 1 > self.counters.get(doc_type, 1):
                    self.counters[doc_type] = number + 1
        except Exception:
            safe_print_exc()

    def _validate_egn(self, egn: str) -> str:
        egns = str(egn).strip()
        if not re.fullmatch(r"\d{10}", egns):
            raise ValueError(f"ЕГН трябва да е 10 цифри, дадено: '{egn}'")
        return egns

    def _validate_eik(self, eik: str) -> str:
        eik_s = str(eik).strip()
        if not re.fullmatch(r"\d{9}|\d{13}", eik_s):
            raise ValueError(f"ЕИК трябва да бъде 9 или 13 цифри, дадено: '{eik}'")
        return eik_s

    def _safe_str(self, value, default: str = "") -> str:
        try:
            if pd.isna(value):
                return default
        except Exception:
            pass
        if value is None:
            return default
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip()

    def _format_date(self, value) -> str:
        val = self._safe_str(value, "")
        if not val:
            return ""
        if re.match(r"^\d{4}-\d{2}-\d{2}$", val):
            return val
        if "/" in val:
            parts = val.split("/")
            if len(parts) == 3:
                try:
                    m, d, y = parts
                    if len(y) == 2:
                        y = "20" + y
                    dt = datetime(year=int(y), month=int(m), day=int(d))
                    return dt.strftime("%Y-%m-%d")
                except Exception:
                    pass
                try:
                    d, m, y = parts
                    if len(y) == 2:
                        y = "20" + y
                    dt = datetime(year=int(y), month=int(m), day=int(d))
                    return dt.strftime("%Y-%m-%d")
                except Exception:
                    pass
        possible = ["%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d.%m.%Y", "%d-%m-%Y", "%m/%d/%y"]
        for fmt in possible:
            try:
                dt = datetime.strptime(val, fmt)
                return dt.strftime("%Y-%m-%d")
            except Exception:
                continue
        raise ValueError(f"Невалидна дата: '{val}'")

    def _format_code(self, value, length: int) -> str:
        val = self._safe_str(value, "")
        if val == "":
            return ""
        return val.zfill(length)

    def _generate_filename(self, doc_type: int) -> str:
        if doc_type not in (1, 2, 3):
            raise ValueError("doc_type must be 1,2 or 3")
        counter = self.counters[doc_type]
        filename = f"ETZ{self.eik}_{doc_type}{counter:04d}.xml"
        self.counters[doc_type] += 1
        return filename

    def _save_xml(self, root: ET.Element, filename: str, output_folder: Path) -> str:
        try:
            out_folder = Path(output_folder).expanduser().resolve()
            out_folder.mkdir(parents=True, exist_ok=True)
            filepath = out_folder / filename
            rough = ET.tostring(root, encoding="windows-1251")
            reparsed = minidom.parseString(rough)
            pretty = reparsed.toprettyxml(indent="  ", encoding="WINDOWS-1251")
            with open(filepath, "wb") as f:
                f.write(pretty)
            return str(filepath.name)
        except Exception:
            safe_print_exc()
            raise

    def create_xml_from_row(self, employee_data: dict, output_folder: str | Path) -> str:
        documenttype_raw = employee_data.get("documenttype", 1)
        try:
            doc_type = int(self._safe_str(documenttype_raw, "1"))
        except Exception:
            doc_type = 1
        if doc_type not in (1, 2, 3):
            raise ValueError(f"Неподдържан documenttype: {doc_type}")
        egn = self._validate_egn(self._safe_str(employee_data.get("egn")))
        firstname = self._safe_str(employee_data.get("firstname", "")).upper()
        secondname = self._safe_str(employee_data.get("secondname", "")).upper()
        thirdname = self._safe_str(employee_data.get("thirdname", "")).upper()

        root = ET.Element("etzemploy")
        ET.SubElement(root, "eik").text = self.eik
        contract = ET.SubElement(root, "contract")
        rowenum = ET.SubElement(contract, "rowenum")

        fields_common = {
            "employtype": self._format_code(employee_data.get("employtype", "1"), 2),
            "codecorrection": self._safe_str(employee_data.get("codecorrection", "0")),
            "documenttype": str(doc_type),
            "egn": egn,
            "egntype": self._safe_str(employee_data.get("egntype", "0")),
            "firstname": firstname,
            "secondname": secondname,
            "thirdname": thirdname,
            "contractdate": self._format_date(employee_data.get("contractdate")),
            "contracttype": self._format_code(employee_data.get("contracttype", "1"), 3),
            "begindate": self._format_date(employee_data.get("begindate")),
        }
        if "termdate" in employee_data and self._safe_str(employee_data.get("termdate")):
            fields_common["termdate"] = self._format_date(employee_data.get("termdate"))

        if doc_type == 1:
            fields_extra = {
                "salary": self._safe_str(employee_data.get("salary", "")),
                "codenkpd": self._format_code(employee_data.get("codenkpd", ""), 8),
                "codekid": self._format_code(employee_data.get("codekid", ""), 4),
                "codeekatte": self._format_code(employee_data.get("codeekatte", "99999"), 5),
                "codehours": self._safe_str(employee_data.get("codehours", "1")),
                "workinghours": self._safe_str(employee_data.get("workinghours", "8")),
                "vacationdays": self._safe_str(employee_data.get("vacationdays", "20")),
            }
        elif doc_type == 2:
            fields_extra = {
                "changedate": self._format_date(employee_data.get("changedate")),
                "entrydate": self._format_date(employee_data.get("entrydate")),
                "salary": self._safe_str(employee_data.get("salary", "")),
                "codenkpd": self._format_code(employee_data.get("codenkpd", ""), 8),
                "codekid": self._format_code(employee_data.get("codekid", ""), 4),
                "codeekatte": self._format_code(employee_data.get("codeekatte", "99999"), 5),
                "codehours": self._safe_str(employee_data.get("codehours", "1")),
                "workinghours": self._safe_str(employee_data.get("workinghours", "8")),
                "vacationdays": self._safe_str(employee_data.get("vacationdays", "20")),
            }
        else:
            fields_extra = {
                "usedvacation": self._safe_str(employee_data.get("usedvacation", "0")),
                "enddate": self._format_date(employee_data.get("enddate")),
                "endreason": self._format_code(employee_data.get("endreason", "0"), 3),
                "experience": self._format_code(employee_data.get("experience", "0"), 6),
            }

        combined = {**fields_common, **fields_extra}
        for fname, fval in combined.items():
            ET.SubElement(rowenum, fname).text = fval

        filename = self._generate_filename(doc_type)
        return self._save_xml(root, filename, Path(output_folder))


class NAPXMLGeneratorGUI:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("НАП XML Генератор")
        self.root.geometry("980x720")
        self.root.minsize(880, 600)

        self.excel_file_path = tk.StringVar()
        self.output_folder_path = tk.StringVar()
        self.eik = "175397143"
        self.config_file = DEFAULT_CONFIG_FILE
        self.cancel_requested = False

        self._load_settings()
        self._build_gui()
        self.log_message("Приложението стартира успешно.")

    def _load_settings(self):
        try:
            p = Path(self.config_file)
            if p.exists():
                with p.open("r", encoding="utf-8") as f:
                    cfg = json.load(f)
                    if cfg.get("output_folder"):
                        self.output_folder_path.set(cfg.get("output_folder"))
        except Exception:
            safe_print_exc()

    def _save_settings(self):
        try:
            cfg = {"output_folder": self.output_folder_path.get()}
            with open(self.config_file, "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
        except Exception:
            safe_print_exc()

    def _build_gui(self):
        frame = ttk.Frame(self.root, padding=12)
        frame.grid(sticky=(tk.N, tk.S, tk.E, tk.W))
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        header = ttk.Frame(frame)
        header.grid(row=0, column=0, columnspan=3, sticky=(tk.W, tk.E))
        ttk.Label(header, text="🏢 НАП XML Генератор", font=("Segoe UI", 18, "bold")).pack(anchor=tk.W)
        ttk.Label(header, text=f"ЕИК: {self.eik}", font=("Segoe UI", 10, "bold"), foreground="blue").pack(anchor=tk.W)
        ttk.Separator(frame).grid(row=1, column=0, columnspan=3, sticky=(tk.E, tk.W), pady=6)

        files_frame = ttk.LabelFrame(frame, text="Файлове", padding=8)
        files_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=8)
        files_frame.columnconfigure(1, weight=1)

        ttk.Label(files_frame, text="CSV/Excel файл:").grid(row=0, column=0, sticky=tk.W, padx=4, pady=6)
        entry_file = ttk.Entry(files_frame, textvariable=self.excel_file_path, state="readonly")
        entry_file.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=4)
        ttk.Button(files_frame, text="📁 Избери файл", command=self.select_input_file).grid(row=0, column=2, padx=4)

        ttk.Label(files_frame, text="Изходна папка:").grid(row=1, column=0, sticky=tk.W, padx=4, pady=6)
        entry_out = ttk.Entry(files_frame, textvariable=self.output_folder_path)
        entry_out.grid(row=1, column=1, sticky=(tk.W, tk.E), padx=4)
        ttk.Button(files_frame, text="📁 Избери папка", command=self.select_output_folder).grid(row=1, column=2, padx=4)

        ctrl = ttk.Frame(frame)
        ctrl.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)

        self.btn_preview = ttk.Button(ctrl, text="👁 Преглед на данните", command=self.preview_data)
        self.btn_preview.pack(side=tk.LEFT, padx=6)

        self.btn_generate = ttk.Button(ctrl, text="⚡ Генерирай XML файлове", command=self.generate_xml_files)
        self.btn_generate.pack(side=tk.LEFT, padx=6)

        self.btn_cancel = ttk.Button(ctrl, text="⏹️ Спри", command=self.request_cancel)
        self.btn_cancel.pack(side=tk.LEFT, padx=6)

        self.btn_open_out = ttk.Button(ctrl, text="📂 Отвори папката", command=self.open_output_folder)
        self.btn_open_out.pack(side=tk.LEFT, padx=6)

        self.btn_help = ttk.Button(ctrl, text="❓ Помощ", command=self.show_help)
        self.btn_help.pack(side=tk.LEFT, padx=6)

        self.btn_exit = ttk.Button(ctrl, text="❌ Изход", command=self.on_exit)
        self.btn_exit.pack(side=tk.RIGHT, padx=6)

        progress_frame = ttk.Frame(frame)
        progress_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=6)
        self.progress_var = tk.DoubleVar(value=0.0)
        self.progress = ttk.Progressbar(progress_frame, variable=self.progress_var, maximum=100)
        self.progress.pack(fill=tk.X, padx=4)
        self.progress_label = ttk.Label(progress_frame, text="")
        self.progress_label.pack(anchor=tk.W, padx=4)

        log_frame = ttk.LabelFrame(frame, text="Лог", padding=6)
        log_frame.grid(row=5, column=0, columnspan=3, sticky=(tk.N, tk.S, tk.E, tk.W), pady=8)
        frame.rowconfigure(5, weight=1)
        frame.columnconfigure(1, weight=1)

        self.log_text = scrolledtext.ScrolledText(log_frame, height=18, font=("Consolas", 10))
        self.log_text.pack(fill=tk.BOTH, expand=True)
        self.status_var = tk.StringVar(value="Готов")
        status = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W, padding=4)
        status.grid(row=2, column=0, sticky=(tk.E, tk.W))

    def log_message(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{ts}] {msg}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def select_input_file(self):
        p = filedialog.askopenfilename(
            title="Избери CSV/Excel файл",
            filetypes=[("CSV файлове", "*.csv"), ("Excel файлове", "*.xls;*.xlsx"), ("Всички файлове", "*.*")]
        )
        if p:
            self.excel_file_path.set(p)
            self.log_message(f"Избран файл: {Path(p).name}")
            self.status_var.set(f"Файл: {Path(p).name}")

    def select_output_folder(self):
        p = filedialog.askdirectory(title="Избери изходна папка")
        if p:
            self.output_folder_path.set(p)
            self._save_settings()
            self.log_message(f"Изходна папка: {p}")

    def open_output_folder(self):
        p = self.output_folder_path.get()
        if not p:
            messagebox.showinfo("Инфо", "Моля, изберете изходна папка първо.")
            return
        open_folder_cross_platform(Path(p))
        self.log_message("Отворена папка: " + str(p))

    def show_help(self):
        help_text = (
            "НАП XML Генератор - помощ\n\n"
            "Поддържани входни файлове:\n- CSV (различни енкодинги)\n- Excel (xls/xlsx)\n\n"
            "Стъпки:\n"
            "1) Изберете файл с данни (CSV или Excel).\n"
            "2) Изберете изходна папка.\n"
            "3) Използвайте 'Преглед на данните'.\n"
            "4) Натиснете 'Генерирай XML файлове'.\n\n"
            "Бележки: XML файловете са WINDOWS-1251, pretty-printed, именуване ETZ<ЕИК>_<тип><nnnn>.xml\n"
        )
        help_win = tk.Toplevel(self.root)
        help_win.title("Помощ")
        help_win.geometry("700x400")
        txt = scrolledtext.ScrolledText(help_win, wrap=tk.WORD)
        txt.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        txt.insert(tk.END, help_text)
        txt.configure(state="disabled")
        ttk.Button(help_win, text="Затвори", command=help_win.destroy).pack(pady=6)

    def load_data(self) -> pd.DataFrame:
        path = self.excel_file_path.get()
        if not path:
            raise FileNotFoundError("Не е избран входен файл.")
        p = Path(path)
        if not p.exists():
            raise FileNotFoundError("Файлът не съществува.")

        ext = p.suffix.lower()
        if ext in [".xls", ".xlsx"]:
            df = pd.read_excel(p, dtype=str)
            self.log_message("Excel зареден успешно.")
            return df
        else:
            encodings = ["utf-8", "windows-1251", "cp1252", "iso-8859-1"]
            last_exc = None
            for enc in encodings:
                try:
                    df = pd.read_csv(p, encoding=enc, dtype=str)
                    self.log_message(f"CSV зареден с encoding={enc}")
                    return df
                except Exception as e:
                    last_exc = e
                    continue
            raise last_exc if last_exc else Exception("Неуспешно четене на CSV.")

    def preview_data(self):
        try:
            df = self.load_data()
        except Exception as e:
            messagebox.showerror("Грешка при зареждане", str(e))
            self.log_message(f"Грешка при зареждане: {e}")
            return
        pv = tk.Toplevel(self.root)
        pv.title("Преглед на данните (първи 50 реда)")
        pv.geometry("1100x700")
        info = ttk.Label(pv, text=f"Редове: {len(df)} | Колони: {len(df.columns)}")
        info.pack(anchor=tk.W, padx=8, pady=6)
        tree_frame = ttk.Frame(pv)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        cols = list(df.columns)
        tree = ttk.Treeview(tree_frame, columns=cols, show="headings")
        vsb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=150, minwidth=80)
        for idx, row in df.head(50).iterrows():
            vals = [str(row.get(c, ""))[:200] for c in cols]
            tree.insert("", tk.END, values=vals)

    def request_cancel(self):
        self.cancel_requested = True
        self.log_message("Прекратяване...")

    def generate_xml_files(self):
        if not self.excel_file_path.get():
            messagebox.showerror("Грешка", "Моля, изберете входен файл.")
            return
        if not self.output_folder_path.get():
            messagebox.showerror("Грешка", "Моля, изберете изходна папка.")
            return
        self._save_settings()
        self.cancel_requested = False
        self.btn_generate.configure(state="disabled")
        self.progress_var.set(0)
        threading.Thread(target=self._generate_thread, daemon=True).start()

    def _generate_thread(self):
        try:
            df = self.load_data()
        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("Грешка", str(e)))
            self.log_message(str(e))
            self.root.after(0, lambda: self.btn_generate.configure(state="normal"))
            return
        total = len(df)
        gen = NAPXMLGenerator(self.eik, self.output_folder_path.get() or DEFAULT_OUTPUT_FOLDER)
        generated = []
        for idx, row in df.iterrows():
            if self.cancel_requested:
                break
            try:
                rowd = {k: v for k, v in row.to_dict().items() if pd.notna(v)}
                fname = gen.create_xml_from_row(rowd, Path(self.output_folder_path.get()))
                generated.append(fname)
                self.root.after(0, lambda f=fname: self.log_message(f"✅ {f}"))
            except Exception as e:
                self.root.after(0, lambda m=str(e): self.log_message("❌ " + m))
            progress = ((idx + 1) / total) * 100
            self.root.after(0, lambda p=progress: self.progress_var.set(p))
        self.root.after(0, lambda: self.btn_generate.configure(state="normal"))
        if generated:
            messagebox.showinfo("Готово", f"Генерирани {len(generated)} файла.")
        else:
            messagebox.showinfo("Готово", "Няма генерирани файлове.")

    def on_exit(self):
        self._save_settings()
        self.root.quit()
        self.root.destroy()


def main():
    root = tk.Tk()
    style = ttk.Style()
    if "vista" in style.theme_names():
        style.theme_use("vista")
    elif "clam" in style.theme_names():
        style.theme_use("clam")
    app = NAPXMLGeneratorGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
