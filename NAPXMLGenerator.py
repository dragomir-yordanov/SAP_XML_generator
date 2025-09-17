import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import xml.etree.ElementTree as ET
import os
import threading
from datetime import datetime
import json
import xml.dom.minidom as minidom
import re

class NAPXMLGenerator:

    def __init__(self, eik, output_folder="xml_output"):
        self.eik = str(eik)
        self.output_folder = os.path.abspath(output_folder)
        self.counters = {1: 1, 2: 1, 3: 1}
        self._init_counters_from_existing_files()

    def _init_counters_from_existing_files(self):
        """Проверява кои файлове вече има в папката и наглася броячите"""
        if not os.path.exists(self.output_folder):
            return

        import re
        pattern = re.compile(rf"^ETZ{self.eik}_(\d)(\d{{4}})\.xml$")
        for fname in os.listdir(self.output_folder):
            match = pattern.match(fname)
            if match:
                doc_type = int(match.group(1))
                number = int(match.group(2))
                if number + 1 > self.counters[doc_type]:
                    self.counters[doc_type] = number + 1
    
    def create_xml_base(self, employee_data, document_type):
        """Създава базовата XML структура"""
        root = ET.Element("etzemploy")
        
        # EIK елемент
        eik_elem = ET.SubElement(root, "eik")
        eik_elem.text = self.eik
        
        # Contract елемент
        contract = ET.SubElement(root, "contract")
        rowenum = ET.SubElement(contract, "rowenum")
        
        return root, rowenum
    
    def create_xml_from_row(self, employee_data, output_folder):
        """Създава XML файл според documenttype"""
        doc_type = int(employee_data.get('documenttype', 1))
        
        if doc_type == 1:
            return self.create_employment_xml(employee_data, output_folder)
        elif doc_type == 2:
            return self.create_amendment_xml(employee_data, output_folder)
        elif doc_type == 3:
            return self.create_termination_xml(employee_data, output_folder)
        else:
            raise ValueError(f"Неподдържан documenttype: {doc_type}")
    
    def _safe_str(self, value, default=''):
        if pd.isna(value) or value is None:
            return default
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip()

    
    def _format_date(self, value):
        val = self._safe_str(value, '')
        if not val:
            return ''

        # ако вече е в ISO формат, директно връщаме
        if re.match(r"^\d{4}-\d{2}-\d{2}$", val):
            return val

        # специална обработка за формати с /
        if "/" in val:
            parts = val.split("/")
            if len(parts) == 3:
                m, d, y = parts
                if len(y) == 2:  # ако е 25 → правим 2025
                    y = "20" + y
                try:
                    return f"{int(y):04d}-{int(m):02d}-{int(d):02d}"
                except Exception:
                    pass  # ако не стане, ще падне към стандартния парсинг

        # fallback към стандартни формати
        possible_formats = [
            "%Y-%m-%d",
            "%d/%m/%Y",
            "%m/%d/%Y",
            "%d.%m.%Y",
            "%m/%d/%y",
            "%d-%m-%Y",
        ]
        for fmt in possible_formats:
            try:
                dt = datetime.strptime(val, fmt)
                return dt.strftime("%Y-%m-%d")
            except ValueError:
                continue

        return val  # ако не успее
    
    def _format_code(self, value, length):
        """Форматира поле с водещи нули според изискванията"""
        val = self._safe_str(value, '')
        return val.zfill(length) if val else ''

    
    def _generate_filename(self, doc_type):
        counter = self.counters[doc_type]
        filename = f"ETZ{self.eik}_{doc_type}{counter:04d}.xml"
        self.counters[doc_type] += 1
        return filename
    
    def create_employment_xml(self, employee_data, output_folder):
        """Създава XML за назначаване (documenttype=1)"""
        root, rowenum = self.create_xml_base(employee_data, 1)       

        # Полетата за назначаване
        fields = {
            #'employtype': self._safe_str(employee_data.get('employtype'), '1').zfill(2),
            'employtype': self._format_code(employee_data.get('employtype', '1'), 2),
            'codecorrection': self._safe_str(employee_data.get('codecorrection'), '0'),
            'documenttype': '1',
            'egn': self._safe_str(employee_data['egn']),
            'egntype': self._safe_str(employee_data.get('egntype'), '0'),
            'firstname': self._safe_str(employee_data['firstname']).upper(),
            'secondname': self._safe_str(employee_data['secondname']).upper(),
            'thirdname': self._safe_str(employee_data['thirdname']).upper(),
            'contractdate': self._format_date(employee_data['contractdate']),
            #'contracttype': self._safe_str(employee_data.get('contracttype'), '001').zfill(3),
            'contracttype': self._format_code(employee_data.get('contracttype', '1'), 3),
            'begindate': self._format_date(employee_data['begindate']),
        }
        
        # Add termdate if present
        if 'termdate' in employee_data and self._safe_str(employee_data['termdate']):
            fields['termdate'] = self._format_date(employee_data['termdate'])
        
        # Add remaining fields
        remaining_fields = {
            'salary': self._safe_str(employee_data['salary']),

            #'codenkpd': self._safe_str(employee_data['codenkpd']),
            #'codekid': self._safe_str(employee_data['codekid']),
            #'codeekatte': self._safe_str(employee_data.get('codeekatte'), '99999'),

            'codenkpd': self._format_code(employee_data.get('codenkpd'), 8),
            'codekid': self._format_code(employee_data.get('codekid'), 4),
            'codeekatte': self._format_code(employee_data.get('codeekatte', '99999'), 5),

            'codehours': self._safe_str(employee_data.get('codehours'), '1'),
            'workinghours': self._safe_str(employee_data.get('workinghours'), '8'),
            'vacationdays': self._safe_str(employee_data.get('vacationdays'), '20')
        }
        
        fields.update(remaining_fields)
        
        for field, value in fields.items():
            elem = ET.SubElement(rowenum, field)
            elem.text = value
        
        filename = self._generate_filename(1)
        return self._save_xml(root, filename, output_folder)
    
    def create_amendment_xml(self, employee_data, output_folder):
        """Създава XML за анекс/изменение (documenttype=2)"""
        root, rowenum = self.create_xml_base(employee_data, 2)
        
        fields = {
            'employtype': self._safe_str(employee_data.get('employtype'), '1').zfill(2),
            'codecorrection': self._safe_str(employee_data.get('codecorrection'), '0'),
            'documenttype': '2',
            'egn': self._safe_str(employee_data['egn']),
            'egntype': self._safe_str(employee_data.get('egntype'), '0'),
            'firstname': self._safe_str(employee_data['firstname']).upper(),
            'secondname': self._safe_str(employee_data['secondname']).upper(),
            'thirdname': self._safe_str(employee_data['thirdname']).upper(),
            'contractdate': self._format_date(employee_data['contractdate']),
            'contracttype': self._safe_str(employee_data.get('contracttype'), '001').zfill(3),
            'begindate': self._format_date(employee_data['begindate']),
        }
        
        # Add termdate if present
        if 'termdate' in employee_data and self._safe_str(employee_data['termdate']):
            fields['termdate'] = self._format_date(employee_data['termdate'])
        
        # Add remaining fields specific to amendment
        remaining_fields = {
            'changedate': self._format_date(employee_data['changedate']),
            'entrydate': self._format_date(employee_data['entrydate']),
            'salary': self._safe_str(employee_data['salary']),
            #'codenkpd': self._safe_str(employee_data['codenkpd']),
            #'codekid': self._safe_str(employee_data['codekid']),
            #'codeekatte': self._safe_str(employee_data.get('codeekatte'), '99999'),
            'codenkpd': self._format_code(employee_data.get('codenkpd'), 8),
            'codekid': self._format_code(employee_data.get('codekid'), 4),
            'codeekatte': self._format_code(employee_data.get('codeekatte', '99999'), 5),
            'codehours': self._safe_str(employee_data.get('codehours'), '1'),
            'workinghours': self._safe_str(employee_data.get('workinghours'), '8'),
            'vacationdays': self._safe_str(employee_data.get('vacationdays'), '20')
        }
        
        fields.update(remaining_fields)
        
        for field, value in fields.items():
            elem = ET.SubElement(rowenum, field)
            elem.text = value
        
        filename = self._generate_filename(2)
        return self._save_xml(root, filename, output_folder)
    
    def create_termination_xml(self, employee_data, output_folder):
        """Създава XML за прекратяване (documenttype=3)"""
        root, rowenum = self.create_xml_base(employee_data, 3)
        
        fields = {
            'employtype': self._safe_str(employee_data.get('employtype'), '1').zfill(2),
            'codecorrection': self._safe_str(employee_data.get('codecorrection'), '0'),
            'documenttype': '3',
            'egn': self._safe_str(employee_data['egn']),
            'egntype': self._safe_str(employee_data.get('egntype'), '0'),
            'firstname': self._safe_str(employee_data['firstname']).upper(),
            'secondname': self._safe_str(employee_data['secondname']).upper(),
            'thirdname': self._safe_str(employee_data['thirdname']).upper(),
            'contractdate': self._format_date(employee_data['contractdate']),
            'contracttype': self._safe_str(employee_data.get('contracttype'), '001').zfill(3),
            'begindate': self._format_date(employee_data['begindate']),
        }
        
        # Add termdate if present
        if 'termdate' in employee_data and self._safe_str(employee_data['termdate']):
            fields['termdate'] = self._format_date(employee_data['termdate'])
        
        # Add remaining fields specific to termination
        remaining_fields = {
            'usedvacation': self._safe_str(employee_data.get('usedvacation'), '0'),
            'enddate': self._format_date(employee_data['enddate']),
            #'endreason': self._safe_str(employee_data.get('endreason'), '0').zfill(3),
            'endreason': self._format_code(employee_data.get('endreason', '0'), 3),
            #'experience': self._safe_str(employee_data.get('experience'), '0').zfill(6)
            'experience': self._format_code(employee_data.get('experience', '0'), 6),
        }
        
        fields.update(remaining_fields)
        
        for field, value in fields.items():
            elem = ET.SubElement(rowenum, field)
            elem.text = value
        
        filename = self._generate_filename(3)
        return self._save_xml(root, filename, output_folder)
    
    def _save_xml(self, root, filename, output_folder):
        absolute_output_folder = os.path.abspath(output_folder)
        os.makedirs(absolute_output_folder, exist_ok=True)

        filepath = os.path.join(absolute_output_folder, filename)

        rough_string = ET.tostring(root, encoding="windows-1251")
        reparsed = minidom.parseString(rough_string)
        pretty_xml = reparsed.toprettyxml(indent="  ", encoding="WINDOWS-1251")

        with open(filepath, "wb") as f:
            f.write(pretty_xml)

        return filename


class NAPXMLGeneratorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("НАП XML Генератор v1.1")
        self.root.geometry("900x650")
        self.root.resizable(True, True)
        
        # Променливи
        self.excel_file_path = tk.StringVar()
        self.output_folder_path = tk.StringVar()

        # Removed EIK variable - will be hardcoded
        self.eik = "175397143"  # Hardcoded EIK
        
        # Настройки
        self.config_file = "nap_config.json"
        self.load_settings()
        
        self.setup_gui()
    
    def load_settings(self):
        """Зарежда запазени настройки"""
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    self.output_folder_path.set(config.get('output_folder'))
        except:
            pass

    
    def save_settings(self):
        """Записва настройките"""
        try:
            config = {
                'output_folder': self.output_folder_path.get()
            }
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(config, f, ensure_ascii=False, indent=2)
        except:
            pass
    
    def setup_gui(self):
        """Създава графичния интерфейс"""
        # Главен frame
        main_frame = ttk.Frame(self.root, padding="15")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # Ако няма запазена папка – поискай избор
        if not self.output_folder_path.get():
            folder_path = filedialog.askdirectory(title="Избери изходна папка")
            if folder_path:
                self.output_folder_path.set(folder_path)
                self.save_settings()

        # Grid настройки
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        row = 0
        
        # Заглавие и лого
        header_frame = ttk.Frame(main_frame)
        header_frame.grid(row=row, column=0, columnspan=3, pady=(0, 25))
        
        title_label = ttk.Label(header_frame, text="🏢 НАП XML Генератор", 
                               font=('Arial', 18, 'bold'))
        title_label.pack()
        
        subtitle_label = ttk.Label(header_frame, text="Автоматично генериране на XML файлове за НАП", 
                                  font=('Arial', 10))
        subtitle_label.pack()
        
        # EIK Info (read-only display)
        eik_info_label = ttk.Label(header_frame, text=f"ЕИК: {self.eik}", 
                                  font=('Arial', 10, 'bold'), foreground='blue')
        eik_info_label.pack(pady=(5, 0))
        row += 1
        
        # Файлове
        files_frame = ttk.LabelFrame(main_frame, text=" Файлове ", padding="10")
        files_frame.grid(row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 15))
        files_frame.columnconfigure(1, weight=1)
        
        # Входен Excel/CSV файл
        ttk.Label(files_frame, text="Excel/CSV файл:").grid(row=0, column=0, sticky=tk.W, pady=5)
        input_frame = ttk.Frame(files_frame)
        input_frame.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=5, padx=(10, 0))
        input_frame.columnconfigure(0, weight=1)
        
        self.file_entry = ttk.Entry(input_frame, textvariable=self.excel_file_path, 
                                   state='readonly', font=('Arial', 10))
        self.file_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 10))
        
        ttk.Button(input_frame, text="📁 Избери файл", 
                  command=self.select_excel_file).grid(row=0, column=1)
        
        # Изходна папка
        ttk.Label(files_frame, text="Изходна папка:").grid(row=1, column=0, sticky=tk.W, pady=5)
        output_frame = ttk.Frame(files_frame)
        output_frame.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5, padx=(10, 0))
        output_frame.columnconfigure(0, weight=1)
        
        ttk.Entry(output_frame, textvariable=self.output_folder_path, 
                 font=('Arial', 10)).grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 10))
        ttk.Button(output_frame, text="📁 Избери папка", 
                  command=self.select_output_folder).grid(row=0, column=1)
        row += 1
        
        # Контролни бутони
        control_frame = ttk.Frame(main_frame)
        control_frame.grid(row=row, column=0, columnspan=3, pady=15)
        
        # Големи бутони с икони
        self.preview_button = ttk.Button(control_frame, text="👁 Преглед на данните", 
                                command=self.preview_data)

        self.preview_button.pack(side=tk.LEFT, padx=(0, 15))
        
        self.generate_button = ttk.Button(control_frame, text="⚡ Генрирай XML файлове", 
                                         command=self.generate_xml_files)
        self.generate_button.pack(side=tk.LEFT, padx=(0, 15))

        
        self.exit_button = ttk.Button(control_frame, text="❌ Изход", 
                              command=self.root.quit)
        self.exit_button.pack(side=tk.LEFT, padx=(0, 15))

        ttk.Button(control_frame, text="❓ Помощ", 
                  command=self.show_help).pack(side=tk.LEFT)
        row += 1
        
        # Progress bar с етикет
        progress_frame = ttk.Frame(main_frame)
        progress_frame.grid(row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        progress_frame.columnconfigure(0, weight=1)
        
        self.progress_label = ttk.Label(progress_frame, text="")
        self.progress_label.grid(row=0, column=0, sticky=tk.W)
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, 
                                           maximum=100, length=500)
        self.progress_bar.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=5)
        row += 1
        
        # Лог област
        log_frame = ttk.LabelFrame(main_frame, text=" Лог ", padding="5")
        log_frame.grid(row=row, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(10, 0))
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=10, font=('Consolas', 9))
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        main_frame.rowconfigure(row, weight=1)
        
        # Статус бар
        self.status_var = tk.StringVar(value="Готов за работа")
        status_frame = ttk.Frame(self.root)
        status_frame.grid(row=1, column=0, sticky=(tk.W, tk.E))
        status_frame.columnconfigure(0, weight=1)
        
        status_bar = ttk.Label(status_frame, textvariable=self.status_var, 
                              relief=tk.SUNKEN, anchor=tk.W, padding="5")
        status_bar.grid(row=0, column=0, sticky=(tk.W, tk.E))
        
        # Започвай с лог съобщение
        self.log_message("НАП XML Генератор стартиран успешно")
    
    def log_message(self, message):
        """Добавя съобщение в лога"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
    
    def select_excel_file(self):
        """Избира CSV файл"""
        file_path = filedialog.askopenfilename(
            title="Избери CSV файл",
            filetypes=[
                ("CSV файлове", "*.csv"),
                ("Всички файлове", "*.*")
            ]
        )
        if file_path:
            self.excel_file_path.set(file_path)
            self.log_message(f"Избран файл: {os.path.basename(file_path)}")
            self.status_var.set(f"Избран файл: {os.path.basename(file_path)}")
    
    def select_output_folder(self):
        """Избира изходна папка"""
        folder_path = filedialog.askdirectory(title="Избери изходна папка")
        if folder_path:
            self.output_folder_path.set(folder_path)
            self.log_message(f"Изходна папка: {folder_path}")
    
    def load_data(self):
        """Зарежда данните от файла (само CSV)"""
        file_path = self.excel_file_path.get()
        file_extension = os.path.splitext(file_path)[1].lower()
    
        if file_extension == '.csv':
            # Пробва различни кодировки за CSV
            for encoding in ['utf-8', 'windows-1251', 'cp1252', 'iso-8859-1']:
                try:
                    df = pd.read_csv(file_path, encoding=encoding)
                    self.log_message(f"CSV файл зареден успешно с кодировка {encoding}")
                    return df
                except UnicodeDecodeError:
                    continue
            raise Exception("Неуспешно четене на CSV файла с всички опитани кодировки")
        elif file_extension in ['.xlsx', '.xls']:
            raise Exception("Excel файловете не се поддържат. Моля конвертирайте файла в CSV формат или инсталирайте openpyxl библиотеката.")
        else:
            raise Exception("Неподдържан формат на файл. Поддържат се само CSV файлове.")
    
    def preview_data(self):
        """Показва преглед на данните"""
        if not self.excel_file_path.get():
            messagebox.showerror("Грешка", "Моля изберете файл!")
            return
        
        try:
            df = self.load_data()
            
            # Анализ на данните
            doc_counts = df['documenttype'].value_counts().sort_index() if 'documenttype' in df.columns else {}
            
            # Създава прозорец за преглед
            preview_window = tk.Toplevel(self.root)
            preview_window.title("Преглед на данните")
            preview_window.geometry("1000x700")
            
            # Информационен панел
            info_frame = ttk.LabelFrame(preview_window, text=" Информация за файла ", padding="10")
            info_frame.pack(fill=tk.X, padx=10, pady=5)
            
            ttk.Label(info_frame, text=f"📄 Файл: {os.path.basename(self.excel_file_path.get())}", 
                     font=('Arial', 11, 'bold')).pack(anchor=tk.W)
            ttk.Label(info_frame, text=f"📊 Общо записи: {len(df)} | Колони: {len(df.columns)}").pack(anchor=tk.W)
            
            # Check if termdate column exists and show info
            if 'termdate' in df.columns:
                termdate_count = df['termdate'].notna().sum()
                ttk.Label(info_frame, text=f"📅 Записи с termdate: {termdate_count}", 
                         foreground='green').pack(anchor=tk.W)
            
            # Статистика по типове документи
            if doc_counts.any():
                type_names = {1: 'Назначавания', 2: 'Анекси', 3: 'Прекратявания'}
                stats_text = "📈 Разпределение: " + " | ".join([
                    f"{type_names.get(doc_type, f'Тип {doc_type}')}: {count}" 
                    for doc_type, count in doc_counts.items()
                ])
                ttk.Label(info_frame, text=stats_text).pack(anchor=tk.W)
            
            ttk.Label(info_frame, text=f"📋 Колони: {', '.join(df.columns.astype(str)[:10])}{'...' if len(df.columns) > 10 else ''}").pack(anchor=tk.W)
            
            # Таблица с данните
            tree_frame = ttk.LabelFrame(preview_window, text=" Данни (първите 50 записа) ", padding="5")
            tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
            
            # Създаване на Treeview
            tree = ttk.Treeview(tree_frame)
            
            # Scrollbars
            v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
            h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=tree.xview)
            tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
            
            # Grid layout
            tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
            v_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
            h_scrollbar.grid(row=1, column=0, sticky=(tk.W, tk.E))
            
            tree_frame.columnconfigure(0, weight=1)
            tree_frame.rowconfigure(0, weight=1)
            
            # Настройване на колони
            columns = list(df.columns)
            tree['columns'] = columns
            tree['show'] = 'headings'
            
            for col in columns:
                tree.heading(col, text=str(col))
                tree.column(col, width=100, minwidth=80)
            
            # Добавяне на данни (първите 50 реда)
            for index, row in df.head(50).iterrows():
                values = []
                for col in columns:
                    value = row[col]
                    if pd.isna(value):
                        values.append("")
                    else:
                        values.append(str(value)[:50])  # Ограничава дължината
                tree.insert('', tk.END, values=values)
            
            # Информация за ограничението
            if len(df) > 50:
                ttk.Label(preview_window, text=f"ℹ️ Показани са първите 50 от {len(df)} записа", 
                         font=('Arial', 9), foreground='blue').pack(pady=5)
            
        except Exception as e:
            messagebox.showerror("Грешка", f"Грешка при четене на файла:\n{str(e)}")
            self.log_message(f"Грешка при преглед: {str(e)}")
    
    def generate_xml_files(self):
        """Стартира генериране на XML файловете"""
        # Валидации
        if not self.excel_file_path.get():
            messagebox.showerror("Грешка", "Моля изберете Excel/CSV файл!")
            return
        
        # Запазва настройките
        self.save_settings()
        
        # Стартира в отделен thread
        threading.Thread(target=self._generate_xml_thread, daemon=True).start()
    
    def _generate_xml_thread(self):
        """Генерира XML файловете в отделен thread"""
        try:
            # Деактивира бутона
            self.root.after(0, lambda: self.generate_button.configure(state='disabled'))
            self.root.after(0, lambda: self.status_var.set("Обработка в процес..."))
            self.root.after(0, lambda: self.log_message("🚀 Започва обработка на файла..."))
            
            # Зарежда данните
            df = self.load_data()
            
            total_rows = len(df)
            self.root.after(0, lambda: self.log_message(f"📊 Общо записи за обработка: {total_rows}"))
            
            # Check if termdate column exists
            has_termdate = 'termdate' in df.columns
            if has_termdate:
                termdate_count = df['termdate'].notna().sum()
                self.root.after(0, lambda: self.log_message(f"📅 Записи с termdate поле: {termdate_count}"))
            
            # Създава генератора с пътя към изходната папка
            generator = NAPXMLGenerator(self.eik, self.output_folder_path.get())
            
            # Статистики
            generated_files = []
            errors = []
            stats = {'employment': 0, 'amendment': 0, 'termination': 0}
            
            for index, row in df.iterrows():
                try:
                    employee_data = row.to_dict()
                    # Премахване на NaN стойности
                    employee_data = {k: v for k, v in employee_data.items() if pd.notna(v)}
                    
                    # Проверка за задължителни полета
                    if 'egn' not in employee_data or not employee_data.get('egn'):
                        raise ValueError(f"Липсва задължително поле 'egn' - данни в реда: {list(employee_data.keys())}")
                    
                    # Генериране на XML
                    filename = generator.create_xml_from_row(employee_data, self.output_folder_path.get())
                    generated_files.append(filename)
                    
                    # Статистики
                    doc_type = int(employee_data.get('documenttype', 1))
                    if doc_type == 1:
                        stats['employment'] += 1
                    elif doc_type == 2:
                        stats['amendment'] += 1 
                    elif doc_type == 3:
                        stats['termination'] += 1
                    
                    # Обновяване на прогреса
                    progress = ((index + 1) / total_rows) * 100
                    self.root.after(0, lambda p=progress: self.progress_var.set(p))
                    self.root.after(0, lambda p=index+1, t=total_rows: 
                                   self.progress_label.config(text=f"Обработени {p} от {t} записа"))
                    
                    self.root.after(0, lambda f=filename: self.log_message(f"✅ Генериран: {f}"))
                    
                except Exception as e:
                    error_msg = f"Грешка в ред {index + 2} (Excel ред {index + 2}): {str(e)}"
                    errors.append(error_msg)
                    self.root.after(0, lambda msg=error_msg: self.log_message(f"❌ {msg}"))
            
            # Финален статус
            self.root.after(0, lambda: self.progress_var.set(100))
            self.root.after(0, lambda: self.log_message("🎉 Генерирането завърши успешно!"))
            
            # Статистики
            stats_msg = f"📈 Статистики:\n"
            stats_msg += f"   Назначавания: {stats['employment']}\n"
            stats_msg += f"   Анекси: {stats['amendment']}\n" 
            stats_msg += f"   Прекратявания: {stats['termination']}\n"
            stats_msg += f"   Общо успешни: {len(generated_files)}\n"
            if errors:
                stats_msg += f"   Грешки: {len(errors)}"
            
            self.root.after(0, lambda: self.log_message(stats_msg))
            
            # Резултат за потребителя
            result_msg = f"✅ Успешно генерирани {len(generated_files)} XML файла!\n\n"
            result_msg += f"📁 Местоположение: {os.path.abspath(self.output_folder_path.get())}\n\n"
            result_msg += f"📊 Разпределение:\n"
            result_msg += f"   • Назначавания: {stats['employment']}\n"
            result_msg += f"   • Анекси: {stats['amendment']}\n"
            result_msg += f"   • Прекратявания: {stats['termination']}\n"
            
            if has_termdate:
                result_msg += f"\n📅 Файлове с termdate поле: включени автоматично\n"
            
            if errors:
                result_msg += f"\n⚠️ Грешки: {len(errors)} (вижте лога за подробности)"
            
            self.root.after(0, lambda: messagebox.showinfo("🎉 Генерирането завърши!", result_msg))
            self.root.after(0, lambda: self.status_var.set(f"Готово - {len(generated_files)} файла генерирани"))
            
            # Отваря папката с резултатите
            try:
                import subprocess
                absolute_path = os.path.abspath(self.output_folder_path.get())
                subprocess.run(['explorer', absolute_path], check=True)
            except:
                pass  # Ако не може да отвори папката, не прави нищо
                
        except Exception as e:
            error_msg = f"Главна грешка: {str(e)}"
            self.root.after(0, lambda: self.log_message(f"💥 {error_msg}"))
            self.root.after(0, lambda: messagebox.showerror("Грешка", error_msg))
            self.root.after(0, lambda: self.status_var.set("Грешка при генериране"))
        finally:
            self.root.after(0, lambda: self.generate_button.configure(state='normal'))
            self.root.after(0, lambda: self.progress_var.set(0))
            self.root.after(0, lambda: self.progress_label.config(text=""))
    
    def show_help(self):
        """Показва подробна помощ"""
        help_text = """
🏢 НАП XML Генератор - Ръководство за употреба

╔══════════════════════════════════════════════════════════════════╗

📋 СТЪПКИ ЗА РАБОТА:

1️⃣ Въведете ЕИК на фирмата (запазва се автоматично)
2️⃣ Изберете Excel (.xlsx, .xls) или CSV файл
3️⃣ По желание променете изходната папка
4️⃣ Натиснете "Преглед на данните" за проверка
5️⃣ Натиснете "Генерирай XML файлове"
6️⃣ Програмата автоматично отваря папката с резултатите

╚══════════════════════════════════════════════════════════════════╝

📊 СТРУКТУРА НА ФАЙЛА:

Файлът трябва да съдържа следните колони:

🔹 ЗАДЪЛЖИТЕЛНИ ЗА ВСИЧКИ:
   documenttype, egn, egntype, firstname, secondname, thirdname,
   contractdate, contracttype, begindate

🔹 ДОПЪЛНИТЕЛНО ПОЛЕ:
   termdate - крайна дата на договора (автоматично се включва ако е налично)

🔹 ЗА НАЗНАЧАВАНИЯ (documenttype = 1):
   salary, codenkpd, codekid, codeekatte, codehours, 
   workinghours, vacationdays

🔹 ЗА АНЕКСИ (documenttype = 2):
   changedate, entrydate, salary, codenkpd, codekid,
   codeekatte, codehours, workinghours, vacationdays

🔹 ЗА ПРЕКРАТЯВАНИЯ (documenttype = 3):
   usedvacation, enddate, endreason, experience

╔══════════════════════════════════════════════════════════════════╗

📅 ФОРМАТИ НА ДАННИТЕ:

• ДАТИ: ГГГГ-ММ-ДД (2025-08-28) или ДД/ММ/ГГГГ
• ЕГН: 10 цифри (8008888888)
• ЗАПЛАТА: Число без валута (1650)
• ИМЕНА: Автоматично се конвертират в главни букви
• TERMDATE: Ако е налично, автоматично се добавя към XML

╚══════════════════════════════════════════════════════════════════╝

🔄 ИМЕНУВАНЕ НА ФАЙЛОВЕТЕ:

XML файловете се именуват като: ETZ[ЕИК]_[NNNN].xml
Например: ETZ175397143_10001.xml, ETZ175397143_10002.xml, и т.н.

╔══════════════════════════════════════════════════════════════════╗

💡 СЪВЕТИ:

✅ Използвайте "Преглед на данните" за проверка преди генериране
✅ Програмата автоматично валидира ЕГН и дати
✅ Празните клетки се попълват автоматично със стойности по подразбиране
✅ XML файловете се записват с Windows-1251 кодировка за НАП
✅ Имената на файловете включват номерация за лесна идентификация
✅ Полето termdate се включва автоматично когато е налично в данните

╚══════════════════════════════════════════════════════════════════╝

❓ ПРИ ПРОБЛЕМИ:

• Проверете дали всички задължителни колони са попълнени
• Уверете се, че датите са в правилен формат
• Валидни типове документи: 1, 2, 3
• За техническа поддръжка се свържете с IT отдела

Версия: 1.1 | Създадено за HR отдела - Поддържа termdate поле
        """
        
        help_window = tk.Toplevel(self.root)
        help_window.title("📖 Помощ - НАП XML Генератор")
        help_window.geometry("700x600")
        
        text_widget = scrolledtext.ScrolledText(help_window, wrap=tk.WORD, font=('Arial', 10), 
                                              padx=15, pady=15)
        text_widget.pack(fill=tk.BOTH, expand=True)
        text_widget.insert(tk.END, help_text)
        text_widget.configure(state='disabled')
        
        # Бутон за затваряне
        ttk.Button(help_window, text="Затвори", 
                  command=help_window.destroy).pack(pady=10)

def main():
    """Главна функция"""
    try:
        root = tk.Tk()
        
        # Настройване на стил
        style = ttk.Style()
        available_themes = style.theme_names()
        if 'vista' in available_themes:
            style.theme_use('vista')
        elif 'clam' in available_themes:
            style.theme_use('clam')
        
        # Създаване на приложението
        app = NAPXMLGeneratorGUI(root)
        
        # Настройване на затваряне
        def on_closing():
            app.save_settings()
            root.destroy()
        
        root.protocol("WM_DELETE_WINDOW", on_closing)
        
        # Стартиране
        root.mainloop()
        
    except Exception as e:
        print(f"Грешка при стартиране: {e}")
        input("Натиснете Enter за затваряне...")

if __name__ == "__main__":
    main()