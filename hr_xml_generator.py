import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import xml.etree.ElementTree as ET
import os
from datetime import datetime
import traceback

class HRXMLGenerator:
    def __init__(self, root):
        self.root = root
        self.root.title("HR XML Генератор - Генериране на файлове за служители")
        self.root.geometry("800x650")
        
        # Настройка на стил
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except:
            pass
        style.configure("Treeview", background="white", fieldbackground="white", foreground="black")
        style.configure("Treeview.Heading", background="#4da6ff", foreground="white", font=("Arial", 11, "bold"))
        style.map("Treeview", background=[("selected", "#cce6ff")])
        
        # Променливи за съхранение на данни
        self.data = None
        self.output_folder = ""
        
        # Checkbox променливи
        self.generate_appointment = tk.BooleanVar(value=True)
        self.generate_amendment = tk.BooleanVar(value=True)
        self.generate_termination = tk.BooleanVar(value=True)
        
         # Избрани редове (чрез чекбоксове)
        self.row_vars = {}

        self.setup_ui()
        
    def setup_ui(self):
        # Главна рамка
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Заглавие
        title_label = ttk.Label(main_frame, text="НАП XML Генератор", 
                               font=("Arial", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))
        
        # Секция за избор на входен файл
        ttk.Label(main_frame, text="1. Изберете входен Excel/CSV файл:").grid(
            row=1, column=0, columnspan=3, sticky=tk.W, pady=(0, 5))
        
        input_frame = ttk.Frame(main_frame)
        input_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 15))
        
        self.input_file_label = ttk.Label(input_frame, text="Не е избран файл", 
                                         foreground="gray")
        self.input_file_label.grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        
        ttk.Button(input_frame, text="Избери файл", 
                  command=self.select_input_file).grid(row=0, column=1)
        
        # Секция за избор на изходна папка
        ttk.Label(main_frame, text="2. Изберете папка за запазване на XML файловете:").grid(
            row=3, column=0, columnspan=3, sticky=tk.W, pady=(0, 5))
        
        output_frame = ttk.Frame(main_frame)
        output_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 15))
        
        self.output_folder_label = ttk.Label(output_frame, text="Не е избрана папка", 
                                           foreground="gray")
        self.output_folder_label.grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        
        ttk.Button(output_frame, text="Избери папка", 
                  command=self.select_output_folder).grid(row=0, column=1)
        
        # Секция за избор на типове файлове
        ttk.Label(main_frame, text="3. Изберете кои типове XML файлове да се генерират:").grid(
            row=5, column=0, columnspan=3, sticky=tk.W, pady=(15, 5))
        
        checkbox_frame = ttk.Frame(main_frame)
        checkbox_frame.grid(row=6, column=0, columnspan=3, sticky=tk.W, pady=(0, 15))
        
        ttk.Checkbutton(checkbox_frame, text="Назначаване (documenttype = 1)", 
                       variable=self.generate_appointment).grid(row=0, column=0, sticky=tk.W, pady=2)
        
        ttk.Checkbutton(checkbox_frame, text="Допълнително споразумение (documenttype = 2)", 
                       variable=self.generate_amendment).grid(row=1, column=0, sticky=tk.W, pady=2)
        
        ttk.Checkbutton(checkbox_frame, text="Прекратяване (documenttype = 3)", 
                       variable=self.generate_termination).grid(row=2, column=0, sticky=tk.W, pady=2)
        
        # Секция за преглед на данните
        ttk.Label(main_frame, text="4. Преглед на данните (изберете служители):").grid(
            row=7, column=0, columnspan=4, sticky=tk.W, pady=(15, 5))
        
        # Treeview за показване на данните
        self.tree_frame = ttk.Frame(main_frame)
        self.tree_frame.grid(row=8, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), 
                           pady=(0, 15))
        
        self.tree = ttk.Treeview(self.tree_frame, columns=(), show='tree headings', height=8)
        
        # Scrollbars
        v_scrollbar = ttk.Scrollbar(self.tree_frame, orient="vertical", command=self.tree.yview)
        h_scrollbar = ttk.Scrollbar(self.tree_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        
        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        h_scrollbar.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        # Бутони за генериране и изход
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=9, column=0, columnspan=4, pady=(15, 0))

        ttk.Button(button_frame, text="Генерирай XML файлове",
                  command=self.generate_xml_files, style="Accent.TButton").grid(row=0, column=0, padx=(0, 10))

        ttk.Button(button_frame, text="Изчисти",
                  command=self.clear_all).grid(row=0, column=1, padx=(0, 10))

        ttk.Button(button_frame, text="Изход",
                  command=self.root.destroy).grid(row=0, column=2)
        
        # Конфигуриране на разтягането
        self.tree_frame.grid_rowconfigure(0, weight=1)
        self.tree_frame.grid_columnconfigure(0, weight=1)
        
     
        
        # Статус етикет
        self.status_label = ttk.Label(main_frame, text="Готов за работа", 
                                    foreground="green")
        self.status_label.grid(row=10, column=0, columnspan=3, pady=(10, 0))
        
        # Конфигуриране на разтягането
        main_frame.grid_rowconfigure(8, weight=1)
        main_frame.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(0, weight=1)
        self.root.grid_columnconfigure(0, weight=1)
    
    def select_input_file(self):
        file_path = filedialog.askopenfilename(
            title="Изберете Excel или CSV файл",
            filetypes=[
                ("Excel файлове", "*.xlsx *.xls"),
                ("CSV файлове", "*.csv"),
                ("Всички файлове", "*.*")
            ]
        )
        
        if file_path:
            try:
                # Зареждане на данните
                if file_path.endswith('.csv'):
                    # Опит с различни кодирания за CSV
                    try:
                        self.data = pd.read_csv(file_path, encoding='utf-8')
                    except UnicodeDecodeError:
                        try:
                            self.data = pd.read_csv(file_path, encoding='windows-1251')
                        except UnicodeDecodeError:
                            self.data = pd.read_csv(file_path, encoding='iso-8859-1')
                else:
                    self.data = pd.read_excel(file_path, engine='openpyxl')
                
                self.input_file_label.config(text=os.path.basename(file_path), 
                                           foreground="black")
                self.display_data()
                self.status_label.config(text=f"Заредени {len(self.data)} записа", 
                                       foreground="green")
                
            except Exception as e:
                messagebox.showerror("Грешка", f"Неуспешно зареждане на файла:\n{str(e)}\n\nУверете се, че имате инсталиран openpyxl:\npip install openpyxl")
                self.status_label.config(text="Грешка при зареждане", foreground="red")
    
    def select_output_folder(self):
        folder_path = filedialog.askdirectory(title="Изберете папка за запазване")
        if folder_path:
            self.output_folder = folder_path
            self.output_folder_label.config(text=folder_path, foreground="black")
    
    def display_data(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        self.row_vars = {}

        if self.data is None or self.data.empty:
            return

        columns = list(self.data.columns)
        self.tree["columns"] = ["select"] + columns

        self.tree.heading("select", text="✔")
        self.tree.column("select", width=40, anchor=tk.CENTER)

        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=100, minwidth=50)

        for index, row in self.data.iterrows():
            row_id = self.tree.insert("", "end", values=("",) + tuple(row))
            var = tk.BooleanVar(value=False)
            self.row_vars[row_id] = var
    
    def format_date(self, date_value):
        """Форматиране на дата в YYYY-MM-DD формат"""
        if pd.isna(date_value) or date_value == '########':
            return None
        
        try:
            # Ако е вече datetime обект
            if isinstance(date_value, pd.Timestamp):
                return date_value.strftime('%Y-%m-%d')
            
            # Ако е string в формат M/D/YYYY
            if isinstance(date_value, str) and '/' in date_value:
                date_obj = datetime.strptime(date_value, '%m/%d/%Y')
                return date_obj.strftime('%Y-%m-%d')
            
            # Опит за парсване като дата
            date_obj = pd.to_datetime(date_value)
            return date_obj.strftime('%Y-%m-%d')
            
        except:
            return None
    
    def format_value(self, value, field_type="string"):
        """Форматиране на стойност според типа"""
        if pd.isna(value) or value == '########':
            return None
        
        if field_type == "numeric":
            try:
                # Конвертиране на научна нотация
                if isinstance(value, float) and 'E+' in str(value):
                    return str(int(value))
                return str(int(float(value)))
            except:
                return str(value)
        
        return str(value).strip()
    
    def create_xml_file(self, row, file_type):
        """Създаване на XML файл за конкретен ред и тип"""
        root = ET.Element("etzemploy")
        
        # EIK
        eik_elem = ET.SubElement(root, "eik")
        eik_elem.text = self.format_value(row['eik'], "numeric")
        
        # Contract
        contract = ET.SubElement(root, "contract")
        rowenum = ET.SubElement(contract, "rowenum")
        
        # Общи полета за всички типове
        fields = {
            'employtype': ('employtype', 'numeric'),
            'codecorrection': ('codecorrection', 'numeric'),
            'documenttype': ('documenttype', 'numeric'),
            'egn': ('egn', 'numeric'),
            'egntype': ('egntype', 'numeric'),
            'firstname': ('firstname', 'string'),
            'secondname': ('secondname', 'string'),
            'thirdname': ('thirdname', 'string'),
            'contractdate': ('contractdate', 'date'),
            'contracttype': ('contracttype', 'numeric'),
            'begindate': ('begindate', 'date')
        }
        
        # Добавяне на специфични полета според типа документ
        if file_type == "appointment":  # Назначаване
            additional_fields = {
                'salary': ('salary', 'numeric'),
                'codenkpd': ('codenkpd', 'numeric'),
                'codekid': ('codekid', 'numeric'),
                'codeekatte': ('codeekatte', 'numeric'),
                'codehours': ('codehours', 'numeric'),
                'workinghours': ('workinghours', 'numeric'),
                'vacationdays': ('vacationdays', 'numeric')
            }
        elif file_type == "amendment":  # Допълнително споразумение
            additional_fields = {
                'changedate': ('changedate', 'date'),
                'entrydate': ('entrydate', 'date'),
                'salary': ('salary', 'numeric'),
                'codenkpd': ('codenkpd', 'numeric'),
                'codekid': ('codekid', 'numeric'),
                'codeekatte': ('codeekatte', 'numeric'),
                'codehours': ('codehours', 'numeric'),
                'workinghours': ('workinghours', 'numeric'),
                'vacationdays': ('vacationdays', 'numeric')
            }
        else:  # Прекратяване
            additional_fields = {
                'usedvacation': ('usedvacation', 'numeric'),
                'enddate': ('enddate', 'date'),
                'endreason': ('endreason', 'numeric'),
                'experience': ('experience', 'numeric')
            }
        
        # Обединяване на всички полета
        all_fields = {**fields, **additional_fields}
        
        # Добавяне на елементите в XML
        for field_name, (xml_tag, field_type) in all_fields.items():
            if field_name in row:
                elem = ET.SubElement(rowenum, xml_tag)
                
                if field_type == 'date':
                    formatted_date = self.format_date(row[field_name])
                    if formatted_date:
                        elem.text = formatted_date
                else:
                    formatted_value = self.format_value(row[field_name], field_type)
                    if formatted_value:
                        elem.text = formatted_value
        
        return root
    
    def save_xml_file(self, xml_root, filename):
        """Запазване на XML файл с правилното кодиране"""
        try:
            # Създаване на XML string
            xml_str = ET.tostring(xml_root, encoding='unicode')
            
            # Добавяне на XML декларация с правилното кодиране
            xml_content = '<?xml version="1.0" encoding="WINDOWS-1251"?>\n' + xml_str
            
            # Запазване с WINDOWS-1251 кодиране
            full_path = os.path.join(self.output_folder, filename)
            with open(full_path, 'w', encoding='windows-1251') as f:
                f.write(xml_content)
            
            return True
        except Exception as e:
            print(f"Грешка при запазване на {filename}: {str(e)}")
            return False
    
    def generate_xml_files(self):
        if self.data is None:
            messagebox.showerror("Грешка", "Моля изберете входен файл първо!")
            return
        
        if not self.output_folder:
            messagebox.showerror("Грешка", "Моля изберете изходна папка първо!")
            return
        
        # Проверка дали е избран поне един тип файл
        if not (self.generate_appointment.get() or self.generate_amendment.get() or self.generate_termination.get()):
            messagebox.showerror("Грешка", "Моля изберете поне един тип XML файл за генериране!")
            return
        
        try:
            generated_files = []
            errors = []
            
            # Прогрес диалог
            progress_window = tk.Toplevel(self.root)
            progress_window.title("Генериране...")
            progress_window.geometry("400x150")
            progress_window.transient(self.root)
            progress_window.grab_set()
            
            progress_label = ttk.Label(progress_window, text="Генериране на XML файлове...")
            progress_label.pack(pady=20)
            
            progress_var = tk.DoubleVar()
            progress_bar = ttk.Progressbar(progress_window, variable=progress_var, 
                                         maximum=len(self.data))
            progress_bar.pack(pady=10, padx=20, fill=tk.X)
            
            progress_window.update()
            
            for index, row in self.data.iterrows():
                try:
                    egn = self.format_value(row['egn'], 'numeric')
                    firstname = self.format_value(row['firstname'])
                    documenttype = int(row['documenttype']) if not pd.isna(row['documenttype']) else 1
                    
                    # Генериране според избраните опции и documenttype
                    if documenttype == 1 and self.generate_appointment.get():
                        xml_root = self.create_xml_file(row, "appointment")
                        filename = f"{egn}_{firstname}_назначаване.xml"
                        if self.save_xml_file(xml_root, filename):
                            generated_files.append(f"{filename} (назначаване)")
                        else:
                            errors.append(f"Ред {index + 1}: Грешка при запазване на {filename}")
                    
                    elif documenttype == 2 and self.generate_amendment.get():
                        xml_root = self.create_xml_file(row, "amendment")
                        filename = f"{egn}_{firstname}_допълнение.xml"
                        if self.save_xml_file(xml_root, filename):
                            generated_files.append(f"{filename} (допълнително споразумение)")
                        else:
                            errors.append(f"Ред {index + 1}: Грешка при запазване на {filename}")
                    
                    elif documenttype == 3 and self.generate_termination.get():
                        xml_root = self.create_xml_file(row, "termination")
                        filename = f"{egn}_{firstname}_прекратяване.xml"
                        if self.save_xml_file(xml_root, filename):
                            generated_files.append(f"{filename} (прекратяване)")
                        else:
                            errors.append(f"Ред {index + 1}: Грешка при запазване на {filename}")
                    
                    elif documenttype not in [1, 2, 3]:
                        errors.append(f"Ред {index + 1}: Неизвестен тип документ {documenttype}")
                    
                    # Актуализиране на прогреса
                    progress_var.set(progress_var.get() + 1)
                    progress_label.config(text=f"Обработка на ред {index + 1} от {len(self.data)}")
                    progress_window.update()
                    
                except Exception as e:
                    errors.append(f"Ред {index + 1}: {str(e)}")
            
            progress_window.destroy()
            
            # Показване на резултата
            if generated_files:
                success_msg = f"Успешно генерирани {len(generated_files)} файла:\n\n"
                success_msg += "\n".join(generated_files[:10])  # Показване на първите 10
                if len(generated_files) > 10:
                    success_msg += f"\n... и още {len(generated_files) - 10} файла"
                
                if errors:
                    success_msg += f"\n\nГрешки: {len(errors)}"
                
                messagebox.showinfo("Успех", success_msg)
                self.status_label.config(text=f"Генерирани {len(generated_files)} файла", 
                                       foreground="green")
            else:
                messagebox.showwarning("Внимание", "Не са генерирани файлове. Проверете избраните опции и данните.")
            
            if errors:
                error_msg = "Възникнаха следните грешки:\n\n" + "\n".join(errors[:5])
                if len(errors) > 5:
                    error_msg += f"\n... и още {len(errors) - 5} грешки"
                messagebox.showwarning("Грешки", error_msg)
                
        except Exception as e:
            messagebox.showerror("Грешка", f"Неочаквана грешка:\n{str(e)}")
            self.status_label.config(text="Грешка при генериране", foreground="red")
    
    def clear_all(self):
        """Изчистване на всички данни"""
        self.data = None
        self.output_folder = ""
        self.input_file_label.config(text="Не е избран файл", foreground="gray")
        self.output_folder_label.config(text="Не е избрана папка", foreground="gray")
        self.status_label.config(text="Готов за работа", foreground="green")
        
        # Изчистване на таблицата
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.tree["columns"] = ()

def main():
    root = tk.Tk()
    app = HRXMLGenerator(root)
    root.mainloop()

if __name__ == "__main__":
    main()