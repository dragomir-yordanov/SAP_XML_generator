#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
NAP XML Generator - Refactored Version

Key improvements:
- Better separation of concerns
- Proper error handling and logging
- Type hints throughout
- Configuration management
- Async processing capabilities
- Comprehensive validation
- Test-friendly architecture
"""

import asyncio
import json
import logging
import platform
import re
import subprocess
import xml.etree.ElementTree as ET
import xml.dom.minidom as minidom
from dataclasses import dataclass, field
from datetime import datetime
from enum import Enum
from pathlib import Path
from typing import Dict, List, Optional, Union, Any
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd


# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('nap_generator.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class DocumentType(Enum):
    """XML document types for NAP generation."""
    NEW_EMPLOYEE = 1
    EMPLOYEE_CHANGE = 2
    EMPLOYEE_TERMINATION = 3


class ValidationError(Exception):
    """Custom exception for validation errors."""
    pass


@dataclass
class EmployeeData:
    """Data class for employee information with validation."""
    egn: str
    firstname: str
    secondname: str
    thirdname: str
    contractdate: str
    begindate: str
    document_type: DocumentType = DocumentType.NEW_EMPLOYEE
    employtype: str = "01"
    codecorrection: str = "0"
    egntype: str = "0"
    contracttype: str = "001"
    termdate: Optional[str] = None
    salary: Optional[str] = None
    codenkpd: str = ""
    codekid: str = ""
    codeekatte: str = "99999"
    codehours: str = "1"
    workinghours: str = "8"
    vacationdays: str = "20"
    changedate: Optional[str] = None
    entrydate: Optional[str] = None
    usedvacation: str = "0"
    enddate: Optional[str] = None
    endreason: str = "000"
    experience: str = "000000"

    def __post_init__(self):
        """Validate data after initialization."""
        self._validate()

    def _validate(self):
        """Validate employee data."""
        if not re.match(r'^\d{10}$', self.egn):
            raise ValidationError(f"Invalid EGN format: {self.egn}")
        
        if not all([self.firstname, self.secondname, self.thirdname]):
            raise ValidationError("All name fields are required")
        
        self._validate_date(self.contractdate, "Contract date")
        self._validate_date(self.begindate, "Begin date")
        
        if self.termdate:
            self._validate_date(self.termdate, "Term date")
        if self.changedate:
            self._validate_date(self.changedate, "Change date")
        if self.entrydate:
            self._validate_date(self.entrydate, "Entry date")
        if self.enddate:
            self._validate_date(self.enddate, "End date")

    @staticmethod
    def _validate_date(date_str: str, field_name: str):
        """Validate date format."""
        if not re.match(r'^\d{4}-\d{2}-\d{2}$', date_str):
            raise ValidationError(f"Invalid date format for {field_name}: {date_str}")


@dataclass
class GeneratorConfig:
    """Configuration for the XML generator."""
    eik: str
    output_folder: Path = Path("xml_output")
    config_file: Path = Path("nap_config.json")
    encoding: str = "windows-1251"
    
    def __post_init__(self):
        if not re.match(r'^\d{9}|\d{13}$', self.eik):
            raise ValidationError(f"Invalid EIK format: {self.eik}")
        
        self.output_folder = Path(self.output_folder).expanduser().resolve()
        
    def save(self):
        """Save configuration to file."""
        try:
            config_data = {
                "eik": self.eik,
                "output_folder": str(self.output_folder),
                "encoding": self.encoding
            }
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(config_data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            logger.error(f"Failed to save config: {e}")
    
    @classmethod
    def load(cls, config_file: Path = Path("nap_config.json")) -> "GeneratorConfig":
        """Load configuration from file."""
        try:
            if config_file.exists():
                with open(config_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                return cls(
                    eik=data.get("eik", "175397143"),
                    output_folder=Path(data.get("output_folder", "xml_output")),
                    config_file=config_file,
                    encoding=data.get("encoding", "windows-1251")
                )
        except Exception as e:
            logger.error(f"Failed to load config: {e}")
        
        return cls(eik="175397143", config_file=config_file)


class DataProcessor:
    """Handles data loading and processing from various file formats."""
    
    @staticmethod
    def load_data(file_path: Path) -> pd.DataFrame:
        """Load data from CSV or Excel file with proper encoding detection."""
        if not file_path.exists():
            raise FileNotFoundError(f"File not found: {file_path}")
        
        ext = file_path.suffix.lower()
        
        try:
            if ext in ['.xls', '.xlsx']:
                df = pd.read_excel(file_path, dtype=str)
                logger.info(f"Successfully loaded Excel file: {file_path.name}")
            else:
                df = DataProcessor._load_csv_with_encoding_detection(file_path)
            
            # Clean column names
            df.columns = df.columns.str.strip().str.lower()
            
            # Remove completely empty rows
            df = df.dropna(how='all')
            
            return df
            
        except Exception as e:
            logger.error(f"Failed to load data from {file_path}: {e}")
            raise
    
    @staticmethod
    def _load_csv_with_encoding_detection(file_path: Path) -> pd.DataFrame:
        """Load CSV with automatic encoding detection."""
        encodings = ['utf-8', 'windows-1251', 'cp1252', 'iso-8859-1', 'utf-8-sig']
        
        for encoding in encodings:
            try:
                df = pd.read_csv(file_path, encoding=encoding, dtype=str)
                logger.info(f"Successfully loaded CSV with encoding: {encoding}")
                return df
            except UnicodeDecodeError:
                continue
            except Exception as e:
                logger.warning(f"Failed to load CSV with {encoding}: {e}")
                continue
        
        raise ValueError("Could not determine file encoding")
    
    @staticmethod
    def format_date(date_value: Any) -> str:
        """Format various date formats to YYYY-MM-DD."""
        if pd.isna(date_value) or date_value is None:
            return ""
        
        date_str = str(date_value).strip()
        if not date_str:
            return ""
        
        # Already in correct format
        if re.match(r'^\d{4}-\d{2}-\d{2}$', date_str):
            return date_str
        
        # Try various formats
        formats = [
            '%Y-%m-%d', '%d/%m/%Y', '%m/%d/%Y', '%d.%m.%Y', 
            '%d-%m-%Y', '%m/%d/%y', '%d/%m/%y'
        ]
        
        for fmt in formats:
            try:
                dt = datetime.strptime(date_str, fmt)
                return dt.strftime('%Y-%m-%d')
            except ValueError:
                continue
        
        raise ValidationError(f"Invalid date format: {date_str}")
    
    @staticmethod
    def row_to_employee_data(row: pd.Series) -> EmployeeData:
        """Convert DataFrame row to EmployeeData object."""
        try:
            doc_type_raw = row.get('documenttype', '1')
            doc_type = DocumentType(int(str(doc_type_raw).strip() or '1'))
            
            return EmployeeData(
                egn=str(row.get('egn', '')).strip(),
                firstname=str(row.get('firstname', '')).strip().upper(),
                secondname=str(row.get('secondname', '')).strip().upper(),
                thirdname=str(row.get('thirdname', '')).strip().upper(),
                contractdate=DataProcessor.format_date(row.get('contractdate')),
                begindate=DataProcessor.format_date(row.get('begindate')),
                document_type=doc_type,
                employtype=str(row.get('employtype', '01')).zfill(2),
                codecorrection=str(row.get('codecorrection', '0')),
                egntype=str(row.get('egntype', '0')),
                contracttype=str(row.get('contracttype', '001')).zfill(3),
                termdate=DataProcessor.format_date(row.get('termdate')) or None,
                salary=str(row.get('salary', '')) or None,
                codenkpd=str(row.get('codenkpd', '')).zfill(8) if row.get('codenkpd') else '',
                codekid=str(row.get('codekid', '')).zfill(4) if row.get('codekid') else '',
                codeekatte=str(row.get('codeekatte', '99999')).zfill(5),
                codehours=str(row.get('codehours', '1')),
                workinghours=str(row.get('workinghours', '8')),
                vacationdays=str(row.get('vacationdays', '20')),
                changedate=DataProcessor.format_date(row.get('changedate')) or None,
                entrydate=DataProcessor.format_date(row.get('entrydate')) or None,
                usedvacation=str(row.get('usedvacation', '0')),
                enddate=DataProcessor.format_date(row.get('enddate')) or None,
                endreason=str(row.get('endreason', '000')).zfill(3),
                experience=str(row.get('experience', '000000')).zfill(6)
            )
        except Exception as e:
            logger.error(f"Failed to convert row to EmployeeData: {e}")
            raise ValidationError(f"Invalid employee data: {e}")


class XMLGenerator:
    """Generates XML files from employee data."""
    
    def __init__(self, config: GeneratorConfig):
        self.config = config
        self.counters: Dict[DocumentType, int] = {
            DocumentType.NEW_EMPLOYEE: 1,
            DocumentType.EMPLOYEE_CHANGE: 1,
            DocumentType.EMPLOYEE_TERMINATION: 1
        }
        self._initialize_counters()
    
    def _initialize_counters(self):
        """Initialize counters based on existing files."""
        try:
            if not self.config.output_folder.exists():
                return
            
            pattern = re.compile(
                rf"^ETZ{re.escape(self.config.eik)}_(\d)(\d{{4}})\.xml$", 
                re.IGNORECASE
            )
            
            for file_path in self.config.output_folder.iterdir():
                if not file_path.is_file():
                    continue
                
                match = pattern.match(file_path.name)
                if match:
                    doc_type = DocumentType(int(match.group(1)))
                    number = int(match.group(2))
                    self.counters[doc_type] = max(self.counters[doc_type], number + 1)
                    
        except Exception as e:
            logger.error(f"Failed to initialize counters: {e}")
    
    def generate_xml(self, employee: EmployeeData) -> str:
        """Generate XML file for employee data."""
        try:
            root = self._create_xml_element(employee)
            filename = self._generate_filename(employee.document_type)
            self._save_xml(root, filename)
            
            logger.info(f"Generated XML file: {filename}")
            return filename
            
        except Exception as e:
            logger.error(f"Failed to generate XML for employee {employee.egn}: {e}")
            raise
    
    def _create_xml_element(self, employee: EmployeeData) -> ET.Element:
        """Create XML element structure for employee."""
        root = ET.Element("etzemploy")
        ET.SubElement(root, "eik").text = self.config.eik
        
        contract = ET.SubElement(root, "contract")
        rowenum = ET.SubElement(contract, "rowenum")
        
        # Common fields
        common_fields = {
            "employtype": employee.employtype,
            "codecorrection": employee.codecorrection,
            "documenttype": str(employee.document_type.value),
            "egn": employee.egn,
            "egntype": employee.egntype,
            "firstname": employee.firstname,
            "secondname": employee.secondname,
            "thirdname": employee.thirdname,
            "contractdate": employee.contractdate,
            "contracttype": employee.contracttype,
            "begindate": employee.begindate,
        }
        
        if employee.termdate:
            common_fields["termdate"] = employee.termdate
        
        # Document type specific fields
        if employee.document_type == DocumentType.NEW_EMPLOYEE:
            specific_fields = {
                "salary": employee.salary or "",
                "codenkpd": employee.codenkpd,
                "codekid": employee.codekid,
                "codeekatte": employee.codeekatte,
                "codehours": employee.codehours,
                "workinghours": employee.workinghours,
                "vacationdays": employee.vacationdays,
            }
        elif employee.document_type == DocumentType.EMPLOYEE_CHANGE:
            specific_fields = {
                "changedate": employee.changedate or "",
                "entrydate": employee.entrydate or "",
                "salary": employee.salary or "",
                "codenkpd": employee.codenkpd,
                "codekid": employee.codekid,
                "codeekatte": employee.codeekatte,
                "codehours": employee.codehours,
                "workinghours": employee.workinghours,
                "vacationdays": employee.vacationdays,
            }
        else:  # EMPLOYEE_TERMINATION
            specific_fields = {
                "usedvacation": employee.usedvacation,
                "enddate": employee.enddate or "",
                "endreason": employee.endreason,
                "experience": employee.experience,
            }
        
        # Add all fields to XML
        all_fields = {**common_fields, **specific_fields}
        for field_name, field_value in all_fields.items():
            ET.SubElement(rowenum, field_name).text = str(field_value)
        
        return root
    
    def _generate_filename(self, doc_type: DocumentType) -> str:
        """Generate filename for XML file."""
        counter = self.counters[doc_type]
        filename = f"ETZ{self.config.eik}_{doc_type.value}{counter:04d}.xml"
        self.counters[doc_type] += 1
        return filename
    
    def _save_xml(self, root: ET.Element, filename: str):
        """Save XML to file with pretty formatting."""
        self.config.output_folder.mkdir(parents=True, exist_ok=True)
        file_path = self.config.output_folder / filename
        
        # Create pretty formatted XML
        rough_string = ET.tostring(root, encoding=self.config.encoding)
        reparsed = minidom.parseString(rough_string)
        pretty_xml = reparsed.toprettyxml(indent="  ", encoding=self.config.encoding.upper())
        
        with open(file_path, 'wb') as f:
            f.write(pretty_xml)


class NAPXMLGeneratorApp:
    """Main application class for the GUI."""
    
    def __init__(self, root: tk.Tk):
        self.root = root
        self.config = GeneratorConfig.load()
        self.setup_variables()  # Initialize variables first
        self.setup_ui()
        
        logger.info("Application started successfully")
    
    def setup_variables(self):
        """Initialize UI variables."""
        self.input_file_var = tk.StringVar()
        self.output_folder_var = tk.StringVar(value=str(self.config.output_folder))
        self.progress_var = tk.DoubleVar()
        self.status_var = tk.StringVar(value="Ready")
        self.cancel_requested = False
    
    def setup_ui(self):
        """Setup the user interface."""
        self.root.title("NAP XML Generator")
        self.root.geometry("1000x750")
        self.root.minsize(900, 650)
        
        # Configure style
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
        elif "clam" in style.theme_names():
            style.theme_use("clam")
        
        self.create_main_frame()
    
    def create_main_frame(self):
        """Create the main application frame."""
        main_frame = ttk.Frame(self.root, padding=15)
        main_frame.grid(sticky=(tk.N, tk.S, tk.E, tk.W))
        
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        
        self.create_header(main_frame)
        self.create_file_selection(main_frame)
        self.create_controls(main_frame)
        self.create_progress_section(main_frame)
        self.create_log_section(main_frame)
        self.create_status_bar()
    
    def create_header(self, parent):
        """Create application header."""
        header_frame = ttk.Frame(parent)
        header_frame.grid(row=0, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        
        title_label = ttk.Label(
            header_frame, 
            text="🏢 NAP XML Generator", 
            font=("Segoe UI", 18, "bold")
        )
        title_label.pack(anchor=tk.W)
        
        eik_label = ttk.Label(
            header_frame, 
            text=f"EIK: {self.config.eik}", 
            font=("Segoe UI", 10, "bold"), 
            foreground="blue"
        )
        eik_label.pack(anchor=tk.W)
        
        ttk.Separator(parent).grid(row=1, column=0, columnspan=3, sticky=(tk.E, tk.W), pady=8)
    
    def create_file_selection(self, parent):
        """Create file selection section."""
        files_frame = ttk.LabelFrame(parent, text="Files", padding=10)
        files_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        files_frame.columnconfigure(1, weight=1)
        
        # Input file selection
        ttk.Label(files_frame, text="Input File:").grid(row=0, column=0, sticky=tk.W, padx=5, pady=8)
        input_entry = ttk.Entry(files_frame, textvariable=self.input_file_var, state="readonly")
        input_entry.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(
            files_frame, 
            text="📁 Browse", 
            command=self.select_input_file
        ).grid(row=0, column=2, padx=5)
        
        # Output folder selection
        ttk.Label(files_frame, text="Output Folder:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=8)
        output_entry = ttk.Entry(files_frame, textvariable=self.output_folder_var)
        output_entry.grid(row=1, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(
            files_frame, 
            text="📁 Browse", 
            command=self.select_output_folder
        ).grid(row=1, column=2, padx=5)
    
    def create_controls(self, parent):
        """Create control buttons."""
        controls_frame = ttk.Frame(parent)
        controls_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=15)
        
        self.preview_btn = ttk.Button(
            controls_frame, 
            text="👁️ Preview Data", 
            command=self.preview_data
        )
        self.preview_btn.pack(side=tk.LEFT, padx=8)
        
        self.generate_btn = ttk.Button(
            controls_frame, 
            text="⚡ Generate XML", 
            command=self.generate_xml_files
        )
        self.generate_btn.pack(side=tk.LEFT, padx=8)
        
        self.cancel_btn = ttk.Button(
            controls_frame, 
            text="⏹️ Cancel", 
            command=self.cancel_operation
        )
        self.cancel_btn.pack(side=tk.LEFT, padx=8)
        
        self.open_folder_btn = ttk.Button(
            controls_frame, 
            text="📂 Open Output", 
            command=self.open_output_folder
        )
        self.open_folder_btn.pack(side=tk.LEFT, padx=8)
        
        ttk.Button(
            controls_frame, 
            text="❓ Help", 
            command=self.show_help
        ).pack(side=tk.LEFT, padx=8)
        
        ttk.Button(
            controls_frame, 
            text="❌ Exit", 
            command=self.on_exit
        ).pack(side=tk.RIGHT, padx=8)
    
    def create_progress_section(self, parent):
        """Create progress bar section."""
        progress_frame = ttk.Frame(parent)
        progress_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        
        self.progress_bar = ttk.Progressbar(
            progress_frame, 
            variable=self.progress_var, 
            maximum=100
        )
        self.progress_bar.pack(fill=tk.X, padx=5)
        
        self.progress_label = ttk.Label(progress_frame, text="")
        self.progress_label.pack(anchor=tk.W, padx=5, pady=5)
    
    def create_log_section(self, parent):
        """Create log display section."""
        log_frame = ttk.LabelFrame(parent, text="Log", padding=8)
        log_frame.grid(row=5, column=0, columnspan=3, sticky=(tk.N, tk.S, tk.E, tk.W), pady=10)
        
        parent.rowconfigure(5, weight=1)
        parent.columnconfigure(1, weight=1)
        
        self.log_text = scrolledtext.ScrolledText(
            log_frame, 
            height=20, 
            font=("Consolas", 9)
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
    
    def create_status_bar(self):
        """Create status bar."""
        status_bar = ttk.Label(
            self.root, 
            textvariable=self.status_var, 
            relief=tk.SUNKEN, 
            anchor=tk.W, 
            padding=5
        )
        status_bar.grid(row=1, column=0, sticky=(tk.E, tk.W))
    
    def log_message(self, message: str):
        """Add message to log display."""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
    
    def select_input_file(self):
        """Open file dialog to select input file."""
        file_path = filedialog.askopenfilename(
            title="Select Input File",
            filetypes=[
                ("CSV files", "*.csv"),
                ("Excel files", "*.xls;*.xlsx"),
                ("All files", "*.*")
            ]
        )
        
        if file_path:
            self.input_file_var.set(file_path)
            self.log_message(f"Selected file: {Path(file_path).name}")
            self.status_var.set(f"File: {Path(file_path).name}")
    
    def select_output_folder(self):
        """Open dialog to select output folder."""
        folder_path = filedialog.askdirectory(title="Select Output Folder")
        
        if folder_path:
            self.output_folder_var.set(folder_path)
            self.config.output_folder = Path(folder_path)
            self.config.save()
            self.log_message(f"Output folder: {folder_path}")
    
    def preview_data(self):
        """Preview loaded data in a new window."""
        try:
            if not self.input_file_var.get():
                messagebox.showerror("Error", "Please select an input file first.")
                return
            
            df = DataProcessor.load_data(Path(self.input_file_var.get()))
            self._show_preview_window(df)
            
        except Exception as e:
            self.log_message(f"Preview error: {e}")
            messagebox.showerror("Preview Error", str(e))
    
    def _show_preview_window(self, df: pd.DataFrame):
        """Show data preview in a new window."""
        preview_window = tk.Toplevel(self.root)
        preview_window.title(f"Data Preview (First 50 rows)")
        preview_window.geometry("1200x800")
        
        info_label = ttk.Label(
            preview_window, 
            text=f"Rows: {len(df)} | Columns: {len(df.columns)}"
        )
        info_label.pack(anchor=tk.W, padx=10, pady=8)
        
        tree_frame = ttk.Frame(preview_window)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        columns = list(df.columns)
        tree = ttk.Treeview(tree_frame, columns=columns, show="headings")
        
        # Add scrollbars
        v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
        h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        
        # Grid layout
        tree.grid(row=0, column=0, sticky="nsew")
        v_scrollbar.grid(row=0, column=1, sticky="ns")
        h_scrollbar.grid(row=1, column=0, sticky="ew")
        
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)
        
        # Configure columns
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=150, minwidth=100)
        
        # Add data
        for idx, row in df.head(50).iterrows():
            values = [str(row.get(col, ""))[:200] for col in columns]
            tree.insert("", tk.END, values=values)
    
    def generate_xml_files(self):
        """Generate XML files from input data."""
        if not self.input_file_var.get():
            messagebox.showerror("Error", "Please select an input file.")
            return
        
        if not self.output_folder_var.get():
            messagebox.showerror("Error", "Please select an output folder.")
            return
        
        self.config.output_folder = Path(self.output_folder_var.get())
        self.config.save()
        
        self.cancel_requested = False
        self.generate_btn.configure(state="disabled")
        self.progress_var.set(0)
        
        # Run generation in separate thread
        import threading
        threading.Thread(target=self._generate_xml_thread, daemon=True).start()
    
    def _generate_xml_thread(self):
        """Generate XML files in background thread."""
        try:
            # Load data
            df = DataProcessor.load_data(Path(self.input_file_var.get()))
            total_rows = len(df)
            
            # Initialize generator
            generator = XMLGenerator(self.config)
            
            generated_files = []
            errors = []
            
            for idx, (_, row) in enumerate(df.iterrows()):
                if self.cancel_requested:
                    self.root.after(0, lambda: self.log_message("Operation cancelled"))
                    break
                
                try:
                    employee_data = DataProcessor.row_to_employee_data(row)
                    filename = generator.generate_xml(employee_data)
                    generated_files.append(filename)
                    
                    self.root.after(0, lambda f=filename: self.log_message(f"✅ Generated: {f}"))
                    
                except Exception as e:
                    error_msg = f"Row {idx + 1}: {str(e)}"
                    errors.append(error_msg)
                    self.root.after(0, lambda msg=error_msg: self.log_message(f"❌ Error: {msg}"))
                
                # Update progress
                progress = ((idx + 1) / total_rows) * 100
                self.root.after(0, lambda p=progress: self.progress_var.set(p))
                self.root.after(0, lambda i=idx+1, t=total_rows: 
                               self.progress_label.configure(text=f"Processing: {i}/{t}"))
            
            # Show completion message
            self.root.after(0, lambda: self._show_completion_message(generated_files, errors))
            
        except Exception as e:
            self.root.after(0, lambda: self.log_message(f"Generation failed: {e}"))
            self.root.after(0, lambda: messagebox.showerror("Generation Error", str(e)))
        
        finally:
            self.root.after(0, lambda: self.generate_btn.configure(state="normal"))
            self.root.after(0, lambda: self.progress_label.configure(text=""))
    
    def _show_completion_message(self, generated_files: List[str], errors: List[str]):
        """Show completion message with results summary."""
        if generated_files:
            message = f"Successfully generated {len(generated_files)} XML files."
            if errors:
                message += f"\n{len(errors)} errors occurred. Check log for details."
            messagebox.showinfo("Generation Complete", message)
            self.log_message(f"Generation complete: {len(generated_files)} files, {len(errors)} errors")
        else:
            messagebox.showwarning("Generation Complete", "No files were generated.")
    
    def cancel_operation(self):
        """Cancel the current operation."""
        self.cancel_requested = True
        self.log_message("Cancellation requested...")
    
    def open_output_folder(self):
        """Open the output folder in system file explorer."""
        output_path = Path(self.output_folder_var.get())
        if not output_path.exists():
            messagebox.showinfo("Info", "Output folder doesn't exist yet.")
            return
        
        try:
            if platform.system() == "Windows":
                subprocess.run(["explorer", str(output_path)], check=False)
            elif platform.system() == "Darwin":
                subprocess.run(["open", str(output_path)], check=False)
            else:
                subprocess.run(["xdg-open", str(output_path)], check=False)
            
            self.log_message(f"Opened folder: {output_path}")
            
        except Exception as e:
            self.log_message(f"Failed to open folder: {e}")
    
    def show_help(self):
        """Show help dialog."""
        help_text = """
NAP XML Generator - Help

Supported Input Files:
• CSV files (various encodings supported)
• Excel files (.xls, .xlsx)

Steps:
1. Select your data file (CSV or Excel)
2. Choose output folder for XML files
3. Use 'Preview Data' to verify your data
4. Click 'Generate XML' to create files

Features:
• Automatic encoding detection for CSV files
• Data validation and error reporting
• Progress tracking with cancellation support
• Pretty-formatted XML output (WINDOWS-1251)
• Automatic file naming: ETZ<EIK>_<type><nnnn>.xml

Required Columns:
• egn (10 digits)
• firstname, secondname, thirdname
• contractdate, begindate (YYYY-MM-DD format)
• documenttype (1=New, 2=Change, 3=Termination)

Optional columns depend on document type.
Check the log for detailed error messages.
        """
        
        help_window = tk.Toplevel(self.root)
        help_window.title("Help")
        help_window.geometry("750x500")
        help_window.resizable(True, True)
        
        text_widget = scrolledtext.ScrolledText(
            help_window, 
            wrap=tk.WORD, 
            font=("Consolas", 10)
        )
        text_widget.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        text_widget.insert(tk.END, help_text.strip())
        text_widget.configure(state="disabled")
        
        ttk.Button(
            help_window, 
            text="Close", 
            command=help_window.destroy
        ).pack(pady=10)
    
    def on_exit(self):
        """Handle application exit."""
        self.config.save()
        logger.info("Application closing")
        self.root.quit()
        self.root.destroy()


class CLIInterface:
    """Command-line interface for batch processing."""
    
    def __init__(self):
        self.config = GeneratorConfig.load()
    
    def process_file(self, input_file: str, output_folder: Optional[str] = None) -> None:
        """Process a file via command line."""
        try:
            if output_folder:
                self.config.output_folder = Path(output_folder)
            
            print(f"Loading data from: {input_file}")
            df = DataProcessor.load_data(Path(input_file))
            print(f"Loaded {len(df)} rows")
            
            generator = XMLGenerator(self.config)
            generated_files = []
            errors = []
            
            for idx, (_, row) in enumerate(df.iterrows()):
                try:
                    employee_data = DataProcessor.row_to_employee_data(row)
                    filename = generator.generate_xml(employee_data)
                    generated_files.append(filename)
                    print(f"Generated: {filename}")
                    
                except Exception as e:
                    error_msg = f"Row {idx + 1}: {str(e)}"
                    errors.append(error_msg)
                    print(f"Error: {error_msg}")
            
            print(f"\nCompleted: {len(generated_files)} files generated, {len(errors)} errors")
            if errors:
                print("\nErrors:")
                for error in errors[:10]:  # Show first 10 errors
                    print(f"  {error}")
                if len(errors) > 10:
                    print(f"  ... and {len(errors) - 10} more errors")
                    
        except Exception as e:
            print(f"Processing failed: {e}")
            logger.error(f"CLI processing failed: {e}")


def main():
    """Main application entry point."""
    import sys
    
    if len(sys.argv) > 1:
        # CLI mode
        cli = CLIInterface()
        input_file = sys.argv[1]
        output_folder = sys.argv[2] if len(sys.argv) > 2 else None
        cli.process_file(input_file, output_folder)
    else:
        # GUI mode
        root = tk.Tk()
        app = NAPXMLGeneratorApp(root)
        
        try:
            root.mainloop()
        except KeyboardInterrupt:
            logger.info("Application interrupted by user")
        except Exception as e:
            logger.error(f"Application error: {e}")
            messagebox.showerror("Application Error", f"Unexpected error: {e}")


if __name__ == "__main__":
    main()