import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk
import os
import traceback
from datetime import datetime, date, timedelta, time as time_of_day
import openpyxl
from openpyxl.worksheet.hyperlink import Hyperlink
import openpyxl.packaging.relationship
import zipfile
import xml.etree.ElementTree as ET
import re

class XLSXMergerApp:
    # Column mapping: Results column → Template column
    XLSM_COLUMN_MAP = {
        'Date':                     'Detection Date',
        'Time':                     'Detection Time',
        'Emission Classification':  'Detection Type',
        'Equipment_Type':           'Equipment',
        'Component_Type':           'Component',
        '# of Tanks':              'Number of Tanks',
        '# of Flares':             'Number of Flares',
        'Emission_Size':            'Magnitude',
        'Consistency':              'Persistence',
        'HSE':                      'HSE Observations',
        'HSE Notes':                'HSE Notes',
        'PICTURE':                  'Image URL',
        'VIDEO':                    'Video URL',
    }

    # Results column → Flight Report V2 header. File 2 stays the tablet workbook.
    FLIGHT_V2_COLUMN_MAP = {
        'Date':                     'Detection Date',
        'Time':                     'Detection Time',
        'Emission Classification':  'Detection Type',
        'Equipment_Type':           'Equipment',
        'Component_Type':           'Component',
        '# of Tanks':               'Number of Tanks',
        '# of Flares':              'Number of Flares',
        'Emission_Size':            'Magnitude',
        'Consistency':              'Persistence',
        'HSE':                      'HSE Observations',
        'HSE Notes':                'HSE Notes',
        'PICTURE':                  'Image URL',
        'VIDEO':                    'Video URL',
        'Gen. Notes':               'Flyover Notes',
    }

    # Copied onto extra detection rows. Never overwritten from the tablet file.
    FLIGHT_V2_IDENTITY_COLUMNS = (
        'FID',
        'Facility_ID',
        'Site Name',
        'Inspection Type',
        'Area',
        'Site Latitude',
        'Site Longitude',
        'Facility Type',
    )

    # Template header → defined name on the Validation sheet.
    FLIGHT_V2_DROPDOWN_NAMES = {
        'Detection Type': 'Emission_Type',
        'Magnitude': 'Size',
        'Persistence': 'Persistence',
        'Equipment': 'Equipment',
        'Component': 'Component',
        'Flare Pilot Lit?': 'Flare_Unlit',
        'Any Tank Hatches Fully Open?': 'Tank_Hatches',
    }

    # Tablet wording → Validation-sheet wording. Keys are lowercase.
    FLIGHT_V2_SYNONYMS = {
        'Detection Type': {},
        'Magnitude': {},
        'Persistence': {},
        'Equipment': {
            'tank': 'Tank - Oil',
            'flare': 'Flare/Combustor',
            'heater': 'Line Heater',
            'pipe': 'Piping',
            'compressor': 'Engine/Compr/Gen',
            'wellhead': 'Wellhead',
        },
        'Component': {
            'thief hatch': 'Hatch',
            't connection': 'Connector',
            'prv': 'PRV',
            'other': 'Other',
        },
    }

    # Component_Type values that belong on a different dropdown column.
    # Component itself is left blank.
    FLIGHT_V2_COMPONENT_REROUTE = {
        'lit': ('Flare Pilot Lit?', 'Yes'),
        'unlit': ('Flare Pilot Lit?', 'No'),
        'open tank': ('Any Tank Hatches Fully Open?', 'Yes'),
    }

    FLIGHT_V2_SHEET = 'Data Collection'
    FLIGHT_V2_DATA_START_ROW = 3
    _X14_EXT_RE = re.compile(
        r'<ext\b[^>]*uri="\{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF\}"[^>]*>.*?</ext>',
        re.DOTALL,
    )

    def __init__(self, root):
        self.root = root
        self.root.title("Flight Report V2")
        self.root.geometry("1180x700")
        self.root.resizable(True, True)
        
        # Set dark theme
        self.style = ttk.Style()
        
        # Configure dark theme colors
        bg_color = '#2b2b2b'
        self.root.configure(bg=bg_color)
        
        # Configure frame styles
        self.style.configure('TFrame', background=bg_color)
        self.style.configure('TLabelframe', background=bg_color, foreground='white')
        self.style.configure('TLabelframe.Label', background=bg_color, foreground='white')
        
        # Configure label styles
        self.style.configure('TLabel', background=bg_color, foreground='white')
        
        # Simple dark button style
        self.style.configure('TButton',
            background=bg_color,
            foreground='black'
        )
        
        # Simple dark accent button style
        self.style.configure('Accent.TButton',
            background=bg_color,
            foreground='#1e1e1e',
            font=("Arial", 12, "bold")
        )

        # Configure Radiobutton style for dark theme
        self.style.configure('TRadiobutton', background=bg_color, foreground='white')
        
        # Configure the log text colors
        self.log_background = '#1e1e1e'
        self.log_foreground = '#ffffff'

        # Persistent logfile – one per run, saved next to the script
        log_filename = f"csvmerge_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        self.log_path = os.path.join(os.getcwd(), log_filename)
        # Open in line-buffered append mode so data hits disk immediately
        self.log_file = open(self.log_path, "a", encoding="utf-8", buffering=1)
        print(f"[csvmerge] Writing detailed log to {self.log_path}")
        
        self.file1_path = None
        self.file2_path = None
        self.kmz_path = None
        self.filter_date = None

        # Only Flight Report V2 is available. Standard XLSX and XLSM modes stay in code but are not offered.
        self.merge_mode = tk.StringVar(value="flight_v2")
        
        self.create_widgets()
    
    def create_widgets(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Title
        title_label = ttk.Label(main_frame, text="Flight Report V2", font=("Arial", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 10))

        # ── File selection frames ──────────────────────────────────────
        # Create three frames side by side
        self.left_frame = ttk.LabelFrame(main_frame, text="Flight Report Template (V2)", padding="10")
        self.left_frame.grid(row=1, column=0, padx=(0, 5), sticky="nsew")
        
        self.middle_frame = ttk.LabelFrame(main_frame, text="Results Folder", padding="10")
        self.middle_frame.grid(row=1, column=1, padx=5, sticky="nsew")
        
        right_frame = ttk.LabelFrame(main_frame, text="KMZ File (Coordinates)", padding="10")
        right_frame.grid(row=1, column=2, padx=(5, 0), sticky="nsew")
        
        # Configure grid weights
        main_frame.columnconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.columnconfigure(2, weight=1)
        main_frame.rowconfigure(1, weight=1)
        main_frame.rowconfigure(4, weight=2)  # More weight for log area
        
        # Left frame widgets (File 1)
        self.file1_label = ttk.Label(self.left_frame, text="No file selected", wraplength=200)
        self.file1_label.pack(fill=tk.X, expand=True, pady=(0, 10))
        
        file1_button = ttk.Button(self.left_frame, text="Browse...", command=self.browse_file1)
        file1_button.pack(pady=5)
        
        # Middle frame widgets (File 2)
        self.file2_label = ttk.Label(self.middle_frame, text="No file selected", wraplength=200)
        self.file2_label.pack(fill=tk.X, expand=True, pady=(0, 10))
        
        file2_button = ttk.Button(self.middle_frame, text="Browse...", command=self.browse_file2)
        file2_button.pack(pady=5)
        
        # Right frame widgets (KMZ File)
        self.kmz_label = ttk.Label(right_frame, text="No KMZ file selected", wraplength=200)
        self.kmz_label.pack(fill=tk.X, expand=True, pady=(0, 10))
        
        kmz_button = ttk.Button(right_frame, text="Browse...", command=self.browse_kmz)
        kmz_button.pack(pady=5)
        
        # Date filter widgets are kept for the older merge modes, but Flight Report V2
        # includes every date, so the control stays disabled and off the window.
        self.date_frame = ttk.LabelFrame(main_frame, text="Date Filter (Not used)", padding="10")
        self.date_frame.grid(row=2, column=0, columnspan=3, pady=(20, 10), sticky="ew")
        
        self.date_instruction_label = ttk.Label(self.date_frame, text="All dates in the results folder are merged into one report.", font=("Arial", 10))
        self.date_instruction_label.pack(pady=(0, 5))
        
        self.date_entry_main = ttk.Entry(self.date_frame, font=("Arial", 12), width=15)
        self.date_entry_main.pack(pady=5)
        
        # Add placeholder text
        self.date_entry_main.insert(0, "YYYY-MM-DD")
        self.date_entry_main.bind("<FocusIn>", self.clear_date_placeholder)
        self.date_entry_main.bind("<FocusOut>", self.restore_date_placeholder)
        self.date_entry_main.config(state="disabled")
        self.date_frame.grid_remove()
        
        # Merge button at the bottom
        merge_button = ttk.Button(main_frame, text="MERGE", command=self.merge_files, style="Accent.TButton")
        merge_button.grid(row=3, column=0, columnspan=3, pady=(10, 10), sticky="ew")
        
        # Log/Error display area
        log_frame = ttk.LabelFrame(main_frame, text="Log and Errors", padding="10")
        log_frame.grid(row=4, column=0, columnspan=3, pady=(10, 0), sticky="nsew")
        
        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            wrap=tk.WORD,
            height=10,
            bg=self.log_background,
            fg=self.log_foreground,
            insertbackground='black'  # cursor color
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
        self.log_text.config(state=tk.DISABLED)
        
        # Clear log button
        clear_log_button = ttk.Button(log_frame, text="Clear Log", command=self.clear_log)
        clear_log_button.pack(pady=(5, 0), anchor=tk.E)
        
        # Status bar
        self.status_var = tk.StringVar()
        self.status_var.set("Ready")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        
        # Initialize log
        self.log("Application started. Ready to build a Flight Report V2.")
    
    def log(self, message, level="INFO"):
        """Add a message to the log with timestamp and level."""
        timestamp = datetime.now().strftime("%H:%M:%S")
        log_entry = f"[{timestamp}] [{level}] {message}\n"
        
        # Configure colors based on level
        tags = {"INFO": "info", "WARNING": "warning", "ERROR": "error"}
        
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, log_entry, tags.get(level, "info"))
        
        # Configure tag colors with dark theme appropriate colors
        self.log_text.tag_config("info", foreground='#ffffff')  # white
        self.log_text.tag_config("warning", foreground='#ffa500')  # orange
        self.log_text.tag_config("error", foreground='#ff6b6b')  # light red
        
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

        # Also write to disk
        try:
            self.log_file.write(log_entry)
        except Exception:
            # If writing fails, ignore – GUI log still shows the message
            pass
    
    def clear_log(self):
        """Clear the log text."""
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state=tk.DISABLED)
        self.log("Log cleared.")
    
    def _on_mode_change(self):
        """Update UI labels and options when merge mode changes."""
        mode = self.merge_mode.get()
        # Reset file selections
        self.file1_path = None
        self.file2_path = None
        self.file1_label.config(text="No file selected")
        self.file2_label.config(text="No file selected")

        if mode == "xlsm":
            self.left_frame.config(text="XLSM Template")
            self.middle_frame.config(text="Results XLSX")
            self.date_frame.config(text="Date Filter (Optional for XLSM mode)")
            self.date_instruction_label.config(
                text="Enter date to filter results (YYYY-MM-DD) or leave blank:"
            )
            self.log("Switched to XLSM Template Populate mode")
        elif mode == "flight_v2":
            self.left_frame.config(text="Flight Report Template (V2)")
            self.middle_frame.config(text="Results Folder")
            self.date_frame.config(text="Date Filter (Not used)")
            self.date_instruction_label.config(
                text="All dates in the results folder are merged into one report."
            )
            self.log("Switched to Flight Report V2 mode")
        else:
            self.left_frame.config(text="First XLSX (Site Info)")
            self.middle_frame.config(text="Second XLSX (Tablet Results)")
            self.date_frame.config(text="Date Filter (Required)")
            self.date_instruction_label.config(
                text="Enter date to filter File 2 data (YYYY-MM-DD format):"
            )
            self.log("Switched to Standard XLSX Merge mode")

    def clear_date_placeholder(self, event):
        """Clear the placeholder text when the date entry gains focus."""
        if self.date_entry_main.get() == "YYYY-MM-DD":
            self.date_entry_main.delete(0, tk.END)
    
    def restore_date_placeholder(self, event):
        """Restore the placeholder text if the date entry is empty when it loses focus."""
        if not self.date_entry_main.get().strip():
            self.date_entry_main.insert(0, "YYYY-MM-DD")
    
    def validate_date_input(self):
        """Validate the date input format and return parsed date."""
        date_str = self.date_entry_main.get().strip()
        
        if not date_str or date_str == "YYYY-MM-DD":
            return None, "Please enter a date in YYYY-MM-DD format."
        
        try:
            # Try to parse the date
            parsed_date = datetime.strptime(date_str, "%Y-%m-%d").date()
            return parsed_date, None
        except ValueError:
            return None, f"Invalid date format: '{date_str}'. Please use YYYY-MM-DD format."
    
    def browse_file1(self):
        filetypes = [("Excel files", "*.xlsx"), ("Excel Macro files", "*.xlsm"), ("All files", "*.*")]
        filepath = filedialog.askopenfilename(filetypes=filetypes)
        if filepath:
            self.file1_path = filepath
            self.file1_label.config(text=os.path.basename(filepath))
            self.status_var.set(f"First file selected: {os.path.basename(filepath)}")
            self.log(f"First file selected: {filepath}")
    
    def browse_file2(self):
        filepath = filedialog.askdirectory(title="Select Results Folder")
        if filepath:
            self.file2_path = filepath
            self.file2_label.config(text=os.path.basename(filepath))
            self.status_var.set(f"Results folder selected: {os.path.basename(filepath)}")
            self.log(f"Results folder selected: {filepath}")
    
    def browse_kmz(self):
        filepath = filedialog.askopenfilename(
            filetypes=[("KMZ files", "*.kmz"), ("KML files", "*.kml"), ("All files", "*.*")]
        )
        if filepath:
            self.kmz_path = filepath
            self.kmz_label.config(text=os.path.basename(filepath))
            self.status_var.set(f"KMZ file selected: {os.path.basename(filepath)}")
            self.log(f"KMZ file selected: {filepath}")
    
    def parse_kmz_file(self, kmz_path):
        """Parse KMZ file to extract Pin #, Latitude, and Longitude data"""
        self.log(f"Parsing KMZ file: {os.path.basename(kmz_path)}")
        
        pin_coordinates = {}
        try:
            # Check if it's a KMZ (zip) file or direct KML file
            if kmz_path.lower().endswith('.kmz'):
                # Extract KML from KMZ (zip file)
                with zipfile.ZipFile(kmz_path, 'r') as kmz:
                    # Look for doc.kml or any .kml file
                    kml_file = None
                    for filename in kmz.namelist():
                        if filename.lower().endswith('.kml'):
                            kml_file = filename
                            break
                    
                    if not kml_file:
                        self.log("No KML file found in KMZ archive", "ERROR")
                        return {}
                    
                    # Read the KML content
                    with kmz.open(kml_file) as kml:
                        kml_content = kml.read().decode('utf-8')
            else:
                # Direct KML file
                with open(kmz_path, 'r', encoding='utf-8') as kml:
                    kml_content = kml.read()
            
            # Parse XML
            root = ET.fromstring(kml_content)
            
            # Define namespaces (KML uses namespace)
            namespaces = {'kml': 'http://www.opengis.net/kml/2.2'}
            
            # Find all Placemark elements
            placemarks = root.findall('.//kml:Placemark', namespaces)
            if not placemarks:
                # Try without namespace (some KML files might not use namespace)
                placemarks = root.findall('.//Placemark')
            
            self.log(f"Found {len(placemarks)} placemarks in KMZ file")
            
            for placemark in placemarks:
                # Get name
                name_elem = placemark.find('.//kml:name', namespaces)
                if name_elem is None:
                    name_elem = placemark.find('.//name')
                
                if name_elem is not None and name_elem.text:
                    name = name_elem.text.strip()
                    
                    # Extract Pin # from name (looking for patterns like "My Place 32")
                    pin_match = re.search(r'My Place (\d+)', name, re.IGNORECASE)
                    if not pin_match:
                        # Try other patterns like "Pin 32" or just a number
                        pin_match = re.search(r'Pin (\d+)', name, re.IGNORECASE)
                    if not pin_match:
                        # Try to extract any number from the name
                        pin_match = re.search(r'(\d+)', name)
                    
                    if pin_match:
                        pin_number = pin_match.group(1)
                        
                        # Get coordinates
                        coord_elem = placemark.find('.//kml:coordinates', namespaces)
                        if coord_elem is None:
                            coord_elem = placemark.find('.//coordinates')
                        
                        if coord_elem is not None and coord_elem.text:
                            coords_text = coord_elem.text.strip()
                            # Parse coordinates (format: longitude,latitude[,altitude])
                            coords_parts = coords_text.split(',')
                            if len(coords_parts) >= 2:
                                try:
                                    longitude = float(coords_parts[0])
                                    latitude = float(coords_parts[1])
                                    
                                    pin_coordinates[pin_number] = {
                                        'latitude': latitude,
                                        'longitude': longitude,
                                        'name': name
                                    }
                                    
                                    self.log(f"  Pin {pin_number}: {latitude:.6f}, {longitude:.6f} ({name})")
                                except ValueError as e:
                                    self.log(f"  Error parsing coordinates for {name}: {e}", "WARNING")
                        else:
                            self.log(f"  No coordinates found for {name}", "WARNING")
                    else:
                        self.log(f"  Could not extract pin number from: {name}", "WARNING")
            
            self.log(f"Successfully extracted coordinates for {len(pin_coordinates)} pins")
            return pin_coordinates
            
        except Exception as e:
            self.log(f"Error parsing KMZ file: {str(e)}", "ERROR")
            self.log(f"Traceback: {traceback.format_exc()}", "ERROR")
            return {}
    
    def extract_hyperlinks(self, excel_file):
        """Extract hyperlink information from an Excel file"""
        self.log(f"Extracting hyperlink information from {os.path.basename(excel_file)}")
        
        hyperlinks = {}
        try:
            # Open the excel file with openpyxl
            workbook = openpyxl.load_workbook(excel_file, data_only=False)
            sheet = workbook.active
            
            # Extract hyperlinks
            for row_idx, row in enumerate(sheet.rows, 1):
                for col_idx, cell in enumerate(row, 1):
                    if cell.hyperlink:
                        col_letter = openpyxl.utils.get_column_letter(col_idx)
                        cell_address = f"{col_letter}{row_idx}"
                        # Store hyperlink information - clean SharePoint URLs
                        target_url = cell.hyperlink.target
                        if target_url and '-my.' in target_url:
                            target_url = target_url.replace('-my.', '.')
                        
                        hyperlinks[cell_address] = {
                            'target': target_url,
                            'cell_value': cell.value,
                            'column_name': sheet.cell(1, col_idx).value  # Get column header
                        }
            
            self.log(f"Found {len(hyperlinks)} hyperlinks in {os.path.basename(excel_file)}")
            if hyperlinks:
                sample_links = list(hyperlinks.items())[:3]
                for cell, link_info in sample_links:
                    self.log(f"  Sample: Cell {cell} (Column: {link_info['column_name']}) -> {link_info['target'][:50]}...")
            
            return hyperlinks
        
        except Exception as e:
            self.log(f"Error extracting hyperlinks: {str(e)}", "WARNING")
            return {}
    
    def process_df2_with_hyperlinks(self, df2, file2_hyperlinks):
        """Process dataframe 2 to extract hyperlinks for PICTURE and VIDEO columns"""
        self.log("Processing dataframe 2 to extract PICTURE and VIDEO hyperlinks")
        
        # Create new columns to store hyperlink URLs
        df2["PICTURE_URL"] = ""
        df2["VIDEO_URL"] = ""
        
        # Get column indices for PICTURE and VIDEO
        workbook = openpyxl.load_workbook(self.file2_path, data_only=False)
        sheet = workbook.active
        
        picture_col_idx = None
        video_col_idx = None
        site_col_idx = None
        
        # Find column indices (case-insensitive)
        for col_idx in range(1, sheet.max_column + 1):
            col_name = sheet.cell(1, col_idx).value
            if col_name and isinstance(col_name, str):
                if col_name.upper() == "PICTURE":
                    picture_col_idx = col_idx
                elif col_name.upper() == "VIDEO":
                    video_col_idx = col_idx
                elif col_name.upper() == "SITE #":
                    site_col_idx = col_idx
        
        if not picture_col_idx:
            self.log("Warning: PICTURE column not found in file 2", "WARNING")
        if not video_col_idx:
            self.log("Warning: VIDEO column not found in file 2", "WARNING")
        
        if picture_col_idx and site_col_idx:
            picture_col_letter = openpyxl.utils.get_column_letter(picture_col_idx)
            
            # Create mapping of row number to hyperlink URL for PICTURE column
            picture_links = {}
            for row_idx in range(2, sheet.max_row + 1):  # Skip header row
                cell_addr = f"{picture_col_letter}{row_idx}"
                if cell_addr in file2_hyperlinks:
                    site_value = sheet.cell(row_idx, site_col_idx).value
                    if site_value:
                        picture_links[row_idx] = file2_hyperlinks[cell_addr]['target']
            
            # Apply to dataframe
            for idx, row in df2.iterrows():
                row_num = idx + 2  # +2 because idx is 0-based and Excel is 1-based, and we have header row
                if row_num in picture_links:
                    df2.at[idx, "PICTURE_URL"] = picture_links[row_num]
        
        if video_col_idx and site_col_idx:
            video_col_letter = openpyxl.utils.get_column_letter(video_col_idx)
            
            # Create mapping of row number to hyperlink URL for VIDEO column
            video_links = {}
            for row_idx in range(2, sheet.max_row + 1):  # Skip header row
                cell_addr = f"{video_col_letter}{row_idx}"
                if cell_addr in file2_hyperlinks:
                    site_value = sheet.cell(row_idx, site_col_idx).value
                    if site_value:
                        video_links[row_idx] = file2_hyperlinks[cell_addr]['target']
            
            # Apply to dataframe
            for idx, row in df2.iterrows():
                row_num = idx + 2  # +2 because idx is 0-based and Excel is 1-based, and we have header row
                if row_num in video_links:
                    df2.at[idx, "VIDEO_URL"] = video_links[row_num]
        
        # Log statistics
        picture_count = df2["PICTURE_URL"].notna().sum()
        video_count = df2["VIDEO_URL"].notna().sum()
        self.log(f"Extracted {picture_count} PICTURE URLs and {video_count} VIDEO URLs")
        
        return df2
    
    def validate_files(self):
        # Check if both files are selected
        if not self.file1_path or not self.file2_path:
            messagebox.showerror("Error", "Please select both XLSX files.")
            self.log("Error: Please select both XLSX files.", "ERROR")
            return False
        
        # KMZ file is optional - if provided, we'll add coordinates
        if self.kmz_path:
            if not os.path.exists(self.kmz_path):
                messagebox.showerror("Error", "Selected KMZ file does not exist.")
                self.log("Error: Selected KMZ file does not exist.", "ERROR")
                return False
        
        # Validate date input (mandatory)
        filter_date, date_error = self.validate_date_input()
        if date_error:
            messagebox.showerror("Error", date_error)
            self.log(f"Error: {date_error}", "ERROR")
            return False
        
        self.filter_date = filter_date
        self.log(f"Date filter set to: {filter_date}")
        
        try:
            # Try to read the files
            self.log(f"Reading file 1: {self.file1_path}")
            df1 = pd.read_excel(self.file1_path)
            
            self.log(f"Reading file 2: {self.file2_path}")
            df2 = pd.read_excel(self.file2_path)
            
            # Extract hyperlinks from both files
            file1_hyperlinks = self.extract_hyperlinks(self.file1_path)
            file2_hyperlinks = self.extract_hyperlinks(self.file2_path)
            
            # Parse KMZ file if provided
            pin_coordinates = {}
            if self.kmz_path:
                pin_coordinates = self.parse_kmz_file(self.kmz_path)
            
            # Case-insensitive column lookup
            df1_cols_upper = {col.upper(): col for col in df1.columns}
            df2_cols_upper = {col.upper(): col for col in df2.columns}
            
            # Check if dataframes are empty
            if df1.empty:
                messagebox.showerror("Error", "First file is empty.")
                self.log("Error: First file is empty.", "ERROR")
                return False
            
            if df2.empty:
                messagebox.showerror("Error", "Second file is empty.")
                self.log("Error: Second file is empty.", "ERROR")
                return False
            
            # Log dataframe shapes
            self.log(f"File 1 shape: {df1.shape[0]} rows, {df1.shape[1]} columns")
            self.log(f"File 2 shape: {df2.shape[0]} rows, {df2.shape[1]} columns")
            
            # Check if required columns exist (case insensitive)
            if "FID" not in df1_cols_upper:
                messagebox.showerror("Error", "'FID' column not found in the first file.")
                self.log("Error: 'FID' column not found in the first file.", "ERROR")
                return False
            
            if "SITE #" not in df2_cols_upper:
                messagebox.showerror("Error", "'Site #' column not found in the second file.")
                self.log("Error: 'Site #' column not found in the second file.", "ERROR")
                return False
            
            # Check for Pin # column in file 2 (optional but helpful for KMZ matching)
            pin_col = None
            self.log(f"All columns in file 2: {list(df2.columns)}")
            self.log(f"Uppercase column mapping: {df2_cols_upper}")
            
            if "PIN #" in df2_cols_upper:
                pin_col = df2_cols_upper["PIN #"]
                self.log(f"Found 'Pin #' column in file 2: '{pin_col}'")
                
                # Show sample values from this column
                sample_values = df2[pin_col].head(5).tolist()
                self.log(f"Sample values from '{pin_col}' column: {sample_values}")
            else:
                self.log("'Pin #' column not found in file 2 - KMZ coordinate matching may not work", "WARNING")
                # Check if there are similar columns
                pin_like_cols = [col for col in df2.columns if 'pin' in col.lower() or 'vid' in col.lower()]
                if pin_like_cols:
                    self.log(f"Found similar columns: {pin_like_cols}", "WARNING")
            
            # Get the actual column names using our case-insensitive mapping
            fid_col = df1_cols_upper["FID"]
            site_col = df2_cols_upper["SITE #"]
            
            # Check for NaN values in key columns
            if df1[fid_col].isna().any():
                warning_msg = f"Warning: Missing values found in {fid_col} column of first file."
                self.log(warning_msg, "WARNING")
                messagebox.showwarning("Warning", warning_msg)
            
            if df2[site_col].isna().any():
                warning_msg = f"Warning: Missing values found in {site_col} column of second file."
                self.log(warning_msg, "WARNING")
                messagebox.showwarning("Warning", warning_msg)
            
            # Check first file has at least 7 columns
            if len(df1.columns) < 7:
                messagebox.showerror("Error", "First file should have at least 7 columns (A-G).")
                self.log("Error: First file should have at least 7 columns (A-G).", "ERROR")
                return False
            
            # Preview data in log
            self.log("First 5 rows of File 1:")
            for i, row in df1.head().iterrows():
                self.log(f"  Row {i}: {fid_col}={row.get(fid_col, 'N/A')}")
            
            self.log("First 5 rows of File 2:")
            for i, row in df2.head().iterrows():
                self.log(f"  Row {i}: {site_col}={row.get(site_col, 'N/A')}")
            
            # Add the actual column names to the dataframes for later use
            df1._fid_col = fid_col
            df2._site_col = site_col
            df2._pin_col = pin_col  # Store pin column reference
            
            return True, df1, df2, file1_hyperlinks, file2_hyperlinks, pin_coordinates
        
        except Exception as e:
            error_message = f"Error reading files: {str(e)}"
            self.log(f"Error: {error_message}\n{traceback.format_exc()}", "ERROR")
            messagebox.showerror("Error", error_message)
            return False
    
    def process_df1_with_hyperlinks(self, df1, file1_hyperlinks):
        """Process dataframe 1 to extract all hyperlinks"""
        self.log("Processing dataframe 1 to extract hyperlinks")
        
        # Get column indices for all columns with hyperlinks
        workbook = openpyxl.load_workbook(self.file1_path, data_only=False)
        sheet = workbook.active
        
        fid_col_idx = None
        
        # Find FID column index (case-insensitive)
        for col_idx in range(1, sheet.max_column + 1):
            col_name = sheet.cell(1, col_idx).value
            if col_name and isinstance(col_name, str) and col_name.upper() == "FID":
                fid_col_idx = col_idx
                break
        
        if not fid_col_idx:
            self.log("Warning: FID column not found in file 1", "WARNING")
            return df1
        
        # Create a map of columns with hyperlinks
        column_hyperlinks = {}
        
        # Find columns with hyperlinks
        for cell_addr, link_info in file1_hyperlinks.items():
            col_name = link_info['column_name']
            if col_name and col_name not in column_hyperlinks:
                column_hyperlinks[col_name] = {}
        
        # For each column with hyperlinks, create a URL column
        for col_name in column_hyperlinks:
            url_col_name = f"{col_name}_URL"
            df1[url_col_name] = ""
        
        # Now populate the URL columns
        fid_col_letter = openpyxl.utils.get_column_letter(fid_col_idx)
        
        # Create a map of FID values to row indices in df1
        fid_to_indices = {}
        for idx, row in df1.iterrows():
            fid_value = str(row['FID']).strip()
            if fid_value not in fid_to_indices:
                fid_to_indices[fid_value] = []
            fid_to_indices[fid_value].append(idx)
        
        # Group hyperlinks by column and row (FID)
        for cell_addr, link_info in file1_hyperlinks.items():
            col_name = link_info['column_name']
            if not col_name:
                continue
            
            # Extract row number from cell address
            row_idx = int(''.join(filter(str.isdigit, cell_addr)))
            if row_idx <= 1:  # Skip header row
                continue
            
            # Get the FID value for this row
            fid_cell = f"{fid_col_letter}{row_idx}"
            fid_value = sheet[fid_cell].value
            
            if fid_value is None:
                continue
            
            # Convert to string for comparison
            fid_str = str(fid_value).strip()
            
            # Find all corresponding rows in the dataframe with this FID
            if fid_str in fid_to_indices:
                url_col_name = f"{col_name}_URL"
                if url_col_name in df1.columns:
                    for idx in fid_to_indices[fid_str]:
                        df1.at[idx, url_col_name] = link_info['target']
        
        # Log statistics
        url_columns = [col for col in df1.columns if col.endswith('_URL')]
        url_counts = {col: df1[col].notna().sum() for col in url_columns}
        
        for col, count in url_counts.items():
            if count > 0:
                self.log(f"Extracted {count} URLs for column {col.replace('_URL', '')}")
        
        return df1
    
    # ── XLSM Template Populate ─────────────────────────────────────────
    def populate_xlsm_template(self):
        """Populate an XLSM template with data from a results XLSX file.

        Merge key: Facility_ID (template col B) == Site # (results col D).
        Column mapping is defined in XLSM_COLUMN_MAP.
        Hyperlinks in PICTURE / VIDEO columns are preserved and written to
        Image URL / Video URL in the template.
        Macros and formatting in the template are preserved.
        """
        self.log("Starting XLSM Template Populate...")

        # ── Validate file selections ────────────────────────────────────
        if not self.file1_path or not self.file2_path:
            messagebox.showerror("Error", "Please select both the XLSM template and the results XLSX file.")
            self.log("Error: Both files must be selected.", "ERROR")
            return
        if not self.file1_path.lower().endswith('.xlsm'):
            messagebox.showerror("Error", "The template file must be an .xlsm file.")
            self.log("Error: Template file is not .xlsm", "ERROR")
            return

        try:
            self.status_var.set("Loading files...")
            self.root.update_idletasks()

            # ── Load template workbook (preserve VBA/macros) ────────────
            self.log(f"Loading template: {os.path.basename(self.file1_path)}")
            tmpl_wb = openpyxl.load_workbook(self.file1_path, keep_vba=True)

            # Use the first (or only) sheet
            tmpl_ws = tmpl_wb.active
            tmpl_sheet_name = tmpl_ws.title
            self.log(f"Template sheet: '{tmpl_sheet_name}' — {tmpl_ws.max_row - 1} data rows, {tmpl_ws.max_column} columns")

            # Build header → column-index map for template (1-based)
            tmpl_headers = {}
            for col_idx in range(1, tmpl_ws.max_column + 1):
                h = tmpl_ws.cell(1, col_idx).value
                if h:
                    tmpl_headers[h] = col_idx
            self.log(f"Template headers: {list(tmpl_headers.keys())}")

            # Build Facility_ID → row-index map (template)
            fac_id_col = tmpl_headers.get('Facility_ID')
            if fac_id_col is None:
                messagebox.showerror("Error", "'Facility_ID' column not found in the template.")
                self.log("Error: 'Facility_ID' column missing from template.", "ERROR")
                return

            # Helper: normalize a key (e.g. "2", "2.0", 2 -> "2") so the lookup
            # is tolerant of numeric/string variations.
            def _norm_key(v):
                if v is None:
                    return ""
                s = str(v).strip()
                if not s:
                    return ""
                try:
                    f = float(s)
                    if f.is_integer():
                        return str(int(f))
                    return str(f)
                except (ValueError, TypeError):
                    return s

            fac_id_to_row = {}
            for row_idx in range(2, tmpl_ws.max_row + 1):
                val = tmpl_ws.cell(row_idx, fac_id_col).value
                key = _norm_key(val)
                if key:
                    fac_id_to_row[key] = row_idx
            self.log(f"Template Facility_ID entries: {len(fac_id_to_row)}")

            # Also build an FID → row-index map as a fallback merge key.
            # Some templates use FID (sequential index) as the Site # key
            # rather than Facility_ID.
            fid_col = tmpl_headers.get('FID')
            fid_to_row = {}
            if fid_col is not None:
                for row_idx in range(2, tmpl_ws.max_row + 1):
                    val = tmpl_ws.cell(row_idx, fid_col).value
                    key = _norm_key(val)
                    if key:
                        fid_to_row[key] = row_idx
                self.log(f"Template FID entries (fallback key): {len(fid_to_row)}")

            # ── Load results workbook ───────────────────────────────────
            self.log(f"Loading results: {os.path.basename(self.file2_path)}")
            res_wb = openpyxl.load_workbook(self.file2_path, data_only=False)
            res_ws = res_wb.active
            self.log(f"Results sheet: '{res_ws.title}' — {res_ws.max_row - 1} data rows, {res_ws.max_column} columns")

            # Build header → column-index map for results (1-based)
            res_headers = {}
            for col_idx in range(1, res_ws.max_column + 1):
                h = res_ws.cell(1, col_idx).value
                if h:
                    res_headers[h] = col_idx
            self.log(f"Results headers: {list(res_headers.keys())}")

            # Verify merge key exists
            site_col = res_headers.get('Site #')
            if site_col is None:
                messagebox.showerror("Error", "'Site #' column not found in the results file.")
                self.log("Error: 'Site #' column missing from results.", "ERROR")
                return

            # ── Optional date filtering ─────────────────────────────────
            filter_date = None
            date_str = self.date_entry_main.get().strip()
            if date_str and date_str != "YYYY-MM-DD":
                try:
                    filter_date = datetime.strptime(date_str, "%Y-%m-%d").date()
                    self.log(f"Date filter active: {filter_date}")
                except ValueError:
                    messagebox.showerror("Error", f"Invalid date format: '{date_str}'. Use YYYY-MM-DD or leave blank.")
                    self.log(f"Error: Invalid date format '{date_str}'", "ERROR")
                    return

            date_col = res_headers.get('Date')

            # ── Iterate results and populate template ───────────────────
            self.status_var.set("Populating template...")
            self.root.update_idletasks()

            matched = 0
            skipped_no_match = 0
            skipped_date = 0
            skipped_empty = 0

            # Decide which template column to use as the merge key. Prefer
            # Facility_ID, but if none of the results' Site # values match
            # any Facility_ID and FID matches exist, fall back to FID.
            using_fid_fallback = False
            if fid_to_row:
                fac_hits = 0
                fid_hits = 0
                for res_row in range(2, res_ws.max_row + 1):
                    raw = res_ws.cell(res_row, site_col).value
                    k = _norm_key(raw)
                    if not k:
                        continue
                    if k in fac_id_to_row:
                        fac_hits += 1
                    if k in fid_to_row:
                        fid_hits += 1
                if fac_hits == 0 and fid_hits > 0:
                    using_fid_fallback = True
                    self.log(
                        f"No Site # values match Facility_ID, but {fid_hits} match FID. "
                        "Using FID as the merge key.",
                        "WARNING",
                    )

            active_key_map = fid_to_row if using_fid_fallback else fac_id_to_row
            active_key_name = "FID" if using_fid_fallback else "Facility_ID"

            for res_row in range(2, res_ws.max_row + 1):
                # Get Site # (merge key)
                raw_site = res_ws.cell(res_row, site_col).value
                if raw_site is None:
                    skipped_empty += 1
                    continue
                site_key = _norm_key(raw_site)

                # Optional date filter
                if filter_date and date_col:
                    raw_date = res_ws.cell(res_row, date_col).value
                    if raw_date:
                        try:
                            if isinstance(raw_date, (datetime, date)):
                                row_date = raw_date if isinstance(raw_date, date) else raw_date.date()
                            else:
                                row_date = datetime.strptime(str(raw_date).strip(), "%Y-%m-%d").date()
                            if row_date != filter_date:
                                skipped_date += 1
                                continue
                        except (ValueError, TypeError):
                            pass  # Can't parse — don't skip

                # Check if this results row has any actual data beyond Company/Batch/Site
                has_data = False
                for res_col_name in self.XLSM_COLUMN_MAP:
                    rc = res_headers.get(res_col_name)
                    if rc:
                        v = res_ws.cell(res_row, rc).value
                        if v is not None and str(v).strip() != '':
                            has_data = True
                            break
                if not has_data:
                    skipped_empty += 1
                    continue

                # Find matching template row (using the chosen key column,
                # with the other as a secondary fallback).
                tmpl_row = active_key_map.get(site_key)
                if tmpl_row is None:
                    other_map = fac_id_to_row if using_fid_fallback else fid_to_row
                    tmpl_row = other_map.get(site_key)
                if tmpl_row is None:
                    skipped_no_match += 1
                    self.log(
                        f"Results row {res_row}: No template match for Site # '{site_key}' "
                        f"(tried {active_key_name})",
                        "WARNING",
                    )
                    continue

                # ── Write mapped columns ────────────────────────────────
                for res_col_name, tmpl_col_name in self.XLSM_COLUMN_MAP.items():
                    rc = res_headers.get(res_col_name)
                    tc = tmpl_headers.get(tmpl_col_name)
                    if rc is None or tc is None:
                        continue

                    res_cell = res_ws.cell(res_row, rc)
                    value = res_cell.value
                    if value is None or str(value).strip() == '':
                        continue

                    tmpl_cell = tmpl_ws.cell(tmpl_row, tc)
                    tmpl_cell.value = value

                    # Carry over hyperlinks for PICTURE / VIDEO columns
                    if res_col_name in ('PICTURE', 'VIDEO') and res_cell.hyperlink:
                        target_url = res_cell.hyperlink.target
                        if target_url:
                            tmpl_cell.hyperlink = Hyperlink(ref=tmpl_cell.coordinate, target=target_url)
                            tmpl_cell.font = openpyxl.styles.Font(
                                color="0563C1", underline="single"
                            )

                matched += 1
                if matched <= 5:
                    self.log(f"  Populated template row {tmpl_row} from results Site # '{site_key}'")

            self.log(f"\nPopulate statistics:")
            self.log(f"  Matched & populated:   {matched}")
            self.log(f"  Skipped (no match):    {skipped_no_match}")
            self.log(f"  Skipped (date filter): {skipped_date}")
            self.log(f"  Skipped (empty row):   {skipped_empty}")

            # ── KMZ coordinate enrichment (optional) ────────────────────
            if self.kmz_path:
                pin_coordinates = self.parse_kmz_file(self.kmz_path)
                if pin_coordinates:
                    pin_col_name = 'Pin #'
                    pin_res_col = res_headers.get(pin_col_name)
                    src_lat_col = tmpl_headers.get('Source Latitude')
                    src_lon_col = tmpl_headers.get('Source Longitude')

                    if pin_res_col and src_lat_col and src_lon_col:
                        coord_count = 0
                        for res_row in range(2, res_ws.max_row + 1):
                            raw_pin = res_ws.cell(res_row, pin_res_col).value
                            if raw_pin is None:
                                continue
                            try:
                                pin_val = str(int(float(str(raw_pin)))) if str(raw_pin).replace('.', '', 1).isdigit() else str(raw_pin).strip()
                            except (ValueError, TypeError):
                                pin_val = str(raw_pin).strip()

                            if pin_val in pin_coordinates:
                                raw_site = res_ws.cell(res_row, site_col).value
                                if raw_site is None:
                                    continue
                                sk = _norm_key(raw_site)
                                tmpl_row = active_key_map.get(sk)
                                if tmpl_row is None:
                                    other_map = fac_id_to_row if using_fid_fallback else fid_to_row
                                    tmpl_row = other_map.get(sk)
                                if tmpl_row:
                                    coords = pin_coordinates[pin_val]
                                    # Only fill if currently empty
                                    cur_lat = tmpl_ws.cell(tmpl_row, src_lat_col).value
                                    cur_lon = tmpl_ws.cell(tmpl_row, src_lon_col).value
                                    if not cur_lat and not cur_lon:
                                        tmpl_ws.cell(tmpl_row, src_lat_col).value = coords['latitude']
                                        tmpl_ws.cell(tmpl_row, src_lon_col).value = coords['longitude']
                                        coord_count += 1
                        self.log(f"Added KMZ coordinates to {coord_count} rows")
                    else:
                        self.log("Could not find Pin #, Source Latitude, or Source Longitude columns for KMZ matching", "WARNING")

            # ── Save output ─────────────────────────────────────────────
            self.log("Prompting for output file location...")
            output_path = filedialog.asksaveasfilename(
                defaultextension=".xlsm",
                filetypes=[("Excel Macro files", "*.xlsm"), ("All files", "*.*")],
                title="Save Populated Template As"
            )

            if output_path:
                self.log(f"Saving to {output_path}...")
                tmpl_wb.save(output_path)
                success_msg = (
                    f"XLSM template populated successfully! "
                    f"{matched} rows filled. Saved to {os.path.basename(output_path)}"
                )
                self.status_var.set(success_msg)
                self.log(success_msg)
                print(success_msg)
            else:
                self.log("Save operation cancelled by user.")
                self.status_var.set("Save cancelled.")

        except Exception as e:
            error_msg = f"An error occurred during XLSM populate: {str(e)}"
            self.status_var.set("Error during XLSM populate.")
            self.log(f"Error: {error_msg}\n{traceback.format_exc()}", "ERROR")
            messagebox.showerror("Error", error_msg)

    # ── Flight Report V2 ───────────────────────────────────────────────
    @staticmethod
    def _norm_merge_key(value):
        """Normalize an id so 2, 2.0, and "2" match."""
        if value is None:
            return ""
        text = str(value).strip()
        if not text:
            return ""
        try:
            number = float(text)
            if number.is_integer():
                return str(int(number))
            return str(number)
        except (ValueError, TypeError):
            return text

    @staticmethod
    def _header_map(worksheet):
        headers = {}
        for col_idx in range(1, worksheet.max_column + 1):
            header = worksheet.cell(1, col_idx).value
            if header is None:
                continue
            text = str(header).strip()
            if text:
                headers[text] = col_idx
        return headers

    @staticmethod
    def _lookup_header(headers, name):
        if name in headers:
            return headers[name]
        target = name.strip().lower()
        for header, col_idx in headers.items():
            if header.strip().lower() == target:
                return col_idx
        return None

    @staticmethod
    def _cell_is_formula(cell):
        value = cell.value
        if value is None:
            return False
        if isinstance(value, str):
            return value.startswith("=")
        return hasattr(value, "text")

    @staticmethod
    def _collapse_text(value):
        return re.sub(r"\s+", " ", str(value).strip())

    @staticmethod
    def _snap_dropdown(value, allowed, synonyms):
        """Return (canonical value or None, status).

        status is empty, blank, match, or unmatched.
        The canonical value is the exact Validation-sheet string.
        """
        if value is None:
            return None, "empty"
        text = XLSXMergerApp._collapse_text(value)
        if text == "":
            return None, "empty"
        if text.lower() == "n/a":
            return None, "blank"
        allowed_map = {}
        for item in allowed:
            allowed_map[XLSXMergerApp._collapse_text(item).lower()] = str(item).strip()
        key = text.lower()
        if key in allowed_map:
            return allowed_map[key], "match"
        synonym = synonyms.get(key)
        if synonym:
            synonym_key = XLSXMergerApp._collapse_text(synonym).lower()
            if synonym_key in allowed_map:
                return allowed_map[synonym_key], "synonym"
        return None, "unmatched"

    @staticmethod
    def _flight_v2_end_time(value):
        """Detection time plus 2 minutes, keeping the timezone suffix."""
        if value is None:
            return None
        suffix = ""
        hour_width = 2
        if isinstance(value, datetime):
            hours, minutes = value.hour, value.minute
        elif isinstance(value, time_of_day):
            hours, minutes = value.hour, value.minute
        elif isinstance(value, (int, float)) and not isinstance(value, bool):
            number = float(value)
            if number < 0 or number >= 1:
                return None
            total_minutes = int(round(number * 24 * 60))
            hours, minutes = divmod(total_minutes, 60)
        else:
            text = str(value).strip()
            if not text:
                return None
            match = re.match(r"^(\d{1,2}):(\d{2})(?::\d{2})?\s*(\([^)]*\))?$", text)
            if not match:
                return None
            hours = int(match.group(1))
            minutes = int(match.group(2))
            hour_width = len(match.group(1))
            suffix = match.group(3) or ""
        if hours > 23 or minutes > 59:
            return None
        rolled = datetime(2000, 1, 1, hours, minutes) + timedelta(minutes=2)
        if hour_width >= 2:
            hour_text = f"{rolled.hour:02d}"
        else:
            hour_text = str(rolled.hour)
        body = f"{hour_text}:{rolled.minute:02d}"
        if suffix:
            body = f"{body} {suffix}"
        return body

    @staticmethod
    def _parse_result_date(value):
        if value is None or value == "":
            return None
        if isinstance(value, datetime):
            return value.date()
        if isinstance(value, date):
            return value
        text = str(value).strip()
        if not text:
            return None
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                continue
        try:
            return datetime.fromisoformat(text.replace("Z", "")).date()
        except ValueError:
            return None

    def _flight_v2_named_values(self, workbook, defined_name):
        """Read one Validation-sheet list through its defined name."""
        defined = workbook.defined_names.get(defined_name)
        if defined is None:
            self.log(f"Defined name '{defined_name}' was not found.", "WARNING")
            return []
        match = re.search(
            r"(?:'(?P<quoted>[^']+)'|(?P<plain>[^'!]+))!"
            r"\$(?P<col1>[A-Z]+)\$(?P<row1>\d+)"
            r"(?::\$(?P<col2>[A-Z]+)\$(?P<row2>\d+))?",
            defined.attr_text,
        )
        if not match:
            self.log(
                f"Could not read defined name '{defined_name}': {defined.attr_text}",
                "WARNING",
            )
            return []
        sheet_name = match.group("quoted") or match.group("plain")
        if sheet_name not in workbook.sheetnames:
            self.log(f"Sheet '{sheet_name}' for '{defined_name}' is missing.", "WARNING")
            return []
        sheet = workbook[sheet_name]
        col1 = openpyxl.utils.column_index_from_string(match.group("col1"))
        row1 = int(match.group("row1"))
        col2 = openpyxl.utils.column_index_from_string(match.group("col2") or match.group("col1"))
        row2 = int(match.group("row2") or match.group("row1"))
        values = []
        for col_idx in range(min(col1, col2), max(col1, col2) + 1):
            for row_idx in range(min(row1, row2), max(row1, row2) + 1):
                cell_value = sheet.cell(row_idx, col_idx).value
                if cell_value is not None and str(cell_value).strip():
                    values.append(str(cell_value).strip())
        return values

    def _load_flight_v2_dropdowns(self, workbook):
        lists = {}
        for header, defined_name in self.FLIGHT_V2_DROPDOWN_NAMES.items():
            lists[header] = self._flight_v2_named_values(workbook, defined_name)
            self.log(f"Dropdown {header}: {lists[header]}")
        return lists

    def _write_flight_v2_cell(self, worksheet, row_idx, col_idx, value):
        cell = worksheet.cell(row_idx, col_idx)
        if self._cell_is_formula(cell):
            self.log(f"Skipped formula cell {cell.coordinate}", "WARNING")
            return None
        cell.value = value
        return cell

    def _identity_snapshot(self, worksheet, headers, row_idx):
        values = {}
        formats = {}
        for column_name in self.FLIGHT_V2_IDENTITY_COLUMNS:
            col_idx = headers.get(column_name)
            if not col_idx:
                continue
            cell = worksheet.cell(row_idx, col_idx)
            if self._cell_is_formula(cell):
                continue
            values[column_name] = cell.value
            formats[column_name] = cell.number_format
        return values, formats

    def _append_flight_v2_row(self, worksheet, headers, identity_values, identity_formats, row_idx):
        for column_name, value in identity_values.items():
            col_idx = headers.get(column_name)
            if not col_idx:
                continue
            cell = self._write_flight_v2_cell(worksheet, row_idx, col_idx, value)
            if cell is not None:
                number_format = identity_formats.get(column_name)
                if number_format:
                    cell.number_format = number_format
        return row_idx

    @staticmethod
    def _xlsx_sheet_part(archive, sheet_name):
        workbook_xml = archive.read("xl/workbook.xml").decode("utf-8")
        rels_xml = archive.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        sheet_match = re.search(
            rf'<sheet\b[^>]*name="{re.escape(sheet_name)}"[^>]*r:id="([^"]+)"',
            workbook_xml,
        )
        if not sheet_match:
            sheet_match = re.search(
                rf'<sheet\b[^>]*r:id="([^"]+)"[^>]*name="{re.escape(sheet_name)}"',
                workbook_xml,
            )
        if not sheet_match:
            return None
        relationship_id = sheet_match.group(1)
        rel_match = re.search(
            rf'<Relationship\b[^>]*Id="{relationship_id}"[^>]*Target="([^"]+)"',
            rels_xml,
        )
        if not rel_match:
            rel_match = re.search(
                rf'<Relationship\b[^>]*Target="([^"]+)"[^>]*Id="{relationship_id}"',
                rels_xml,
            )
        if not rel_match:
            return None
        target = rel_match.group(1).lstrip("/")
        if target.startswith("../"):
            target = target[3:]
        if not target.startswith("xl/"):
            target = "xl/" + target
        return target

    @classmethod
    def _extract_x14_validation_ext(cls, xlsx_path, sheet_name):
        try:
            with zipfile.ZipFile(xlsx_path) as archive:
                part = cls._xlsx_sheet_part(archive, sheet_name)
                if not part or part not in archive.namelist():
                    return None
                xml = archive.read(part).decode("utf-8")
        except (OSError, zipfile.BadZipFile, KeyError, UnicodeDecodeError):
            return None
        match = cls._X14_EXT_RE.search(xml)
        return match.group(0) if match else None

    @classmethod
    def _restore_x14_validation_ext(cls, xlsx_path, sheet_name, ext_xml):
        """Put the extension dropdown back if openpyxl dropped it on save."""
        if not ext_xml:
            return False
        try:
            with zipfile.ZipFile(xlsx_path) as archive:
                part = cls._xlsx_sheet_part(archive, sheet_name)
                if not part or part not in archive.namelist():
                    return False
                xml = archive.read(part).decode("utf-8")
                if "x14:dataValidations" in xml:
                    return False
                # xr:uid is declared on the original worksheet, which openpyxl
                # does not keep. The dropdown does not need that attribute.
                ext_xml = re.sub(r'\s+xr:uid="[^"]*"', "", ext_xml)
                if "</extLst>" in xml:
                    xml = xml.replace("</extLst>", ext_xml + "</extLst>", 1)
                else:
                    xml = xml.replace(
                        "</worksheet>",
                        "<extLst>" + ext_xml + "</extLst></worksheet>",
                        1,
                    )
                infos = archive.infolist()
                payloads = {info.filename: archive.read(info.filename) for info in infos}
            payloads[part] = xml.encode("utf-8")
            temp_path = xlsx_path + ".tmp"
            with zipfile.ZipFile(temp_path, "w") as updated:
                for info in infos:
                    updated.writestr(info, payloads[info.filename])
            os.replace(temp_path, xlsx_path)
            return True
        except (OSError, zipfile.BadZipFile, KeyError, UnicodeDecodeError):
            temp_path = xlsx_path + ".tmp"
            if os.path.exists(temp_path):
                try:
                    os.remove(temp_path)
                except OSError:
                    pass
            return False

    FLIGHT_V2_DEDUP_FIELDS = (
        "Date",
        "Time",
        "Emission Classification",
        "Equipment_Type",
        "Component_Type",
        "# of Tanks",
        "# of Flares",
        "Emission_Size",
        "Consistency",
        "HSE",
        "HSE Notes",
        "Gen. Notes",
    )

    def _flight_v2_signature(self, site_key, values):
        """Identity of one detection, so the same leak in two files is kept once."""
        parts = [site_key]
        for field in self.FLIGHT_V2_DEDUP_FIELDS:
            value = values.get(field)
            if field == "Date":
                parsed = self._parse_result_date(value)
                parts.append(parsed.isoformat() if parsed else "")
            elif value is None:
                parts.append("")
            else:
                parts.append(self._collapse_text(value).lower())
        return tuple(parts)

    def _load_flight_v2_folder(self, folder):
        """Read every results workbook in a folder.

        Rows that describe the same detection are collapsed to one, keeping
        the copy that has more filled cells. Distinct leaks at the same site
        and time stay separate.
        """
        names = sorted(
            name for name in os.listdir(folder)
            if not name.startswith("~$") and name.lower().endswith((".xlsx", ".xlsm"))
        )
        if not names:
            raise ValueError("The results folder does not contain any Excel files.")

        records = []
        best_by_signature = {}
        duplicates = 0
        for name in names:
            path = os.path.join(folder, name)
            self.log(f"Loading results: {name}")
            workbook = openpyxl.load_workbook(path, data_only=False)
            worksheet = workbook.active
            headers = self._header_map(worksheet)
            site_col = self._lookup_header(headers, "Site #")
            if site_col is None:
                workbook.close()
                raise ValueError(f"'Site #' column was not found in {name}.")

            resolved = {}
            for res_name in self.FLIGHT_V2_COLUMN_MAP:
                res_col = self._lookup_header(headers, res_name)
                if res_col is None and res_name == "Gen. Notes":
                    res_col = self._lookup_header(headers, "Gen Notes")
                resolved[res_name] = res_col

            file_rows = 0
            for row_idx in range(2, worksheet.max_row + 1):
                site_key = self._norm_merge_key(worksheet.cell(row_idx, site_col).value)
                if not site_key:
                    continue
                values = {}
                hyperlinks = {}
                for res_name, res_col in resolved.items():
                    if res_col is None:
                        continue
                    cell = worksheet.cell(row_idx, res_col)
                    if cell.value is None or str(cell.value).strip() == "":
                        continue
                    values[res_name] = cell.value
                    if cell.hyperlink and cell.hyperlink.target:
                        hyperlinks[res_name] = cell.hyperlink.target
                if not any(values.get(field) not in (None, "") for field in (
                    "Date", "Time", "Emission Classification", "Equipment_Type",
                    "Component_Type", "Gen. Notes", "HSE Notes", "PICTURE", "VIDEO",
                    "Emission_Size", "Consistency",
                )):
                    continue
                record = {
                    "site_key": site_key,
                    "source": name,
                    "source_row": row_idx,
                    "date": self._parse_result_date(values.get("Date")),
                    "values": values,
                    "hyperlinks": hyperlinks,
                }
                signature = self._flight_v2_signature(site_key, values)
                score = len(values) + len(hyperlinks)
                previous = best_by_signature.get(signature)
                if previous is None:
                    best_by_signature[signature] = (score, len(records))
                    records.append(record)
                    file_rows += 1
                elif score > previous[0]:
                    records[previous[1]] = record
                    best_by_signature[signature] = (score, previous[1])
                    duplicates += 1
                else:
                    duplicates += 1
            workbook.close()
            self.log(f"  {file_rows} detection rows kept from {name}")

        def sort_key(record):
            site_key = record["site_key"]
            try:
                site_num = (0, int(site_key))
            except ValueError:
                site_num = (1, site_key)
            clock = record["values"].get("Time")
            return (
                site_num,
                record["date"] or date.min,
                "" if clock is None else str(clock),
                self._collapse_text(record["values"].get("Gen. Notes") or ""),
            )

        records.sort(key=sort_key)
        dates_found = sorted({record["date"].isoformat() for record in records if record["date"]})
        self.log(f"Results files: {len(names)}")
        self.log(f"Distinct detections: {len(records)}")
        self.log(f"Duplicate detections skipped: {duplicates}")
        self.log(f"Dates included: {', '.join(dates_found) if dates_found else 'none'}")
        return records

    def populate_flight_v2(self):
        """Fill the Flight Report V2 template from every results file in a folder.

        All flight dates are included. Site # matches Facility_ID, then FID.
        Each distinct leak becomes its own row. Dropdown cells are written
        with the exact Validation-sheet spelling.
        """
        self.log("Starting Flight Report V2 merge...")

        if not self.file1_path or not self.file2_path:
            messagebox.showerror(
                "Error",
                "Please select the Flight Report template and the results folder.",
            )
            self.log("Error: The template and the results folder must be selected.", "ERROR")
            return
        if not self.file1_path.lower().endswith((".xlsx", ".xlsm")):
            messagebox.showerror("Error", "The Flight Report template must be an Excel file.")
            self.log("Error: Template file is not an Excel file.", "ERROR")
            return
        if not os.path.isdir(self.file2_path):
            messagebox.showerror("Error", "Flight Report V2 needs a folder of results files.")
            self.log("Error: Results path is not a folder.", "ERROR")
            return

        self.log("Date filter is not used. Every date in the results folder is included.")

        if self.kmz_path:
            self.log(
                "Flight Report V2 has no Source Latitude or Source Longitude columns. "
                "KMZ coordinates are not written into Site Latitude or Site Longitude."
            )

        try:
            self.status_var.set("Loading Flight Report template...")
            self.root.update_idletasks()

            x14_ext = self._extract_x14_validation_ext(self.file1_path, self.FLIGHT_V2_SHEET)
            if x14_ext:
                self.log("Captured Flyover Notes dropdown from the template.")
            else:
                self.log("Flyover Notes extension dropdown was not found in the template.", "WARNING")

            self.log(f"Loading template: {os.path.basename(self.file1_path)}")
            tmpl_wb = openpyxl.load_workbook(self.file1_path)
            if self.FLIGHT_V2_SHEET not in tmpl_wb.sheetnames:
                messagebox.showerror(
                    "Error",
                    f"Sheet '{self.FLIGHT_V2_SHEET}' was not found in the template.",
                )
                self.log(f"Error: missing sheet '{self.FLIGHT_V2_SHEET}'.", "ERROR")
                return
            tmpl_ws = tmpl_wb[self.FLIGHT_V2_SHEET]
            tmpl_headers = self._header_map(tmpl_ws)
            self.log(f"Template headers: {list(tmpl_headers.keys())}")

            fac_col = tmpl_headers.get("Facility_ID")
            fid_col = tmpl_headers.get("FID")
            if fac_col is None or fid_col is None:
                messagebox.showerror("Error", "The template must have FID and Facility_ID columns.")
                self.log("Error: FID or Facility_ID column missing from template.", "ERROR")
                return

            dropdowns = self._load_flight_v2_dropdowns(tmpl_wb)

            fac_rows = {}
            fid_rows = {}
            fac_identity = {}
            fid_identity = {}
            keyed_rows = []
            # Row 2 is a formula row on the original template, but a filled
            # copy may start site data on row 2. Index every row that has an
            # id, and skip rows that only hold flag formulas.
            for row_idx in range(2, tmpl_ws.max_row + 1):
                fac_cell = tmpl_ws.cell(row_idx, fac_col)
                fid_cell = tmpl_ws.cell(row_idx, fid_col)
                if self._cell_is_formula(fac_cell) or self._cell_is_formula(fid_cell):
                    continue
                fac_key = self._norm_merge_key(fac_cell.value)
                fid_key = self._norm_merge_key(fid_cell.value)
                if not fac_key and not fid_key:
                    continue
                keyed_rows.append(row_idx)
                snapshot = self._identity_snapshot(tmpl_ws, tmpl_headers, row_idx)
                if fac_key:
                    fac_rows.setdefault(fac_key, []).append(row_idx)
                    fac_identity.setdefault(fac_key, snapshot)
                if fid_key:
                    fid_rows.setdefault(fid_key, []).append(row_idx)
                    fid_identity.setdefault(fid_key, snapshot)
            self.log(f"Template Facility_ID entries: {len(fac_rows)}")
            self.log(f"Template FID entries: {len(fid_rows)}")

            records = self._load_flight_v2_folder(self.file2_path)

            self.status_var.set("Populating Flight Report...")
            self.root.update_idletasks()

            used_rows = set()
            next_row = (max(keyed_rows) if keyed_rows else 1) + 1
            if next_row < 2:
                next_row = 2

            def row_has_formula(row_idx):
                for col_idx in range(1, tmpl_ws.max_column + 1):
                    if self._cell_is_formula(tmpl_ws.cell(row_idx, col_idx)):
                        return True
                return False

            matched = 0
            appended = 0
            skipped_no_match = 0
            dropdown_rewritten = 0
            dropdown_blanked = 0
            rerouted = 0
            matched_by_facility = 0
            matched_by_fid = 0

            def take_existing(site_key):
                if site_key in fac_identity:
                    row_map = fac_rows
                    identity = fac_identity
                    key_name = "Facility_ID"
                elif site_key in fid_identity:
                    row_map = fid_rows
                    identity = fid_identity
                    key_name = "FID"
                else:
                    return None, None, None
                bucket = row_map.get(site_key, [])
                while bucket:
                    row_idx = bucket.pop(0)
                    if row_idx not in used_rows:
                        used_rows.add(row_idx)
                        return row_idx, identity.get(site_key), key_name
                return None, identity.get(site_key), key_name

            for record in records:
                site_key = record["site_key"]
                source_label = f"{record['source']} row {record['source_row']}"
                tmpl_row, snapshot, key_name = take_existing(site_key)
                if key_name == "Facility_ID":
                    matched_by_facility += 1
                elif key_name == "FID":
                    matched_by_fid += 1
                if tmpl_row is None:
                    if snapshot is None:
                        skipped_no_match += 1
                        self.log(
                            f"{source_label}: No template match for Site # '{site_key}'.",
                            "WARNING",
                        )
                        continue
                    identity_values, identity_formats = snapshot
                    while row_has_formula(next_row):
                        next_row += 1
                    tmpl_row = self._append_flight_v2_row(
                        tmpl_ws, tmpl_headers, identity_values, identity_formats, next_row
                    )
                    used_rows.add(tmpl_row)
                    next_row += 1
                    appended += 1

                for res_name, tmpl_name in self.FLIGHT_V2_COLUMN_MAP.items():
                    if tmpl_name == "Component":
                        continue
                    tmpl_col = tmpl_headers.get(tmpl_name)
                    if tmpl_col is None:
                        continue
                    value = record["values"].get(res_name)
                    if value is None or str(value).strip() == "":
                        continue

                    if tmpl_name in self.FLIGHT_V2_DROPDOWN_NAMES:
                        canonical, status = self._snap_dropdown(
                            value,
                            dropdowns.get(tmpl_name, []),
                            self.FLIGHT_V2_SYNONYMS.get(tmpl_name, {}),
                        )
                        if status == "empty":
                            continue
                        if status in ("blank", "unmatched"):
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_col, None)
                            dropdown_blanked += 1
                            if status == "unmatched":
                                self.log(
                                    f"{source_label} Site # '{site_key}': "
                                    f"'{self._collapse_text(value)}' is not in the {tmpl_name} "
                                    "dropdown. Left blank.",
                                    "WARNING",
                                )
                            continue
                        value = canonical
                        dropdown_rewritten += 1

                    written = self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_col, value)
                    if written is None:
                        continue
                    if res_name in ("PICTURE", "VIDEO"):
                        target_url = record["hyperlinks"].get(res_name)
                        if target_url:
                            written.hyperlink = Hyperlink(
                                ref=written.coordinate, target=target_url
                            )
                            written.font = openpyxl.styles.Font(color="0563C1", underline="single")

                    if res_name == "Time":
                        end_col = tmpl_headers.get("End Time of Survey")
                        end_value = self._flight_v2_end_time(value)
                        if end_col is None:
                            self.log("Template column 'End Time of Survey' was not found.", "WARNING")
                        elif end_value is None:
                            self.log(
                                f"{source_label} Site # '{site_key}': "
                                f"could not add 2 minutes to detection time '{value}'. "
                                "End Time of Survey left blank.",
                                "WARNING",
                            )
                        else:
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, end_col, end_value)

                tmpl_component_col = tmpl_headers.get("Component")
                raw_component = record["values"].get("Component_Type")
                if tmpl_component_col is not None and raw_component not in (None, ""):
                    component_text = self._collapse_text(raw_component)
                    reroute = self.FLIGHT_V2_COMPONENT_REROUTE.get(component_text.lower())
                    if reroute:
                        target_header, target_value = reroute
                        self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_component_col, None)
                        target_col = tmpl_headers.get(target_header)
                        canonical, status = self._snap_dropdown(
                            target_value,
                            dropdowns.get(target_header, []),
                            {},
                        )
                        if target_col is not None and status in ("match", "synonym"):
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, target_col, canonical)
                            rerouted += 1
                        else:
                            self.log(
                                f"{source_label} Site # '{site_key}': "
                                f"could not write '{target_value}' into {target_header}.",
                                "WARNING",
                            )
                    else:
                        canonical, status = self._snap_dropdown(
                            raw_component,
                            dropdowns.get("Component", []),
                            self.FLIGHT_V2_SYNONYMS.get("Component", {}),
                        )
                        if status in ("blank", "unmatched"):
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_component_col, None)
                            dropdown_blanked += 1
                            if status == "unmatched":
                                self.log(
                                    f"{source_label} Site # '{site_key}': "
                                    f"'{component_text}' is not in the Component dropdown. Left blank.",
                                    "WARNING",
                                )
                        elif status in ("match", "synonym"):
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_component_col, canonical)
                            dropdown_rewritten += 1

                matched += 1
                if matched <= 5:
                    self.log(
                        f"  Populated template row {tmpl_row} from Site # '{site_key}' "
                        f"using {key_name}"
                    )

            self.log("Populate statistics:")
            self.log(f"  Matched detections:              {matched}")
            self.log(f"  Extra leak rows appended:        {appended}")
            self.log(f"  Matched on Facility_ID:          {matched_by_facility}")
            self.log(f"  Matched on FID:                  {matched_by_fid}")
            self.log(f"  Skipped (no template match):     {skipped_no_match}")
            self.log(f"  Dropdown values rewritten:       {dropdown_rewritten}")
            self.log(f"  Dropdown values left blank:      {dropdown_blanked}")
            self.log(f"  Component values moved:          {rerouted}")

            self.log("Prompting for output file location...")
            output_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                title="Save Flight Report As",
            )
            if not output_path:
                self.log("Save operation cancelled by user.")
                self.status_var.set("Save cancelled.")
                return

            self.log(f"Saving to {output_path}...")
            # The template sheet is password-protected. Turn protection off on
            # this saved copy only; the selected template file is not overwritten.
            for worksheet in tmpl_wb.worksheets:
                worksheet.protection.sheet = False
            tmpl_wb.save(output_path)
            if x14_ext:
                restored = self._restore_x14_validation_ext(
                    output_path, self.FLIGHT_V2_SHEET, x14_ext
                )
                still_there = self._extract_x14_validation_ext(
                    output_path, self.FLIGHT_V2_SHEET
                )
                if restored:
                    self.log("Restored the Flyover Notes dropdown.")
                elif still_there:
                    self.log("Flyover Notes dropdown was already present after save.")
                else:
                    self.log("Could not restore the Flyover Notes dropdown.", "WARNING")

            success_msg = (
                f"Flight Report V2 populated successfully! "
                f"{matched} rows filled. Saved to {os.path.basename(output_path)}"
            )
            self.status_var.set(success_msg)
            self.log(success_msg)
            print(success_msg)

        except Exception as e:
            error_msg = f"An error occurred during Flight Report V2 merge: {str(e)}"
            self.status_var.set("Error during Flight Report V2 merge.")
            self.log(f"Error: {error_msg}\n{traceback.format_exc()}", "ERROR")
            messagebox.showerror("Error", error_msg)

    def merge_files(self):
        return self.populate_flight_v2()

    def _merge_files_standard(self):
        """Standard XLSX merge. Not offered in the UI."""
        self.log("Starting standard merge process...")
        validation_result = self.validate_files()
        if not validation_result:
            return
        
        _, df1, df2, file1_hyperlinks, file2_hyperlinks, pin_coordinates = validation_result
        
        # Get the actual column names (case preserved but matched case-insensitively)
        fid_col = df1._fid_col  # This was stored during validation
        site_col = df2._site_col  # This was stored during validation
        pin_col = df2._pin_col  # This was stored during validation
        
        if pin_col:
            self.log(f"Pin # column found in file 2: '{pin_col}'")
        else:
            self.log("No Pin # column found in file 2")
        
        try:
            self.status_var.set("Merging files...")
            self.root.update_idletasks()
            
            # Process both dataframes to extract hyperlinks
            df1 = self.process_df1_with_hyperlinks(df1, file1_hyperlinks)
            df2 = self.process_df2_with_hyperlinks(df2, file2_hyperlinks)
            
            # Filter df2 by the specified date
            self.log(f"Filtering File 2 data by date: {self.filter_date}")
            original_df2_count = len(df2)
            
            # Find date column in df2 (look for common date column names)
            date_column = None
            possible_date_columns = ['Date', 'DATE', 'date', 'Date Collected', 'Collection Date', 'Survey Date', 'Inspection Date']
            
            for col in df2.columns:
                if col in possible_date_columns or 'date' in col.lower():
                    date_column = col
                    self.log(f"Found date column: {col}")
                    break
            
            if not date_column:
                error_msg = f"No date column found in File 2. Looking for columns containing 'date' or common date column names: {', '.join(possible_date_columns)}"
                self.log(error_msg, "ERROR")
                messagebox.showerror("Error", error_msg)
                return
            
            # Convert date column to datetime for filtering
            try:
                # Try different date formats
                df2[date_column] = pd.to_datetime(df2[date_column], errors='coerce')
                
                # Filter by the specified date
                filtered_df2 = df2[df2[date_column].dt.date == self.filter_date]
                
                if filtered_df2.empty:
                    error_msg = f"No rows found in File 2 with date {self.filter_date}. Available dates in File 2: {sorted(df2[date_column].dt.date.dropna().unique())}"
                    self.log(error_msg, "ERROR")
                    messagebox.showerror("Error", error_msg)
                    return
                
                df2 = filtered_df2.copy()
                filtered_count = len(df2)
                
                self.log(f"Date filtering complete:")
                self.log(f"  - Original rows in File 2: {original_df2_count}")
                self.log(f"  - Rows matching date {self.filter_date}: {filtered_count}")
                self.log(f"  - Filtered out: {original_df2_count - filtered_count} rows")
                
            except Exception as e:
                error_msg = f"Error filtering by date: {str(e)}"
                self.log(error_msg, "ERROR")
                messagebox.showerror("Error", error_msg)
                return
            
            # Normalize FID and Site # columns for better matching
            self.log("Normalizing FID and Site # columns for consistent matching...")
            
            # Helper function to convert values to a standard format
            def normalize_id(value):
                if pd.isna(value):
                    return ""
                
                # Convert to string first
                value_str = str(value).strip()
                
                # Try to convert to float and back to string to handle numeric variations
                try:
                    # Convert to float first to handle values like "123.0"
                    float_val = float(value_str)
                    
                    # If it's a whole number, convert to int to remove decimal part
                    if float_val.is_integer():
                        return str(int(float_val))
                    else:
                        return str(float_val)
                except:
                    # If conversion fails, return the original string
                    return value_str
            
            # Apply normalization to both columns using the correct column names
            df1['FID_normalized'] = df1[fid_col].apply(normalize_id)
            df2['Site_normalized'] = df2[site_col].apply(normalize_id)
            
            # Log some examples of normalization
            if not df1.empty:
                sample_fids = df1[['FID', 'FID_normalized']].head(5)
                self.log("Sample FID normalizations:")
                for _, row in sample_fids.iterrows():
                    self.log(f"  Original: '{row[fid_col]}' → Normalized: '{row['FID_normalized']}'")
            
            if not df2.empty:
                sample_sites = df2[['Site #', 'Site_normalized']].head(5)
                self.log("Sample Site # normalizations:")
                for _, row in sample_sites.iterrows():
                    self.log(f"  Original: '{row[site_col]}' → Normalized: '{row['Site_normalized']}'")
            
            # Create a clean version of Site # for matching with compound sites
            self.log("Creating clean version of Site # for compound site matching...")
            df2['Clean Site #'] = df2['Site_normalized'].apply(lambda x: x.split('/')[0].strip() if '/' in x else x)
            
            # Check if there are actual compound sites
            compound_sites = df2[df2['Site_normalized'] != df2['Clean Site #']]
            if not compound_sites.empty:
                self.log(f"Found {len(compound_sites)} compound sites (e.g., 331/332)", "INFO")
                if not compound_sites.empty:
                    self.log(f"Example: {compound_sites[site_col].iloc[0]} → {compound_sites['Clean Site #'].iloc[0]}")
            
            # Get list of columns from df2 to include in final result (excluding temporary columns)
            self.log("Identifying columns from file 2 to include in final result...")
            columns_from_df2 = []
            for col in df2.columns:
                if col in ['Site_normalized', 'Clean Site #', 'PICTURE_URL', 'VIDEO_URL']:
                    continue  # Skip temporary columns
                elif col not in ['Site #']:  # Include Pin # and other columns except Site #
                    columns_from_df2.append(col)
            
            self.log(f"Found {len(columns_from_df2)} columns from file 2 to include: {', '.join(columns_from_df2)}")
            
            # New approach: Create a new dataframe to store results
            result_rows = []
            match_count = 0
            no_match_count = 0
            
            # For each row in df2
            self.log(f"Processing {len(df2)} rows from file 2...")
            for idx, row2 in df2.iterrows():
                site_num = row2['Site_normalized']
                clean_site_num = row2['Clean Site #']
                
                # First try exact match using normalized values
                matching_rows = df1[df1['FID_normalized'] == site_num]
                match_type = "exact"
                
                # If no exact match, try with the clean site number
                if matching_rows.empty and site_num != clean_site_num:
                    matching_rows = df1[df1['FID_normalized'] == clean_site_num]
                    match_type = "clean"
                
                if not matching_rows.empty:
                    match_count += 1
                    self.log(f"Row {idx}: Found {len(matching_rows)} {match_type} match(es) for Site # {row2[site_col]}")
                    
                    # For each matching row in df1, create a new row with updated values
                    for _, row1 in matching_rows.iterrows():
                        new_row_dict = row1.to_dict()
                        
                        # Add values from df2 for specified columns
                        for col in columns_from_df2:
                            new_row_dict[col] = row2[col]
                        
                        # Add URL information for PICTURE and VIDEO columns
                        if not pd.isna(row2.get('PICTURE_URL', '')) and row2.get('PICTURE_URL', '') != '':
                            new_row_dict['PICTURE_URL'] = row2['PICTURE_URL']
                        
                        if not pd.isna(row2.get('VIDEO_URL', '')) and row2.get('VIDEO_URL', '') != '':
                            new_row_dict['VIDEO_URL'] = row2['VIDEO_URL']
                        
                        result_rows.append(new_row_dict)
                else:
                    no_match_count += 1
                    self.log(f"Row {idx}: No match found for Site # {row2[site_col]}", "WARNING")
            
            # For rows in df1 that don't have a match in df2, add them unchanged
            self.log("Adding rows from file 1 that don't have matches in file 2...")
            # Need to check against both original and clean site numbers
            all_site_nums = set(df2['Site_normalized']).union(set(df2['Clean Site #']))
            unmatched_fids = set(df1['FID_normalized']) - all_site_nums
            unmatched_count = len(unmatched_fids)
            
            self.log(f"Found {unmatched_count} FIDs in file 1 without matches in file 2")
            
            if unmatched_count > 0:
                unmatched_df = df1[df1['FID_normalized'].isin(unmatched_fids)]
                result_rows.extend(unmatched_df.to_dict('records'))
            
            # Create result dataframe
            self.log("Creating final result dataframe...")
            if not result_rows:
                error_msg = "Error: No matching rows found between the two files."
                self.log(error_msg, "ERROR")
                messagebox.showerror("Error", error_msg)
                return
            
            result_df = pd.DataFrame(result_rows)
            
            # CRITICAL FIX: Reset index to avoid duplicate indices that cause coordinate assignment issues
            result_df = result_df.reset_index(drop=True)
            self.log(f"Reset result dataframe index. New shape: {result_df.shape}")
            
            # Log statistics
            self.log(f"Merge statistics:")
            self.log(f"  - Total rows in file 1: {len(df1)}")
            self.log(f"  - Total rows in file 2: {len(df2)}")
            self.log(f"  - Rows from file 2 with matches: {match_count}")
            self.log(f"  - Rows from file 2 without matches: {no_match_count}")
            self.log(f"  - FIDs from file 1 without matches: {unmatched_count}")
            self.log(f"  - Total rows in result: {len(result_df)}")
            
            # Add coordinate data from KMZ if available
            if pin_coordinates:
                self.log("Adding latitude and longitude from KMZ file...")
                
                # Initialize coordinate columns only if they don't exist, preserve existing data
                if 'Source Latitude' not in result_df.columns:
                    result_df['Source Latitude'] = ""
                    self.log("Created new Source Latitude column")
                else:
                    self.log("Source Latitude column already exists - preserving existing data")
                
                if 'Source Longitude' not in result_df.columns:
                    result_df['Source Longitude'] = ""
                    self.log("Created new Source Longitude column")
                else:
                    self.log("Source Longitude column already exists - preserving existing data")
                
                coordinate_matches = 0
                
                # Check if Pin # column exists in result
                pin_col_name = None
                self.log(f"All columns in result dataframe: {list(result_df.columns)}")
                
                # Look for Pin # column (case insensitive)
                for col in result_df.columns:
                    if col.upper() == 'PIN #':
                        pin_col_name = col
                        break
                
                # If not found, check for similar columns
                if not pin_col_name:
                    pin_like_cols = [col for col in result_df.columns if 'pin' in col.lower() or 'vid' in col.lower()]
                    self.log(f"Pin # column not found. Similar columns available: {pin_like_cols}", "WARNING")
                
                if pin_col_name:
                    self.log(f"Using '{pin_col_name}' column to match with KMZ pin numbers")
                    
                    # Debug: Show some sample values
                    sample_pin_values = result_df[pin_col_name].dropna().head(10).tolist()
                    self.log(f"Sample Pin # values from result: {sample_pin_values}")
                    self.log(f"Sample KMZ pin numbers: {list(pin_coordinates.keys())[:10]}")
                    
                    # Check for potential confusion with other columns
                    potential_confusion_cols = [col for col in result_df.columns if 'vid' in col.lower()]
                    if potential_confusion_cols:
                        self.log(f"WARNING: Found potential confusion columns: {potential_confusion_cols}")
                        for conf_col in potential_confusion_cols:
                            sample_conf_values = result_df[conf_col].dropna().head(5).tolist()
                            self.log(f"Sample values from '{conf_col}': {sample_conf_values}")
                    
                    # Match Pin # with KMZ pin numbers and add coordinates
                    for idx, row in result_df.iterrows():
                        # Get pin value and handle different data types
                        raw_pin_value = row.get(pin_col_name, '')
                        
                        # Convert to string and normalize
                        if pd.isna(raw_pin_value):
                            pin_value = ''
                        else:
                            # Handle numeric values (like 32.0 -> "32")
                            try:
                                if isinstance(raw_pin_value, (int, float)):
                                    if float(raw_pin_value).is_integer():
                                        pin_value = str(int(float(raw_pin_value)))
                                    else:
                                        pin_value = str(raw_pin_value)
                                else:
                                    pin_value = str(raw_pin_value).strip()
                            except (ValueError, TypeError):
                                pin_value = str(raw_pin_value).strip()
                        
                        # Debug first few matches
                        if idx < 10:
                            self.log(f"Row {idx}: Raw pin = '{raw_pin_value}' (type: {type(raw_pin_value)}), Normalized = '{pin_value}'")
                        
                        # Try to find matching pin coordinates
                        if pin_value and pin_value in pin_coordinates:
                            # Check if coordinates are already populated (preserve existing data)
                            current_lat = result_df.at[idx, 'Source Latitude']
                            current_lon = result_df.at[idx, 'Source Longitude']
                            
                            # Only update if coordinates are empty/missing
                            if pd.isna(current_lat) or current_lat == "" or pd.isna(current_lon) or current_lon == "":
                                coords = pin_coordinates[pin_value]
                                result_df.at[idx, 'Source Latitude'] = coords['latitude']
                                result_df.at[idx, 'Source Longitude'] = coords['longitude']
                                coordinate_matches += 1
                                if idx < 10:
                                    self.log(f"Row {idx}: ADDED coordinates for Pin '{pin_value}' -> Lat: {coords['latitude']}, Lon: {coords['longitude']}")
                            else:
                                if idx < 10:
                                    self.log(f"Row {idx}: PRESERVED existing coordinates for Pin '{pin_value}' -> Lat: {current_lat}, Lon: {current_lon}")
                        else:
                            if idx < 10:
                                self.log(f"Row {idx}: No match for pin value '{pin_value}' (empty: {not pin_value})")
                    
                    # Count preserved coordinates
                    preserved_count = 0
                    for idx, row in result_df.iterrows():
                        if not (pd.isna(row['Source Latitude']) or row['Source Latitude'] == "" or pd.isna(row['Source Longitude']) or row['Source Longitude'] == ""):
                            preserved_count += 1
                    
                    total_rows_with_coords = preserved_count
                    added_count = coordinate_matches
                    existing_count = preserved_count - coordinate_matches
                    
                    self.log(f"Coordinate assignment summary:")
                    self.log(f"  - Added new coordinates: {added_count} rows")
                    self.log(f"  - Preserved existing coordinates: {existing_count} rows") 
                    self.log(f"  - Total rows with coordinates: {total_rows_with_coords} rows")
                    
                    if coordinate_matches == 0 and existing_count == 0:
                        self.log("Warning: No Pin # values matched Pin numbers in KMZ file", "WARNING")
                        # Show some examples for debugging
                        pin_examples_df = result_df[pin_col_name].dropna().astype(str).str.strip().unique()[:5]
                        pin_examples_kmz = list(pin_coordinates.keys())[:5]
                        self.log(f"Sample Pin # values from data: {list(pin_examples_df)}", "WARNING")
                        self.log(f"Sample Pin numbers from KMZ: {pin_examples_kmz}", "WARNING")
                else:
                    self.log("Warning: Pin # column not found in result - cannot match KMZ coordinates", "WARNING")
                    self.log("Available columns in result:", "WARNING")
                    self.log(f"  {list(result_df.columns)}", "WARNING")
            
            # Remove temporary columns used for matching
            columns_to_remove = ['FID_normalized']
            if 'FID_normalized' in result_df.columns:
                result_df = result_df.drop(columns=columns_to_remove, errors='ignore')
            
            # Remove unnecessary columns (including user-requested ones)
            # Note: Pin # is kept during coordinate processing but removed at the end
            self.log("Removing unnecessary columns...")
            columns_to_remove = ["Site #", "Clean Site #", "Batch #", "Company Name", "Pin #", "Vid #", "Gen Notes", "Gen. Notes"]
            before_columns = set(result_df.columns)
            
            # Case-insensitive removal
            columns_to_remove_actual = []
            for col_to_remove in columns_to_remove:
                for existing_col in result_df.columns:
                    if existing_col.upper() == col_to_remove.upper():
                        columns_to_remove_actual.append(existing_col)
            
            # Remove duplicates
            columns_to_remove_actual = list(set(columns_to_remove_actual))
            
            if columns_to_remove_actual:
                self.log(f"Removing columns: {', '.join(columns_to_remove_actual)}")
                result_df = result_df.drop(columns=columns_to_remove_actual, errors='ignore')
            
            after_columns = set(result_df.columns)
            removed_columns = before_columns - after_columns
            
            if removed_columns:
                self.log(f"Successfully removed columns: {', '.join(removed_columns)}")
            
            # Log final columns for debugging
            self.log(f"Final columns in result: {list(result_df.columns)}")
            
            # Sort the result by FID in ascending order
            self.log("Sorting result by FID in ascending order...")
            # Convert to numeric for proper sorting if possible, otherwise sort as strings
            try:
                result_df['FID_sort'] = pd.to_numeric(result_df['FID'])
                result_df = result_df.sort_values('FID_sort')
                result_df = result_df.drop(columns=['FID_sort'])
                self.log("Sorted FID numerically")
            except:
                # If conversion to numeric fails, sort as strings
                result_df = result_df.sort_values('FID')
                self.log("Sorted FID as strings (numeric conversion failed)")
            
            # Final check for empty dataframe
            if result_df.empty:
                error_msg = "Error: Result dataframe is empty after processing."
                self.log(error_msg, "ERROR")
                messagebox.showerror("Error", error_msg)
                return
            
            # Ask user where to save the output file
            self.log("Prompting for output file location...")
            output_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                title="Save Merged File As"
            )
            
            if output_path:
                self.log(f"Saving result to {output_path}...")
                with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                    # Extract all URL columns
                    url_columns = {}
                    for col in result_df.columns:
                        if col.endswith('_URL'):
                            # Original column name is everything before _URL
                            original_col = col[:-4]
                            url_columns[original_col] = result_df[col].tolist()
                            result_df = result_df.drop(columns=[col])
 
                    # Normalize date columns and ensure proper types
                    date_like_targets = {"DATE", "VERIFIED DATE"}
                    colname_map_upper = {c.upper(): c for c in result_df.columns}
                    for target in date_like_targets:
                        if target in colname_map_upper:
                            real_col = colname_map_upper[target]
                            try:
                                result_df[real_col] = pd.to_datetime(result_df[real_col], errors='coerce').dt.date
                                self.log(f"Normalized '{real_col}' to date type for Excel output")
                            except Exception as e:
                                self.log(f"Warning: could not normalize '{real_col}' to date: {e}", "WARNING")

                    # Write the dataframe without URL columns
                    result_df.to_excel(writer, index=False, sheet_name='Sheet1')
 
                    # Adjust column widths
                    worksheet = writer.sheets['Sheet1']
                    
                    # Process all columns for width adjustment
                    for i, col in enumerate(result_df.columns):
                        # Set column width to appropriate size
                        max_length = max(
                            result_df[col].astype(str).map(len).max(),  # max data length
                            len(str(col))  # header length
                        ) * 1.8  # increased multiplier for width
                        
                        # Convert to Excel column letter
                        col_letter = openpyxl.utils.get_column_letter(i + 1)
                        worksheet.column_dimensions[col_letter].width = max_length
                    
                    # Add hyperlinks for all columns with URLs
                    for col_name, urls in url_columns.items():
                        if col_name in result_df.columns:
                            col_idx = list(result_df.columns).index(col_name) + 1  # +1 for 1-based indexing
                        else:
                            # Add the column at the end if it doesn't exist
                            col_idx = len(result_df.columns) + 1
                            worksheet.cell(1, col_idx).value = col_name
 
                        col_letter = openpyxl.utils.get_column_letter(col_idx)
                        hyperlink_count = 0
 
                        # Add hyperlinks for each row
                        for row_idx, url in enumerate(urls, start=2):  # Start from row 2 (skip header)
                            if pd.notna(url) and url != '':
                                # Get cell
                                cell = worksheet[f"{col_letter}{row_idx}"]
 
                                # If the cell doesn't have a value, use the column name as the text
                                if not cell.value:
                                    cell.value = col_name
 
                                # Create a hyperlink directly on the cell
                                cell.hyperlink = url
 
                                # Style the cell as a hyperlink
                                cell.font = openpyxl.styles.Font(
                                    color="0563C1",  # Excel blue
                                    underline="single"
                                )
 
                                hyperlink_count += 1
 
                        self.log(f"Added {hyperlink_count} hyperlinks to {col_name} column")

                    # Apply short date format to Date and Verified Date columns in the sheet
                    short_date_cols = []
                    header_cells = {worksheet.cell(1, c_idx).value: c_idx for c_idx in range(1, worksheet.max_column + 1)}
                    for header in ["Date", "Verified Date"]:
                        if header in header_cells:
                            short_date_cols.append(header_cells[header])
                    if short_date_cols:
                        for c_idx in short_date_cols:
                            col_letter = openpyxl.utils.get_column_letter(c_idx)
                            for row_idx in range(2, worksheet.max_row + 1):
                                cell = worksheet[f"{col_letter}{row_idx}"]
                                cell.number_format = "mm/dd/yyyy"
                        self.log("Applied short date format to Date columns")
                
                success_msg = (
                    f"Files merged successfully with hyperlinks preserved! Saved to "
                    f"{os.path.basename(output_path)}"
                )
                self.status_var.set(success_msg)
                self.log(success_msg)
                self.log("Merge completed successfully!")
                # NOTE: removed final Tk pop-up to avoid occasional macOS Tk SIGBUS crash.
                print(success_msg)
            else:
                self.log("Save operation cancelled by user")
                self.status_var.set("Merge cancelled.")
        
        except Exception as e:
            error_msg = f"An error occurred during merge: {str(e)}"
            self.status_var.set("Error during merge.")
            self.log(f"Error: {error_msg}\n{traceback.format_exc()}", "ERROR")
            messagebox.showerror("Error", error_msg)
 
 
def main():
    root = tk.Tk()
    app = XLSXMergerApp(root)
    root.mainloop()
 
if __name__ == "__main__":
    main()
 