"""
Phone Data Cleaner
A desktop application for normalizing and validating phone-number datasets.
Separates supported mobile numbers from invalid or unsupported rows using country rules.
Includes multi-column scanning and optional batch export.

This project was developed with AI assistance. Product decisions, workflow design,
testing, and iteration were directed by Oussama Saaouf.
Tech Stack: customtkinter, pandas, openpyxl
"""

import customtkinter as ctk
from tkinter import filedialog, messagebox, simpledialog
import pandas as pd
import re
import os
from datetime import datetime
import math


# === Country Configuration ===
COUNTRY_CONFIG = {
    "UAE 🇦🇪": {
        "code": "971",
        "mobile_prefixes": ["05", "5"],
        "landline_prefixes": ["04", "02", "03", "06", "07", "09"],
        "min_local_length": 9,
        "description": "UAE Mobile (05x → 9715x)"
    },
    "Saudi Arabia 🇸🇦": {
        "code": "966",
        "mobile_prefixes": ["05", "5"],
        "landline_prefixes": ["01", "1"],
        "min_local_length": 9,
        "description": "Saudi Mobile (05x → 9665x)"
    },
    "Qatar 🇶🇦": {
        "code": "974",
        "mobile_prefixes": ["3", "5", "6", "7"],
        "landline_prefixes": ["44", "4"],
        "min_local_length": 8,
        "description": "Qatar Mobile (8 digits → 974xxxxxxxx)"
    },
    "Morocco 🇲🇦": {
        "code": "212",
        "mobile_prefixes": ["06", "07", "6", "7"],
        "landline_prefixes": ["05", "5"],
        "min_local_length": 9,
        "description": "Morocco Mobile (06x/07x → 2126x/2127x)"
    },
    "USA 🇺🇸": {
        "code": "1",
        "mobile_prefixes": [],
        "landline_prefixes": [],
        "min_local_length": 10,
        "description": "USA Numbers (10 digits → 1xxxxxxxxxx)"
    }
}

# Keywords to identify phone columns
PHONE_COLUMN_KEYWORDS = ['phone', 'mobile', 'whatsapp', 'tel', 'contact', 'cell', 'number', 'gsm']


class PhoneDataCleaner(ctk.CTk):
    """Main application class for Phone Data Cleaner."""
    
    def __init__(self):
        super().__init__()
        
        # === App Configuration ===
        self.title("Phone Data Cleaner")
        self.geometry("650x750")
        self.resizable(False, False)
        
        # Set appearance mode and color theme
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")
        
        # === State Variables ===
        self.df = None
        self.input_filepath = None
        self.phone_columns = []  # Changed to list for multi-column support
        self.gold_leads = []
        self.trash_count = 0
        self.total_rows = 0
        self.selected_country = ctk.StringVar(value="UAE 🇦🇪")
        self.split_enabled = ctk.BooleanVar(value=False)
        self.rows_per_file = ctk.StringVar(value="50")
        
        # === Build UI ===
        self._create_widgets()
        
    def _create_widgets(self):
        """Create and layout all UI widgets."""
        
        # === Main Container ===
        self.main_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.main_frame.pack(fill="both", expand=True, padx=30, pady=20)
        
        # === Header Section ===
        self.header_frame = ctk.CTkFrame(self.main_frame, fg_color="#1a1a2e", corner_radius=15)
        self.header_frame.pack(fill="x", pady=(0, 12))
        
        self.title_label = ctk.CTkLabel(
            self.header_frame,
            text="Phone Data Cleaner",
            font=ctk.CTkFont(family="Segoe UI", size=28, weight="bold"),
            text_color="#00d4ff"
        )
        self.title_label.pack(pady=(18, 5))
        
        self.subtitle_label = ctk.CTkLabel(
            self.header_frame,
            text="Multi-column scanning • Validation • Batch export",
            font=ctk.CTkFont(size=11),
            text_color="#8892b0"
        )
        self.subtitle_label.pack(pady=(0, 12))
        
        # === Country Selector ===
        self.country_frame = ctk.CTkFrame(self.main_frame, fg_color="#16213e", corner_radius=12)
        self.country_frame.pack(fill="x", pady=(0, 12))
        
        self.country_inner_frame = ctk.CTkFrame(self.country_frame, fg_color="transparent")
        self.country_inner_frame.pack(pady=12, padx=20, fill="x")
        
        self.country_label = ctk.CTkLabel(
            self.country_inner_frame,
            text="🎯 Select Target Market:",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#ffffff"
        )
        self.country_label.pack(side="left", padx=(0, 15))
        
        self.country_dropdown = ctk.CTkComboBox(
            self.country_inner_frame,
            values=list(COUNTRY_CONFIG.keys()),
            variable=self.selected_country,
            width=200,
            height=32,
            font=ctk.CTkFont(size=12),
            dropdown_font=ctk.CTkFont(size=12),
            fg_color="#0f3460",
            border_color="#0077b6",
            button_color="#0077b6",
            button_hover_color="#005f8a",
            dropdown_fg_color="#1a1a2e",
            dropdown_hover_color="#16213e",
            command=self._on_country_change
        )
        self.country_dropdown.pack(side="left")
        
        # Country info label
        self.country_info_label = ctk.CTkLabel(
            self.country_frame,
            text=f"ℹ️ {COUNTRY_CONFIG['UAE 🇦🇪']['description']}",
            font=ctk.CTkFont(size=10),
            text_color="#6c757d"
        )
        self.country_info_label.pack(pady=(0, 8))
        
        # === Stats Panel ===
        self.stats_frame = ctk.CTkFrame(self.main_frame, fg_color="#16213e", corner_radius=12)
        self.stats_frame.pack(fill="x", pady=(0, 12))
        
        # Stats Grid - 4 columns now
        self.stats_frame.grid_columnconfigure((0, 1, 2, 3), weight=1)
        
        # Total Rows Stat
        self.total_stat_frame = ctk.CTkFrame(self.stats_frame, fg_color="transparent")
        self.total_stat_frame.grid(row=0, column=0, padx=8, pady=15)
        
        self.total_value_label = ctk.CTkLabel(
            self.total_stat_frame,
            text="0",
            font=ctk.CTkFont(size=26, weight="bold"),
            text_color="#ffffff"
        )
        self.total_value_label.pack()
        
        self.total_text_label = ctk.CTkLabel(
            self.total_stat_frame,
            text="📋 Rows",
            font=ctk.CTkFont(size=9),
            text_color="#a0a0a0"
        )
        self.total_text_label.pack()
        
        # Columns Detected Stat
        self.columns_stat_frame = ctk.CTkFrame(self.stats_frame, fg_color="transparent")
        self.columns_stat_frame.grid(row=0, column=1, padx=8, pady=15)
        
        self.columns_value_label = ctk.CTkLabel(
            self.columns_stat_frame,
            text="0",
            font=ctk.CTkFont(size=26, weight="bold"),
            text_color="#00d4ff"
        )
        self.columns_value_label.pack()
        
        self.columns_text_label = ctk.CTkLabel(
            self.columns_stat_frame,
            text="📱 Phone Cols",
            font=ctk.CTkFont(size=9),
            text_color="#00d4ff"
        )
        self.columns_text_label.pack()
        
        # Gold Leads Stat
        self.gold_stat_frame = ctk.CTkFrame(self.stats_frame, fg_color="transparent")
        self.gold_stat_frame.grid(row=0, column=2, padx=8, pady=15)
        
        self.gold_value_label = ctk.CTkLabel(
            self.gold_stat_frame,
            text="0",
            font=ctk.CTkFont(size=26, weight="bold"),
            text_color="#00d26a"
        )
        self.gold_value_label.pack()
        
        self.gold_text_label = ctk.CTkLabel(
            self.gold_stat_frame,
            text="🏆 Gold Leads",
            font=ctk.CTkFont(size=9),
            text_color="#00d26a"
        )
        self.gold_text_label.pack()
        
        # Trash Removed Stat
        self.trash_stat_frame = ctk.CTkFrame(self.stats_frame, fg_color="transparent")
        self.trash_stat_frame.grid(row=0, column=3, padx=8, pady=15)
        
        self.trash_value_label = ctk.CTkLabel(
            self.trash_stat_frame,
            text="0",
            font=ctk.CTkFont(size=26, weight="bold"),
            text_color="#ff4757"
        )
        self.trash_value_label.pack()
        
        self.trash_text_label = ctk.CTkLabel(
            self.trash_stat_frame,
            text="🗑️ Trash",
            font=ctk.CTkFont(size=9),
            text_color="#ff4757"
        )
        self.trash_text_label.pack()
        
        # === File Info Section ===
        self.file_frame = ctk.CTkFrame(self.main_frame, fg_color="#1a1a2e", corner_radius=12)
        self.file_frame.pack(fill="x", pady=(0, 12))
        
        self.file_label = ctk.CTkLabel(
            self.file_frame,
            text="📂 No file selected",
            font=ctk.CTkFont(size=12),
            text_color="#6c757d",
            wraplength=550
        )
        self.file_label.pack(pady=12, padx=20)
        
        # === Import Button ===
        self.import_btn = ctk.CTkButton(
            self.main_frame,
            text="1️⃣  Import File (.xlsx / .csv)",
            font=ctk.CTkFont(size=14, weight="bold"),
            height=45,
            corner_radius=10,
            fg_color="#0077b6",
            hover_color="#005f8a",
            command=self._import_file
        )
        self.import_btn.pack(fill="x", pady=(0, 12))
        
        # === Export Options Section ===
        self.export_options_frame = ctk.CTkFrame(self.main_frame, fg_color="#1a1a2e", corner_radius=12)
        self.export_options_frame.pack(fill="x", pady=(0, 12))
        
        # Section Title
        self.export_options_title = ctk.CTkLabel(
            self.export_options_frame,
            text="📦 Export Options",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#ffd700"
        )
        self.export_options_title.pack(pady=(12, 8))
        
        # Checkbox and Entry Container
        self.batch_options_container = ctk.CTkFrame(self.export_options_frame, fg_color="transparent")
        self.batch_options_container.pack(pady=(0, 12), padx=20, fill="x")
        
        # Split Checkbox
        self.split_checkbox = ctk.CTkCheckBox(
            self.batch_options_container,
            text="Split Output into Batches?",
            font=ctk.CTkFont(size=12),
            variable=self.split_enabled,
            onvalue=True,
            offvalue=False,
            fg_color="#0077b6",
            hover_color="#005f8a",
            checkmark_color="#ffffff",
            command=self._toggle_batch_options
        )
        self.split_checkbox.pack(side="left", padx=(0, 25))
        
        # Rows per File Label
        self.rows_label = ctk.CTkLabel(
            self.batch_options_container,
            text="Rows per File:",
            font=ctk.CTkFont(size=12),
            text_color="#8892b0"
        )
        self.rows_label.pack(side="left", padx=(0, 8))
        
        # Rows per File Entry
        self.rows_entry = ctk.CTkEntry(
            self.batch_options_container,
            width=80,
            height=32,
            font=ctk.CTkFont(size=12),
            textvariable=self.rows_per_file,
            fg_color="#0f3460",
            border_color="#0077b6",
            state="disabled",
            justify="center"
        )
        self.rows_entry.pack(side="left")
        
        # Batch info label
        self.batch_info_label = ctk.CTkLabel(
            self.export_options_frame,
            text="ℹ️ Enable to split large exports into multiple smaller files",
            font=ctk.CTkFont(size=10),
            text_color="#6c757d"
        )
        self.batch_info_label.pack(pady=(0, 10))
        
        # === Process & Export Button ===
        self.process_btn = ctk.CTkButton(
            self.main_frame,
            text="2️⃣  Process & Export Gold Leads",
            font=ctk.CTkFont(size=14, weight="bold"),
            height=45,
            corner_radius=10,
            fg_color="#006400",
            hover_color="#004d00",
            state="disabled",
            command=self._process_and_export
        )
        self.process_btn.pack(fill="x")
        
        # === Progress Bar ===
        self.progress_frame = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        self.progress_frame.pack(fill="x", pady=(10, 0))
        
        self.progress_label = ctk.CTkLabel(
            self.progress_frame,
            text="",
            font=ctk.CTkFont(size=10),
            text_color="#8892b0"
        )
        self.progress_label.pack(pady=(0, 4))
        
        self.progress_bar = ctk.CTkProgressBar(
            self.progress_frame,
            width=580,
            height=10,
            corner_radius=5,
            fg_color="#1a1a2e",
            progress_color="#00d4ff"
        )
        self.progress_bar.pack()
        self.progress_bar.set(0)
        
        # === Footer ===
        self.footer_label = ctk.CTkLabel(
            self.main_frame,
            text="Multi-Column Scanning • Batch Export • WhatsApp Ready Numbers",
            font=ctk.CTkFont(size=9),
            text_color="#4a5568"
        )
        self.footer_label.pack(pady=(10, 0))
    
    def _toggle_batch_options(self):
        """Enable/disable batch options based on checkbox state."""
        if self.split_enabled.get():
            self.rows_entry.configure(state="normal")
            self.batch_info_label.configure(
                text="✅ Batch mode enabled. Output will be split into multiple files.",
                text_color="#00d26a"
            )
        else:
            self.rows_entry.configure(state="disabled")
            self.batch_info_label.configure(
                text="ℹ️ Enable to split large exports into multiple smaller files",
                text_color="#6c757d"
            )
    
    def _on_country_change(self, choice):
        """Handle country dropdown change."""
        config = COUNTRY_CONFIG.get(choice, {})
        description = config.get("description", "")
        self.country_info_label.configure(text=f"ℹ️ {description}")
        
    def _detect_phone_columns(self, df: pd.DataFrame) -> list:
        """
        Auto-detect ALL columns that might contain phone numbers.
        Looks for keywords: phone, mobile, whatsapp, tel, contact, cell, number.
        
        Returns:
            list: List of column names that likely contain phone numbers
        """
        phone_columns = []
        
        for col in df.columns:
            col_lower = str(col).lower()
            for keyword in PHONE_COLUMN_KEYWORDS:
                if keyword in col_lower:
                    if col not in phone_columns:
                        phone_columns.append(col)
                    break
        
        # If no columns found by keyword, fallback to 2nd column
        if not phone_columns and len(df.columns) >= 2:
            phone_columns.append(df.columns[1])
        elif not phone_columns and len(df.columns) >= 1:
            phone_columns.append(df.columns[0])
        
        return phone_columns
    
    def _clean_phone_number(self, phone, country: str, source_column: str = "") -> tuple:
        """
        Clean and validate a phone number based on selected country.
        Applies source-column-aware rules for better data quality.
        
        Args:
            phone: Raw phone number
            country: Selected country from dropdown
            source_column: Name of the source column (e.g., 'Phone', 'WhatsApp')
            
        Returns:
            tuple: (is_gold, cleaned_number)
                   is_gold = True for valid mobiles, False for trash
        """
        if pd.isna(phone):
            return (False, None)
        
        # Convert to string and strip non-numeric characters
        phone_str = str(phone)
        cleaned = re.sub(r'\D', '', phone_str)
        
        # Get country config
        config = COUNTRY_CONFIG.get(country, COUNTRY_CONFIG["UAE 🇦🇪"])
        country_code = config["code"]
        mobile_prefixes = config["mobile_prefixes"]
        landline_prefixes = config["landline_prefixes"]
        min_length = config["min_local_length"]
        
        # Check minimum length
        if len(cleaned) < min_length - 1:
            return (False, None)
        
        # Determine if source is WhatsApp column (for special rules)
        is_whatsapp_source = 'whatsapp' in source_column.lower() if source_column else False
        
        # === UAE 🇦🇪 Logic ===
        if country == "UAE 🇦🇪":
            # Already in international format 9715x
            if cleaned.startswith('9715') and len(cleaned) >= 12:
                return (True, cleaned)
            
            # Handle 009715
            if cleaned.startswith('009715'):
                formatted = cleaned[2:]
                if len(formatted) >= 12:
                    return (True, formatted)
                return (False, None)
            
            # Standard: 05xxxxxxxx -> 9715xxxxxxxx
            if cleaned.startswith('05') and len(cleaned) >= 10:
                formatted = '971' + cleaned[1:]
                return (True, formatted)
            
            # Short format: 5xxxxxxxx (9 digits)
            if cleaned.startswith('5') and len(cleaned) == 9:
                formatted = '971' + cleaned
                return (True, formatted)
            
            # === WHATSAPP-ONLY SPECIAL RULE ===
            # Fix scraper issue: 15xxxxxxxx (10 digits) -> 9715xxxxxxxx
            # Only apply this for WhatsApp column to prevent corrupting international numbers
            if is_whatsapp_source:
                if cleaned.startswith('15') and len(cleaned) == 10:
                    # Remove leading '1' and prepend '971'
                    formatted = '971' + cleaned[1:]
                    return (True, formatted)
            
            # Landlines: 04, 02, 03, 06, 07, 09 (TRASH)
            for prefix in landline_prefixes:
                if cleaned.startswith(prefix) or cleaned.startswith('971' + prefix[1:] if prefix.startswith('0') else ''):
                    return (False, None)
            
            return (False, None)
        
        # === Saudi Arabia 🇸🇦 Logic ===
        elif country == "Saudi Arabia 🇸🇦":
            if cleaned.startswith('9665') and len(cleaned) >= 12:
                return (True, cleaned)
            
            if cleaned.startswith('009665'):
                formatted = cleaned[2:]
                if len(formatted) >= 12:
                    return (True, formatted)
                return (False, None)
            
            if cleaned.startswith('05') and len(cleaned) >= 10:
                formatted = '966' + cleaned[1:]
                return (True, formatted)
            
            if cleaned.startswith('5') and len(cleaned) == 9:
                formatted = '966' + cleaned
                return (True, formatted)
            
            if cleaned.startswith('01') or cleaned.startswith('9661'):
                return (False, None)
            
            return (False, None)
        
        # === Qatar 🇶🇦 Logic ===
        elif country == "Qatar 🇶🇦":
            if cleaned.startswith('974') and len(cleaned) >= 11:
                if cleaned.startswith('97444'):
                    return (False, None)
                return (True, cleaned)
            
            if cleaned.startswith('00974'):
                formatted = cleaned[2:]
                if len(formatted) >= 11 and not formatted.startswith('97444'):
                    return (True, formatted)
                return (False, None)
            
            if len(cleaned) == 8:
                first_digit = cleaned[0]
                if first_digit in ['3', '5', '6', '7']:
                    formatted = '974' + cleaned
                    return (True, formatted)
                if first_digit == '4':
                    return (False, None)
            
            if cleaned.startswith('44'):
                return (False, None)
            
            return (False, None)
        
        # === Morocco 🇲🇦 Logic ===
        elif country == "Morocco 🇲🇦":
            if cleaned.startswith('212') and len(cleaned) >= 12:
                if cleaned.startswith('2126') or cleaned.startswith('2127'):
                    return (True, cleaned)
                if cleaned.startswith('2125'):
                    return (False, None)
                return (False, None)
            
            if cleaned.startswith('00212'):
                formatted = cleaned[2:]
                if len(formatted) >= 12:
                    if formatted.startswith('2126') or formatted.startswith('2127'):
                        return (True, formatted)
                return (False, None)
            
            if (cleaned.startswith('06') or cleaned.startswith('07')) and len(cleaned) >= 10:
                formatted = '212' + cleaned[1:]
                return (True, formatted)
            
            if (cleaned.startswith('6') or cleaned.startswith('7')) and len(cleaned) == 9:
                formatted = '212' + cleaned
                return (True, formatted)
            
            if cleaned.startswith('05') or cleaned.startswith('5'):
                return (False, None)
            
            return (False, None)
        
        # === USA 🇺🇸 Logic ===
        elif country == "USA 🇺🇸":
            if cleaned.startswith('1') and len(cleaned) == 11:
                return (True, cleaned)
            
            if cleaned.startswith('001') and len(cleaned) == 13:
                formatted = cleaned[2:]
                return (True, formatted)
            
            if len(cleaned) == 10:
                formatted = '1' + cleaned
                return (True, formatted)
            
            return (False, None)
        
        return (False, None)
    
    def _import_file(self):
        """Handle file import dialog and load data."""
        filepath = filedialog.askopenfilename(
            title="Select Leads File",
            filetypes=[
                ("Excel/CSV Files", "*.xlsx *.xls *.csv"),
                ("Excel Files", "*.xlsx *.xls"),
                ("CSV Files", "*.csv"),
                ("All Files", "*.*")
            ]
        )
        
        if not filepath:
            return
        
        try:
            # Reset progress
            self.progress_bar.set(0)
            self.progress_label.configure(text="📥 Loading file...")
            self.update()
            
            # Read file based on extension
            if filepath.endswith('.csv'):
                self.df = pd.read_csv(filepath, dtype=str)
            else:
                self.df = pd.read_excel(filepath, dtype=str)
            
            self.input_filepath = filepath
            self.total_rows = len(self.df)
            
            # Detect ALL phone columns (multi-column scanning)
            self.phone_columns = self._detect_phone_columns(self.df)
            
            # Update UI
            filename = os.path.basename(filepath)
            columns_text = ", ".join([f"'{col}'" for col in self.phone_columns])
            
            self.file_label.configure(
                text=f"✅ Loaded: {filename}\n📱 Phone Columns Detected ({len(self.phone_columns)}): {columns_text}",
                text_color="#00d26a"
            )
            
            self.total_value_label.configure(text=str(self.total_rows))
            self.columns_value_label.configure(text=str(len(self.phone_columns)))
            self.gold_value_label.configure(text="—")
            self.trash_value_label.configure(text="—")
            
            # Reset progress
            self.progress_bar.set(0)
            self.progress_label.configure(text="")
            
            # Enable process button
            self.process_btn.configure(state="normal")
            
            country = self.selected_country.get()
            messagebox.showinfo(
                "File Loaded",
                f"Successfully loaded {self.total_rows} rows.\n\n"
                f"📱 Phone Columns Detected ({len(self.phone_columns)}):\n"
                f"   {columns_text}\n\n"
                f"🎯 Target Market: {country}\n\n"
                f"💡 Multi-Column Mode: Each row will be scanned for ALL phone numbers.\n"
                f"   Different valid numbers = Multiple output rows.\n\n"
                f"Click 'Process & Export' to extract Gold leads."
            )
            
        except Exception as e:
            self.progress_label.configure(text="")
            messagebox.showerror("Import Error", f"Failed to read file:\n{str(e)}")
    
    def _process_and_export(self):
        """Process the data with multi-column scanning and export clean leads."""
        if self.df is None:
            messagebox.showwarning("No Data", "Please import a file first.")
            return
        
        try:
            # Get selected country
            country = self.selected_country.get()
            
            # Disable buttons during processing
            self.import_btn.configure(state="disabled")
            self.process_btn.configure(state="disabled")
            
            # Process each row - Multi-Column Scanning
            gold_data = []
            trash_count = 0
            seen_phones = set()  # Global deduplication across all columns
            total = len(self.df)
            
            self.progress_label.configure(
                text=f"⚙️ Scanning {len(self.phone_columns)} column(s) across {total:,} rows..."
            )
            self.update()
            
            for idx, row in self.df.iterrows():
                # Update progress bar
                progress = (idx + 1) / total
                self.progress_bar.set(progress)
                
                # Update label every 100 rows for performance
                if idx % 100 == 0 or idx == total - 1:
                    self.progress_label.configure(
                        text=f"⚙️ Processing... {idx + 1:,} / {total:,} ({int(progress * 100)}%)"
                    )
                    self.update()
                
                # Track valid phones found in this row
                row_valid_phones = []
                row_trash = 0
                
                # Scan ALL detected phone columns for this row
                for phone_col in self.phone_columns:
                    phone = row.get(phone_col, None)
                    # Pass source column for context-aware cleaning rules
                    is_gold, cleaned_phone = self._clean_phone_number(phone, country, source_column=phone_col)
                    
                    if is_gold and cleaned_phone:
                        # Check if this phone is unique (not seen globally and not in this row)
                        if cleaned_phone not in seen_phones and cleaned_phone not in [p for p, _ in row_valid_phones]:
                            row_valid_phones.append((cleaned_phone, phone_col))
                    else:
                        row_trash += 1
                
                # Add all unique valid phones from this row to gold_data
                for cleaned_phone, source_col in row_valid_phones:
                    if cleaned_phone not in seen_phones:
                        seen_phones.add(cleaned_phone)
                        # Create new row with Clean_Phone as first column and Source_Column
                        new_row = {
                            'Clean_Phone': cleaned_phone,
                            'Source_Column': source_col
                        }
                        # Add all original columns
                        for col in self.df.columns:
                            new_row[col] = row[col]
                        gold_data.append(new_row)
                
                # Count remaining as trash
                trash_count += row_trash
            
            # Update stats
            gold_count = len(gold_data)
            
            self.gold_value_label.configure(text=str(gold_count))
            self.trash_value_label.configure(text=str(trash_count))
            
            self.progress_bar.set(1)
            self.progress_label.configure(text="✅ Processing complete!")
            self.update()
            
            # Re-enable buttons
            self.import_btn.configure(state="normal")
            self.process_btn.configure(state="normal")
            
            if gold_count == 0:
                config = COUNTRY_CONFIG.get(country, {})
                messagebox.showwarning(
                    "No Gold Leads",
                    f"No valid mobile numbers found for {country}.\n\n"
                    f"Expected format: {config.get('description', 'N/A')}\n\n"
                    f"Scanned columns: {', '.join(self.phone_columns)}\n\n"
                    f"Please check your data and try again."
                )
                return
            
            # Create output DataFrame
            result_df = pd.DataFrame(gold_data)
            
            # === BATCH EXPORT LOGIC ===
            if self.split_enabled.get():
                self._export_batches(result_df, gold_count, trash_count, country)
            else:
                self._export_single_file(result_df, gold_count, trash_count, country)
            
        except Exception as e:
            self.import_btn.configure(state="normal")
            self.process_btn.configure(state="normal")
            self.progress_label.configure(text="❌ Error occurred")
            messagebox.showerror("Processing Error", f"An error occurred:\n{str(e)}")
    
    def _export_single_file(self, result_df: pd.DataFrame, gold_count: int, trash_count: int, country: str):
        """Export data as a single Excel file."""
        input_dir = os.path.dirname(self.input_filepath)
        input_name = os.path.splitext(os.path.basename(self.input_filepath))[0]
        country_code = COUNTRY_CONFIG.get(country, {}).get("code", "XXX")
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"{input_name}_GOLD_{country_code}_{timestamp}.xlsx"
        
        save_path = filedialog.asksaveasfilename(
            title="Save Gold Leads",
            defaultextension=".xlsx",
            initialfile=output_filename,
            initialdir=input_dir,
            filetypes=[("Excel File", "*.xlsx")]
        )
        
        if not save_path:
            return
        
        result_df.to_excel(save_path, index=False, engine='openpyxl')
        
        # Calculate extraction stats
        original_rows = self.total_rows
        expansion_rate = (gold_count / original_rows * 100) if original_rows > 0 else 0
        
        messagebox.showinfo(
            "🏆 Export Complete!",
            f"Gold Leads Extracted for {country}!\n\n"
            f"📊 Multi-Column Extraction Stats:\n"
            f"   • Original Rows: {original_rows:,}\n"
            f"   • Phone Columns Scanned: {len(self.phone_columns)}\n"
            f"   • Gold Leads Extracted: {gold_count:,} ✅\n"
            f"   • Trash (Invalid/Landlines): {trash_count:,} 🗑️\n"
            f"   • Extraction Rate: {expansion_rate:.1f}%\n\n"
            f"💡 Note: Multiple valid numbers per row = Multiple output rows\n\n"
            f"💾 Saved to:\n{save_path}"
        )
        
        self.file_label.configure(
            text=f"✅ Exported: {os.path.basename(save_path)}",
            text_color="#ffd700"
        )
    
    def _export_batches(self, result_df: pd.DataFrame, gold_count: int, trash_count: int, country: str):
        """Export data as multiple batch files."""
        try:
            rows_per_file = int(self.rows_per_file.get())
            if rows_per_file <= 0:
                raise ValueError("Must be positive")
        except ValueError:
            messagebox.showerror("Invalid Input", "Please enter a valid positive number for 'Rows per File'.")
            return
        
        total_rows = len(result_df)
        num_batches = math.ceil(total_rows / rows_per_file)
        
        input_dir = os.path.dirname(self.input_filepath)
        country_code = COUNTRY_CONFIG.get(country, {}).get("code", "XXX")
        default_base = f"Campaign_{country_code}"
        
        base_filename = simpledialog.askstring(
            "Batch Export",
            f"Enter base filename for {num_batches} batch files:\n\n"
            f"(Files will be named: <base>_Part1.xlsx, <base>_Part2.xlsx, etc.)",
            initialvalue=default_base,
            parent=self
        )
        
        if not base_filename:
            return
        
        save_dir = filedialog.askdirectory(
            title="Select Folder to Save Batch Files",
            initialdir=input_dir
        )
        
        if not save_dir:
            return
        
        self.progress_bar.set(0)
        self.progress_label.configure(text=f"📦 Exporting {num_batches} batch files...")
        self.update()
        
        saved_files = []
        for i in range(num_batches):
            start_idx = i * rows_per_file
            end_idx = min((i + 1) * rows_per_file, total_rows)
            
            batch_df = result_df.iloc[start_idx:end_idx]
            batch_filename = f"{base_filename}_Part{i + 1}.xlsx"
            batch_path = os.path.join(save_dir, batch_filename)
            
            batch_df.to_excel(batch_path, index=False, engine='openpyxl')
            saved_files.append(batch_filename)
            
            progress = (i + 1) / num_batches
            self.progress_bar.set(progress)
            self.progress_label.configure(
                text=f"📦 Exporting batch {i + 1} / {num_batches}..."
            )
            self.update()
        
        self.progress_bar.set(1)
        self.progress_label.configure(text="✅ Batch export complete!")
        
        original_rows = self.total_rows
        expansion_rate = (gold_count / original_rows * 100) if original_rows > 0 else 0
        
        messagebox.showinfo(
            "🏆 Batch Export Complete!",
            f"Gold Leads Split into {num_batches} Batch Files!\n\n"
            f"📊 Multi-Column Extraction Stats:\n"
            f"   • Original Rows: {original_rows:,}\n"
            f"   • Phone Columns Scanned: {len(self.phone_columns)}\n"
            f"   • Gold Leads Extracted: {gold_count:,} ✅\n"
            f"   • Trash (Invalid/Landlines): {trash_count:,} 🗑️\n"
            f"   • Rows per File: {rows_per_file}\n"
            f"   • Batch Files Created: {num_batches} 📦\n\n"
            f"💾 Saved to folder:\n{save_dir}\n\n"
            f"📁 Files:\n" + "\n".join([f"   • {f}" for f in saved_files[:5]]) +
            (f"\n   ... and {len(saved_files) - 5} more" if len(saved_files) > 5 else "")
        )
        
        self.file_label.configure(
            text=f"✅ Exported {num_batches} batch files to:\n{save_dir}",
            text_color="#ffd700"
        )


def main():
    """Main entry point for the application."""
    app = PhoneDataCleaner()
    app.mainloop()


if __name__ == "__main__":
    main()
