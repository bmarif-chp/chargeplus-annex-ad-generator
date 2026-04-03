import sys
import os
import fitz  # py pdf handler
import pandas as pd
import openpyxl
import re
import random
from datetime import datetime
from dateutil.relativedelta import relativedelta
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QComboBox, QPushButton, QFileDialog, 
    QDateEdit, QHBoxLayout, QLineEdit, QLabel, QMessageBox, QProgressBar, 
    QTextEdit, QCheckBox, QScrollArea, QFrame, QSizePolicy, QInputDialog
)
from PyQt5.QtGui import QPixmap
from PyQt5.QtCore import QDate, Qt
from PyQt5.QtGui import QFont  
from PyQt5.QtGui import QIcon  

import pkgutil
from io import BytesIO

import embedded_files
import base64




# File paths
excel_bytes = base64.b64decode(embedded_files.DATA_XLSX)
excel_file = BytesIO(excel_bytes)

def load_pdf_template(template_name):
    """Loads a PDF template from embedded files."""
    try:
        template_var_name = f"{template_name}_PDF"  # Append `_PDF`
        template_data = getattr(embedded_files, template_var_name, None)
        
        if template_data is None:
            raise FileNotFoundError(f"Template {template_var_name} not found in embedded files.")
        
        decoded_data = base64.b64decode(template_data)
        if len(decoded_data) == 0:
            raise ValueError(f"Embedded PDF template {template_var_name} is empty.")

        return BytesIO(decoded_data)

    except Exception as e:
        print(f"Error loading {template_name}: {e}")
        return None


pdf_templates = {
    "AC1gun": lambda: load_pdf_template("TEMPLATE_AC1GUN"),
    "AC2gun": lambda: load_pdf_template("TEMPLATE_AC2GUN"),
    "AC1gunMV72": lambda: load_pdf_template("TEMPLATE_AC1GUNMV72"),
    "AC2gunMV72": lambda: load_pdf_template("TEMPLATE_AC2GUNMV72"),
    "DC1gun": lambda: load_pdf_template("TEMPLATE_DC1GUN"),
    "DC2gun": lambda: load_pdf_template("TEMPLATE_DC2GUN"),
    "FormD": lambda: load_pdf_template("TEMPLATE_FORMD"),
}

output_folder = "output"

# Load Excel sheets
df = pd.read_excel(excel_file, sheet_name="Data")
df_es = pd.read_excel(excel_file, sheet_name="ES")

# import ES titles and names as a dictionary to interpret
es_titles = dict(zip(df_es["Name"], df_es["Designation"]))

class PDFGeneratorApp(QWidget):
    def __init__(self):
        super().__init__()
        self.selected_sites = {}
        self.embedded_excel_data = None  # Store Excel file in memory
        self.initUI()
        self.load_embedded_excel()  # Load embedded data at startup
        self.reload_excel_data()  
        self.setWindowIcon(QIcon(self.get_logo_pixmap())) 

    def get_logo_pixmap(self):
        """Load the logo image from embedded data."""
        try:
            if not hasattr(embedded_files, "LOGO_IMAGE"):
                raise ValueError("LOGO_IMAGE not found in embedded_files.py")

            logo_bytes = base64.b64decode(embedded_files.LOGO_IMAGE)
            pixmap = QPixmap()
            if not pixmap.loadFromData(logo_bytes):
                raise ValueError("Failed to load embedded logo image.")
            return pixmap
        except Exception as e:
            print(f"Error loading logo image: {e}")
            return QPixmap()



    def initUI(self):
        self.setWindowTitle("Annex Generator")
        self.resize(1000, 600)

        # Define a consistent font
        main_font = QFont()
        main_font.setPointSize(11)  

        # Define a bold font for section labels
        bold_font = QFont()
        bold_font.setPointSize(12)  
        bold_font.setBold(True)  

        self.layout = QVBoxLayout()

        # Select ES
        es_label = QLabel("Select ES Name:")
        es_label.setFont(bold_font)  
        self.layout.addWidget(es_label)

        self.es_combo = QComboBox()
        self.es_combo.addItem("")  
        self.es_names = df_es["Name"].dropna().unique()
        self.es_combo.addItems(self.es_names)
        self.es_combo.currentIndexChanged.connect(self.handle_es_selection)
        self.es_combo.setFont(main_font) 
        self.layout.addWidget(self.es_combo)

        # Select PM Date
        pm_label = QLabel("Select PM Date:")
        pm_label.setFont(bold_font)
        self.layout.addWidget(pm_label)

        self.pm_date_edit = QDateEdit()
        self.pm_date_edit.setCalendarPopup(True)
        self.pm_date_edit.setDate(QDate.currentDate())
        self.pm_date_edit.setFont(main_font)
        self.layout.addWidget(self.pm_date_edit)

        # Site selection with improved search
        search_label = QLabel("Search and Select Site:")
        search_label.setFont(bold_font)
        self.layout.addWidget(search_label)
        
        search_layout = QHBoxLayout()
        self.site_search = QComboBox()
        self.site_search.setEditable(True)
        self.site_search.setInsertPolicy(QComboBox.NoInsert)
        self.site_search.setMaxVisibleItems(10)
        self.site_search.setFixedWidth(400)  

        self.all_sites = df["Site Name"].dropna().unique()  
        self.site_search.addItems(self.all_sites)
        self.site_search.setCurrentText("")  

        self.site_search.setFont(main_font)
        self.site_search.lineEdit().setFont(main_font)

        self.site_search.lineEdit().textEdited.connect(self.filter_sites)  
        self.site_search.lineEdit().returnPressed.connect(self.auto_select_top_result)  
        self.site_search.activated.connect(self.add_selected_site)

        search_layout.addWidget(self.site_search)
        self.layout.addLayout(search_layout)

        # Selected Sites Label
        sites_label = QLabel("Selected Sites & PPE:")
        sites_label.setFont(bold_font)
        self.layout.addWidget(sites_label)

        # Scrollable area for selected sites
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setFixedHeight(350)
        self.scroll_area.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        self.scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)

        self.scroll_content = QWidget()
        self.selected_list_layout = QVBoxLayout(self.scroll_content)
        self.scroll_area.setWidget(self.scroll_content)
        self.layout.addWidget(self.scroll_area)

        # Output folder button
        self.output_folder_btn = QPushButton("Select Output Folder")
        self.output_folder_btn.setFont(main_font)  
        self.output_folder_btn.clicked.connect(self.select_output_folder)
        self.layout.addWidget(self.output_folder_btn)

        # Generate PDFs button
        generate_layout = QHBoxLayout()
        self.generate_btn = QPushButton("Generate PDFs")
        self.generate_btn.setFont(main_font)
        self.generate_btn.clicked.connect(self.generate_pdfs)
        generate_layout.addWidget(self.generate_btn)

        # Sign Checkbox (Next to Generate Button)
        self.sign_checkbox = QCheckBox("Sign")
        self.sign_checkbox.setEnabled(False)
        self.sign_checkbox.setFont(main_font)  
        generate_layout.addWidget(self.sign_checkbox)

        self.layout.addLayout(generate_layout)

        # Progress bar
        self.progress_bar = QProgressBar()
        self.layout.addWidget(self.progress_bar)

        # Log text
        log_label = QLabel("Generation Log:")
        log_label.setFont(bold_font)
        self.layout.addWidget(log_label)

        self.log_text_edit = QTextEdit()
        self.log_text_edit.setReadOnly(True)
        self.log_text_edit.setFixedHeight(100)
        self.log_text_edit.setFont(main_font) 
        self.layout.addWidget(self.log_text_edit)

        self.setLayout(self.layout)

        # self.reload_excel_data()


        # excel logic
    def load_embedded_excel(self):
        """Loads the embedded Excel file into memory and ensures no redundant errors."""
        try:
            if not hasattr(embedded_files, "DATA_XLSX"):
                self.show_error("DATA_XLSX not found in embedded_files.py")
                return

            excel_bytes = base64.b64decode(embedded_files.DATA_XLSX)

            if not excel_bytes:  # Check if the data is actually empty
                self.show_error("Embedded Excel file is empty.")
                return

            self.embedded_excel_data = BytesIO(excel_bytes)

        except Exception as e:
            self.show_error(f"Unexpected error loading embedded Excel: {str(e)}")



    def reload_excel_data(self):
        """Reads Excel sheets from in-memory storage."""
        try:
            if not self.embedded_excel_data:
                raise ValueError("Excel data is not loaded into memory.")

            self.embedded_excel_data.seek(0)  # Reset pointer
            excel_file = BytesIO(self.embedded_excel_data.read())

            self.df = pd.read_excel(excel_file, sheet_name="Data")
            self.df_es = pd.read_excel(excel_file, sheet_name="ES")
            self.df_models = pd.read_excel(excel_file, sheet_name="Models")

            # Update ES Titles and site list
            self.es_titles = dict(zip(self.df_es["Name"], self.df_es["Designation"]))
            self.es_passwords = dict(zip(self.df_es["Name"], self.df_es["Password"]))
            self.all_sites = self.df["Site Name"].dropna().unique()
            self.site_search.clear()
            self.site_search.addItems(self.all_sites)
            self.site_search.setCurrentText("")


        except Exception as e:
            self.show_error(f"Error loading Excel data: {str(e)}")

    def handle_es_selection(self):
        selected_es = self.es_combo.currentText().strip()
        if not selected_es:
            return

        # Check if ES has a password
        correct_password = self.es_passwords.get(selected_es, None)

        # If there's no password or it's empty, allow immediately
        if not correct_password:
            self.update_sign_checkbox()
            return

        # Ask user for password
        password, ok = QInputDialog.getText(self, "Enter Password", f"Enter password for {selected_es}:", QLineEdit.Password)

        if not ok or password != str(correct_password):
            self.show_error("Incorrect password.")
            self.es_combo.blockSignals(True)  # Prevent signal loop
            self.es_combo.setCurrentIndex(0)  # Reset to blank selection
            self.es_combo.blockSignals(False)
            return

        self.update_sign_checkbox()



        # def import_data_file(self):
        #     """Allows the user to select and permanently import a new Excel file"""
        #     file_path, _ = QFileDialog.getOpenFileName(self, "Select Data File", "", "Excel Files (*.xlsx)")
        #     if file_path:
        #         try:
        #             with open(file_path, "rb") as f:
        #                 self.embedded_excel_data = BytesIO(f.read())  # Store in memory
        #             self.reload_excel_data()  # Reload everything
        #             self.log_text_edit.append("Successfully imported new data.xlsx!")
        #         except Exception as e:
        #             self.show_error(f"Error importing Excel: {str(e)}")


    # app logic


    def filter_sites(self, text):
        """Fuzzy search for matching site names (case-insensitive)."""
        self.site_search.clear()


        filtered_sites = [site for site in self.all_sites if text.lower() in site.lower()]

        sorted_sites = sorted(
            filtered_sites,
            key=lambda s: (not s.lower().startswith(text.lower()), s.lower())
        )

        self.site_search.addItems(sorted_sites if sorted_sites else self.all_sites)
        self.site_search.setEditText(text)  # Keeps user input in place


    def auto_select_top_result(self):
        """Auto-selects the top suggested site and adds it when Enter is pressed."""
        current_text = self.site_search.lineEdit().text().strip()

        if not self.site_search.count():
            return  

        best_match = self.site_search.itemText(0) if self.site_search.count() > 0 else current_text

        self.site_search.setCurrentText(best_match)  # Autofill selection
        self.add_selected_site()  


    def update_sign_checkbox(self):
        """Enable the Sign checkbox if the selected ES has a signature file embedded."""
        selected_es = self.es_combo.currentText().strip()
        sig_var = f"TEMPLATE_{selected_es.upper().replace('.', '_').replace('-', '_').replace(' ', '_')}_PNG"
        
        has_signature = hasattr(embedded_files, sig_var)
        self.sign_checkbox.setEnabled(has_signature)


    def show_error(self, message):
        """Displays an error message dialog."""
        msg = QMessageBox()
        msg.setIcon(QMessageBox.Critical)
        msg.setText("Error")
        msg.setInformativeText(message)
        msg.setWindowTitle("Error")
        msg.exec_()

    def add_selected_site(self):
        """Add a selected site with input fields and a remove button."""
        site_name = self.site_search.currentText().strip()
        if site_name and site_name not in self.selected_sites:
            row = df[df["Site Name"] == site_name]
            if row.empty:
                self.show_error(f"Site '{site_name}' not found in data.")
                return

            row = row.iloc[0].copy()

            # Check if 'Type' is NaN and handle it
            if pd.isna(row["Type"]):
                self.show_error(f"Site '{site_name}' has an undefined Type.")
                return

            # Row Layout (Grid-like Alignment)
            row_layout = QHBoxLayout()

            # Site Name Label (Expands with window)
            site_label = QLabel(site_name)
            site_label.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)  # Expands with window width
            row_layout.addWidget(site_label)

            # PPE1 Input (Fixed Width)
            ppe_input1 = QLineEdit()
            ppe_input1.setPlaceholderText("PPE1")
            ppe_input1.setFixedWidth(80)
            row_layout.addWidget(ppe_input1)

            # PPE2 Input (if required)
            ppe_input2 = None
            if row["Type"] in ["AC2gun", "DC2gun"]:
                ppe_input2 = QLineEdit()
                ppe_input2.setPlaceholderText("PPE2")
                ppe_input2.setFixedWidth(80)
                row_layout.addWidget(ppe_input2)

            # Earth Loop Input (Fixed Width)
            el_input = QLineEdit()
            el_input.setPlaceholderText("EL")
            el_input.setFixedWidth(80)
            el_input.setEnabled(False)
            row_layout.addWidget(el_input)

            # "Customer Owned" Checkbox (Fixed Width)
            customer_owned_checkbox = QCheckBox("Customer Owned")
            customer_owned_checkbox.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
            row_layout.addWidget(customer_owned_checkbox)

            # LEW Checkbox (Fixed Width)
            lew_checkbox = QCheckBox("LEW")
            lew_checkbox.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
            row_layout.addWidget(lew_checkbox)

            # Enable EL if LEW is checked
            lew_checkbox.stateChanged.connect(lambda state, el_input=el_input: el_input.setEnabled(state == Qt.Checked))

            remove_button = QPushButton("X")
            remove_button.setFixedSize(20, 20)
            remove_button.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
            remove_button.clicked.connect(lambda: self.remove_selected_site(site_name, row_layout))
            row_layout.addWidget(remove_button)

            # Store site data
            if ppe_input2:
                self.selected_sites[site_name] = (row, lew_checkbox, customer_owned_checkbox, ppe_input1, ppe_input2, el_input, remove_button)
            else:
                self.selected_sites[site_name] = (row, lew_checkbox, customer_owned_checkbox, ppe_input1, el_input, remove_button)

            # Add to layout
            self.selected_list_layout.addLayout(row_layout)

            # Remove site from dropdown
            index = self.site_search.findText(site_name)
            if index != -1:
                self.site_search.removeItem(index)


    def remove_selected_site(self, site_name, row_layout):
        """Removes a site from selection and re-adds it to the dropdown."""
        if site_name in self.selected_sites:
            for i in reversed(range(row_layout.count())):
                widget = row_layout.itemAt(i).widget()
                if widget:
                    widget.deleteLater()
            row_layout.deleteLater()

            del self.selected_sites[site_name]

            self.site_search.addItem(site_name)


    def select_output_folder(self):
        global output_folder
        folder = QFileDialog.getExistingDirectory(self, "Select Output Folder")
        if folder:
            output_folder = folder

    def log_pm_data(self, pm_date, site_name, address, model, ppe1, ppe2, selected_es, next_pm_date, output_pdf, form_d_pdf=None, el=None):
        """Logs the PM data to PM_log.xlsx."""
        log_file = "PM_log.xlsx"
        log_data = {
            "PM Date": pm_date,
            "Site Name": site_name,
            "Address": address,
            "Model": model,
            "PPE1": ppe1,
            "PPE2": ppe2,
            "ES Name": selected_es,
            "Next PM": next_pm_date,
            "Annex A": output_pdf,
            "Form D": form_d_pdf,
            "Earth Loop": el
        }

        # load/create logbook excel
        if os.path.exists(log_file):
            wb_log = openpyxl.load_workbook(log_file)
            ws_log = wb_log.active
        else:
            wb_log = openpyxl.Workbook()
            ws_log = wb_log.active
            # init new log file
            headers = ["PM Date", "Site Name", "Address", "Model", "PPE1", "PPE2", "ES Name", "Next PM", "Annex A", "Form D", "Earth Loop"]
            ws_log.append(headers)

        ws_log.append([log_data["PM Date"], log_data["Site Name"], log_data["Address"], log_data["Model"],
                    log_data["PPE1"], log_data["PPE2"], log_data["ES Name"], log_data["Next PM"], log_data["Annex A"], log_data["Form D"], log_data["Earth Loop"]])

        wb_log.save(log_file)


    def generate_pdfs(self):
        selected_es = self.es_combo.currentText()
        pm_date = self.pm_date_edit.date().toString("dd/MM/yyyy")
        next_pm_date = (datetime.strptime(pm_date, "%d/%m/%Y") + relativedelta(months=6)).strftime("%d/%m/%Y")
        es_title = es_titles.get(selected_es, "")

        wb = openpyxl.load_workbook(excel_file)
        ws = wb["Data"]

        sig_var = f"TEMPLATE_{selected_es.upper().replace('.', '_').replace('-', '_').replace(' ', '_')}_PNG"
        sig_data_b64 = getattr(embedded_files, sig_var, None)
        sig_data = base64.b64decode(sig_data_b64) if sig_data_b64 else None
        has_signature = sig_data is not None

        self.sign_checkbox.setEnabled(has_signature)
        sign_docs = self.sign_checkbox.isChecked() and has_signature

        total_sites = len(self.selected_sites)
        self.progress_bar.setMaximum(total_sites)
        self.progress_bar.setValue(0)
        self.log_text_edit.clear()

        for i, (site_name, values) in enumerate(self.selected_sites.items(), start=1):
            try:
                row, lew_checkbox, customer_owned_checkbox, ppe_input1, *optional_inputs = values
                charger_type = row["Type"]

                if charger_type not in pdf_templates:
                    self.show_error(f"Missing PDF template for {charger_type}.")
                    self.log_text_edit.append(f"Error: Missing PDF template for {charger_type}.")
                    continue
                
                model_name = row["Model"]
                if "Marvel 72" in model_name:
                    if "Single Gun" in model_name:
                        pdf_template = pdf_templates["AC1gunMV72"]()  # for MV72 with 1 removed gun
                    else:
                        pdf_template = pdf_templates["AC2gunMV72"]()  # Use the AC2gunMV72 template
                else:
                    pdf_template = pdf_templates[charger_type]()  # Use the default template for the charger type

                
                if not pdf_template:
                    self.show_error(f"PDF template not found: {charger_type}")
                    self.log_text_edit.append(f"Error: PDF template not found: {charger_type}")
                    continue


                safe_site_name = re.sub(r'[<>:"/\\|?*]', '_', site_name)
                output_pdf = os.path.join(output_folder, f"Form A - {safe_site_name}.pdf")

                # ppe ranges from ROM
                df_models = pd.read_excel(excel_file, sheet_name="Models")

                # extract models from ROM
                
                ppe_row = self.df_models[self.df_models["Model"] == model_name]

                if not ppe_row.empty:
                    ppe_low = int(ppe_row["pppe_low"].values[0]) if pd.notna(ppe_row["pppe_low"].values[0]) else 215
                    ppe_high = int(ppe_row["pppe_high"].values[0]) if pd.notna(ppe_row["pppe_high"].values[0]) else 220
                else:
                    ppe_low, ppe_high = 215, 220  # Default range

                ppe_range = (ppe_low, ppe_high)

                # assign PPE values
                ppe1 = ppe_input1.text().strip() or str(random.randint(*ppe_range))
                ppe2 = ""
                if charger_type in ["AC2gun", "DC2gun"]:
                    # Only assign ppe2 if the charger type is AC2gun or DC2gun
                    ppe2 = optional_inputs[0].text().strip() if len(optional_inputs) > 1 else ""
                    if not ppe2:
                        ppe2 = str(random.randint(*ppe_range))

                ppe_display = f"{ppe1}, {ppe2}" if ppe2 else ppe1

                if customer_owned_checkbox.isChecked():
                    rrp = ""
                    rrp_date = ""
                    rrp_sig = None
                    rrp_company = ""  # Set to blank if Customer Owned is checked
                else:
                    rrp = selected_es
                    rrp_date = pm_date
                    rrp_sig = sig_data if sign_docs and sig_data else None
                    rrp_company = "CHARGE+ PTE LTD"  # Set to 'CHARGE+ PTE LTD' otherwise

                snqr = f"S/N {row['Serial Number']}"
                if charger_type in ["AC2gun", "DC2gun"]:
                    qr1 = row["QR1"]
                    qr2 = row["QR2"]
                    if pd.notna(qr1) and pd.notna(qr2):
                        snqr += f" (QR: {int(qr1)},{int(qr2)})"
                    elif pd.notna(qr1):
                        snqr += f" (QR: {int(qr1)})"
                else:
                    qr1 = row["QR1"]
                    if pd.notna(qr1):
                        snqr += f" (QR: {int(qr1)})"

                approval_id = row["Approval ID"] if pd.notna(row["Approval ID"]) else "N/A"

                data = {
                    "[sitename]": site_name,
                    "[address]": row["Address"],
                    "[model]": row["Model"],
                    "[snqr]": snqr,
                    "[approvalid]": approval_id,
                    "[pmdate]": pm_date,
                    "[nextpmdate]": next_pm_date,
                    "[ppe]": ppe_display,
                    "[esname]": selected_es,
                    "[estitle]": es_title,
                    "[rrp]": rrp,
                    "[rrpdate]": rrp_date,
                    "[sig]": "",  # Blanked out
                    "[rrpsig]": "",
                    "[rrpcompany]": rrp_company
                }

                doc = fitz.open(stream=pdf_template, filetype="pdf")


                #Locate [sig] and [rrpsig] positions BEFORE blanking them out
                sig_positions = {}
                rrpsig_positions = {}


                for page in doc:
                    sig_instances = page.search_for("[sig]")
                    rrpsig_instances = page.search_for("[rrpsig]")

                    if sig_instances:
                        sig_positions[page.number] = sig_instances[0]  # Store first occurrence
                    if rrpsig_instances:
                        rrpsig_positions[page.number] = rrpsig_instances[0]


                for page in doc:
                    for key, value in data.items():
                        if pd.notna(value):
                            text_instances = page.search_for(key)
                            for inst in text_instances:
                                x, y, x1, y1 = inst
                                page.draw_rect([x, y, x1, y1], color=(1, 1, 1), fill=(1, 1, 1))  
                                page.insert_text((x, y + 10), str(value), fontsize=10, color=(0, 0, 0))

                if sign_docs:
                    for page_number, inst in sig_positions.items():
                        page = doc[page_number]
                        x, y, x1, y1 = inst

                        sig_width, sig_height = 60, 25 
                        x_offset, y_offset = -20, 22  
                        
                        sig_rect = fitz.Rect(x + x_offset, y - sig_height + y_offset, x + sig_width + x_offset, y + y_offset)
                        if has_signature:
                            page.insert_image(sig_rect, stream=sig_data)

                    for page_number, inst in rrpsig_positions.items():
                        page = doc[page_number]
                        x, y, x1, y1 = inst

                        rrpsig_width, rrpsig_height = 60, 25
                        rrpsig_x_offset, rrpsig_y_offset = -20, 22  # Shift **left and down**

                        rrpsig_rect = fitz.Rect(
                            x + rrpsig_x_offset,
                            y - rrpsig_height + rrpsig_y_offset,
                            x + rrpsig_width + rrpsig_x_offset,
                            y + rrpsig_y_offset
                        )

                        if rrp_sig:  # make sure rrp_sig holds the in-memory signature (bytes)
                            page.insert_image(rrpsig_rect, stream=rrp_sig)

                doc.save(output_pdf)

                # Handle LEW Form D if checkbox is checked
                form_d_pdf = None
                # el_input = None
                if lew_checkbox.isChecked():
                    form_d_bytes = pdf_templates["FormD"]()

                    if form_d_bytes is None:
                        self.show_error(f"Embedded template not found for Form D.")
                        self.log_text_edit.append(f"Error: Embedded template not found for Form D.")
                        continue

                    form_d_pdf = os.path.join(output_folder, f"Form D - {safe_site_name}.pdf")
                    if isinstance(row["Installed"], str):
                        installdate = datetime.strptime(row["Installed"], "%d/%m/%Y").strftime("%d/%m/%Y")
                    else:
                        installdate = row["Installed"].strftime("%d/%m/%Y")
                    es_input = optional_inputs[0].text().strip() if len(optional_inputs) > 1 else ""
                    # Find EL input directly from selected_sites tuple
                    el_input_widget = None
                    if site_name in self.selected_sites:
                        # Extract EL from tuple — whether it’s a 6-tuple or 7-tuple
                        inputs = self.selected_sites[site_name]
                        # Check each element for QLineEdit with placeholder "EL"
                        for widget in inputs:
                            if isinstance(widget, QLineEdit) and widget.placeholderText() == "EL":
                                el_input_widget = widget
                                break

                    el_input = el_input_widget.text().strip() if el_input_widget else ""
                    if not el_input:
                        el_input = f"{random.uniform(0.15, 0.4):.2f}"



                    if customer_owned_checkbox.isChecked():
                        rrp = ""
                        rrp_date = ""
                        rrp_sig = None
                    else:
                        rrp = selected_es
                        rrp_date = pm_date
                        rrp_sig = sig_data if sign_docs and sig_data else None


                    # PDF Data replacement for Form D (also applies RRP logic)
                    data_d = {
                        "[sitename]": site_name,
                        "[address]": row["Address"],
                        "[model]": row["Model"],
                        "[snqr]": snqr,
                        "[approvalid]": approval_id,
                        "[pmdate]": pm_date,
                        "[nextpmdate]": next_pm_date,
                        "[installdate]": installdate,
                        "[es]": es_input,
                        "[el]": el_input,
                        "[esname]": selected_es,
                        "[estitle]": es_title,
                        "[rrp]": rrp,         
                        "[rrpdate]": rrp_date, 
                        "[sig]": "",  
                        "[rrpsig]": "",
                        "[rrpcompany]": rrp_company  
                    }

                    # Modify PDF for Form D
                    doc_d = fitz.open(stream=form_d_bytes, filetype="pdf")
                    for page in doc_d:
                        for key, value in data_d.items():
                            if pd.notna(value):
                                text_instances = page.search_for(key)
                                for inst in text_instances:
                                    x, y, x1, y1 = inst
                                    page.draw_rect([x, y, x1, y1], color=(1, 1, 1), fill=(1, 1, 1))
                                    page.insert_text((x, y + 10), str(value), fontsize=10, color=(0, 0, 0))


                    sig_positions = {}
                    rrpsig_positions = {}

                    for page in doc_d:
                        sig_instances = page.search_for("[sig]")
                        rrpsig_instances = page.search_for("[rrpsig]")

                        if sig_instances:
                            sig_positions[page.number] = sig_instances[0]  # Store first occurrence
                        if rrpsig_instances:
                            rrpsig_positions[page.number] = rrpsig_instances[0]

                    if sign_docs:
                        for page_number, inst in sig_positions.items():
                            page = doc_d[page_number]
                            x, y, x1, y1 = inst

                            sig_width, sig_height = 60, 25  
                            x_offset, y_offset = -20, 22  
                            
                            sig_rect = fitz.Rect(x + x_offset, y - sig_height + y_offset, x + sig_width + x_offset, y + y_offset)
                            page.insert_image(sig_rect, stream=sig_data)


                        for page_number, inst in rrpsig_positions.items():
                            page = doc_d[page_number]
                            x, y, x1, y1 = inst

                            rrpsig_width, rrpsig_height = 60, 25
                            rrpsig_x_offset, rrpsig_y_offset = -20, 22  # Shift **left and down**

                            rrpsig_rect = fitz.Rect(
                                x + rrpsig_x_offset,
                                y - rrpsig_height + rrpsig_y_offset,
                                x + rrpsig_width + rrpsig_x_offset,
                                y + rrpsig_y_offset
                            )

                            if rrp_sig:  # make sure rrp_sig holds the in-memory signature (bytes)
                                page.insert_image(rrpsig_rect, stream=rrp_sig)
                    doc_d.save(form_d_pdf)


                self.log_pm_data(pm_date, site_name, row["Address"], row["Model"], ppe1, ppe2, selected_es, next_pm_date, output_pdf, None, None)

                self.progress_bar.setValue(i)
                self.log_text_edit.append(f"Generated PDF for {site_name}")

            except Exception as e:
                self.show_error(f"Error generating '{site_name}': {str(e)}")
                self.log_text_edit.append(f"Error generating '{site_name}': {str(e)}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = PDFGeneratorApp()
    window.show()
    sys.exit(app.exec_())