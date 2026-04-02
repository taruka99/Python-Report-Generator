#!/usr/bin/env python3
"""
PyQt-based Service & Maintenance Report Generator

- Two HTML inputs
- Word .docx template with {{ placeholders }}
- Manual inputs for customer & contacts
- Generates a completed Word report via docxtpl

Requires:
    pip install PyQt5 docxtpl beautifulsoup4 lxml
"""

import sys
from pathlib import Path
from datetime import datetime

from bs4 import BeautifulSoup
from docxtpl import DocxTemplate

from PyQt5.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QLabel,
    QLineEdit,
    QPushButton,
    QFileDialog,
    QGridLayout,
    QVBoxLayout,
    QHBoxLayout,
    QMessageBox,
    QGroupBox,
)


# ------------------ HTML Parsing (stubs to customise) ------------------ #

def load_html(path: Path) -> BeautifulSoup:
    text = path.read_text(encoding="utf-8", errors="ignore")
    return BeautifulSoup(text, "lxml")


def parse_device_info_report(html_path: Path) -> dict:
    """
    Parse HTML with PME / licensing information.

    TODO: customise this to match your real report.
    For now: looks for lines mentioning 'Power Monitoring Expert' and 'Version'.
    """
    soup = load_html(html_path)
    text = soup.get_text("\n", strip=True)

    pme_version = "Unknown"
    cumulative_update = ""
    pme_licensed_module_list = ""
    pme_licensed_module = ""
    pme_entry = ""
    pme_mid = ""
    pme_high = ""
    unlimited_client = ""
    pme_device_comment = ""

    for line in text.splitlines():
        lower = line.lower()
        if "power monitoring expert" in lower and "version" in lower:
            pme_version = line.strip()
        if "cumulative update" in lower:
            cumulative_update = line.strip()

    return {
        "PME_Software_Version": pme_version,
        "Cumulative_Update": cumulative_update,
        "PME_Licensed_Module_list": pme_licensed_module_list,
        "PME_Licensed_Module": pme_licensed_module,
        "PME_EntryRange_Device_Licenses": pme_entry,
        "PME_MidRange_Device_Licenses": pme_mid,
        "PME_HighRange_Device_Licenses": pme_high,
        "Unlimited_Client_Access": unlimited_client,
        "PME_Device_Licenses_Comment": pme_device_comment,
    }


def parse_system_health_report(html_path: Path) -> dict:
    """
    Parse HTML with OS / disk / DB / backup / cyber info.

    TODO: customise this to match your real report.
    Currently just grabs some obvious-looking lines as examples.
    """
    soup = load_html(html_path)
    text = soup.get_text("\n", strip=True)

    operating_system = ""
    server_hardware = ""
    server_hardware_comment = ""
    cybersecurity_solution = ""
    backup_solution = ""

    c_drive = ""
    d_drive = ""
    e_drive = ""
    f_drive = ""
    z_drive = ""
    disk_comment = ""

    sql_database = ""
    ion_data_size = ""
    ion_network_size = ""
    ion_system_log_size = ""
    app_modules = ""
    db_size_comment = ""

    for line in text.splitlines():
        lower = line.lower()

        if ("microsoft windows" in lower or "server 201" in lower) and not operating_system:
            operating_system = line.strip()

        if ("intel(" in lower or "xeon" in lower) and not server_hardware:
            server_hardware = line.strip()

        if "cyber" in lower:
            cybersecurity_solution = line.strip()

        if "backup" in lower and "solution" in lower:
            backup_solution = line.strip()

        if "c:" in line and ("total" in lower or "available" in lower):
            c_drive = line.strip()
        if "d:" in line and ("total" in lower or "available" in lower):
            d_drive = line.strip()
        if "e:" in line and ("total" in lower or "available" in lower):
            e_drive = line.strip()
        if "f:" in line and ("total" in lower or "available" in lower):
            f_drive = line.strip()
        if "z:" in line and ("total" in lower or "available" in lower):
            z_drive = line.strip()

        if "database" in lower and "sql" in lower:
            sql_database = line.strip()
        if "ion_data" in lower or "ion data" in lower:
            ion_data_size = line.strip()
        if "ion_network" in lower or "ion network" in lower:
            ion_network_size = line.strip()
        if "ion_system_log" in lower or "ion system log" in lower:
            ion_system_log_size = line.strip()

    return {
        "Operating_System": operating_system,
        "Server_Hardware": server_hardware,
        "Server_Hardware_Comment": server_hardware_comment,
        "Cybersecuirty_Solution": cybersecurity_solution,  # match template's spelling
        "Backup_Solution": backup_solution,

        "C_Drive": c_drive,
        "D_Drive": d_drive,
        "E_Drive": e_drive,
        "F_Drive": f_drive,
        "Z_Drive": z_drive,
        "Hard_Disk_Comment": disk_comment,

        "SQL_Server_Database_": sql_database,
        "ION_Data_Size": ion_data_size,
        "ION_Network_Size": ion_network_size,
        "ION_System_Log_Size": ion_system_log_size,
        "Application_Modules": app_modules,
        "Database_Size_Comment": db_size_comment,
    }


# ------------------ Report Generation ------------------ #

def generate_report_from_values(values: dict) -> str:
    """
    Build context dict for docxtpl from form values and generate .docx.
    Returns the output path (string).
    """
    template_path = Path(values["template_path"])
    out_path = Path(values["output_path"])

    device_html = Path(values["device_html"])
    system_html = Path(values["system_html"])

    parsed_device = parse_device_info_report(device_html) if device_html.exists() else {}
    parsed_system = parse_system_health_report(system_html) if system_html.exists() else {}

    context = {}

    # Core info (field names match your Word template placeholders)
    context["CUSTOMER"] = values["customer"]
    context["SYSTEM"] = values["system"]
    context["SUBJECT"] = values["subject"]
    context["Date"] = values["date"]
    context["Site_Address"] = values["site_address"]

    # Contacts
    context["Primary_Site_Contact"] = values["primary_contact"]
    context["OC_Email"] = values["oc_email"]
    context["OC_Phone"] = values["oc_phone"]

    context["Primary_Billing_Contact"] = values["billing_contact"]
    context["Billing_Email"] = values["billing_email"]
    context["Billing_Phone"] = values["billing_phone"]

    context["IT__Technical_Contact"] = values["it_contact"]
    context["IT_Email"] = values["it_email"]
    context["IT_Phone"] = values["it_phone"]

    # Merge parsed technical data
    context.update(parsed_device)
    context.update(parsed_system)

    # Now render Word template
    doc = DocxTemplate(str(template_path))
    doc.render(context)
    doc.save(str(out_path))

    return str(out_path)


# ------------------ PyQt Main Window ------------------ #

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Service & Maintenance Report Generator (PyQt)")
        self._build_ui()

    # -- UI construction -- #

    def _build_ui(self):
        central = QWidget()
        main_layout = QVBoxLayout()
        central.setLayout(main_layout)
        self.setCentralWidget(central)

        # Files group
        files_group = QGroupBox("Files")
        files_layout = QGridLayout()
        files_group.setLayout(files_layout)

        self.device_html_edit = QLineEdit()
        self.system_html_edit = QLineEdit()
        self.template_edit = QLineEdit()
        self.output_edit = QLineEdit()

        device_btn = QPushButton("Browse…")
        system_btn = QPushButton("Browse…")
        template_btn = QPushButton("Browse…")
        output_btn = QPushButton("Save As…")

        device_btn.clicked.connect(self.browse_device_html)
        system_btn.clicked.connect(self.browse_system_html)
        template_btn.clicked.connect(self.browse_template)
        output_btn.clicked.connect(self.browse_output)

        files_layout.addWidget(QLabel("Device / PME Info HTML:"), 0, 0)
        files_layout.addWidget(self.device_html_edit, 0, 1)
        files_layout.addWidget(device_btn, 0, 2)

        files_layout.addWidget(QLabel("System / Health HTML:"), 1, 0)
        files_layout.addWidget(self.system_html_edit, 1, 1)
        files_layout.addWidget(system_btn, 1, 2)

        files_layout.addWidget(QLabel("Word Template (.docx):"), 2, 0)
        files_layout.addWidget(self.template_edit, 2, 1)
        files_layout.addWidget(template_btn, 2, 2)

        files_layout.addWidget(QLabel("Output Report (.docx):"), 3, 0)
        files_layout.addWidget(self.output_edit, 3, 1)
        files_layout.addWidget(output_btn, 3, 2)

        # Customer group
        customer_group = QGroupBox("Customer & Report Details")
        customer_layout = QGridLayout()
        customer_group.setLayout(customer_layout)

        self.customer_edit = QLineEdit()
        self.system_edit = QLineEdit()
        self.subject_edit = QLineEdit()
        self.site_address_edit = QLineEdit()
        self.date_edit = QLineEdit(datetime.today().strftime("%d/%m/%Y"))

        customer_layout.addWidget(QLabel("Customer:"), 0, 0)
        customer_layout.addWidget(self.customer_edit, 0, 1)

        customer_layout.addWidget(QLabel("System:"), 1, 0)
        customer_layout.addWidget(self.system_edit, 1, 1)

        customer_layout.addWidget(QLabel("Subject:"), 2, 0)
        customer_layout.addWidget(self.subject_edit, 2, 1)

        customer_layout.addWidget(QLabel("Site Address:"), 3, 0)
        customer_layout.addWidget(self.site_address_edit, 3, 1)

        customer_layout.addWidget(QLabel("Date:"), 4, 0)
        customer_layout.addWidget(self.date_edit, 4, 1)

        # Contacts group
        contacts_group = QGroupBox("Contacts")
        contacts_layout = QGridLayout()
        contacts_group.setLayout(contacts_layout)

        self.primary_contact_edit = QLineEdit()
        self.oc_email_edit = QLineEdit()
        self.oc_phone_edit = QLineEdit()

        self.billing_contact_edit = QLineEdit()
        self.billing_email_edit = QLineEdit()
        self.billing_phone_edit = QLineEdit()

        self.it_contact_edit = QLineEdit()
        self.it_email_edit = QLineEdit()
        self.it_phone_edit = QLineEdit()

        row = 0
        contacts_layout.addWidget(QLabel("Primary Site Contact:"), row, 0)
        contacts_layout.addWidget(self.primary_contact_edit, row, 1); row += 1

        contacts_layout.addWidget(QLabel("OC Email:"), row, 0)
        contacts_layout.addWidget(self.oc_email_edit, row, 1); row += 1

        contacts_layout.addWidget(QLabel("OC Phone:"), row, 0)
        contacts_layout.addWidget(self.oc_phone_edit, row, 1); row += 1

        row += 1  # blank row

        contacts_layout.addWidget(QLabel("Billing Contact:"), row, 0)
        contacts_layout.addWidget(self.billing_contact_edit, row, 1); row += 1

        contacts_layout.addWidget(QLabel("Billing Email:"), row, 0)
        contacts_layout.addWidget(self.billing_email_edit, row, 1); row += 1

        contacts_layout.addWidget(QLabel("Billing Phone:"), row, 0)
        contacts_layout.addWidget(self.billing_phone_edit, row, 1); row += 1

        row += 1  # blank row

        contacts_layout.addWidget(QLabel("IT Contact:"), row, 0)
        contacts_layout.addWidget(self.it_contact_edit, row, 1); row += 1

        contacts_layout.addWidget(QLabel("IT Email:"), row, 0)
        contacts_layout.addWidget(self.it_email_edit, row, 1); row += 1

        contacts_layout.addWidget(QLabel("IT Phone:"), row, 0)
        contacts_layout.addWidget(self.it_phone_edit, row, 1); row += 1

        # Buttons
        buttons_layout = QHBoxLayout()
        self.generate_btn = QPushButton("Generate Report")
        self.close_btn = QPushButton("Close")

        self.generate_btn.clicked.connect(self.on_generate)
        self.close_btn.clicked.connect(self.close)

        buttons_layout.addStretch(1)
        buttons_layout.addWidget(self.generate_btn)
        buttons_layout.addWidget(self.close_btn)

        # Assemble main layout
        main_layout.addWidget(files_group)
        main_layout.addWidget(customer_group)
        main_layout.addWidget(contacts_group)
        main_layout.addLayout(buttons_layout)

    # -- File browsers -- #

    def browse_device_html(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select Device / PME HTML", "", "HTML Files (*.html *.htm);;All Files (*)")
        if path:
            self.device_html_edit.setText(path)

    def browse_system_html(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select System / Health HTML", "", "HTML Files (*.html *.htm);;All Files (*)")
        if path:
            self.system_html_edit.setText(path)

    def browse_template(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select Word Template", "", "Word Documents (*.docx);;All Files (*)")
        if path:
            self.template_edit.setText(path)

    def browse_output(self):
        path, _ = QFileDialog.getSaveFileName(self, "Select Output Report", "", "Word Documents (*.docx);;All Files (*)")
        if path:
            if not path.lower().endswith(".docx"):
                path += ".docx"
            self.output_edit.setText(path)

    # -- Generate report -- #

    def on_generate(self):
        try:
            values = self.collect_values()
        except ValueError as e:
            QMessageBox.warning(self, "Missing data", str(e))
            return

        try:
            out_path = generate_report_from_values(values)
        except Exception as e:
            QMessageBox.critical(self, "Error generating report", str(e))
            return

        QMessageBox.information(self, "Success", f"Report generated:\n{out_path}")

    def collect_values(self) -> dict:
        """
        Get values from the UI and do basic validation.
        Raises ValueError if something critical is missing.
        """
        device_html = self.device_html_edit.text().strip()
        system_html = self.system_html_edit.text().strip()
        template_path = self.template_edit.text().strip()
        output_path = self.output_edit.text().strip()

        if not template_path:
            raise ValueError("Please select a Word template.")
        if not output_path:
            raise ValueError("Please select an output report filename.")

        vals = {
            "device_html": device_html,
            "system_html": system_html,
            "template_path": template_path,
            "output_path": output_path,

            "customer": self.customer_edit.text().strip(),
            "system": self.system_edit.text().strip(),
            "subject": self.subject_edit.text().strip(),
            "site_address": self.site_address_edit.text().strip(),
            "date": self.date_edit.text().strip(),

            "primary_contact": self.primary_contact_edit.text().strip(),
            "oc_email": self.oc_email_edit.text().strip(),
            "oc_phone": self.oc_phone_edit.text().strip(),

            "billing_contact": self.billing_contact_edit.text().strip(),
            "billing_email": self.billing_email_edit.text().strip(),
            "billing_phone": self.billing_phone_edit.text().strip(),

            "it_contact": self.it_contact_edit.text().strip(),
            "it_email": self.it_email_edit.text().strip(),
            "it_phone": self.it_phone_edit.text().strip(),
        }

        return vals


# ------------------ Entry point ------------------ #

def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.resize(800, 600)
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
