from PyQt6.QtWidgets import (
    QApplication, QWidget, QLabel, QLineEdit, QTextEdit, QPushButton, QVBoxLayout, QHBoxLayout, QGridLayout, QMessageBox
)
from PyQt6.QtGui import QFont, QColor
from PyQt6.QtCore import Qt, QThread, pyqtSignal
import subprocess
import os
import json
import sys
import io
import runpy
from PyQt6.QtWidgets import (
    QApplication, QWidget, QLabel, QLineEdit, QTextEdit, QPushButton, QVBoxLayout, QHBoxLayout, QGridLayout, QMessageBox, QDialog, QFormLayout, QCheckBox
)

# ...existing code...
import os
import json
# ...existing code...
from datetime import datetime
# Config editor dialog
class ConfigDialog(QDialog):
    def __init__(self, config_path, parent=None):
        super().__init__(parent)
        self.config_path = config_path
        self.setWindowTitle("Edit Config")
        self.setMinimumWidth(420)

        self.cfg = self._load_cfg()

        form = QFormLayout(self)

        # API creds
        self.ed_username = QLineEdit(self.cfg.get("username", ""))
        self.ed_password = QLineEdit(self.cfg.get("password", ""))
        self.ed_password.setEchoMode(QLineEdit.EchoMode.Password)
        chk_api = QCheckBox("Show")
        chk_api.toggled.connect(lambda on: self.ed_password.setEchoMode(QLineEdit.EchoMode.Normal if on else QLineEdit.EchoMode.Password))
        api_pw_row = QHBoxLayout()
        api_pw_row.addWidget(self.ed_password)
        api_pw_row.addWidget(chk_api)

        # UI (Selenium) creds
        self.ed_username_s = QLineEdit(self.cfg.get("username_selenium", ""))
        self.ed_password_s = QLineEdit(self.cfg.get("password_selenium", ""))
        self.ed_password_s.setEchoMode(QLineEdit.EchoMode.Password)
        chk_ui = QCheckBox("Show")
        chk_ui.toggled.connect(lambda on: self.ed_password_s.setEchoMode(QLineEdit.EchoMode.Normal if on else QLineEdit.EchoMode.Password))
        ui_pw_row = QHBoxLayout()
        ui_pw_row.addWidget(self.ed_password_s)
        ui_pw_row.addWidget(chk_ui)

        # Optional fields
        self.ed_project = QLineEdit(str(self.cfg.get("project_id", "")))
        self.ed_corr_resp = QLineEdit(str(self.cfg.get("rfiresponsecorrtype", "")))
        self.ed_corr_subm = QLineEdit(str(self.cfg.get("rfi_submission_corrtype", "")))
        self.ed_corr_cmtf = QLineEdit(str(self.cfg.get("commenteddoc_corrtype", "")))

        self.ed_folderpath_resp = QLineEdit(str(self.cfg.get("rfiresponsefolderpath", "")))
        self.ed_folderpath_submssn = QLineEdit(str(self.cfg.get("rfisubmissionfolderpath", "")))
        self.ed_for_selenium_org_name = QLineEdit(str(self.cfg.get("for_selenium_organizationname", "")))
        self.ed_mail_url = QLineEdit(str(self.cfg.get("mail_url", "")))
        self.ed_input_org_id = QLineEdit(str(self.cfg.get("inputorganizationid", "")))





        form.addRow(QLabel("API Username:"), self.ed_username)
        form.addRow(QLabel("API Password:"), api_pw_row)
        form.addRow(QLabel("UI Username:"), self.ed_username_s)
        form.addRow(QLabel("UI Password:"), ui_pw_row)
        form.addRow(QLabel("Project ID:"), self.ed_project)
        form.addRow(QLabel("RFI Response CorrType:"), self.ed_corr_resp)
        form.addRow(QLabel("RFI Submission CorrType:"), self.ed_corr_subm)
        form.addRow(QLabel("Commented Forward CorrType:"), self.ed_corr_cmtf)
        form.addRow(QLabel("Responsefolderpath:"), self.ed_folderpath_resp)
        form.addRow(QLabel("Submissionfolderpath"), self.ed_folderpath_submssn)
        form.addRow(QLabel("Selenium Organization Name:"), self.ed_for_selenium_org_name)
        form.addRow(QLabel("Mail URL:"), self.ed_mail_url)
        form.addRow(QLabel("Input consultant_Organization ID:"), self.ed_input_org_id)

        btns = QHBoxLayout()
        btn_save = QPushButton("Save")
        btn_cancel = QPushButton("Cancel")
        btn_save.clicked.connect(self._on_save)
        btn_cancel.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(btn_save)
        btns.addWidget(btn_cancel)
        form.addRow(btns)

    def _load_cfg(self):
        try:
            with open(self.config_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except FileNotFoundError:
            return {}
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to load config:\n{e}")
            return {}

    def _on_save(self):
        try:
            self.cfg["username"] = self.ed_username.text().strip()
            self.cfg["password"] = self.ed_password.text()
            self.cfg["username_selenium"] = self.ed_username_s.text().strip()
            self.cfg["password_selenium"] = self.ed_password_s.text()
            if self.ed_project.text().strip():
                self.cfg["project_id"] = self.ed_project.text().strip()
            if self.ed_corr_resp.text().strip():
                self.cfg["rfiresponsecorrtype"] = self.ed_corr_resp.text().strip()
            if self.ed_corr_subm.text().strip():
                self.cfg["rfi_submission_corrtype"] = self.ed_corr_subm.text().strip()
            if self.ed_corr_cmtf.text().strip():
                self.cfg["commenteddoc_corrtype"] = self.ed_corr_cmtf.text().strip()

            if self.ed_folderpath_resp.text().strip():
               self.cfg["rfiresponsefolderpath"] = self.ed_folderpath_resp.text().strip()
            
            if self.ed_folderpath_submssn.text().strip():
               self.cfg["rfisubmissionfolderpath"] = self.ed_folderpath_submssn.text().strip()
            if self.ed_for_selenium_org_name.text().strip():
               self.cfg["for_selenium_organizationname"] = self.ed_for_selenium_org_name.text().strip()
            if self.ed_mail_url.text().strip():
               self.cfg["mail_url"] = self.ed_mail_url.text().strip()
            if self.ed_input_org_id.text().strip():
               self.cfg["inputorganizationid"] = self.ed_input_org_id.text().strip()

            if not self.cfg.get("password") or not self.cfg.get("password_selenium"):
                QMessageBox.warning(self, "Validation", "Passwords cannot be empty.")
                return

            with open(self.config_path, "w", encoding="utf-8") as f:
                json.dump(self.cfg, f, indent=2)
            self.accept()
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to save config:\n{e}")

# ...existing code...


# ...existing code...
# Worker thread for running scripts and capturing output
class ScriptRunner(QThread):
    output_signal = pyqtSignal(str)
    finished_signal = pyqtSignal(str)
    error_signal = pyqtSignal(str)

    def __init__(self, script_name, date, working_dir=None):
        super().__init__()
        self.script_name = script_name
        self.date = date
        self.working_dir = working_dir if working_dir else os.getcwd()

    def run(self):
        """Run a Python script within this process so the bundled exe doesn't require system Python.

        We execute the target script via runpy.run_path after temporarily redirecting
        sys.stdout/stderr to a stream that emits lines to the GUI. We also set
        sys.argv so scripts that read command-line args continue to work.
        """
        class QtStream(io.TextIOBase):
            def __init__(self, emitter):
                self.emitter = emitter
                self._buffer = ""

            def write(self, s):
                # Accumulate and emit on newlines to preserve line semantics
                try:
                    text = str(s)
                except Exception:
                    text = s
                self._buffer += text
                while "\n" in self._buffer:
                    line, self._buffer = self._buffer.split("\n", 1)
                    self.emitter.emit(line + "\n")
                return len(text)

            def flush(self):
                if self._buffer:
                    self.emitter.emit(self._buffer)
                    self._buffer = ""

        try:
            # Resolve script path (works both in dev and frozen modes)
            if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
                script_path = os.path.join(self.working_dir, self.script_name)
            else:
                # If a relative name like "rfi_response.py" is given, look relative to CWD
                script_path = os.path.abspath(self.script_name)

            if not os.path.exists(script_path):
                # Also try alongside this launcher script
                alt = os.path.join(os.path.dirname(os.path.abspath(__file__)), self.script_name)
                if os.path.exists(alt):
                    script_path = alt

            # Prepare environment
            old_cwd = os.getcwd()
            os.chdir(self.working_dir)

            # Redirect stdout/stderr so prints from the script appear in the GUI
            qt_stream = QtStream(self.output_signal)
            old_stdout, old_stderr = sys.stdout, sys.stderr
            sys.stdout, sys.stderr = qt_stream, qt_stream

            # Provide argv to the script
            old_argv = sys.argv
            sys.argv = [script_path]
            if self.date:
                sys.argv.append(self.date)

            try:
                runpy.run_path(script_path, run_name="__main__")
                self.finished_signal.emit(f"\n{os.path.basename(self.script_name)} finished.\n")
            finally:
                # Restore IO and state
                sys.stdout.flush()
                sys.stderr.flush()
                sys.stdout, sys.stderr = old_stdout, old_stderr
                sys.argv = old_argv
                os.chdir(old_cwd)

        except Exception as e:
            self.error_signal.emit(f"Error: {str(e)}\n")


# ...existing code...
class RFIDesktopApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("RFI Desktop App")
        self.setFixedSize(500, 540)
        self.setStyleSheet("background-color: #f8f9fa;")

        # Fonts and colors
        STANDARD_FONT = QFont("Arial", 12)
        TITLE_FONT = QFont("Arial", 18, QFont.Weight.Bold)
        BUTTON_FONT = QFont("Arial", 12, QFont.Weight.Bold)
        BG_COLOR = "#f8f9fa"
        PRIMARY_COLOR = "#1976d2"
        SECONDARY_COLOR = "#388e3c"
        EXIT_COLOR = "#d32f2f"
        FOOTER_COLOR = "#848F20"

        # Path to config file next to this script
        self.config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config_rfi.json")

        # Title
        title_label = QLabel("STARGATE RFI DOWNLOAD SUPPORT")
        title_label.setFont(TITLE_FONT)
        title_label.setStyleSheet(f"color: {PRIMARY_COLOR}; background: {BG_COLOR};")

        # Date input
        date_label = QLabel("Enter Date (dd-mm-yyyy):")
        date_label.setFont(STANDARD_FONT)
        date_label.setStyleSheet(f"background: {BG_COLOR};")
        self.date_entry = QLineEdit()
        self.date_entry.setFont(STANDARD_FONT)
        self.date_entry.setFixedWidth(180)
        self.date_entry.setStyleSheet("border: 1px solid #bbb; border-radius: 4px; padding: 4px;")

        date_layout = QHBoxLayout()
        date_layout.addWidget(date_label)
        date_layout.addWidget(self.date_entry)
        date_layout.addStretch()

        # Output Text Box
        self.output_text = QTextEdit()
        self.output_text.setFont(QFont("Consolas", 10))
        self.output_text.setFixedHeight(140)
        self.output_text.setReadOnly(True)
        self.output_text.setStyleSheet("background: #f5f5f5; color: #222; border-radius: 4px;")

        # Buttons
        btn1 = QPushButton("Run Response to RFI")
        btn1.setFont(BUTTON_FONT)
        btn1.setStyleSheet(f"background: {PRIMARY_COLOR}; color: white; border-radius: 6px; padding: 6px;")
        btn1.clicked.connect(lambda: self.run_script("rfi_response.py"))

        btn2 = QPushButton("Run RFI Submission")
        btn2.setFont(BUTTON_FONT)
        btn2.setStyleSheet(f"background: {SECONDARY_COLOR}; color: white; border-radius: 6px; padding: 6px;")
        btn2.clicked.connect(lambda: self.run_script("rfi_submission.py"))

        ''''btn3 = QPushButton("Run Commtd wrkflw Trnsmttl Frwrd Subcon")
        btn3.setFont(BUTTON_FONT)
        btn3.setStyleSheet(f"background: #71c0f5; color: white; border-radius: 6px; padding: 6px;")
        btn3.clicked.connect(lambda: self.run_script("workflowtnsmt_mailtype_cmmtfrwd.py"))'''

        btn4 = QPushButton("Run RFI Commented Forward")
        btn4.setFont(BUTTON_FONT)
        btn4.setStyleSheet("background: #848F20; color: white; border-radius: 6px; padding: 6px;")
        btn4.clicked.connect(lambda: self.run_script("rfi_responseforwardwthmailattmt.py"))

        # New: Edit Config button
        btn_cfg = QPushButton("Edit Config")
        btn_cfg.setFont(BUTTON_FONT)
        btn_cfg.setStyleSheet("background: #455A64; color: white; border-radius: 6px; padding: 6px;")
        btn_cfg.clicked.connect(self.open_config_editor)

        btn_layout = QGridLayout()
        btn_layout.addWidget(btn1, 0, 0)
        btn_layout.addWidget(btn2, 1, 0)
        ''''btn_layout.addWidget(btn3, 2, 0)
        btn_layout.addWidget(btn4, 3, 0)'''
        btn_layout.addWidget(btn_cfg, 4, 0)

        # Exit Button
        exit_btn = QPushButton("Exit")
        exit_btn.setFont(BUTTON_FONT)
        exit_btn.setStyleSheet(f"background: {EXIT_COLOR}; color: white; border-radius: 6px; padding: 6px;")
        exit_btn.setFixedWidth(120)
        exit_btn.clicked.connect(self.close)

        # Footer
        footer = QLabel("© 2025 RFI Automation")
        footer.setFont(QFont("Arial", 9))
        footer.setStyleSheet(f"color: {FOOTER_COLOR}; background: {BG_COLOR};")
        footer.setAlignment(Qt.AlignmentFlag.AlignCenter)

        # Main Layout
        main_layout = QVBoxLayout()
        main_layout.addWidget(title_label)
        main_layout.addLayout(date_layout)
        main_layout.addWidget(self.output_text)
        main_layout.addLayout(btn_layout)
        main_layout.addWidget(exit_btn)
        main_layout.addStretch()
        main_layout.addWidget(footer)

        self.setLayout(main_layout)

    def open_config_editor(self):
        dlg = ConfigDialog(self.config_path, self)
        if dlg.exec():
            QMessageBox.information(self, "Config", "Config saved.")
# ...existing code...

# ...existing code...
    def run_script(self, script_name):
        import sys
        date_text = self.date_entry.text().strip()
        if not date_text:
            QMessageBox.warning(self, "Input Error", "Enter date as dd-mm-yyyy or yyyymmdd.")
            return

        # Normalize date to yyyymmdd
        try:
            if "-" in date_text:
                dt = datetime.strptime(date_text, "%d-%m-%Y")
                date_arg = dt.strftime("%Y%m%d")
            elif len(date_text) == 8 and date_text.isdigit():
                date_arg = date_text
            else:
                raise ValueError
        except Exception:
            QMessageBox.warning(self, "Input Error", "Enter date as dd-mm-yyyy or yyyymmdd.")
            return

        self.output_text.setPlainText(f"Running {script_name}...\n")

        # Determine working directory for subprocess
        if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
            working_dir = sys._MEIPASS
        else:
            working_dir = os.getcwd()

        self.runner = ScriptRunner(script_name, date_arg, working_dir)
        self.runner.output_signal.connect(self.append_output)
        self.runner.finished_signal.connect(self.append_output)
        self.runner.error_signal.connect(self.append_output)
        self.runner.start()

    def append_output(self, text):
        from PyQt6.QtGui import QTextCursor
        self.output_text.moveCursor(QTextCursor.MoveOperation.End)
        self.output_text.insertPlainText(text)
        self.output_text.moveCursor(QTextCursor.MoveOperation.End)

# ✅ Only run GUI if this is the main script
if __name__ == "__main__":
    import sys
    app = QApplication(sys.argv)
    window = RFIDesktopApp()
    window.show()
    sys.exit(app.exec())
