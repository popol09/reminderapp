import sys
import sqlite3
import win32com.client as win32
from PyQt6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QLineEdit, QTextEdit, QComboBox, QListWidget,
    QRadioButton, QButtonGroup, QSpinBox, QDateEdit, QTimeEdit,
    QDialog, QMessageBox, QMainWindow
)
from PyQt6.QtCore import QDate, QTime
from qt_material import apply_stylesheet
import qtawesome as qta


# Database setup
conn = sqlite3.connect("reminders.db")
cursor = conn.cursor()
cursor.execute("""
CREATE TABLE IF NOT EXISTS reminders (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account TEXT,
    title TEXT,
    to_email TEXT,
    cc_email TEXT,
    content TEXT,
    frequency TEXT,
    extra_info TEXT,
    send_time TEXT
)
""")
conn.commit()


# Outlook accounts
def get_outlook_accounts():
    try:
        outlook = win32.Dispatch("Outlook.Application").Session
        return [acct.SmtpAddress for acct in outlook.Accounts]
    except Exception:
        return ["DefaultAccount@example.com"]


class ReminderForm(QDialog):
    def __init__(self, parent=None, reminder=None, view_only=False):
        super().__init__(parent)
        self.setWindowTitle("Reminder Details")
        self.setGeometry(300, 200, 500, 600)
        self.reminder = reminder
        self.view_only = view_only

        layout = QVBoxLayout(self)
        # Outlook account
        layout.addWidget(QLabel("Select Outlook Account:"))
        self.account_dropdown = QComboBox()
        self.account_dropdown.addItems(get_outlook_accounts())
        layout.addWidget(self.account_dropdown)

        # Title
        layout.addWidget(QLabel("Title:"))
        self.title_input = QLineEdit()
        layout.addWidget(self.title_input)

        # To / CC
        layout.addWidget(QLabel("To:"))
        self.to_input = QLineEdit()
        layout.addWidget(self.to_input)

        layout.addWidget(QLabel("Cc:"))
        self.cc_input = QLineEdit()
        layout.addWidget(self.cc_input)

        # Content
        layout.addWidget(QLabel("Content:"))
        self.content_input = QTextEdit()
        layout.addWidget(self.content_input)

        # Frequency
        layout.addWidget(QLabel("Frequency:"))
        self.daily_radio = QRadioButton("Daily")
        self.weekly_radio = QRadioButton("Weekly")
        self.monthly_radio = QRadioButton("Monthly")
        self.custom_radio = QRadioButton("Custom Date")

        self.freq_group = QButtonGroup()
        self.freq_group.addButton(self.daily_radio)
        self.freq_group.addButton(self.weekly_radio)
        self.freq_group.addButton(self.monthly_radio)
        self.freq_group.addButton(self.custom_radio)

        layout.addWidget(self.daily_radio)
        layout.addWidget(self.weekly_radio)
        layout.addWidget(self.monthly_radio)
        layout.addWidget(self.custom_radio)

        # Daily
        self.hour_spin = QSpinBox()
        self.hour_spin.setRange(0, 23)
        self.minute_spin = QSpinBox()
        self.minute_spin.setRange(0, 59)
        layout.addWidget(QLabel("Hour:"))
        layout.addWidget(self.hour_spin)
        layout.addWidget(QLabel("Minute:"))
        layout.addWidget(self.minute_spin)

        # Weekly
        self.weekday_dropdown = QComboBox()
        self.weekday_dropdown.addItems(
            ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
        )
        layout.addWidget(QLabel("Weekly: Select Day"))
        layout.addWidget(self.weekday_dropdown)

        # Monthly
        self.day_of_month = QSpinBox()
        self.day_of_month.setRange(1, 31)
        layout.addWidget(QLabel("Monthly: Select Day (1–31)"))
        layout.addWidget(self.day_of_month)

        # Custom
        self.custom_date = QDateEdit()
        self.custom_date.setCalendarPopup(True)
        self.custom_date.setDate(QDate.currentDate())
        layout.addWidget(QLabel("Custom Date:"))
        layout.addWidget(self.custom_date)

        # Time
        self.time_picker = QTimeEdit()
        self.time_picker.setTime(QTime.currentTime())
        layout.addWidget(QLabel("Select Time:"))
        layout.addWidget(self.time_picker)

        # Save button
        if not view_only:
            self.save_button = QPushButton("Save")
            self.save_button.clicked.connect(self.save_reminder)
            layout.addWidget(self.save_button)

        # Load data if editing
        if self.reminder:
            self.load_data()

        if view_only:
            for widget in self.findChildren(
                (QLineEdit, QTextEdit, QComboBox, QRadioButton, QSpinBox, QDateEdit, QTimeEdit)
            ):
                widget.setDisabled(True)

    def load_data(self):
        account, title, to_email, cc_email, content, freq, extra, send_time = self.reminder[1:]
        self.account_dropdown.setCurrentText(account)
        self.title_input.setText(title)
        self.to_input.setText(to_email)
        self.cc_input.setText(cc_email)
        self.content_input.setHtml(content)

        if freq == "Daily":
            self.daily_radio.setChecked(True)
            h, m = map(int, send_time.split(":"))
            self.hour_spin.setValue(h)
            self.minute_spin.setValue(m)
        elif freq == "Weekly":
            self.weekly_radio.setChecked(True)
            self.weekday_dropdown.setCurrentText(extra)
            self.time_picker.setTime(QTime.fromString(send_time, "HH:mm"))
        elif freq == "Monthly":
            self.monthly_radio.setChecked(True)
            self.day_of_month.setValue(int(extra))
            self.time_picker.setTime(QTime.fromString(send_time, "HH:mm"))
        elif freq == "Custom":
            self.custom_radio.setChecked(True)
            self.custom_date.setDate(QDate.fromString(extra, "yyyy-MM-dd"))
            self.time_picker.setTime(QTime.fromString(send_time, "HH:mm"))

    def save_reminder(self):
        account = self.account_dropdown.currentText()
        title = self.title_input.text()
        to_email = self.to_input.text()
        cc_email = self.cc_input.text()
        content = self.content_input.toHtml()

        if self.daily_radio.isChecked():
            frequency = "Daily"
            send_time = f"{self.hour_spin.value():02d}:{self.minute_spin.value():02d}"
            extra_info = ""
        elif self.weekly_radio.isChecked():
            frequency = "Weekly"
            send_time = self.time_picker.time().toString("HH:mm")
            extra_info = self.weekday_dropdown.currentText()
        elif self.monthly_radio.isChecked():
            frequency = "Monthly"
            send_time = self.time_picker.time().toString("HH:mm")
            extra_info = str(self.day_of_month.value())
        elif self.custom_radio.isChecked():
            frequency = "Custom"
            send_time = self.time_picker.time().toString("HH:mm")
            extra_info = self.custom_date.date().toString("yyyy-MM-dd")
        else:
            frequency = "Unknown"
            send_time = ""
            extra_info = ""

        if self.reminder:  # Edit
            cursor.execute("""
                UPDATE reminders SET account=?, title=?, to_email=?, cc_email=?, content=?,
                frequency=?, extra_info=?, send_time=? WHERE id=?
            """, (account, title, to_email, cc_email, content,
                  frequency, extra_info, send_time, self.reminder[0]))
        else:  # New
            cursor.execute("""
                INSERT INTO reminders (account, title, to_email, cc_email, content,
                frequency, extra_info, send_time) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (account, title, to_email, cc_email, content,
                  frequency, extra_info, send_time))
        conn.commit()
        self.accept()


class ReminderApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Modern Reminder App")
        self.setGeometry(200, 200, 900, 600)

        container = QWidget()
        self.setCentralWidget(container)

        main_layout = QVBoxLayout(container)

        # Toolbar
        toolbar = QHBoxLayout()
        self.add_btn = QPushButton(" Add")
        self.add_btn.setIcon(qta.icon("fa5s.plus", color="white"))
        self.edit_btn = QPushButton(" Edit")
        self.edit_btn.setIcon(qta.icon("fa5s.edit", color="white"))
        self.delete_btn = QPushButton(" Delete")
        self.delete_btn.setIcon(qta.icon("fa5s.trash", color="white"))
        self.view_btn = QPushButton(" View")
        self.view_btn.setIcon(qta.icon("fa5s.eye", color="white"))

        for btn in [self.add_btn, self.edit_btn, self.delete_btn, self.view_btn]:
            toolbar.addWidget(btn)
        toolbar.addStretch()
        main_layout.addLayout(toolbar)

        # Reminder list
        self.reminder_list = QListWidget()
        main_layout.addWidget(self.reminder_list)

        # Load reminders
        self.load_reminders()

        # Connect
        self.add_btn.clicked.connect(self.add_reminder)
        self.edit_btn.clicked.connect(self.edit_reminder)
        self.delete_btn.clicked.connect(self.delete_reminder)
        self.view_btn.clicked.connect(self.view_reminder)

    def load_reminders(self):
        self.reminder_list.clear()
        cursor.execute("SELECT id, title, frequency, send_time FROM reminders")
        for row in cursor.fetchall():
            self.reminder_list.addItem(f"{row[0]} - {row[1]} ({row[2]} at {row[3]})")

    def get_selected_reminder(self):
        current = self.reminder_list.currentRow()
        if current < 0:
            QMessageBox.warning(self, "Error", "Please select a reminder first")
            return None
        cursor.execute("SELECT * FROM reminders")
        reminders = cursor.fetchall()
        return reminders[current]

    def add_reminder(self):
        dialog = ReminderForm(self)
        if dialog.exec():
            self.load_reminders()

    def edit_reminder(self):
        reminder = self.get_selected_reminder()
        if reminder:
            dialog = ReminderForm(self, reminder=reminder)
            if dialog.exec():
                self.load_reminders()

    def delete_reminder(self):
        reminder = self.get_selected_reminder()
        if reminder:
            confirm = QMessageBox.question(self, "Delete", "Are you sure?")
            if confirm == QMessageBox.StandardButton.Yes:
                cursor.execute("DELETE FROM reminders WHERE id=?", (reminder[0],))
                conn.commit()
                self.load_reminders()

    def view_reminder(self):
        reminder = self.get_selected_reminder()
        if reminder:
            dialog = ReminderForm(self, reminder=reminder, view_only=True)
            dialog.exec()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    apply_stylesheet(app, theme="dark_teal.xml")  # Material theme
    window = ReminderApp()
    window.show()
    sys.exit(app.exec())
