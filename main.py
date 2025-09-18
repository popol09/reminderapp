import sys
from PyQt6.QtWidgets import QApplication, QMainWindow, QMessageBox
from qt_material import apply_stylesheet

from ui_main import ReminderUI
from reminder_manager import ReminderManager


class ReminderApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Modern Reminder App")
        self.setGeometry(200, 200, 900, 600)

        # Core components
        self.ui = ReminderUI()
        self.setCentralWidget(self.ui)

        self.manager = ReminderManager()

        # Load reminders into sidebar
        self.load_reminders()

        # Button events
        self.ui.add_btn.clicked.connect(self.add_reminder)
        self.ui.delete_btn.clicked.connect(self.delete_reminder)
        self.ui.edit_btn.clicked.connect(self.edit_reminder)

    def load_reminders(self):
        self.ui.reminder_list.clear()
        for reminder in self.manager.get_reminders():
            self.ui.reminder_list.addItem(f"{reminder[0]} - {reminder[1]}")

    def add_reminder(self):
        # For now, just a demo entry
        self.manager.add_reminder(
            title="Test Reminder",
            content="This is a test.",
            schedule_type="Daily",
            schedule_value="",
            time="17:00",
            recipients="test@example.com",
            cc="",
            outlook_account="Default"
        )
        self.load_reminders()
        QMessageBox.information(self, "Reminder Added", "New reminder created!")

    def delete_reminder(self):
        selected = self.ui.reminder_list.currentItem()
        if not selected:
            QMessageBox.warning(self, "Error", "Select a reminder to delete.")
            return
        reminder_id = int(selected.text().split(" - ")[0])
        self.manager.delete_reminder(reminder_id)
        self.load_reminders()
        QMessageBox.information(self, "Deleted", "Reminder deleted.")

    def edit_reminder(self):
        QMessageBox.information(self, "Edit", "Edit reminder feature coming soon!")


def main():
    app = QApplication(sys.argv)

    # Apply Material Design theme
    apply_stylesheet(app, theme="dark_teal.xml")

    window = ReminderApp()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
