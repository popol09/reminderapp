from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QListWidget, QPushButton,
    QTextEdit, QSplitter
)
from PyQt6.QtCore import Qt
import qtawesome as qta


class ReminderUI(QWidget):
    def __init__(self):
        super().__init__()

        # Sidebar (reminder list)
        self.reminder_list = QListWidget()

        # Content area (details / editor)
        self.reminder_editor = QTextEdit()
        self.reminder_editor.setPlaceholderText("Select or create a reminder...")

        # Toolbar buttons
        self.add_btn = QPushButton(" Add")
        self.add_btn.setIcon(qta.icon("fa5s.plus", color="white"))

        self.edit_btn = QPushButton(" Edit")
        self.edit_btn.setIcon(qta.icon("fa5s.edit", color="white"))

        self.delete_btn = QPushButton(" Delete")
        self.delete_btn.setIcon(qta.icon("fa5s.trash", color="white"))

        toolbar_layout = QHBoxLayout()
        toolbar_layout.addWidget(self.add_btn)
        toolbar_layout.addWidget(self.edit_btn)
        toolbar_layout.addWidget(self.delete_btn)
        toolbar_layout.addStretch()

        # Splitter layout (sidebar + content)
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.addWidget(self.reminder_list)
        splitter.addWidget(self.reminder_editor)
        splitter.setSizes([250, 650])

        # Main layout
        layout = QVBoxLayout(self)
        layout.addLayout(toolbar_layout)
        layout.addWidget(splitter)
