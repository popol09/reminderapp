import sqlite3
from datetime import datetime


class ReminderManager:
    def __init__(self, db_file="reminders.db"):
        self.conn = sqlite3.connect(db_file)
        self.create_table()

    def create_table(self):
        query = """
        CREATE TABLE IF NOT EXISTS reminders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT,
            content TEXT,
            schedule_type TEXT,
            schedule_value TEXT,
            time TEXT,
            recipients TEXT,
            cc TEXT,
            outlook_account TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
        self.conn.execute(query)
        self.conn.commit()

    def add_reminder(self, title, content, schedule_type, schedule_value,
                     time, recipients, cc, outlook_account):
        query = """
        INSERT INTO reminders (title, content, schedule_type, schedule_value,
                               time, recipients, cc, outlook_account)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """
        self.conn.execute(query, (title, content, schedule_type, schedule_value,
                                  time, recipients, cc, outlook_account))
        self.conn.commit()

    def get_reminders(self):
        cursor = self.conn.execute("SELECT * FROM reminders ORDER BY created_at DESC")
        return cursor.fetchall()

    def delete_reminder(self, reminder_id):
        self.conn.execute("DELETE FROM reminders WHERE id = ?", (reminder_id,))
        self.conn.commit()

    def update_reminder(self, reminder_id, **kwargs):
        fields = ", ".join(f"{k} = ?" for k in kwargs)
        values = list(kwargs.values())
        values.append(reminder_id)
        query = f"UPDATE reminders SET {fields} WHERE id = ?"
        self.conn.execute(query, values)
        self.conn.commit()
