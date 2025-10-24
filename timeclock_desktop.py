#!/usr/bin/env python3
"""
timeclock_desktop.py

Desktop Employee Time Clock (Tkinter + SQLite)
- Clock In / Clock Out
- Shows today's records
- Automatically exports previous day's records to Excel (.xlsx) and Word (.docx)
- Designed to be packaged with PyInstaller into a Windows .exe

Requirements:
    pip install openpyxl python-docx
"""

import os
import sqlite3
from datetime import datetime, date
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import Workbook
from docx import Document

DB = "timeclock.db"
EXPORT_DIR = "exports"

# ---------------------------
# Database utilities
# ---------------------------
def get_conn():
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_conn()
    cur = conn.cursor()
    # attendance: today's/current records (we store record_date)
    cur.execute('''
        CREATE TABLE IF NOT EXISTS attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            employee_name TEXT NOT NULL,
            clock_in TEXT,
            clock_out TEXT,
            record_date TEXT
        )
    ''')
    # archive: older records moved here
    cur.execute('''
        CREATE TABLE IF NOT EXISTS archive (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            employee_name TEXT NOT NULL,
            clock_in TEXT,
            clock_out TEXT,
            record_date TEXT
        )
    ''')
    # metadata to track last processed date
    cur.execute('''
        CREATE TABLE IF NOT EXISTS metadata (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    ''')
    conn.commit()
    conn.close()
    os.makedirs(EXPORT_DIR, exist_ok=True)

def get_metadata(key):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT value FROM metadata WHERE key=?", (key,))
    row = cur.fetchone()
    conn.close()
    return row[0] if row else None

def set_metadata(key, value):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("INSERT OR REPLACE INTO metadata (key, value) VALUES (?, ?)", (key, value))
    conn.commit()
    conn.close()

# ---------------------------
# Export functions
# ---------------------------
def export_to_excel(filename, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Attendance"
    ws.append(["ID", "Employee", "Clock In", "Clock Out", "Date"])
    for r in rows:
        ws.append([r["id"], r["employee_name"], r["clock_in"], r["clock_out"], r["record_date"]])
    wb.save(filename)

def export_to_docx(filename, rows):
    doc = Document()
    doc.add_heading("Attendance Records", level=1)
    for r in rows:
        doc.add_paragraph(f"ID: {r['id']}")
        doc.add_paragraph(f"Employee: {r['employee_name']}")
        doc.add_paragraph(f"Clock In: {r['clock_in']}")
        doc.add_paragraph(f"Clock Out: {r['clock_out']}")
        doc.add_paragraph(f"Date: {r['record_date']}")
        doc.add_paragraph("")  # spacer
    doc.save(filename)

def archive_and_export_old_records():
    # Called at startup to move older-than-today records to archive and export them
    conn = get_conn()
    cur = conn.cursor()
    today = date.today().isoformat()
    last_processed = get_metadata("last_processed_date")

    # If never processed, set last_processed to today and do nothing
    if last_processed == today:
        conn.close()
        return

    # Find all records not for today
    cur.execute("SELECT * FROM attendance WHERE record_date != ? OR record_date IS NULL", (today,))
    old_rows = cur.fetchall()

    if old_rows:
        # Prepare export filenames
        # Group by record_date for clarity (export each date separately)
        rows_by_date = {}
        for r in old_rows:
            rd = r["record_date"] if r["record_date"] else "unknown"
            rows_by_date.setdefault(rd, []).append(r)

        for rd, rows in rows_by_date.items():
            safe_date = rd
            base_xlsx = os.path.join(EXPORT_DIR, f"{safe_date}_attendance.xlsx")
            base_docx = os.path.join(EXPORT_DIR, f"{safe_date}_attendance.docx")
            export_to_excel(base_xlsx, rows)
            export_to_docx(base_docx, rows)

        # Move to archive
        cur.executemany(
            "INSERT INTO archive (employee_name, clock_in, clock_out, record_date) VALUES (?, ?, ?, ?)",
            [(r["employee_name"], r["clock_in"], r["clock_out"], r["record_date"]) for r in old_rows]
        )
        # Delete old rows from attendance
        cur.execute("DELETE FROM attendance WHERE record_date != ? OR record_date IS NULL", (today,))
        conn.commit()

    # Update metadata
    set_metadata("last_processed_date", today)
    conn.close()

# ---------------------------
# App logic
# ---------------------------
class TimeClockApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Employee Time Clock")
        self.geometry("700x480")
        self.resizable(False, False)

        # Header
        ttk.Label(self, text="Employee Time Clock", font=("Segoe UI", 18)).pack(pady=8)

        # Input area
        frame = ttk.Frame(self)
        frame.pack(pady=6)

        ttk.Label(frame, text="Employee Name:").grid(row=0, column=0, padx=6, pady=6, sticky="w")
        self.name_var = tk.StringVar()
        self.name_entry = ttk.Combobox(frame, textvariable=self.name_var, width=30)
        self.name_entry.grid(row=0, column=1, padx=6, pady=6)
        self.name_entry['values'] = self.load_employee_list()  # small convenience

        ttk.Button(frame, text="Clock In", command=self.clock_in, width=16).grid(row=0, column=2, padx=6)
        ttk.Button(frame, text="Clock Out", command=self.clock_out, width=16).grid(row=0, column=3, padx=6)

        # Messages
        self.message_var = tk.StringVar()
        ttk.Label(self, textvariable=self.message_var, foreground="green").pack(pady=4)

        # Records Treeview
        self.tree = ttk.Treeview(self, columns=("id", "name", "in", "out"), show="headings", height=14)
        self.tree.heading("id", text="ID")
        self.tree.heading("name", text="Employee")
        self.tree.heading("in", text="Clock In")
        self.tree.heading("out", text="Clock Out")
        self.tree.column("id", width=40, anchor="center")
        self.tree.column("name", width=180, anchor="w")
        self.tree.column("in", width=200, anchor="w")
        self.tree.column("out", width=200, anchor="w")
        self.tree.pack(pady=8)

        # Buttons
        btn_frame = ttk.Frame(self)
        btn_frame.pack(pady=6)
        ttk.Button(btn_frame, text="Export Today to Excel", command=self.manual_export_excel).grid(row=0, column=0, padx=6)
        ttk.Button(btn_frame, text="Export Today to Docx", command=self.manual_export_docx).grid(row=0, column=1, padx=6)
        ttk.Button(btn_frame, text="Open Export Folder", command=self.open_export_folder).grid(row=0, column=2, padx=6)
        ttk.Button(btn_frame, text="Refresh", command=self.refresh).grid(row=0, column=3, padx=6)
        ttk.Button(btn_frame, text="Exit", command=self.quit).grid(row=0, column=4, padx=6)

        # Initialize DB and UI
        init_db()
        archive_and_export_old_records()
        self.refresh()

    def load_employee_list(self):
        # returns a short list of distinct employee names from archive and attendance
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT DISTINCT employee_name FROM attendance")
        rows1 = [r[0] for r in cur.fetchall()]
        cur.execute("SELECT DISTINCT employee_name FROM archive")
        rows2 = [r[0] for r in cur.fetchall()]
        conn.close()
        combined = sorted(set(rows1 + rows2))
        return combined

    def clock_in(self):
        name = self.name_var.get().strip()
        if not name:
            messagebox.showwarning("Missing Name", "Please enter employee name.")
            return
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        today = date.today().isoformat()
        conn = get_conn()
        cur = conn.cursor()
        # Prevent multiple clock-ins for same day without clock-out (Domino's style: if already clocked in, warn)
        cur.execute("SELECT * FROM attendance WHERE employee_name=? AND record_date=?", (name, today))
        existing = cur.fetchone()
        if existing:
            self.message_var.set(f"⚠ {name} is already clocked in today at {existing['clock_in']}.")
            conn.close()
            return
        cur.execute("INSERT INTO attendance (employee_name, clock_in, record_date) VALUES (?, ?, ?)", (name, now, today))
        conn.commit()
        conn.close()
        self.message_var.set(f"✅ {name} clocked in at {now}.")
        self.update_employee_values(name)
        self.refresh()

    def clock_out(self):
        name = self.name_var.get().strip()
        if not name:
            messagebox.showwarning("Missing Name", "Please enter employee name.")
            return
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        today = date.today().isoformat()
        conn = get_conn()
        cur = conn.cursor()
        # find last entry for today without clock_out
        cur.execute("""
            SELECT id, clock_in FROM attendance
            WHERE employee_name=? AND record_date=? AND clock_out IS NULL
            ORDER BY id DESC LIMIT 1
        """, (name, today))
        row = cur.fetchone()
        if not row:
            self.message_var.set(f"⚠ No active session found for {name} to clock out.")
            conn.close()
            return
        cur.execute("UPDATE attendance SET clock_out=? WHERE id=?", (now, row["id"]))
        conn.commit()
        conn.close()
        self.message_var.set(f"👋 {name} clocked out at {now}.")
        self.refresh()

    def refresh(self):
        # repopulate tree with today's records
        for i in self.tree.get_children():
            self.tree.delete(i)
        conn = get_conn()
        cur = conn.cursor()
        today = date.today().isoformat()
        cur.execute("SELECT * FROM attendance WHERE record_date=? ORDER BY id DESC", (today,))
        rows = cur.fetchall()
        for r in rows:
            self.tree.insert("", tk.END, values=(r["id"], r["employee_name"], r["clock_in"], r["clock_out"]))
        conn.close()

    def manual_export_excel(self):
        today = date.today().isoformat()
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT * FROM attendance WHERE record_date=? ORDER BY id ASC", (today,))
        rows = cur.fetchall()
        conn.close()
        if not rows:
            messagebox.showinfo("Export", "No records to export for today.")
            return
        default = os.path.join(EXPORT_DIR, f"{today}_attendance_manual.xlsx")
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=os.path.basename(default),
                                            filetypes=[("Excel files","*.xlsx")])
        if not path:
            return
        list_rows = [dict(r) for r in rows]
        export_to_excel(path, list_rows)
        messagebox.showinfo("Export", f"Exported to {path}")

    def manual_export_docx(self):
        today = date.today().isoformat()
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT * FROM attendance WHERE record_date=? ORDER BY id ASC", (today,))
        rows = cur.fetchall()
        conn.close()
        if not rows:
            messagebox.showinfo("Export", "No records to export for today.")
            return
        default = os.path.join(EXPORT_DIR, f"{today}_attendance_manual.docx")
        path = filedialog.asksaveasfilename(defaultextension=".docx", initialfile=os.path.basename(default),
                                            filetypes=[("Word files","*.docx")])
        if not path:
            return
        list_rows = [dict(r) for r in rows]
        export_to_docx(path, list_rows)
        messagebox.showinfo("Export", f"Exported to {path}")

    def open_export_folder(self):
        os.startfile(os.path.abspath(EXPORT_DIR)) if os.name == 'nt' else os.system(f'xdg-open "{os.path.abspath(EXPORT_DIR)}"')

    def update_employee_values(self, newname):
        # Add the new name to the combobox dropdown if not present
        values = list(self.name_entry['values'])
        if newname and newname not in values:
            values.append(newname)
            values.sort()
            self.name_entry['values'] = values

# ---------------------------
# Main
# ---------------------------
def main():
    init_db()
    archive_and_export_old_records()
    app = TimeClockApp()
    app.mainloop()

if __name__ == "__main__":
    main()
