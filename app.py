import tkinter as tk
from tkinter import ttk, messagebox
from datetime import date
import openpyxl
import os

EXCEL_FILE = "schedule.xlsx"

def ensure_excel_exists():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Date", "Task", "Time", "Priority", "Notes"])
        wb.save(EXCEL_FILE)

def load_tasks():
    ensure_excel_exists()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    tasks = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            tasks.append(row)
    return tasks

def save_task(date_val, task, time_val, priority, notes):
    ensure_excel_exists()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    ws.append([date_val, task, time_val, priority, notes])
    wb.save(EXCEL_FILE)

def delete_task(row_index):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    ws.delete_rows(row_index + 2)
    wb.save(EXCEL_FILE)

class ReminderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("AI Reminder")
        self.root.geometry("600x700")
        self.root.resizable(False, False)
        self.root.configure(bg="#1e1e1e")
        self.build_ui()

    def build_ui(self):
        # Title bar
        title_frame = tk.Frame(self.root, bg="#1e1e1e", pady=12)
        title_frame.pack(fill="x", padx=20)
        tk.Label(title_frame, text="AI Reminder", font=("Segoe UI", 16, "bold"),
                 bg="#1e1e1e", fg="white").pack(side="left")
        tk.Label(title_frame, text=date.today().strftime("%A, %d %b %Y"),
                 font=("Segoe UI", 10), bg="#1e1e1e", fg="#aaaaaa").pack(side="right")

        # Tabs
        style = ttk.Style()
        style.theme_use("default")
        style.configure("TNotebook", background="#1e1e1e", borderwidth=0)
        style.configure("TNotebook.Tab", background="#2d2d2d", foreground="#aaaaaa",
                        padding=[16, 8], font=("Segoe UI", 10))
        style.map("TNotebook.Tab", background=[("selected", "#3d3d3d")],
                  foreground=[("selected", "white")])

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=20, pady=(0, 10))

        self.one_time_frame = tk.Frame(self.notebook, bg="#1e1e1e")
        self.recurring_frame = tk.Frame(self.notebook, bg="#1e1e1e")

        self.notebook.add(self.one_time_frame, text="  One-time tasks  ")
        self.notebook.add(self.recurring_frame, text="  Recurring tasks  ")

        self.build_one_time_tab()

        self.build_recurring_tab()
    def build_one_time_tab(self):
        frame = self.one_time_frame

        # Add task section
        form_frame = tk.Frame(frame, bg="#2d2d2d", padx=16, pady=14)
        form_frame.pack(fill="x", padx=0, pady=(10, 0))

        tk.Label(form_frame, text="Add new task", font=("Segoe UI", 10, "bold"),
                 bg="#2d2d2d", fg="white").grid(row=0, column=0, columnspan=4,
                 sticky="w", pady=(0, 8))

        tk.Label(form_frame, text="Task", font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=1, column=0, sticky="w")
        tk.Label(form_frame, text="Date (DD-MM-YYYY)", font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=1, column=1, sticky="w", padx=(10,0))

        self.task_entry = tk.Entry(form_frame, width=24, font=("Segoe UI", 10),
                                   bg="#3d3d3d", fg="white", insertbackground="white",
                                   relief="flat", bd=4)
        self.task_entry.grid(row=2, column=0, sticky="ew", ipady=4)

        self.date_entry = tk.Entry(form_frame, width=18, font=("Segoe UI", 10),
                                   bg="#3d3d3d", fg="white", insertbackground="white",
                                   relief="flat", bd=4)
        self.date_entry.insert(0, date.today().strftime("%d-%m-%Y"))
        self.date_entry.grid(row=2, column=1, sticky="ew", padx=(10,0), ipady=4)

        tk.Label(form_frame, text="Time", font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=3, column=0, sticky="w", pady=(8,0))
        tk.Label(form_frame, text="Priority", font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=3, column=1, sticky="w",
                 padx=(10,0), pady=(8,0))

        self.time_entry = tk.Entry(form_frame, width=24, font=("Segoe UI", 10),
                                   bg="#3d3d3d", fg="white", insertbackground="white",
                                   relief="flat", bd=4)
        self.time_entry.insert(0, "9:00 AM")
        self.time_entry.grid(row=4, column=0, sticky="ew", ipady=4)

        self.priority_var = tk.StringVar(value="Medium")
        priority_menu = ttk.Combobox(form_frame, textvariable=self.priority_var,
                                     values=["High", "Medium", "Low"],
                                     width=16, font=("Segoe UI", 10), state="readonly")
        priority_menu.grid(row=4, column=1, padx=(10,0), sticky="ew", ipady=4)

        tk.Label(form_frame, text="Notes", font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=5, column=0, sticky="w", pady=(8,0))

        self.notes_entry = tk.Entry(form_frame, width=44, font=("Segoe UI", 10),
                                    bg="#3d3d3d", fg="white", insertbackground="white",
                                    relief="flat", bd=4)
        self.notes_entry.grid(row=6, column=0, columnspan=2, sticky="ew", ipady=4)

        add_btn = tk.Button(form_frame, text="+ Add task", font=("Segoe UI", 10),
                            bg="#4a90d9", fg="white", relief="flat", bd=0,
                            padx=16, pady=6, cursor="hand2",
                            command=self.add_task)
        add_btn.grid(row=7, column=0, sticky="w", pady=(12, 0))

        # Task list section
        list_label_frame = tk.Frame(frame, bg="#1e1e1e")
        list_label_frame.pack(fill="x", padx=0, pady=(14, 6))
        tk.Label(list_label_frame, text="Upcoming tasks", font=("Segoe UI", 10, "bold"),
                 bg="#1e1e1e", fg="white").pack(side="left")

        self.task_list_frame = tk.Frame(frame, bg="#1e1e1e")
        self.task_list_frame.pack(fill="both", expand=True)

        self.refresh_task_list()

    def add_task(self):
        task = self.task_entry.get().strip()
        date_val = self.date_entry.get().strip()
        time_val = self.time_entry.get().strip()
        priority = self.priority_var.get()
        notes = self.notes_entry.get().strip()

        if not task or not date_val:
            messagebox.showwarning("Missing info", "Task name and Date are required!")
            return

        save_task(date_val, task, time_val, priority, notes)

        self.task_entry.delete(0, tk.END)
        self.notes_entry.delete(0, tk.END)
        self.time_entry.delete(0, tk.END)
        self.time_entry.insert(0, "9:00 AM")

        self.refresh_task_list()
        messagebox.showinfo("Done!", f"Task '{task}' added successfully!")

    def refresh_task_list(self):
        for widget in self.task_list_frame.winfo_children():
            widget.destroy()

        tasks = load_tasks()

        if not tasks:
            tk.Label(self.task_list_frame, text="No tasks yet. Add one above!",
                     font=("Segoe UI", 10), bg="#1e1e1e", fg="#666666").pack(pady=20)
            return

        today_str = date.today().strftime("%d-%m-%Y")

        for i, task in enumerate(tasks):
            task_date = str(task[0]) if task[0] else ""
            task_name = task[1] or ""
            task_time = task[2] or "anytime"
            task_priority = task[3] or "Medium"
            task_notes = task[4] or ""

            is_today = task_date == today_str

            row_frame = tk.Frame(self.task_list_frame, bg="#2d2d2d",
                                 pady=8, padx=12)
            row_frame.pack(fill="x", pady=(0, 6))

            left = tk.Frame(row_frame, bg="#2d2d2d")
            left.pack(side="left", fill="x", expand=True)

            label_color = "white" if is_today else "#aaaaaa"
            date_label = "Today" if is_today else task_date

            tk.Label(left, text=task_name, font=("Segoe UI", 10, "bold"),
                     bg="#2d2d2d", fg=label_color).pack(anchor="w")
            tk.Label(left, text=f"{date_label}  ·  {task_time}  ·  {task_notes}",
                     font=("Segoe UI", 9), bg="#2d2d2d", fg="#888888").pack(anchor="w")

            priority_colors = {"High": "#c0392b", "Medium": "#d68910", "Low": "#27ae60"}
            p_color = priority_colors.get(task_priority, "#888888")
            tk.Label(row_frame, text=task_priority, font=("Segoe UI", 9),
                     bg=p_color, fg="white", padx=8, pady=2).pack(side="right",
                     anchor="center")

            del_btn = tk.Button(row_frame, text="✕", font=("Segoe UI", 9),
                                bg="#2d2d2d", fg="#888888", relief="flat",
                                cursor="hand2",
                                command=lambda idx=i: self.delete_task_row(idx))
            del_btn.pack(side="right", padx=(0, 8), anchor="center")

    def delete_task_row(self, index):
        confirm = messagebox.askyesno("Delete task", "Are you sure you want to delete this task?")
        if confirm:
            delete_task(index)
            self.refresh_task_list()

    def build_recurring_tab(self):
        frame = self.recurring_frame

        form_frame = tk.Frame(frame, bg="#2d2d2d", padx=16, pady=14)
        form_frame.pack(fill="x", padx=0, pady=(10, 0))

        tk.Label(form_frame, text="Add recurring task",
                 font=("Segoe UI", 10, "bold"),
                 bg="#2d2d2d", fg="white").grid(row=0, column=0, columnspan=4,
                 sticky="w", pady=(0, 8))

        tk.Label(form_frame, text="Task", font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=1, column=0, sticky="w")
        tk.Label(form_frame, text="Time", font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=1, column=1,
                 sticky="w", padx=(10, 0))

        self.rec_task_entry = tk.Entry(form_frame, width=24,
                                       font=("Segoe UI", 10),
                                       bg="#3d3d3d", fg="white",
                                       insertbackground="white",
                                       relief="flat", bd=4)
        self.rec_task_entry.grid(row=2, column=0, sticky="ew", ipady=4)

        self.rec_time_entry = tk.Entry(form_frame, width=18,
                                       font=("Segoe UI", 10),
                                       bg="#3d3d3d", fg="white",
                                       insertbackground="white",
                                       relief="flat", bd=4)
        self.rec_time_entry.insert(0, "9:00 AM")
        self.rec_time_entry.grid(row=2, column=1, sticky="ew",
                                 padx=(10, 0), ipady=4)

        tk.Label(form_frame, text="Recurrence type",
                 font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=3, column=0,
                 sticky="w", pady=(8, 0))
        tk.Label(form_frame, text="Day / Interval",
                 font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=3, column=1,
                 sticky="w", padx=(10, 0), pady=(8, 0))

        self.rec_type_var = tk.StringVar(value="daily")
        rec_type_menu = ttk.Combobox(form_frame,
                                     textvariable=self.rec_type_var,
                                     values=["daily", "weekly",
                                             "every_x_days"],
                                     width=16, font=("Segoe UI", 10),
                                     state="readonly")
        rec_type_menu.grid(row=4, column=0, sticky="ew", ipady=4)
        rec_type_menu.bind("<<ComboboxSelected>>",
                           self.on_recurrence_type_change)

        self.rec_day_var = tk.StringVar(value="Monday")
        self.rec_day_menu = ttk.Combobox(form_frame,
                                          textvariable=self.rec_day_var,
                                          values=["Monday", "Tuesday",
                                                  "Wednesday", "Thursday",
                                                  "Friday", "Saturday",
                                                  "Sunday"],
                                          width=16, font=("Segoe UI", 10),
                                          state="readonly")
        self.rec_day_menu.grid(row=4, column=1, padx=(10, 0),
                               sticky="ew", ipady=4)

        self.rec_interval_entry = tk.Entry(form_frame, width=18,
                                           font=("Segoe UI", 10),
                                           bg="#3d3d3d", fg="white",
                                           insertbackground="white",
                                           relief="flat", bd=4)
        self.rec_interval_entry.insert(0, "e.g. 3")

        tk.Label(form_frame, text="Priority",
                 font=("Segoe UI", 9),
                 bg="#2d2d2d", fg="#aaaaaa").grid(row=5, column=0,
                 sticky="w", pady=(8, 0))

        self.rec_priority_var = tk.StringVar(value="Medium")
        rec_priority_menu = ttk.Combobox(form_frame,
                                         textvariable=self.rec_priority_var,
                                         values=["High", "Medium", "Low"],
                                         width=16, font=("Segoe UI", 10),
                                         state="readonly")
        rec_priority_menu.grid(row=6, column=0, sticky="ew", ipady=4)

        add_rec_btn = tk.Button(form_frame, text="+ Add recurring",
                                font=("Segoe UI", 10),
                                bg="#4a90d9", fg="white",
                                relief="flat", bd=0,
                                padx=16, pady=6, cursor="hand2",
                                command=self.add_recurring_task)
        add_rec_btn.grid(row=7, column=0, sticky="w", pady=(12, 0))

        list_label_frame = tk.Frame(frame, bg="#1e1e1e")
        list_label_frame.pack(fill="x", padx=0, pady=(14, 6))
        tk.Label(list_label_frame, text="Active recurring tasks",
                 font=("Segoe UI", 10, "bold"),
                 bg="#1e1e1e", fg="white").pack(side="left")

        self.rec_list_frame = tk.Frame(frame, bg="#1e1e1e")
        self.rec_list_frame.pack(fill="both", expand=True)

        self.refresh_recurring_list()

    def on_recurrence_type_change(self, event=None):
        rec_type = self.rec_type_var.get()
        self.rec_day_menu.grid_remove()
        self.rec_interval_entry.grid_remove()
        if rec_type == "weekly":
            self.rec_day_menu.grid(row=4, column=1,
                                   padx=(10, 0), sticky="ew", ipady=4)
        elif rec_type == "every_x_days":
            self.rec_interval_entry.grid(row=4, column=1,
                                         padx=(10, 0), sticky="ew", ipady=4)

    def add_recurring_task(self):
        import json
        from datetime import date

        task = self.rec_task_entry.get().strip()
        time_val = self.rec_time_entry.get().strip()
        rec_type = self.rec_type_var.get()
        priority = self.rec_priority_var.get()

        if not task:
            messagebox.showwarning("Missing info", "Task name is required!")
            return

        new_entry = {
            "task": task,
            "time": time_val,
            "priority": priority,
            "notes": "",
            "recurrence": rec_type
        }

        if rec_type == "weekly":
            new_entry["day"] = self.rec_day_var.get()
        elif rec_type == "every_x_days":
            interval_str = self.rec_interval_entry.get().strip()
            try:
                new_entry["interval"] = int(interval_str)
                new_entry["start_date"] = date.today().strftime("%d-%m-%Y")
            except ValueError:
                messagebox.showwarning("Invalid input",
                                       "Please enter a valid number for interval!")
                return

        with open("recurring.json", "r") as f:
            data = json.load(f)
        data.append(new_entry)
        with open("recurring.json", "w") as f:
            json.dump(data, f, indent=2)

        self.rec_task_entry.delete(0, tk.END)
        self.rec_time_entry.delete(0, tk.END)
        self.rec_time_entry.insert(0, "9:00 AM")
        self.refresh_recurring_list()
        messagebox.showinfo("Done!", f"Recurring task '{task}' added!")

    def refresh_recurring_list(self):
        import json

        for widget in self.rec_list_frame.winfo_children():
            widget.destroy()

        try:
            with open("recurring.json", "r") as f:
                tasks = json.load(f)
        except Exception:
            tasks = []

        if not tasks:
            tk.Label(self.rec_list_frame,
                     text="No recurring tasks yet. Add one above!",
                     font=("Segoe UI", 10),
                     bg="#1e1e1e", fg="#666666").pack(pady=20)
            return

        for i, task in enumerate(tasks):
            rec = task.get("recurrence", "")
            if rec == "weekly":
                rec_label = f"Every {task.get('day', '')}"
            elif rec == "every_x_days":
                rec_label = f"Every {task.get('interval', '?')} days"
            else:
                rec_label = "Daily"

            row_frame = tk.Frame(self.rec_list_frame, bg="#2d2d2d",
                                 pady=8, padx=12)
            row_frame.pack(fill="x", pady=(0, 6))

            left = tk.Frame(row_frame, bg="#2d2d2d")
            left.pack(side="left", fill="x", expand=True)

            tk.Label(left, text=task["task"],
                     font=("Segoe UI", 10, "bold"),
                     bg="#2d2d2d", fg="white").pack(anchor="w")
            tk.Label(left,
                     text=f"{rec_label}  ·  {task.get('time','anytime')}",
                     font=("Segoe UI", 9),
                     bg="#2d2d2d", fg="#888888").pack(anchor="w")

            priority_colors = {
                "High": "#c0392b",
                "Medium": "#d68910",
                "Low": "#27ae60"
            }
            p_color = priority_colors.get(task.get("priority", "Medium"),
                                          "#888888")
            tk.Label(row_frame, text=task.get("priority", "Medium"),
                     font=("Segoe UI", 9),
                     bg=p_color, fg="white",
                     padx=8, pady=2).pack(side="right", anchor="center")

            tk.Button(row_frame, text="Remove",
                      font=("Segoe UI", 9),
                      bg="#2d2d2d", fg="#c0392b",
                      relief="flat", cursor="hand2",
                      command=lambda idx=i: self.remove_recurring(idx)
                      ).pack(side="right", padx=(0, 8), anchor="center")

    def remove_recurring(self, index):
        import json
        confirm = messagebox.askyesno("Remove",
                                      "Remove this recurring task?")
        if confirm:
            with open("recurring.json", "r") as f:
                data = json.load(f)
            data.pop(index)
            with open("recurring.json", "w") as f:
                json.dump(data, f, indent=2)
            self.refresh_recurring_list()

if __name__ == "__main__":
    root = tk.Tk()
    app = ReminderApp(root)
    root.mainloop()