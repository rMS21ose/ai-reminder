import openpyxl
from datetime import date

def get_todays_tasks(filepath="schedule.xlsx"):
    tasks = []

    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    today = date.today()

    for row in ws.iter_rows(min_row=2, values_only=True):
        date_cell  = row[0]
        task_name  = row[1]
        task_time  = row[2]
        priority   = row[3]
        notes      = row[4]

        if date_cell is None or task_name is None:
            continue

        if isinstance(date_cell, str):
            from datetime import datetime
            try:
                date_cell = datetime.strptime(date_cell, "%d-%m-%Y").date()
            except ValueError:
                continue

        if hasattr(date_cell, "date"):
            date_cell = date_cell.date()

        if date_cell == today:
            tasks.append({
                "task": task_name,
                "time": task_time or "anytime",
                "priority": priority or "medium",
                "notes": notes or ""
            })

    return tasks

if __name__ == "__main__":
    tasks = get_todays_tasks()
    if tasks:
        for t in tasks:
            print(t)
    else:
        print("No tasks found for today.")
