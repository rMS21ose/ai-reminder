import json
from datetime import date, datetime

DAYS_OF_WEEK = {
    "Monday": 0,
    "Tuesday": 1,
    "Wednesday": 2,
    "Thursday": 3,
    "Friday": 4,
    "Saturday": 5,
    "Sunday": 6
}

def get_todays_recurring_tasks(filepath="recurring.json"):
    tasks = []
    today = date.today()

    try:
        with open(filepath, "r") as f:
            recurring = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return []

    for item in recurring:
        recurrence = item.get("recurrence", "")

        if recurrence == "daily":
            tasks.append({
                "task": item["task"],
                "time": item.get("time", "anytime"),
                "priority": item.get("priority", "medium"),
                "notes": item.get("notes", "")
            })

        elif recurrence == "weekly":
            day_name = item.get("day", "")
            if day_name in DAYS_OF_WEEK:
                if today.weekday() == DAYS_OF_WEEK[day_name]:
                    tasks.append({
                        "task": item["task"],
                        "time": item.get("time", "anytime"),
                        "priority": item.get("priority", "medium"),
                        "notes": item.get("notes", "")
                    })

        elif recurrence == "every_x_days":
            interval = item.get("interval", 1)
            start_str = item.get("start_date", "")
            try:
                start_date = datetime.strptime(start_str, "%d-%m-%Y").date()
                diff = (today - start_date).days
                if diff >= 0 and diff % interval == 0:
                    tasks.append({
                        "task": item["task"],
                        "time": item.get("time", "anytime"),
                        "priority": item.get("priority", "medium"),
                        "notes": item.get("notes", "")
                    })
            except ValueError:
                continue

    return tasks

if __name__ == "__main__":
    tasks = get_todays_recurring_tasks()
    if tasks:
        print(f"Found {len(tasks)} recurring task(s) for today:")
        for t in tasks:
            print(t)
    else:
        print("No recurring tasks for today.")