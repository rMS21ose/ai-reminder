from excel_reader import get_todays_tasks
from recurring_reader import get_todays_recurring_tasks
from ai_summary import get_ai_summary
from notifier import send_popup
from datetime import date

def run_reminder():
    print(f"Running AI Reminder for {date.today()}...")

    print("Step 1: Reading one-time tasks from Excel...")
    one_time_tasks = get_todays_tasks()
    print(f"  Found {len(one_time_tasks)} one-time task(s)")

    print("Step 2: Reading recurring tasks...")
    recurring_tasks = get_todays_recurring_tasks()
    print(f"  Found {len(recurring_tasks)} recurring task(s)")

    all_tasks = one_time_tasks + recurring_tasks
    print(f"Step 3: Total tasks for today: {len(all_tasks)}")

    if not all_tasks:
        summary = "Good morning! You have no tasks today. Enjoy your free day!"
        print("  No tasks found — sending free day message")
    else:
        print("Step 4: Sending tasks to Groq AI...")
        summary = get_ai_summary(all_tasks)
        print("  AI summary generated!")

    print("Step 5: Firing desktop popup...")
    send_popup(summary)
    print("  Popup sent!")

    print("\nDone! Here is what was shown:")
    print(f"\n{summary}")

if __name__ == "__main__":
    run_reminder()