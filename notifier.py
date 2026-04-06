from plyer import notification

def send_popup(summary):
    notification.notify(
        title="Your Reminders",
        message=summary[:255],
        app_name="AI Reminder",
        timeout=30
    )

if __name__ == "__main__":
    test_message = (
        "Good morning! Check your emails at 8:30 AM, "
        "join your team sync at 10:00 AM, and send the "
        "client email before 5:00 PM. Have a great day!"
    )
    print("Firing test popup...")
    send_popup(test_message)
    print("Popup sent! Did you see it on your screen?")