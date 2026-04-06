# AI Reminder

A desktop reminder application that uses AI to generate 
personalized morning reminders based on your schedule.

## What it does
- Reads your one-time tasks from an Excel schedule
- Reads your recurring tasks (daily, weekly, every X days)
- Sends both to Groq AI which writes a friendly morning summary
- Fires a Windows desktop popup every morning at 9am automatically

## Tech stack
- Python 3
- tkinter (UI)
- openpyxl (Excel reading/writing)
- Groq API with LLaMA 3.3 (AI summary generation)
- plyer (desktop notifications)
- Windows Task Scheduler (auto-run)

## How to run

### 1. Install dependencies
pip install openpyxl groq plyer

### 2. Add your Groq API key
Get a free key from https://console.groq.com
Set it as an environment variable:
set GROQ_API_KEY=your_key_here

### 3. Run the app
python app.py

### 4. Run the reminder manually
python reminder.py

## Project structure
- `app.py` — tkinter desktop UI
- `reminder.py` — main morning script
- `excel_reader.py` — reads schedule.xlsx
- `recurring_reader.py` — reads recurring.json
- `ai_summary.py` — Groq AI integration
- `notifier.py` — desktop popup
- `schedule.xlsx` — one-time tasks store
- `recurring.json` — recurring tasks store