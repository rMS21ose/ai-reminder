from groq import Groq

def get_ai_summary(tasks):
    if not tasks:
        return "Good morning! You have no tasks scheduled for today. Enjoy your free day!"

    import os
    client = Groq(api_key=os.environ.get("GROQ_API_KEY", "your-actual-key-here"))

    task_lines = ""
    for t in tasks:
        line = f"- {t['task']} at {t['time']} (Priority: {t['priority']})"
        if t['notes']:
            line += f" — Note: {t['notes']}"
        task_lines += line + "\n"

    prompt = f"""You are a warm and friendly morning reminder assistant.
Here are today's tasks for the user:

{task_lines}
Write a short, encouraging morning reminder message that covers all the tasks above.
Keep it to 2-3 sentences maximum. Be warm, friendly and motivating.
Do not use bullet points — write it as natural flowing sentences."""

    response = client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[
            {"role": "user", "content": prompt}
        ],
        max_tokens=300
    )

    return response.choices[0].message.content


if __name__ == "__main__":
    test_tasks = [
        {"task": "Send project email", "time": "5:00 PM", "priority": "High", "notes": "To client team"},
        {"task": "Check and reply to emails", "time": "8:30 AM", "priority": "High", "notes": ""},
        {"task": "Team sync meeting", "time": "10:00 AM", "priority": "Medium", "notes": "Join Zoom link"}
    ]

    print("Sending tasks to Groq...")
    summary = get_ai_summary(test_tasks)
    print("\nAI response:")
    print(summary)