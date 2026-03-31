from openpyxl import Workbook, load_workbook
import os
from datetime import datetime

FILE_NAME = "tasks.xlsx"

# ---------------- INIT ----------------
def init_file():
    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.append(["Name", "Date", "Start", "End", "Type", "Priority"])
        wb.save(FILE_NAME)

# ---------------- VALIDATIONS ----------------
def valid_time_format(t):
    try:
        datetime.strptime(t, "%H:%M")
        return True
    except:
        return False

def valid_date_format(d):
    if d == "ALL":
        return True
    try:
        datetime.strptime(d, "%Y-%m-%d")
        return True
    except:
        return False

def get_valid_time(prompt):
    while True:
        t = input(prompt)
        if valid_time_format(t):
            return t
        print("Invalid time. Use HH:MM")

def get_valid_date(prompt):
    while True:
        d = input(prompt)
        if valid_date_format(d):
            return d
        print("Invalid date. Use YYYY-MM-DD")

def get_valid_priority():
    while True:
        p = input("Priority (High/Medium/Low): ").capitalize()
        if p in ["High", "Medium", "Low"]:
            return p
        print("Invalid priority")

# ---------------- TIME UTILS ----------------
def time_to_minutes(t):
    h, m = map(int, t.split(":"))
    return h * 60 + m

def minutes_to_time(m):
    m = m % 1440
    return f"{m//60:02d}:{m%60:02d}"

# ---------------- FILE OPS ----------------
def read_tasks():
    try:
        wb = load_workbook(FILE_NAME)
    except:
        print("Close Excel file before running")
        return []

    ws = wb.active
    tasks = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not all(row):
            continue

        name, date, start, end, t_type, priority = row

        tasks.append({
            "name": name,
            "date": date,
            "start": time_to_minutes(start),
            "end": time_to_minutes(end),
            "type": t_type,
            "priority": priority
        })

    return sorted(tasks, key=lambda x: (x["date"] != "ALL", x["date"], x["start"]))

def write_task(name, date, start, end, t_type, priority):
    wb = load_workbook(FILE_NAME)
    ws = wb.active
    ws.append([name, date, start, end, t_type, priority])
    wb.save(FILE_NAME)

# ---------------- LOGIC ----------------
def is_overlap(t1, t2):
    return t1["start"] < t2["end"] and t2["start"] < t1["end"]

def find_free_slot(tasks, date, duration):
    current = 0

    for t in tasks:
        if not (t["date"] == date or t["date"] == "ALL"):
            continue

        if t["start"] - current >= duration:
            return current, current + duration

        current = max(current, t["end"])

    return current, current + duration

# ---------------- CORE FUNCTION ----------------
def add_task(name, date, start, end, t_type, priority):
    tasks = read_tasks()

    s = time_to_minutes(start)
    e = time_to_minutes(end)

    if s == e:
        print(" Start and End cannot be same")
        return

    if s > e:
        print("Midnight crossing handled")
        e += 1440

    new_task = {
        "name": name,
        "date": date,
        "start": s,
        "end": e,
        "type": t_type,
        "priority": priority
    }

    overlaps = []
    permanent_conflicts = []

    for t in tasks:
        if (t["date"] == date or t["date"] == "ALL") and is_overlap(t, new_task):
            overlaps.append(t)
            if t["date"] == "ALL":
                permanent_conflicts.append(t)

    # No overlap
    if not overlaps:
        write_task(name, date, start, end, t_type, priority)
        print("Task added")
        return

    print("Overlap detected")

    duration = e - s

    # Permanent conflict
    if permanent_conflicts:
        print("Permanent conflict → rescheduling")
        ns, ne = find_free_slot(tasks, date, duration)
        print(f"Rescheduled: {minutes_to_time(ns)} - {minutes_to_time(ne)}")

        write_task(
            name,
            date,
            minutes_to_time(ns),
            minutes_to_time(ne),
            t_type,
            priority
        )
        return

    #  High priority override
    if priority == "High":
        print(" High priority → added anyway")
        write_task(name, date, start, end, t_type, priority)
        return

    # Auto reschedule
    print(" Auto-rescheduling...")
    ns, ne = find_free_slot(tasks, date, duration)

    print(f"Rescheduled: {minutes_to_time(ns)} - {minutes_to_time(ne)}")

    write_task(
        name,
        date,
        minutes_to_time(ns),
        minutes_to_time(ne),
        t_type,
        priority
    )

# ---------------- MAIN LOOP ----------------
init_file()

while True:
    print("\n1. Add Permanent Task")
    print("2. Add Temporary Task")
    print("3. Exit")

    # safe input
    while True:
        try:
            ch = int(input("Choice: "))
            if ch in [1, 2, 3]:
                break
        except:
            pass
        print("Enter 1, 2 or 3")

    if ch == 1:
        name = input("Task name: ")
        start = get_valid_time("Start (HH:MM): ")
        end = get_valid_time("End (HH:MM): ")
        priority = get_valid_priority()

        add_task(name, "ALL", start, end, "Permanent", priority)

    elif ch == 2:
        name = input("Task name: ")
        date = get_valid_date("Date (YYYY-MM-DD): ")
        start = get_valid_time("Start (HH:MM): ")
        end = get_valid_time("End (HH:MM): ")
        priority = get_valid_priority()

        add_task(name, date, start, end, "Temporary", priority)

    else:
        print(" Exiting...")
        break