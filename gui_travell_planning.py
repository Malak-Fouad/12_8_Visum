import tkinter as tk
from tkinter import ttk
from tkcalendar import DateEntry
from datetime import datetime
from tkinter import messagebox

def plan_trip():
    start = entry_start.get()
    end = entry_end.get()
    date = date_picker.get_date().strftime("%m/%d/%Y")
    time = time_entry.get()
    mode = travel_mode.get()
    walk = max_walk.get()
    wheelchair = wheelchair_var.get()

    result = f"""
    🧭 Trip Request:
    Start: {start}
    End: {end}
    Date: {date}
    Time: {time}
    Mode: {mode}
    Max Walk: {walk} miles
    Wheelchair: {'Yes' if wheelchair else 'No'}
    """
    messagebox.showinfo("Trip Info", result)

# === Main Window ===
root = tk.Tk()
root.title("Trip Planner")
root.geometry("360x400")

# === Labels and Inputs ===
ttk.Label(root, text="Trip Options", font=("Helvetica", 14)).pack(pady=5)

ttk.Label(root, text="Start:").pack()
entry_start = ttk.Entry(root, width=30)
entry_start.pack()

ttk.Label(root, text="End:").pack()
entry_end = ttk.Entry(root, width=30)
entry_end.pack()

# === Date and Time ===
ttk.Label(root, text="Date:").pack()
date_picker = DateEntry(root, width=12, background='darkblue', foreground='white', borderwidth=2)
date_picker.set_date(datetime.today())
date_picker.pack()

ttk.Label(root, text="Time (hh:mm AM/PM):").pack()
time_entry = ttk.Entry(root, width=15)
time_entry.insert(0, datetime.now().strftime("%I:%M %p"))
time_entry.pack()

# === Travel Mode ===
ttk.Label(root, text="Travel by:").pack()
travel_mode = ttk.Combobox(root, values=["Transit", "Walk", "Bike", "Car"])
travel_mode.set("Transit")
travel_mode.pack()

# === Max Walk Distance ===
ttk.Label(root, text="Maximum walk (miles):").pack()
max_walk = ttk.Scale(root, from_=0, to=5, orient="horizontal")
max_walk.set(0.5)
max_walk.pack()

# === Wheelchair Option ===
wheelchair_var = tk.BooleanVar()
wheelchair_check = ttk.Checkbutton(root, text="Wheelchair accessible trip", variable=wheelchair_var)
wheelchair_check.pack(pady=5)

# === Plan Button ===
ttk.Button(root, text="Plan Your Trip", command=plan_trip).pack(pady=15)

root.mainloop()
