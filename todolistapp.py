import os
import tkinter as tk
from tkinter import messagebox
import openpyxl

EXCEL_FILE = r"C:\Users\ADMIN\Downloads\minipr2.xlsx"
editing_row = None  # Stores the exact Excel row number being edited


# Create Excel file with headers if it doesn't exist
def init_excel():
  if not os.path.exists(EXCEL_FILE):
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Tasks"
    sheet.append(["Task Name", "Date", "Time", "Priority", "Status"])
    wb.save(EXCEL_FILE)


# Create main window
app = tk.Tk()
app.geometry("950x780")
app.title("TO-DO LIST APPLICATION")
app.configure(bg="lightblue")

# Title
tk.Label(
    app,
    text="MY TO-DO LIST",
    bg="black",
    fg="white",
    font=("times new roman", 24, "bold"),
).grid(row=0, columnspan=2, pady=15)

# 1. Task Name
tk.Label(
    app,
    text="TASK NAME",
    bg="yellow",
    fg="black",
    font=("times new roman", 16, "bold"),
    width=25,
).grid(row=1, column=0, padx=20, pady=8)
task_entry = tk.Entry(app, fg="blue", font=("times new roman", 16), width=30)
task_entry.grid(row=1, column=1, padx=20)

# 2. Date
tk.Label(
    app,
    text="DATE (DD-MM-YYYY)",
    bg="yellow",
    fg="black",
    font=("times new roman", 16, "bold"),
    width=25,
).grid(row=2, column=0, padx=20, pady=8)
date_entry = tk.Entry(app, fg="blue", font=("times new roman", 16), width=30)
date_entry.grid(row=2, column=1, padx=20)

# 3. Time
tk.Label(
    app,
    text="TIME (HH:MM)",
    bg="yellow",
    fg="black",
    font=("times new roman", 16, "bold"),
    width=25,
).grid(row=3, column=0, padx=20, pady=8)
time_entry = tk.Entry(app, fg="blue", font=("times new roman", 16), width=30)
time_entry.grid(row=3, column=1, padx=20)

# 4. Priority
tk.Label(
    app,
    text="PRIORITY (High/Medium/Low)",
    bg="yellow",
    fg="black",
    font=("times new roman", 16, "bold"),
    width=25,
).grid(row=4, column=0, padx=20, pady=8)
priority_entry = tk.Entry(app, fg="blue", font=("times new roman", 16), width=30)
priority_entry.grid(row=4, column=1, padx=20)

# 5. Status
tk.Label(
    app,
    text="STATUS (Pending/Done)",
    bg="yellow",
    fg="black",
    font=("times new roman", 16, "bold"),
    width=25,
).grid(row=5, column=0, padx=20, pady=8)
status_entry = tk.Entry(app, fg="blue", font=("times new roman", 16), width=30)
status_entry.grid(row=5, column=1, padx=20)


# --- Helper Functions ---
def clear_inputs():
  task_entry.delete(0, tk.END)
  date_entry.delete(0, tk.END)
  time_entry.delete(0, tk.END)
  priority_entry.delete(0, tk.END)
  status_entry.delete(0, tk.END)


def load_tasks_to_listbox():
  task_listbox.delete(0, tk.END)
  if not os.path.exists(EXCEL_FILE):
    return
  wb = openpyxl.load_workbook(EXCEL_FILE)
  sheet = wb.active
  for row in sheet.iter_rows(min_row=2, values_only=True):
    if any(row):
      task, date, time, priority, status = row
      task_details = (
          f"Task: {task or ''} | Date: {date or ''} | Time: {time or ''} | "
          f"Priority: {priority or ''} | Status: {status or ''}"
      )
      task_listbox.insert(tk.END, task_details)


# --- Main Functions ---
def add_task():
  if editing_row is not None:
    messagebox.showwarning(
        "Edit Mode", "Please click 'SAVE CHANGES' first before adding a new task."
    )
    return

  task = task_entry.get().strip()
  date = date_entry.get().strip()
  time = time_entry.get().strip()
  priority = priority_entry.get().strip()
  status = status_entry.get().strip()

  if task == "":
    messagebox.showwarning("Input Error", "Please enter a Task Name!")
    return

  try:
    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb.active
    sheet.append([task, date, time, priority, status])
    wb.save(EXCEL_FILE)
  except PermissionError:
    messagebox.showerror(
        "File Open",
        "Please close minipr2.xlsx in Excel before adding a new task!",
    )
    return

  load_tasks_to_listbox()
  clear_inputs()


def load_selected_for_edit(event=None):
  global editing_row
  selected = task_listbox.curselection()
  if not selected:
    messagebox.showwarning("Selection Error", "Please select a task from the list first.")
    return

  index = selected[0]
  editing_row = index + 2  # Excel rows start at 2 (row 1 is headers)

  wb = openpyxl.load_workbook(EXCEL_FILE)
  sheet = wb.active

  clear_inputs()
  task_entry.insert(0, str(sheet.cell(row=editing_row, column=1).value or ""))
  date_entry.insert(0, str(sheet.cell(row=editing_row, column=2).value or ""))
  time_entry.insert(0, str(sheet.cell(row=editing_row, column=3).value or ""))
  priority_entry.insert(0, str(sheet.cell(row=editing_row, column=4).value or ""))
  status_entry.insert(0, str(sheet.cell(row=editing_row, column=5).value or ""))

  edit_btn.config(text="SAVE CHANGES", bg="darkorange")


def handle_edit_button():
  global editing_row

  # If not currently editing, load the selected task into the boxes
  if editing_row is None:
    load_selected_for_edit()
    return

  # If already editing, save the modified values back to Excel
  task = task_entry.get().strip()
  date = date_entry.get().strip()
  time = time_entry.get().strip()
  priority = priority_entry.get().strip()
  status = status_entry.get().strip()

  if task == "":
    messagebox.showwarning("Input Error", "Task Name cannot be empty!")
    return

  try:
    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb.active
    sheet.cell(row=editing_row, column=1, value=task)
    sheet.cell(row=editing_row, column=2, value=date)
    sheet.cell(row=editing_row, column=3, value=time)
    sheet.cell(row=editing_row, column=4, value=priority)
    sheet.cell(row=editing_row, column=5, value=status)
    wb.save(EXCEL_FILE)
  except PermissionError:
    messagebox.showerror(
        "File Open",
        "Please close minipr2.xlsx in Excel before saving changes!",
    )
    return

  load_tasks_to_listbox()
  clear_inputs()
  editing_row = None
  edit_btn.config(text="EDIT SELECTED", bg="orange")
  messagebox.showinfo("Updated", "Task updated successfully!")


def view_all_tasks():
  load_tasks_to_listbox()
  os.startfile(EXCEL_FILE)


def delete_task():
  if editing_row is not None:
    messagebox.showwarning(
        "Edit Mode", "Finish saving your edits before deleting a task."
    )
    return

  selected = task_listbox.curselection()
  if not selected:
    messagebox.showwarning("Selection Error", "Please select a task to delete.")
    return

  index = selected[0]
  try:
    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb.active
    sheet.delete_rows(index + 2)
    wb.save(EXCEL_FILE)
    load_tasks_to_listbox()
  except PermissionError:
    messagebox.showerror(
        "File Open",
        "Please close minipr2.xlsx in Excel before deleting a task!",
    )


# --- Buttons ---
button_frame = tk.Frame(app, bg="lightblue")
button_frame.grid(row=6, columnspan=2, pady=15)

tk.Button(
    button_frame,
    text="ADD TASK",
    bg="green",
    fg="white",
    font=("times new roman", 14, "bold"),
    command=add_task,
).grid(row=0, column=0, padx=8)

edit_btn = tk.Button(
    button_frame,
    text="EDIT SELECTED",
    bg="orange",
    fg="white",
    font=("times new roman", 14, "bold"),
    command=handle_edit_button,
)
edit_btn.grid(row=0, column=1, padx=8)

tk.Button(
    button_frame,
    text="VIEW ALL TASKS",
    bg="blue",
    fg="white",
    font=("times new roman", 14, "bold"),
    command=view_all_tasks,
).grid(row=0, column=2, padx=8)

tk.Button(
    button_frame,
    text="DELETE SELECTED",
    bg="red",
    fg="white",
    font=("times new roman", 14, "bold"),
    command=delete_task,
).grid(row=0, column=3, padx=8)

# --- Task List Display ---
tk.Label(
    app,
    text="YOUR TASKS (Click or Double-Click a task to edit):",
    bg="lightblue",
    fg="black",
    font=("times new roman", 16, "bold"),
).grid(row=7, columnspan=2, pady=5)

task_listbox = tk.Listbox(
    app,
    width=85,
    height=10,
    font=("times new roman", 13),
    bg="white",
    fg="black",
    selectbackground="yellow",
    selectforeground="black",
    exportselection=False,  # Keeps highlight visible while typing in Entry boxes
)
task_listbox.grid(row=8, columnspan=2, padx=20, pady=10)
task_listbox.bind("<Double-Button-1>", load_selected_for_edit)

# Initialize Excel file and load existing tasks on startup
init_excel()
load_tasks_to_listbox()

app.mainloop()
