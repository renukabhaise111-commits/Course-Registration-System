import tkinter as tk
from tkinter import ttk, messagebox
import openpyxl
import os

FILE_NAME = "course_registration.xlsx"

# Course fees
COURSE_FEES = {
    "Python": 3000,
    "Java": 4000,
    "C++": 3500,
    "Web Development": 5000,
    "Data Science": 7000,
    "Machine Learning": 8000
}

# Create Excel file if it does not exist
if not os.path.exists(FILE_NAME):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Registrations"

    sheet.append([
        "Student Name",
        "Course",
        "Duration",
        "Fees"
    ])

    workbook.save(FILE_NAME)


# Main window
root = tk.Tk()
root.title("Course Registration System")
root.geometry("850x600")
root.configure(bg="#EAF2F8")


# Heading
title = tk.Label(
    root,
    text="COURSE REGISTRATION SYSTEM",
    font=("Arial", 20, "bold"),
    bg="#1F4E79",
    fg="white",
    pady=15
)
title.pack(fill="x")


# Form frame
form = tk.Frame(root, bg="#EAF2F8", padx=20, pady=20)
form.pack(fill="x")


# Student Name
tk.Label(
    form, text="Student Name:",
    font=("Arial", 11, "bold"),
    bg="#EAF2F8"
).grid(row=0, column=0, padx=10, pady=10)

name_entry = tk.Entry(form, width=30, font=("Arial", 11))
name_entry.grid(row=0, column=1, padx=10, pady=10)


# Course Dropdown
tk.Label(
    form, text="Course:",
    font=("Arial", 11, "bold"),
    bg="#EAF2F8"
).grid(row=1, column=0, padx=10, pady=10)

course_box = ttk.Combobox(
    form,
    values=list(COURSE_FEES.keys()),
    state="readonly",
    width=27
)
course_box.grid(row=1, column=1, padx=10, pady=10)


# Duration Dropdown
tk.Label(
    form, text="Duration:",
    font=("Arial", 11, "bold"),
    bg="#EAF2F8"
).grid(row=2, column=0, padx=10, pady=10)

duration_box = ttk.Combobox(
    form,
    values=["3 Months", "6 Months", "1 Year"],
    state="readonly",
    width=27
)
duration_box.grid(row=2, column=1, padx=10, pady=10)


# Fees
tk.Label(
    form, text="Fees:",
    font=("Arial", 11, "bold"),
    bg="#EAF2F8"
).grid(row=3, column=0, padx=10, pady=10)

fees_entry = tk.Entry(form, width=30, font=("Arial", 11))
fees_entry.grid(row=3, column=1, padx=10, pady=10)
fees_entry.config(state="readonly")


# Automatically fill fees
def calculate_fees(event=None):
    course = course_box.get()

    if course in COURSE_FEES:
        fees_entry.config(state="normal")
        fees_entry.delete(0, tk.END)
        fees_entry.insert(0, COURSE_FEES[course])
        fees_entry.config(state="readonly")


course_box.bind("<<ComboboxSelected>>", calculate_fees)


# Load Excel data into table
def load_data():
    for row in tree.get_children():
        tree.delete(row)

    workbook = openpyxl.load_workbook(FILE_NAME)
    sheet = workbook.active

    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            tree.insert("", tk.END, values=row)

    workbook.close()


# Clear form
def clear_form():
    name_entry.delete(0, tk.END)
    course_box.set("")
    duration_box.set("")

    fees_entry.config(state="normal")
    fees_entry.delete(0, tk.END)
    fees_entry.config(state="readonly")


# Save registration
def save_data():
    name = name_entry.get().strip()
    course = course_box.get()
    duration = duration_box.get()
    fees = fees_entry.get()

    if name == "" or course == "" or duration == "":
        messagebox.showwarning(
            "Warning",
            "Please fill all fields!"
        )
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    sheet = workbook.active

    sheet.append([name, course, duration, fees])
    workbook.save(FILE_NAME)
    workbook.close()

    messagebox.showinfo(
        "Success",
        "Registration saved successfully!"
    )

    load_data()
    clear_form()


# View all registrations
def view_data():
    load_data()


# Search registration
def search_data():
    search_name = name_entry.get().strip().lower()

    if search_name == "":
        messagebox.showwarning(
            "Warning",
            "Enter student name to search!"
        )
        return

    found = False

    for row in tree.get_children():
        tree.delete(row)

    workbook = openpyxl.load_workbook(FILE_NAME)
    sheet = workbook.active

    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0] and search_name in str(row[0]).lower():
            tree.insert("", tk.END, values=row)
            found = True

    workbook.close()

    if not found:
        messagebox.showinfo(
            "Search",
            "Student not found!"
        )


# Delete selected registration
def delete_data():
    selected = tree.selection()

    if not selected:
        messagebox.showwarning(
            "Warning",
            "Please select a record to delete!"
        )
        return

    values = tree.item(selected[0], "values")

    confirm = messagebox.askyesno(
        "Confirm",
        "Do you want to delete this record?"
    )

    if confirm:
        workbook = openpyxl.load_workbook(FILE_NAME)
        sheet = workbook.active

        for row in range(2, sheet.max_row + 1):
            excel_values = [
                sheet.cell(row, col).value
                for col in range(1, 5)
            ]

            if tuple(str(v) for v in excel_values) == tuple(
                str(v) for v in values
            ):
                sheet.delete_rows(row, 1)
                break

        workbook.save(FILE_NAME)
        workbook.close()

        messagebox.showinfo(
            "Success",
            "Record deleted successfully!"
        )

        load_data()


# Buttons
button_frame = tk.Frame(root, bg="#EAF2F8")
button_frame.pack(pady=10)

tk.Button(
    button_frame, text="Save",
    command=save_data,
    bg="#198754", fg="white",
    width=12
).grid(row=0, column=0, padx=5)

tk.Button(
    button_frame, text="View All",
    command=view_data,
    bg="#0D6EFD", fg="white",
    width=12
).grid(row=0, column=1, padx=5)

tk.Button(
    button_frame, text="Search",
    command=search_data,
    bg="#6F42C1", fg="white",
    width=12
).grid(row=0, column=2, padx=5)

tk.Button(
    button_frame, text="Delete",
    command=delete_data,
    bg="#DC3545", fg="white",
    width=12
).grid(row=0, column=3, padx=5)

tk.Button(
    button_frame, text="Clear",
    command=clear_form,
    bg="#6C757D", fg="white",
    width=12
).grid(row=0, column=4, padx=5)


# Table frame
table_frame = tk.Frame(root, padx=20, pady=15)
table_frame.pack(fill="both", expand=True)

columns = (
    "Student Name",
    "Course",
    "Duration",
    "Fees"
)

tree = ttk.Treeview(
    table_frame,
    columns=columns,
    show="headings",
    height=10
)

for col in columns:
    tree.heading(col, text=col)
    tree.column(col, width=180, anchor="center")

tree.pack(fill="both", expand=True)


# Load records when application starts
load_data()


# Run application
root.mainloop()
