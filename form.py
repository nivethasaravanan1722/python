import tkinter as tk
from tkinter import messagebox
from openpyxl import Workbook, load_workbook
import os
root = tk.Tk()
root.title("Registration Form")
root.geometry("750x600")
root.configure(bg="#cce6ff")
excel_file = "student_data.xlsx"
if not os.path.exists(excel_file):
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Email", "Number", "Branch", "Year", "Interests"])
    wb.save(excel_file)
def make_label(text, x, y):
    tk.Label(root, text=text, bg="#cce6ff",
             font=("Arial", 12)).place(x=x, y=y)
make_label("Enter your Name:", 50, 40)
make_label("Enter your Email:", 50, 100)
make_label("Enter your Number:", 50, 160)
make_label("Select your Branch:", 50, 220)
make_label("Select your Year:", 50, 290)
make_label("Area of Interest:", 50, 360)
name_entry = tk.Entry(root, width=25)
name_entry.place(x=220, y=40)
email_entry = tk.Entry(root, width=25)
email_entry.place(x=220, y=100)
number_entry = tk.Entry(root, width=25)
number_entry.place(x=220, y=160)
branches = ["CSE", "IT", "EEE", "EIE", "CSD", "MECH-AIDS", "AIML"]
branch_var = tk.StringVar(value="CSE")
branch_menu = tk.OptionMenu(root, branch_var, *branches)
branch_menu.place(x=220, y=220)
years = ["1st Year", "2nd Year", "3rd Year", "4th Year"]
year_var = tk.StringVar(value="1st Year")
y_pos = 290
for year in years:
    tk.Radiobutton(root, text=year, variable=year_var,
                   value=year, bg="#cce6ff").place(x=220, y=y_pos)
    y_pos += 25
interests = ["FULL STACK", "CLOUD COMPUTING", "CYBER SECURITY",
             "DATA ANALYST", "WEB ENGINEERING"]
interest_vars = []
y_pos = 360
for interest in interests:
    var = tk.IntVar()
    interest_vars.append((interest, var))
    tk.Checkbutton(root, text=interest, variable=var,
                   bg="#cce6ff").place(x=220, y=y_pos)
    y_pos += 25
def submit():
    name = name_entry.get()
    email = email_entry.get()
    number = number_entry.get()
    branch = branch_var.get()
    year = year_var.get()
    selected_interests = [interest for interest, var in interest_vars if var.get() == 1]
    interest_str = ", ".join(selected_interests)
    wb = load_workbook(excel_file)
    ws = wb.active
    ws.append([name, email, number, branch, year, interest_str])
    wb.save(excel_file)
    messagebox.showinfo(
        "Saved!",
        "Your data has been saved to Excel successfully!"
    )
submit_btn = tk.Button(root, text="SUBMIT", width=10, command=submit)
submit_btn.place(x=320, y=520)
root.mainloop()

