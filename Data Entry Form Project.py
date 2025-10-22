import os
import customtkinter as ctk
from openpyxl import Workbook, load_workbook
from tkinter import messagebox

# Excel sheet creating and saving the data
excel_file = "Data Entry Form.xlsx"

def ensure_excel_header():
    """Create the Excel file with headers if it doesn't exist:"""
    if not os.path.exists(excel_file):
        wb = Workbook()
        ws = wb.active
        ws.append(["First Name", "Last Name", "Mail Adress", "Gender", "Title", "Age", "Nationality", "Registration Status", "# Completed Courses", "# Semesters"])
        wb.save(excel_file)

ensure_excel_header()

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("green")

#Error when you don't accept Terms and Conditions
def submit_button():
    """Collect form values, validate, and append them to the Excel file."""
    if accept_var.get() != "Accepted":
        messagebox.showerror("Error", "You must accept the terms and conditions before submitting.")
        return

    firstname = first_name_entry.get().strip()
    lastname = last_name_entry.get().strip()
    mail = mail_entry.get().strip()
    gender = gender_combobox.get().strip()


    title = title_combobox.get().strip()
    age_text = age_entry.get().strip()
    nationality = nationality_combobox.get().strip()

    registration_status = reg_status_var.get()
    numcourses_text = numcourses_Label_entry.get().strip()
    numsemesters_text = numsemesters_Label_entry.get().strip()

    # Basic validation
    if not firstname or not lastname:
        messagebox.showerror("Validation Error", "First Name and Last Name are required.")
        return
    
    if not mail:
        messagebox.showerror("Validation Error", "Mail Adress is required")
        return

    # Validate numeric fields
    try:
        age = int(age_text) if age_text != "" else None
        numcourses = int(numcourses_text) if numcourses_text != "" else 0
        numsemesters = int(numsemesters_text) if numsemesters_text != "" else 0
    except ValueError:
        messagebox.showerror("Validation Error", "Age, # Completed Courses and # Semesters must be integers.")
        return

    # Append to Excel
    try:
        wb = load_workbook(excel_file)
        ws = wb.active
        ws.append([
            firstname, lastname, mail, gender, title, age,
            nationality, registration_status, numcourses, numsemesters
        ])
        wb.save(excel_file)
        del wb
        messagebox.showinfo("Saved", "Data saved to Excel file.")
    except Exception as e:
        messagebox.showerror("Save Error", f"Failed to save data: {e}")

# Theme Changing
def toggle_theme():
    try:
        current_mode=ctk.get_appearance_mode()
    except Exception:
         # fallback if customtkinter API differs  
        current_mode="Light"
    # normalize to allow "dark"/"Dark"
    if str(current_mode).lower()=="dark":
        ctk.set_appearance_mode("Light")
    else:
        ctk.set_appearance_mode("Dark")


window = ctk.CTk()
window.title("Data Entry Form")

frame = ctk.CTkFrame(window)
frame.pack(padx=20, pady=20)

# User Info
user_info_frame = ctk.CTkFrame(frame)
user_info_frame.grid(row=0, column=0, padx=20, pady=10)

ctk.CTkLabel(user_info_frame, text="First Name").grid(row=0, column=0)
ctk.CTkLabel(user_info_frame, text="Last Name").grid(row=0, column=1)
ctk.CTkLabel(user_info_frame, text="Mail Adress").grid(row=0, column=2)
ctk.CTkLabel(user_info_frame, text="Gender").grid(row=0, column=3)

first_name_entry = ctk.CTkEntry(user_info_frame)
last_name_entry = ctk.CTkEntry(user_info_frame)
mail_entry = ctk.CTkEntry(user_info_frame)
gender_combobox = ctk.CTkComboBox(user_info_frame, values=[" ", "Male", "Female"])

first_name_entry.grid(row=1, column=0)
last_name_entry.grid(row=1, column=1)
mail_entry.grid(row=1, column=2)
gender_combobox.grid(row=1, column=3)

ctk.CTkLabel(user_info_frame, text="Title").grid(row=2, column=0)
ctk.CTkLabel(user_info_frame, text="Age").grid(row=2, column=1)
ctk.CTkLabel(user_info_frame, text="Nationality").grid(row=2, column=2)

title_combobox = ctk.CTkComboBox(user_info_frame, values=[" ", "Mr", "Ms", "Mrs"])
age_entry = ctk.CTkEntry(user_info_frame)
age_entry.insert(0, "18")
nationality_combobox = ctk.CTkComboBox(user_info_frame, values=[" ", "Turkish", "American", "Syrian", "Iraqi", "English", "German", "French"])

title_combobox.grid(row=3, column=0)
age_entry.grid(row=3, column=1)
nationality_combobox.grid(row=3, column=2)

# Course Info
courses_frame = ctk.CTkFrame(frame)
courses_frame.grid(row=1, column=0, sticky="news", padx=20, pady=10)

ctk.CTkLabel(courses_frame, text="Registration Status").grid(row=0, column=0)
reg_status_var = ctk.StringVar(value="Not Registered")
registered_check = ctk.CTkCheckBox(courses_frame, text="Currently Registered", variable=reg_status_var, onvalue="Registered", offvalue="Not Registered")
registered_check.grid(row=1, column=0)

ctk.CTkLabel(courses_frame, text="# Completed Courses").grid(row=0, column=1)
numcourses_Label_entry = ctk.CTkEntry(courses_frame)
numcourses_Label_entry.insert(0, "0")
numcourses_Label_entry.grid(row=1, column=1)

ctk.CTkLabel(courses_frame, text="# Semesters").grid(row=0, column=2)
numsemesters_Label_entry = ctk.CTkEntry(courses_frame)
numsemesters_Label_entry.insert(0, "0")
numsemesters_Label_entry.grid(row=1, column=2)

# Terms and Conditions
terms_frame = ctk.CTkFrame(frame)
terms_frame.grid(row=2, column=0, sticky="news", padx=20, pady=10)

accept_var = ctk.StringVar(value="Not Accepted")
terms_check = ctk.CTkCheckBox(terms_frame, text="I accept the terms and conditions", variable=accept_var, onvalue="Accepted", offvalue="Not Accepted")
terms_check.grid(row=0, column=0)

# Submit Button
submit_btn = ctk.CTkButton(frame, text="Submit", command=submit_button)
submit_btn.grid(row=3, column=0, sticky="news", padx=20, pady=10)

# Theme Switch
theme_switch = ctk.CTkSwitch(window, text="Dark/Light", command=toggle_theme)
theme_switch.pack(anchor="sw", padx=10, pady=10)

window.mainloop()