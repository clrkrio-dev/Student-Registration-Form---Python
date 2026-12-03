"""Student Registration Form - modern Tkinter UI (Excel edition).

The Excel storage logic and admin login are unchanged; only the interface is
restyled with the shared light theme in ``modern_ui.py``.
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import tkinter as tk
from tkinter import ttk, filedialog
from tkinter.messagebox import showwarning, showinfo, showerror
from PIL import Image, ImageTk
import openpyxl

import modern_ui as ui
from course_data import COURSE_SUBJECT

# --------------------------------------------------------------- workbook ---
file_path = r"C:\Users\johnc\Documents\Student Registration Form.xlsx"
if not os.path.exists(file_path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append([
        "Student Number", "Student Name", "Father Name", "Mother Name",
        "Date of Birth", "Mobile Number", "Email Address", "Password", "Gender",
        "Course-Subject", "Photo", "Address",
    ])
    workbook.save(file_path)

workbook = openpyxl.load_workbook(file_path)
sheet = workbook.active

ADMIN_USERNAME = "admin"
ADMIN_PASSWORD = "12345"

# ------------------------------------------------------------------ window --
root = tk.Tk()
root.title("Student Registration Form")
root.geometry("460x520")
root.resizable(False, False)
ui.setup(root)

# -------------------------------------------------------------- login card --
login_frame = tk.Frame(root, bg=ui.BG)
login_frame.pack(fill="both", expand=True)

login_card = ui.card(login_frame)
login_card.pack(padx=28, pady=42, fill="both", expand=True)

badge = tk.Label(
    login_card, text="SR", font=ui.FONT_BADGE, bg=ui.PRIMARY,
    fg="#FFFFFF", width=3, height=2,
)
badge.pack(pady=(30, 12))
tk.Label(login_card, text="Admin Login", font=ui.FONT_HEADING, bg=ui.CARD, fg=ui.TEXT).pack()
tk.Label(
    login_card,
    text="Sign in to manage student records",
    font=ui.FONT_SMALL,
    bg=ui.CARD,
    fg=ui.MUTED,
).pack(pady=(2, 22))

login_fields = tk.Frame(login_card, bg=ui.CARD)
login_fields.pack(fill="x", padx=28)

tk.Label(
    login_fields, text="Username", font=ui.FONT_LABEL, bg=ui.CARD, fg=ui.TEXT, anchor="w"
).pack(fill="x")
username_entry = ui.entry(login_fields, width=26)
ui.add_placeholder(username_entry, "admin")
username_entry.pack(pady=(4, 14))

tk.Label(
    login_fields, text="Password", font=ui.FONT_LABEL, bg=ui.CARD, fg=ui.TEXT, anchor="w"
).pack(fill="x")
password_frame = tk.Frame(login_fields, bg=ui.CARD)
password_frame.pack(fill="x")
password_entry = ui.entry(password_frame, width=20, show="*")
password_entry.pack(side="left", pady=(4, 0))
password_entry.focus()


def toggle_password():
    if password_entry.cget("show") == "*":
        password_entry.config(show="")
        show_btn.config(text="Hide")
    else:
        password_entry.config(show="*")
        show_btn.config(text="Show")


show_btn = ui.button(
    password_frame,
    "Show",
    toggle_password,
    variant="secondary",
    width=7,
    tip="Toggle password visibility",
)
show_btn.pack(side="left", padx=(6, 0), pady=(4, 0))


def login():
    user = ui.text(username_entry)
    pwd = password_entry.get()
    if not user or not pwd:
        showwarning("Missing", "Please fill all fields")
        return
    if user == ADMIN_USERNAME and pwd == ADMIN_PASSWORD:
        showinfo("Success", "Login Successful!")
        open_dashboard()
    else:
        showerror("Error", "Invalid Username or Password")


ui.button(
    login_card,
    "Login",
    login,
    variant="primary",
    width=18,
    tip="Sign in with your admin credentials",
).pack(pady=(22, 8))
tk.Label(
    login_card,
    text="Authorized staff only",
    font=ui.FONT_SMALL,
    bg=ui.CARD,
    fg=ui.MUTED,
).pack(pady=(0, 20))
password_entry.bind("<Return>", lambda event: login())

# -------------------------------------------------------------- dashboard --
dashboard = tk.Frame(root, bg=ui.BG)
dashboard.pack_forget()


def open_dashboard():
    login_frame.pack_forget()
    root.title("Student Registration Form")
    root.geometry("1280x760")
    root.minsize(1080, 680)
    root.resizable(True, True)
    dashboard.pack(fill="both", expand=True)
    set_status("Signed in. Ready to manage records.", "success")
    load_treeview()


ui.header(
    dashboard,
    "Student Registration",
    "Add, review and manage student records in one clean workspace",
)

workspace = tk.Frame(dashboard, bg=ui.BG)
workspace.pack(fill="both", expand=True, padx=18)

left_column = tk.Frame(workspace, bg=ui.BG)
left_column.pack(side="left", fill="both", expand=True, padx=(0, 12))
right_column = tk.Frame(workspace, bg=ui.BG, width=560)
right_column.pack(side="right", fill="both")
right_column.pack_propagate(False)

_, form_inner = ui.scroll_area(left_column)
form_card = ui.card(form_inner)
form_card.pack(fill="x", padx=2, pady=2)

tk.Label(
    form_card, text="Student Details", font=ui.FONT_TITLE, bg=ui.CARD, fg=ui.TEXT
).pack(anchor="w", padx=16, pady=(16, 2))
tk.Label(
    form_card,
    text="Fill in the fields below, then choose a course and its subjects.",
    font=ui.FONT_SMALL,
    bg=ui.CARD,
    fg=ui.MUTED,
).pack(anchor="w", padx=16)


def validate_input(new_value):
    return new_value.isdigit() or new_value == ""


vcmd = (form_card.register(validate_input), "%P")
placeholders = []


def placeholder(entry, text):
    ui.add_placeholder(entry, text)
    placeholders.append((entry, text))
    return entry


ui.section(form_card, "Student information")

row = ui.form_row(form_card, "Student Number")
Number_entry = ui.add(row, ui.entry(row, width=24, validate="key", validatecommand=vcmd))
placeholder(Number_entry, "e.g. 2024001")
ui.tooltip(Number_entry, "Numeric student ID used to identify each record.")

row = ui.form_row(form_card, "Student Name")
Name_entry_1 = ui.add(row, ui.entry(row, width=18))
placeholder(Name_entry_1, "First Name")
Name_entry_2 = ui.add(row, ui.entry(row, width=18))
placeholder(Name_entry_2, "Last Name")

row = ui.form_row(form_card, "Father Name")
Father_entry = ui.add(row, ui.entry(row, width=34))

row = ui.form_row(form_card, "Mother Name")
Mother_entry = ui.add(row, ui.entry(row, width=34))

row = ui.form_row(form_card, "Date of Birth")
Day_entry = ui.add(row, ui.entry(row, width=5))
placeholder(Day_entry, "Day")
Month_entry = ui.add(row, ui.entry(row, width=7))
placeholder(Month_entry, "Month")
Year_entry = ui.add(row, ui.entry(row, width=9))
placeholder(Year_entry, "Year")
ui.add(
    row,
    tk.Label(row, text="(DD/MM/YY)", font=("Segoe UI", 9, "italic"), bg=ui.CARD, fg=ui.MUTED),
)

row = ui.form_row(form_card, "Contact Number")
Code_entry = ui.add(row, ui.entry(row, width=7))
placeholder(Code_entry, "+63")
Phone_entry = ui.add(row, ui.entry(row, width=20, validate="key", validatecommand=vcmd))
placeholder(Phone_entry, "9123456789")

row = ui.form_row(form_card, "Email Address")
Email_entry = ui.add(row, ui.entry(row, width=34))
placeholder(Email_entry, "student@example.com")

row = ui.form_row(form_card, "Password")
Password_entry = ui.add(row, ui.entry(row, width=28, show="*"))


def Button_password():
    if Password_entry.cget("show") == "*":
        Password_entry.config(show="")
        Password_Button.config(text="Hide")
    else:
        Password_entry.config(show="*")
        Password_Button.config(text="Show")


Password_Button = ui.add(
    row,
    ui.button(
        row, "Show", Button_password, variant="secondary", width=7,
        tip="Toggle password visibility",
    ),
)

ui.section(form_card, "Personal details")
row = ui.form_row(form_card, "Gender")
Selected_option = tk.StringVar(value="Male")
ttk.Radiobutton(
    row, text="Male", value="Male", variable=Selected_option, style="Modern.TRadiobutton"
).pack(side="left", padx=(0, 16))
ttk.Radiobutton(
    row, text="Female", value="Female", variable=Selected_option, style="Modern.TRadiobutton"
).pack(side="left")

ui.section(form_card, "Academic information")
row = ui.form_row(form_card, "Course")
IT_var = tk.IntVar()
CS_var = tk.IntVar()
COE_var = tk.IntVar()
ELE_var = tk.IntVar()
all_var = (IT_var, CS_var, COE_var, ELE_var)
all_course = ["IT", "CS", "COE", "ELE"]


def check_selected(selected_var):
    for var in all_var:
        if var != selected_var:
            var.set(0)
    update_combobox()


for var, course_name in zip(all_var, all_course):
    ttk.Checkbutton(
        row, text=course_name, variable=var,
        command=lambda v=var: check_selected(v), style="Modern.TCheckbutton",
    ).pack(side="left", padx=(0, 14))

row = ui.form_row(form_card, "Year Level")
Box = ttk.Combobox(row, width=28, height=20, state="readonly", style="Modern.TCombobox")
Box.set("Select year level")
ui.add(row, Box)
ui.tooltip(Box, "Pick the year level to load its subjects below.")

row = ui.form_row(form_card, "Subjects")
list_frame = tk.Frame(row, bg=ui.CARD)
ui.add(row, list_frame)
Listbox = ui.listbox(list_frame, height=7, width=46)
Listbox.pack(side="left")
subject_scrollbar = ttk.Scrollbar(
    list_frame, orient="vertical", command=Listbox.yview, style="Modern.Vertical.TScrollbar"
)
subject_scrollbar.pack(side="right", fill="y")
Listbox.config(yscrollcommand=subject_scrollbar.set)
ui.tooltip(Listbox, "Ctrl-click to select several subjects.")


def update_combobox():
    Box.set("Select year level")
    Listbox.delete(0, tk.END)
    selected_course = ""
    for var, course_name in zip(all_var, all_course):
        if var.get() == 1:
            selected_course = course_name
            break
    if selected_course == "":
        Box["values"] = []
        return
    Box["values"] = [
        f"{selected_course}-{year}"
        for year in ("1st Year", "2nd Year", "3rd Year", "4th Year")
    ]


def show_subjects(event):
    Listbox.delete(0, tk.END)
    val = Box.get()
    if val in ("", "Select year level"):
        return
    course, year = val.split("-", 1)
    for subject in COURSE_SUBJECT.get(course, {}).get(year, []):
        Listbox.insert(tk.END, subject)


Box.bind("<<ComboboxSelected>>", show_subjects)

ui.section(form_card, "Photo and address")
row = ui.form_row(form_card, "Student Photo")
preview_box = tk.Frame(
    row, bg=ui.PRIMARY_SOFT, width=76, height=76,
    highlightthickness=1, highlightbackground=ui.BORDER,
)
preview_box.pack_propagate(False)
Photo_label_preview = tk.Label(
    preview_box, text="No photo", font=ui.FONT_SMALL, bg=ui.PRIMARY_SOFT, fg=ui.MUTED
)
Photo_label_preview.pack(fill="both", expand=True)
ui.add(row, preview_box)
Photo_var = tk.StringVar()


def open_file():
    filepath = filedialog.askopenfilename(
        title="Select Student Photo",
        filetypes=[("Image Files", "*.png;*.jpg;*.jpeg;*.gif")],
    )
    if filepath:
        Photo_var.set(filepath)
        File_label.config(text=os.path.basename(filepath), fg=ui.TEXT)
        img = Image.open(filepath)
        img = img.resize((72, 72))
        photo_img = ImageTk.PhotoImage(img)
        Photo_label_preview.image = photo_img
        Photo_label_preview.config(image=photo_img, text="")
    else:
        Photo_var.set("")
        File_label.config(text="No file chosen", fg=ui.MUTED)
        Photo_label_preview.config(image="", text="No photo")


ui.add(
    row,
    ui.button(
        row, "Choose File", open_file, variant="secondary",
        tip="Select a JPG, PNG or GIF photo of the student",
    ),
)
File_label = tk.Label(row, text="No file chosen", font=ui.FONT_SMALL, bg=ui.CARD, fg=ui.MUTED)
ui.add(row, File_label)

row = ui.form_row(form_card, "Address")
Studentaddress_entry = ui.add(row, ui.entry(row, width=34))

action_row = ui.form_row(form_card, "Actions")

# ------------------------------------------------------------ records card --
records_card = ui.card(right_column)
records_card.pack(fill="both", expand=True)
tk.Label(
    records_card, text="Student Records", font=ui.FONT_HEADING, bg=ui.CARD, fg=ui.TEXT
).pack(anchor="w", padx=16, pady=(14, 0))
tk.Label(
    records_card,
    text="Click any row to load it back into the form.",
    font=ui.FONT_SMALL,
    bg=ui.CARD,
    fg=ui.MUTED,
).pack(anchor="w", padx=16)

search_row = tk.Frame(records_card, bg=ui.CARD)
search_row.pack(fill="x", padx=16, pady=12)
Search_entry = ui.search_field(search_row, "Search ID, name or course", 22)
Search_entry.pack(side="left")
def reset_search():
    ui.fill(Search_entry, "")
    Search_entry.event_generate("<FocusOut>")
    load_treeview()


ui.add(
    search_row,
    ui.button(
        search_row, "Reset", reset_search,
        variant="ghost", tip="Clear the search and show every record",
    ),
    padx=(6, 0),
)

COLUMNS = (
    "StudentNumber", "StudentName", "FatherName", "MotherName", "DateOfBirth",
    "MobileNumber", "EmailAddress", "Password", "Gender", "CourseSubject", "Address",
)
HEADINGS = (
    "ID", "Name", "Father", "Mother", "DOB", "Mobile",
    "Email", "Password", "Gender", "Course / Subjects", "Address",
)
WIDTHS = (90, 140, 120, 120, 90, 120, 170, 90, 80, 220, 160)
Student_Tree = ui.tree(records_card, COLUMNS, HEADINGS, WIDTHS)

_, set_status = ui.status_bar(root, "Ready")
photo_refs = {}


def load_treeview(filter_text=""):
    global photo_refs
    for item in Student_Tree.get_children():
        Student_Tree.delete(item)
    photo_refs = {}
    workbook = openpyxl.load_workbook(file_path)
    sheet = workbook.active
    filter_text = "" if ui.is_placeholder(Search_entry) else str(filter_text).lower().strip()
    count = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        row_data = (row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7], row[8], row[9], row[11])
        if filter_text:
            if (filter_text not in str(row[0]).lower()
                    and filter_text not in str(row[1]).lower()
                    and filter_text not in str(row[9]).lower()):
                continue
        img_obj = None
        photo_path = row[10]
        if photo_path and os.path.exists(str(photo_path)):
            img = Image.open(str(photo_path))
            img = img.resize((44, 44))
            img_obj = ImageTk.PhotoImage(img)
        item = Student_Tree.insert("", tk.END, values=row_data, image=img_obj)
        if img_obj:
            photo_refs[item] = img_obj
        count += 1
    set_status(f"Showing {count} record(s)", "info" if filter_text else "ready")


def search_tree(event):
    load_treeview(Search_entry.get())


Search_entry.bind("<KeyRelease>", search_tree)


def clear_form():
    for entry, text_value in placeholders:
        ui.fill(entry, text_value)
    for entry in (Father_entry, Mother_entry, Phone_entry, Password_entry, Studentaddress_entry):
        ui.fill(entry, "")
    for var in all_var:
        var.set(0)
    Selected_option.set("Male")
    Box.set("Select year level")
    Listbox.delete(0, tk.END)
    File_label.config(text="No file chosen", fg=ui.MUTED)
    Photo_label_preview.config(image="", text="No photo")
    Photo_var.set("")
    set_status("Form cleared", "ready")


def form_values():
    first = ui.text(Name_entry_1)
    last = ui.text(Name_entry_2)
    course = Box.get()
    if course != "Select year level":
        selected_subjects = ", ".join([Listbox.get(i) for i in Listbox.curselection()])
        course_subject = f"{course}: {selected_subjects}"
    else:
        course_subject = ""
    dob_parts = [ui.text(Day_entry), ui.text(Month_entry), ui.text(Year_entry)]
    return {
        "number": ui.text(Number_entry),
        "name": f"{first} {last}".strip(),
        "father": ui.text(Father_entry),
        "mother": ui.text(Mother_entry),
        "dob": "/".join(dob_parts) if all(dob_parts) else "",
        "mobile": f"{ui.text(Code_entry)}{ui.text(Phone_entry)}",
        "email": ui.text(Email_entry),
        "password": ui.text(Password_entry),
        "gender": Selected_option.get(),
        "course_subject": course_subject,
        "photo": Photo_var.get(),
        "address": ui.text(Studentaddress_entry),
    }


def submit_student():
    values = form_values()
    workbook = openpyxl.load_workbook(file_path)
    sheet = workbook.active
    sheet.append([
        values["number"], values["name"], values["father"], values["mother"],
        values["dob"], values["mobile"], values["email"], values["password"],
        values["gender"], values["course_subject"], values["photo"], values["address"],
    ])
    workbook.save(file_path)
    load_treeview()
    showinfo("Success", "Student Added Successfully!")
    clear_form()
    set_status(f"Student {values['number']} added", "success")


def update_student():
    selected_item = Student_Tree.selection()
    if not selected_item:
        showwarning("Warning", "Please select a student to update")
        return
    values = Student_Tree.item(selected_item)["values"]
    data = form_values()
    workbook = openpyxl.load_workbook(file_path)
    sheet = workbook.active
    for row in sheet.iter_rows(min_row=2):
        if str(row[0].value) == str(values[0]):
            row[0].value = data["number"]
            row[1].value = data["name"]
            row[2].value = data["father"]
            row[3].value = data["mother"]
            row[4].value = data["dob"]
            row[5].value = data["mobile"]
            row[6].value = data["email"]
            row[7].value = data["password"]
            row[8].value = data["gender"]
            row[9].value = data["course_subject"]
            row[10].value = data["photo"]
            row[11].value = data["address"]
            break
    workbook.save(file_path)
    load_treeview()
    showinfo("Success", "Student Updated Successfully!")
    clear_form()
    set_status(f"Student {values[0]} updated", "success")


def on_tree_select(event):
    selected_item = Student_Tree.selection()
    if not selected_item:
        return
    values = Student_Tree.item(selected_item)["values"]
    ui.fill(Number_entry, values[0])
    full_name = str(values[1] or "").split(" ")
    ui.fill(Name_entry_1, full_name[0] if full_name else "")
    ui.fill(Name_entry_2, " ".join(full_name[1:]) if len(full_name) > 1 else "")
    ui.fill(Father_entry, values[2])
    ui.fill(Mother_entry, values[3])
    dob = str(values[4] or "")
    day, month, year = (dob.split("/") + ["", "", ""])[:3]
    ui.fill(Day_entry, day)
    ui.fill(Month_entry, month)
    ui.fill(Year_entry, year)
    mobile = str(values[5] or "")
    if mobile.startswith("+63"):
        ui.fill(Code_entry, "+63")
        ui.fill(Phone_entry, mobile[3:])
    else:
        ui.fill(Code_entry, "")
        ui.fill(Phone_entry, mobile)
    ui.fill(Email_entry, values[6])
    ui.fill(Password_entry, values[7])
    Selected_option.set(values[8] or "Male")

    course_subject = str(values[9] or "")
    for var, course_name in zip(all_var, all_course):
        var.set(1 if course_subject.startswith(course_name) else 0)
    update_combobox()
    if ":" in course_subject:
        course_part, subjects_part = course_subject.split(":", 1)
        Box.set(course_part.strip())
        show_subjects(None)
        Listbox.selection_clear(0, tk.END)
        subjects = [s.strip() for s in subjects_part.split(",")]
        for i in range(Listbox.size()):
            if Listbox.get(i) in subjects:
                Listbox.selection_set(i)
    else:
        Box.set("Select year level")
        Listbox.delete(0, tk.END)
    Photo_var.set(values[10] or "")
    ui.fill(Studentaddress_entry, values[11])
    if Photo_var.get() and os.path.exists(Photo_var.get()):
        img = Image.open(Photo_var.get())
        img = img.resize((72, 72))
        photo_img = ImageTk.PhotoImage(img)
        Photo_label_preview.image = photo_img
        Photo_label_preview.config(image=photo_img, text="")
    else:
        Photo_label_preview.config(image="", text="No photo")
    set_status(f"Loaded {values[0]} into the form", "info")


Student_Tree.bind("<<TreeviewSelect>>", on_tree_select)

ui.add(
    action_row,
    ui.button(action_row, "Submit", submit_student, variant="primary", tip="Save this student to the workbook"),
)
ui.add(
    action_row,
    ui.button(action_row, "Update", update_student, variant="secondary", tip="Update the selected record"),
)
ui.add(
    action_row,
    ui.button(action_row, "Clear", clear_form, variant="ghost", tip="Reset the form to its defaults"),
)

root.mainloop()
