# src/main_page.py
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter.ttk import Combobox
from pathlib import Path
from PIL import Image, ImageTk
import openpyxl
from openpyxl import Workbook
import os
import re
import subprocess
import sys

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = PROJECT_ROOT / "data"
DATA_DIR.mkdir(exist_ok=True)
WORKBOOK = DATA_DIR / "teacher_data.xlsx"
IMAGES_DIR = PROJECT_ROOT / "teacher_images"
IMAGES_DIR.mkdir(exist_ok=True)
ASSETS = PROJECT_ROOT / "assets"
SRC = PROJECT_ROOT / "src"

# Ensure workbook with header exists (same layout used by graph module)
def ensure_workbook():
    if not WORKBOOK.exists():
        wb = Workbook()
        sheet = wb.active
        headers = ["TEACHER ID", "DATE OF REGISTRATION", "NAME", "GENDER", "SUBJECT",
                   "QUALIFICATION", "EMIRATES ID", "ADDRESS", "DATE OF BIRTH", "DEPARTMENT", "SCHOOL HOUSE"]
        sheet.append(headers)
        wb.save(WORKBOOK)

ensure_workbook()

def load_image_for_label(path: Path, size=(190,190)):
    try:
        img = Image.open(path).convert("RGB")
    except Exception:
        default = ASSETS / "profile.png"
        if default.exists():
            img = Image.open(default).convert("RGB")
        else:
            img = Image.new("RGB", size, (200,200,200))
    img = img.resize(size, Image.LANCZOS)
    return ImageTk.PhotoImage(img)

# placeholder behavior for helpful hints in entries
def add_placeholder(entry: tk.Entry, text: str, fg_placeholder="#777", fg_text="#000"):
    def on_focus_in(event):
        if entry.get() == text:
            entry.delete(0, tk.END)
            entry.config(fg=fg_text)
    def on_focus_out(event):
        if entry.get().strip() == "":
            entry.insert(0, text)
            entry.config(fg=fg_placeholder)
    entry.insert(0, text)
    entry.config(fg=fg_placeholder)
    entry.bind("<FocusIn>", on_focus_in)
    entry.bind("<FocusOut>", on_focus_out)

def is_valid_date(s: str):
    return bool(re.fullmatch(r"\d{2}-\d{2}-\d{4}", s.strip()))

def is_valid_emirates_id(s: str):
    s = s.strip()
    return bool(re.fullmatch(r"[0-9\-]{6,}", s))

def load_teacher_names_from_workbook():
    if not WORKBOOK.exists():
        return []
    wb = openpyxl.load_workbook(WORKBOOK, read_only=True)
    sheet = wb.active
    names_set = set()
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row and len(row) >= 3 and row[2]:
            names_set.add(str(row[2]))
    wb.close()
    return sorted(names_set)

def main():
    root = tk.Tk()
    root.title("Teacher Appraisal System")
    root.geometry("1200x700")
    root.config(bg="#06283D")
    root.resizable(True, True)

    # Top red band
    tk.Label(root, text="TEACHER REGISTRATION", bg="#c36464", fg="white",
             font=("Arial", 20, "bold")).pack(side=tk.TOP, fill=tk.X)

    # Top search + buttons
    top_search_var = tk.StringVar()
    search_entry = tk.Entry(root, textvariable=top_search_var, bd=2, font=("arial", 16))
    search_entry.place(x=30, y=70, width=820, height=34)
    tk.Button(root, text="SEARCH", width=12, bg="#68ddfa",
              command=lambda: find_from_search(top_search_var)).place(x=870, y=68)
    tk.Button(root, text="ANALYSIS", width=12, bg="#68ddfa",
              command=lambda: run_analysis()).place(x=990, y=68)

    # Variables
    TID = tk.StringVar()
    date_var = tk.StringVar()
    name = tk.StringVar()
    gender = tk.StringVar()
    subject = tk.StringVar()
    Q = tk.StringVar()
    EID = tk.StringVar()
    address = tk.StringVar()
    DOB = tk.StringVar()
    dept = tk.StringVar()
    house = tk.StringVar()

    # ID and date
    tk.Label(root, text="Teacher ID:", bg="#06283D", fg="white", font=("Arial",10,"bold")).place(x=30, y=110)
    ent_tid = tk.Entry(root, textvariable=TID, width=10)
    ent_tid.place(x=105, y=110)
    tk.Label(root, text="Date of Registration:", bg="#06283D", fg="white", font=("Arial",10,"bold")).place(x=300, y=110)
    ent_date = tk.Entry(root, textvariable=date_var, width=12)
    ent_date.place(x=440, y=110)
    add_placeholder(ent_date, "DD-MM-YYYY")

    # Center LabelFrame with details
    obj = tk.LabelFrame(root, text="TEACHER DETAILS", font=20, bd=2, width=900, bg="#EDEDED", fg="#06283D",
                        height=250, relief=tk.GROOVE)
    obj.place(x=30, y=140)

    # Fields inside
    tk.Label(obj, text="NAME:", font="arial 11", bg="#EDEDED", fg="#06283D").place(x=10, y=10)
    ent_name = tk.Entry(obj, textvariable=name, width=20)
    ent_name.place(x=110, y=10)

    tk.Label(obj, text="QUALIFICATIONS:", font="arial 11", bg="#EDEDED", fg="#06283D").place(x=300, y=10)
    ent_Q = tk.Entry(obj, textvariable=Q, width=28)
    ent_Q.place(x=430, y=10)
    add_placeholder(ent_Q, "e.g. BEd / MEd / Business Administration")

    tk.Label(obj, text="GENDER:", font="arial 11", bg="#EDEDED", fg="#06283D").place(x=10, y=50)
    gender_box = Combobox(obj, values=['MALE', 'FEMALE', 'OTHER'], width=17, state='readonly', textvariable=gender)
    gender_box.place(x=110, y=50)
    gender.set("MALE")

    tk.Label(obj, text="SUBJECT:", font="arial 11", bg="#EDEDED", fg="#06283D").place(x=300, y=50)
    ent_subject = tk.Entry(obj, textvariable=subject, width=20)
    ent_subject.place(x=430, y=50)
    add_placeholder(ent_subject, "e.g. Mathematics / English")

    tk.Label(obj, text="ADDRESS:", font="arial 11", bg="#EDEDED", fg="#06283D").place(x=10, y=90)
    ent_address = tk.Entry(obj, textvariable=address, width=25)
    ent_address.place(x=110, y=90)
    add_placeholder(ent_address, "e.g. Zayed Road, Abu Dhabi")

    tk.Label(obj, text="EMIRATES ID:", font="arial 11", bg="#EDEDED", fg="#06283D").place(x=300, y=90)
    ent_eid = tk.Entry(obj, textvariable=EID, width=22)
    ent_eid.place(x=430, y=90)
    add_placeholder(ent_eid, "e.g. 784-XXXX-XXXXXXX-X")

    tk.Label(obj, text="DATE OF BIRTH:", font="arial 11", bg="#EDEDED", fg="#06283D").place(x=10, y=130)
    ent_dob = tk.Entry(obj, textvariable=DOB, width=12)
    ent_dob.place(x=140, y=130)
    add_placeholder(ent_dob, "DD-MM-YYYY")

    tk.Label(obj, text="DEPARTMENT:", font="arial 11", bg="#EDEDED", fg="#06283D").place(x=300, y=130)
    ent_dept = tk.Entry(obj, textvariable=dept, width=28)
    ent_dept.place(x=430, y=130)
    add_placeholder(ent_dept, "e.g. Commerce / Science")

    tk.Label(obj, text="SCHOOL HOUSE:", font="arial 11", bg="#EDEDED", fg="#06283D").place(x=10, y=170)
    house_box = Combobox(obj, values=['SAPPHIRE', 'RUBY', 'EMERALD', 'DIAMOND'], width=17, state='readonly', textvariable=house)
    house_box.place(x=140, y=170)
    house.set("SAPPHIRE")

    # Right side image and vertical buttons
    right_frame = tk.Frame(root, width=200, height=520, bg="#06283D")
    right_frame.place(x=1000, y=140)

    pic_frame = tk.Frame(right_frame, bd=3, bg="black", width=160, height=160, relief=tk.GROOVE)
    pic_frame.place(x=20, y=10)
    default_profile = ASSETS / "profile.png"
    photo_img = load_image_for_label(default_profile, size=(150,150))
    pic_label = tk.Label(pic_frame, bg="black", image=photo_img)
    pic_label.image = photo_img
    pic_label.place(x=5, y=5)

    # Functions: image upload, clear, save, search, run_analysis
    def showimage():
        filename = filedialog.askopenfilename(initialdir=os.getcwd(), title="Select Image File",
                                              filetypes=(("JPG File", "*.jpg"), ("PNG File", "*.png"), ("All files", "*.*")))
        if filename:
            try:
                img = Image.open(filename).convert("RGB")
                img = img.resize((150,150), Image.LANCZOS)
                teacher_id = TID.get().strip() or "profile"
                save_path = IMAGES_DIR / f"{teacher_id}.jpg"
                img.save(save_path, "JPEG")
                photo = ImageTk.PhotoImage(img)
                pic_label.config(image=photo)
                pic_label.image = photo
            except Exception as e:
                messagebox.showerror("Error", f"Cannot open image: {e}")

    def clear_fields():
        TID.set("")
        date_var.set("")
        name.set("")
        subject.set("")
        Q.set("")
        EID.set("")
        address.set("")
        DOB.set("")
        dept.set("")
        house.set("SAPPHIRE")
        # reset placeholders
        ent_date.delete(0, tk.END); add_placeholder(ent_date, "DD-MM-YYYY")
        ent_Q.delete(0, tk.END); add_placeholder(ent_Q, "e.g. BEd / MEd / Business Administration")
        ent_subject.delete(0, tk.END); add_placeholder(ent_subject, "e.g. Mathematics / English")
        ent_address.delete(0, tk.END); add_placeholder(ent_address, "e.g. Zayed Road, Abu Dhabi")
        ent_eid.delete(0, tk.END); add_placeholder(ent_eid, "e.g. 784-XXXX-XXXXXXX-X")
        ent_dob.delete(0, tk.END); add_placeholder(ent_dob, "DD-MM-YYYY")
        ent_dept.delete(0, tk.END); add_placeholder(ent_dept, "e.g. Commerce / Science")
        photo = load_image_for_label(ASSETS / "profile.png", size=(150,150))
        pic_label.config(image=photo)
        pic_label.image = photo

    def save():
        T1 = TID.get().strip()
        R1 = date_var.get().strip()
        N1 = name.get().strip()
        if R1 == "DD-MM-YYYY":
            R1 = ""
        if not (T1 and R1 and N1):
            messagebox.showerror("Error", "Teacher ID, Date of Registration and Name are required")
            return
        if not is_valid_date(R1):
            messagebox.showerror("Error", "Date of Registration must be DD-MM-YYYY")
            return
        dob_value = DOB.get().strip()
        if dob_value and dob_value != "DD-MM-YYYY" and not is_valid_date(dob_value):
            messagebox.showerror("Error", "Date of Birth must be DD-MM-YYYY or left blank")
            return
        eid_value = EID.get().strip()
        if eid_value and eid_value != "e.g. 784-XXXX-XXXXXXX-X" and not is_valid_emirates_id(eid_value):
            messagebox.showerror("Error", "Emirates ID appears invalid (digits and hyphens only)")
            return
        wb = openpyxl.load_workbook(WORKBOOK)
        sheet = wb.active
        ids = [str(row[0].value) for row in sheet.iter_rows(min_row=2) if row[0].value]
        if T1 in ids:
            messagebox.showerror("Error", "Teacher ID already exists")
            wb.close()
            return
        new_row = [T1, R1, N1, gender.get(), subject.get(), Q.get(), EID.get(), address.get(), DOB.get(), dept.get(), house.get()]
        sheet.append(new_row)
        wb.save(WORKBOOK)
        wb.close()
        messagebox.showinfo("Info", "Teacher data saved successfully")
        clear_fields()

    def find_from_search(search_var_or_str):
        text = search_var_or_str.get().strip() if hasattr(search_var_or_str, "get") else str(search_var_or_str).strip()
        if not text:
            messagebox.showinfo("Info", "Enter name to search")
            return
        wb = openpyxl.load_workbook(WORKBOOK)
        sheet = wb.active
        found = False
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if row[2] and str(row[2]).lower() == text.lower():
                TID.set(row[0] or "")
                date_var.set(row[1] or "")
                name.set(row[2] or "")
                gender.set(row[3] or "MALE")
                subject.set(row[4] or "")
                Q.set(row[5] or "")
                EID.set(row[6] or "")
                address.set(row[7] or "")
                DOB.set(row[8] or "")
                dept.set(row[9] or "")
                house.set(row[10] or "SAPPHIRE")
                img_path = IMAGES_DIR / f"{row[0]}.jpg"
                if img_path.exists():
                    photo = load_image_for_label(img_path, size=(150,150))
                    pic_label.config(image=photo)
                    pic_label.image = photo
                else:
                    photo = load_image_for_label(ASSETS / "profile.png", size=(150,150))
                    pic_label.config(image=photo)
                    pic_label.image = photo
                found = True
                break
        wb.close()
        if not found:
            messagebox.showinfo("Info", "Teacher not found")

    def run_analysis():
        # Launch the analysis window as a separate process (same as your earlier approach)
        try:
            analysis_path = SRC / "graph_python.py"
            if not analysis_path.exists():
                messagebox.showerror("Error", f"Analysis file not found at {analysis_path}")
                return
            subprocess.Popen([sys.executable, str(analysis_path)])
        except Exception as e:
            messagebox.showerror("Error", f"Cannot open analysis: {e}")

    # Right-side vertical buttons
    tk.Button(right_frame, text="upload", width=18, height=2, bg="#bfe9f2", command=showimage).place(x=20, y=180)
    tk.Button(right_frame, text="Save", width=18, height=2, bg="#9ef08b", command=save).place(x=20, y=230)
    tk.Button(right_frame, text="reset", width=18, height=2, bg="#ffb6b6", command=clear_fields).place(x=20, y=280)
    tk.Button(right_frame, text="Exit", width=18, height=2, bg="#8f8f8f", command=root.quit).place(x=20, y=330)

    tk.Button(right_frame, text="Search", width=18, height=2, bg="#68ddfa",
              command=lambda: find_from_search(name)).place(x=20, y=380)
    tk.Button(right_frame, text="Analysis", width=18, height=2, bg="#68ddfa",
              command=run_analysis).place(x=20, y=430)

    ent_tid.focus_set()

    root.mainloop()

if __name__ == "__main__":
    main()