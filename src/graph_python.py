# src/graph_python.py
"""
Teacher Performance Analysis window.

Drop-in replacement for your existing graph_python.py.
This file:
 - Looks for the workbook at ../data/teacher_data.xlsx (same behavior as main_page.py)
 - Creates a two-column layout: left controls + small table, right Matplotlib plot
 - Implements save_scores(), plot_graph(), display_table(), load_teacher_names()
"""

import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
import openpyxl
import os
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from PIL import Image, ImageTk

# -------------------------
# Project paths (same pattern as your main_page.py)
# -------------------------
PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = PROJECT_ROOT / "data"
DATA_DIR.mkdir(exist_ok=True)
WORKBOOK = DATA_DIR / "teacher_data.xlsx"
ASSETS = PROJECT_ROOT / "assets"
IMAGES_DIR = PROJECT_ROOT / "teacher_images"
IMAGES_DIR.mkdir(exist_ok=True)

# Ensure workbook header (safe to call)
def ensure_workbook_headers():
    if not WORKBOOK.exists():
        wb = openpyxl.Workbook()
        sheet = wb.active
        headers = ["TEACHER ID", "DATE OF REGISTRATION", "NAME", "GENDER", "SUBJECT",
                   "QUALIFICATION", "EMIRATES ID", "ADDRESS", "DATE OF BIRTH", "DEPARTMENT", "SCHOOL HOUSE"]
        sheet.append(headers)
        wb.save(WORKBOOK)

ensure_workbook_headers()

# -------------------------
# Helpers
# -------------------------
def load_teacher_names():
    """
    Loads unique teacher names from the main workbook (same as main_page).
    Returns sorted list of names (strings).
    """
    if not WORKBOOK.exists():
        return []
    wb = openpyxl.load_workbook(WORKBOOK, read_only=True)
    sheet = wb.active
    names_set = set()
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row and len(row) >= 3 and row[2]:
            names_set.add(str(row[2]))
    wb.close()
    names = sorted(names_set)
    return names

def safe_open_image(path: Path, size=(150,150)):
    """Return a PhotoImage; fallback to placeholder if file missing."""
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

# -------------------------
# Core: save / plot / display
# -------------------------
def save_scores():
    """Save selected term scores into a per-teacher spreadsheet (workbook with teacher-named sheets)."""
    teacher_name = teacher_name_var.get().strip()
    year = int(year_var.get())
    t1 = int(term1_slider.get())
    t2 = int(term2_slider.get())
    t3 = int(term3_slider.get())

    if not teacher_name:
        messagebox.showerror("Error", "Select a Teacher Name")
        return
    if year <= 0:
        messagebox.showerror("Error", "Choose a valid Year")
        return

    # Use the workbook in data folder (works same as main_page)
    wb = openpyxl.load_workbook(WORKBOOK)

    if teacher_name not in wb.sheetnames:
        sheet = wb.create_sheet(teacher_name)
        sheet.append(['Year', 'Term 1', 'Term 2', 'Term 3'])
    else:
        sheet = wb[teacher_name]
        # Prevent duplicate year
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if row and row[0] == year:
                messagebox.showerror("Error", f"Year {year} already recorded for {teacher_name}")
                wb.close()
                return

    sheet.append([year, t1, t2, t3])
    wb.save(WORKBOOK)
    wb.close()

    messagebox.showinfo("Success", "Scores saved successfully")
    display_table()
    plot_graph()

def plot_graph():
    """Read teacher sheet and draw the Matplotlib plot into the right-hand frame."""
    teacher_name = teacher_name_var.get().strip()
    if not teacher_name:
        # clear any old plot
        for w in graph_frame.winfo_children():
            w.destroy()
        return

    if not WORKBOOK.exists():
        messagebox.showerror("Error", "No data file found")
        return

    wb = openpyxl.load_workbook(WORKBOOK, data_only=True)
    if teacher_name not in wb.sheetnames:
        wb.close()
        # clear previous
        for w in graph_frame.winfo_children():
            w.destroy()
        return

    sheet = wb[teacher_name]

    # collect rows
    years = []
    t1_list = []
    t2_list = []
    t3_list = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row and row[0] is not None:
            years.append(int(row[0]))
            t1_list.append(float(row[1]) if row[1] is not None else 0.0)
            t2_list.append(float(row[2]) if row[2] is not None else 0.0)
            t3_list.append(float(row[3]) if row[3] is not None else 0.0)

    wb.close()

    if not years:
        # nothing to plot
        for w in graph_frame.winfo_children():
            w.destroy()
        return

    # Sort by year
    combined = list(zip(years, t1_list, t2_list, t3_list))
    combined.sort()  # sorts by year
    years_sorted, t1_sorted, t2_sorted, t3_sorted = zip(*combined)

    terms = ['Term 1', 'Term 2', 'Term 3']

    # create figure
    fig, ax = plt.subplots(figsize=(6.5,5))
    for i, yr in enumerate(years_sorted):
        ax.plot(terms, [t1_sorted[i], t2_sorted[i], t3_sorted[i]],
                marker='o', label=str(yr))
    ax.set_ylim(0, 5.5)
    ax.set_ylabel("Scores")
    ax.set_title(f"Scores for {teacher_name}")
    ax.grid(True)
    ax.legend(title="Year", fontsize=8)

    # Clear previous graph frame
    for child in graph_frame.winfo_children():
        child.destroy()

    canvas = FigureCanvasTkAgg(fig, master=graph_frame)
    canvas.draw()
    widget = canvas.get_tk_widget()
    widget.pack(fill="both", expand=True)

def display_table():
    """Display the per-teacher table (year & 3 terms) in the left area under controls."""
    for widget in table_frame.winfo_children():
        widget.destroy()

    teacher_name = teacher_name_var.get().strip()
    if not teacher_name:
        return
    if not WORKBOOK.exists():
        return

    wb = openpyxl.load_workbook(WORKBOOK, data_only=True)
    if teacher_name not in wb.sheetnames:
        wb.close()
        return

    sheet = wb[teacher_name]
    cols = ['Year', 'Term 1 (Apr-Jun)', 'Term 2 (Aug-Dec)', 'Term 3 (Jan-Mar)']
    # Header
    for c, col in enumerate(cols):
        lbl = tk.Label(table_frame, text=col, borderwidth=1, relief='solid',
                       padx=6, pady=3, font=('Arial', 9, 'bold'), bg='#f2f2f2')
        lbl.grid(row=0, column=c, sticky='nsew', padx=1, pady=1)
        table_frame.grid_columnconfigure(c, weight=1)

    r = 1
    for row in sheet.iter_rows(min_row=2, values_only=True):
        for c, val in enumerate(row[:4]):
            t = "" if val is None else str(val)
            lbl = tk.Label(table_frame, text=t, borderwidth=1, relief='solid', padx=6, pady=3)
            lbl.grid(row=r, column=c, sticky='nsew', padx=1, pady=1)
        r += 1

    wb.close()

# -------------------------
# GUI Setup
# -------------------------
root = tk.Tk()
root.title("Teacher Performance Analysis")
root.geometry("1200x800")
root.minsize(1000, 600)
root.configure(bg="#f7f7f7")

# Styling variables
HEADER_BG = "#c36464"
LEFT_BG = "#f0f0f0"
FONT_NORMAL = ("Arial", 10)

# Top header band
header = tk.Label(root, text="TEACHER PERFORMANCE ANALYSIS", bg=HEADER_BG, fg="white",
                  font=("Arial", 16, "bold"), pady=8)
header.pack(side=tk.TOP, fill=tk.X)

# Main container
main = tk.Frame(root, bg=root['bg'])
main.pack(fill='both', expand=True, padx=10, pady=10)

# Left panel - controls (fixed width)
left_panel = tk.Frame(main, bg=LEFT_BG, width=380)
left_panel.pack(side=tk.LEFT, fill='y', padx=(0,10))
left_panel.pack_propagate(False)

# Controls inside left panel
teacher_name_var = tk.StringVar()
year_var = tk.IntVar(value=2024)

tk.Label(left_panel, text="Teacher Name", bg=LEFT_BG, font=FONT_NORMAL).pack(anchor='w', pady=(10,2), padx=12)
teacher_list = load_teacher_names()
teacher_dropdown = ttk.Combobox(left_panel, values=teacher_list, textvariable=teacher_name_var, state="readonly", width=35)
teacher_dropdown.pack(padx=12)
def on_teacher_change(event=None):
    display_table()
    plot_graph()
teacher_dropdown.bind("<<ComboboxSelected>>", on_teacher_change)

tk.Label(left_panel, text="Year", bg=LEFT_BG, font=FONT_NORMAL).pack(anchor='w', pady=(12,2), padx=12)
year_slider = tk.Scale(left_panel, from_=2015, to=2035, orient=tk.HORIZONTAL, variable=year_var, length=300)
year_slider.pack(padx=12, pady=2)

# Term sliders
tk.Label(left_panel, text="Term 1 Score (Apr-Jun)", bg=LEFT_BG, font=FONT_NORMAL).pack(anchor='w', pady=(12,2), padx=12)
term1_slider = tk.Scale(left_panel, from_=1, to=5, orient=tk.HORIZONTAL, length=300)
term1_slider.set(3)
term1_slider.pack(padx=12, pady=2)

tk.Label(left_panel, text="Term 2 Score (Aug-Dec)", bg=LEFT_BG, font=FONT_NORMAL).pack(anchor='w', pady=(12,2), padx=12)
term2_slider = tk.Scale(left_panel, from_=1, to=5, orient=tk.HORIZONTAL, length=300)
term2_slider.set(3)
term2_slider.pack(padx=12, pady=2)

tk.Label(left_panel, text="Term 3 Score (Jan-Mar)", bg=LEFT_BG, font=FONT_NORMAL).pack(anchor='w', pady=(12,2), padx=12)
term3_slider = tk.Scale(left_panel, from_=1, to=5, orient=tk.HORIZONTAL, length=300)
term3_slider.set(3)
term3_slider.pack(padx=12, pady=2)

save_btn = ttk.Button(left_panel, text="Save Scores", command=save_scores)
save_btn.pack(padx=12, pady=12, fill='x')

# small table area
tk.Label(left_panel, text="Scores Table", bg=LEFT_BG, font=("Arial", 11, "bold")).pack(anchor='w', padx=12, pady=(6,2))
table_frame = tk.Frame(left_panel, bg=LEFT_BG)
table_frame.pack(fill='both', expand=True, padx=12, pady=(0,6))

# criteria notes
criteria_frame = tk.Frame(left_panel, bg=LEFT_BG)
criteria_frame.pack(padx=12, pady=6, anchor='w')
criteria = [
    "5 - Excellent",
    "4 - Very Good",
    "3 - Good",
    "2 - Acceptable",
    "1 - Room for Improvement"
]
for t in criteria:
    tk.Label(criteria_frame, text=t, bg=LEFT_BG, font=("Arial", 9)).pack(anchor='w')

# Right panel - Graph (expandable)
graph_frame = tk.Frame(main, bg="white", bd=1, relief='flat')
graph_frame.pack(side=tk.RIGHT, fill='both', expand=True)

# Initial population
if teacher_list:
    teacher_dropdown.current(0)
    display_table()
    plot_graph()

# Run the window
root.mainloop()