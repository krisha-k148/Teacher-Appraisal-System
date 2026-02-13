# login.py
import tkinter as tk
from tkinter import messagebox
from pathlib import Path
import subprocess
import sys
from PIL import Image, ImageTk

PROJECT_ROOT = Path(__file__).resolve().parents[0]
ASSETS = PROJECT_ROOT / "assets"
SRC = PROJECT_ROOT / "src"

def load_image_or_placeholder(path: Path, size=(350, 250)):
    """Load image (PIL) and convert to PhotoImage; fallback to plain placeholder."""
    try:
        img = Image.open(path)
    except Exception:
        img = Image.new("RGB", size, (240, 240, 240))
    img = img.convert("RGBA")
    img = img.resize(size, Image.LANCZOS)
    return ImageTk.PhotoImage(img)

def signin(user_var, pass_var, root_window):
    username = user_var.get().strip()
    password = pass_var.get().strip()
    if username == "admin" and password == "1234":
        try:
            root_window.destroy()
        except Exception:
            pass
        # launch main_page.py as separate process to avoid multiple Tk roots in one process
        main_path = SRC / "main_page.py"
        if not main_path.exists():
            messagebox.showerror("Error", f"Main page not found at {main_path}")
            return
        try:
            subprocess.Popen([sys.executable, str(main_path)])
        except Exception as e:
            messagebox.showerror("Error", f"Cannot open main page: {e}")
    elif username == "" and password == "":
        messagebox.showerror("Error", "All fields required")
    else:
        messagebox.showerror("Error", "Invalid username or password")

def show_login_window():
    root = tk.Tk()
    root.title("Login")
    root.geometry("900x520")
    root.configure(bg="#fff")
    root.resizable(True, True)

    # Left illustrative image
    img_path = ASSETS / "login.png"
    left_img = load_image_or_placeholder(img_path, size=(420, 350))
    tk.Label(root, image=left_img, bg="white").place(x=20, y=60)
    root.left_img = left_img

    # Frame for login controls
    frame = tk.Frame(root, width=380, height=350, bg="white")
    frame.place(x=460, y=80)

    heading = tk.Label(frame, text="Sign in", fg="#57a1f8", bg="white",
                       font=("Microsoft YaHei UI Light", 23, "bold"))
    heading.place(x=120, y=10)

    user_var = tk.StringVar(value="")
    pass_var = tk.StringVar(value="")

    user_entry = tk.Entry(frame, textvariable=user_var, width=28, border=0, bg="white",
                          font=("Microsoft YaHei UI Light", 11))
    user_entry.place(x=30, y=80)
    tk.Frame(frame, width=295, height=2, bg="black").place(x=25, y=107)

    pass_entry = tk.Entry(frame, textvariable=pass_var, width=28, border=0, bg="white",
                          show="*", font=("Microsoft YaHei UI Light", 11))
    pass_entry.place(x=30, y=150)
    tk.Frame(frame, width=295, height=2, bg="black").place(x=30, y=177)

    signin_btn = tk.Button(frame, text="Sign in", bg="#57a1f8", fg="white", border=0, width=39,
                           pady=7, command=lambda: signin(user_var, pass_var, root))
    signin_btn.place(x=35, y=204)

    # Small logo on bottom-right of window
    logo_path = ASSETS / "logo.png"
    logo_img = load_image_or_placeholder(logo_path, size=(120, 120))
    tk.Label(root, image=logo_img, bg="white").place(x=760, y=360)
    root.logo_img = logo_img

    # Accessibility: focus username
    user_entry.focus_set()

    root.mainloop()

if __name__ == "__main__":
    show_login_window()
