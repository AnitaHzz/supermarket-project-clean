import tkinter as tk
from tkinter import messagebox
from PIL import Image, ImageTk, ImageEnhance
from openpyxl import Workbook, load_workbook
import os

# ------------------------------
# Simple Supermarket App (English)
# ------------------------------
# Files expected next to this script:
# users_data.xlsx, stock_data.xlsx, main_bg.jpg, default.jpg,
# chips.jpg, cake.jpg, juice.jpg, cola.jpg, puff.jpg, snack.jpg, cookie.jpg, yogurt.jpg
# ------------------------------

APP_TITLE = "Supermarket"
USERS_FILE = "users_data.xlsx"
STOCK_FILE = "stock_data.xlsx"
BG_FILE = "main_bg.jpg"
DEFAULT_IMG = "default.jpg"

# Admin credentials (hard-coded like original)
ADMIN_USER = "kousar123"
ADMIN_PASS = "123456"

PRODUCT_IMAGE_MAP = {
    "Salted Chips": "chips.jpg",
    "Herb Chips": "chips.jpg",
    "Gossip Candy": "snack.jpg",
    "Cake": "cake.jpg",
    "Yogurt Drink": "yogurt.jpg",
    "Cola": "cola.jpg",
    "Puff Snack": "puff.jpg",
    "ChiToz": "cookie.jpg"
}

# Utility: ensure stock file exists with headers
def ensure_stock_file():
    if not os.path.exists(STOCK_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Inventory"
        ws.append(["Product", "Quantity", "Price"])
        # example default stock (keeps program runnable)
        defaults = [
            ("Salted Chips", 20, 8000),
            ("Herb Chips", 15, 9000),
            ("Gossip Candy", 30, 3500),
            ("Cake", 10, 15000),
            ("Yogurt Drink", 25, 7000),
            ("Cola", 20, 9000),
            ("Puff Snack", 18, 4500),
            ("ChiToz", 22, 6000),
        ]
        for p, q, pr in defaults:
            ws.append([p, q, pr])
        wb.save(STOCK_FILE)

# Utility: ensure users file exists
def ensure_users_file():
    if not os.path.exists(USERS_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Users"
        ws.append(["Username", "Password"])
        wb.save(USERS_FILE)

# Load inventory into dict
def load_inventory():
    ensure_stock_file()
    wb = load_workbook(STOCK_FILE)
    ws = wb["Inventory"]
    inv = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        name = row[0]
        try:
            qty = int(row[1])
        except Exception:
            qty = 0
        try:
            price = float(row[2])
        except Exception:
            price = 0.0
        inv[name] = {"qty": qty, "price": price}
    return inv

# Save inventory dict back to file
def save_inventory_dict(inv):
    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory"
    ws.append(["Product", "Quantity", "Price"])
    for name, data in inv.items():
        ws.append([name, data["qty"], data["price"]])
    wb.save(STOCK_FILE)

# Add new user to file
def add_user(username, password):
    ensure_users_file()
    wb = load_workbook(USERS_FILE)
    ws = wb.active
    ws.append([username, password])
    wb.save(USERS_FILE)

# Check user credentials
def check_user(username, password):
    ensure_users_file()
    wb = load_workbook(USERS_FILE)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == username and str(row[1]) == str(password):
            return True
    return False

# ---------- GUI ----------

root = tk.Tk()
root.title(APP_TITLE)
root.geometry("600x500")
root.resizable(False, False)

# Background
if os.path.exists(BG_FILE):
    try:
        bg_img = Image.open(BG_FILE).resize((600, 500))
        enhancer = ImageEnhance.Brightness(bg_img)
        bg_img = enhancer.enhance(0.35)
        bg_photo = ImageTk.PhotoImage(bg_img)
    except Exception:
        bg_photo = None
else:
    bg_photo = None

canvas = tk.Canvas(root, width=600, height=500)
canvas.pack(fill="both", expand=True)
if bg_photo:
    canvas.create_image(0, 0, image=bg_photo, anchor="nw")
else:
    canvas.configure(bg="#FFEFD5")  # fallback background

# Title
title_label = tk.Label(root, text=APP_TITLE, font=("Arial", 24, "bold"), bg="#FFB07C", fg="white")
canvas.create_window(300, 50, window=title_label)

# Username / Password fields
username_label = tk.Label(root, text="Username", font=("Arial", 14), bg="#FFDAC1", fg="#663300")
username_entry = tk.Entry(root, font=("Arial", 13), bd=2, bg="#FFF1E6", fg="#663300")

password_label = tk.Label(root, text="Password", font=("Arial", 14), bg="#FFDAC1", fg="#663300")
password_entry = tk.Entry(root, show="*", font=("Arial", 13), bd=2, bg="#FFF1E6", fg="#663300")

canvas.create_window(150, 160, window=username_label)
canvas.create_window(350, 160, window=username_entry)
canvas.create_window(150, 220, window=password_label)
canvas.create_window(350, 220, window=password_entry)

status_label = tk.Label(root, text="", font=("Arial", 12), bg="#FFEFD5")

# ---------- Admin panel ----------
def open_admin_panel():
    inv_win = tk.Toplevel()
    inv_win.title("Inventory Manager")
    inv_win.geometry("520x620")
    inv_win.configure(bg="#FFF5E6")

    tk.Label(inv_win, text="Enter stock and price for each product", font=("Arial", 14), bg="#FFD2A6").pack(pady=12)

    inventory = load_inventory()
    products = list(inventory.keys())

    qty_entries = {}
    price_entries = {}

    header_qty = tk.Label(inv_win, text="Quantity", bg="#FFB07C", font=("Arial", 12))
    header_price = tk.Label(inv_win, text="Price (Toman)", bg="#FFB07C", font=("Arial", 12))
    header_qty.place(x=260, y=60)
    header_price.place(x=360, y=60)

    for i, p in enumerate(products):
        y = 100 + i * 50
        lbl = tk.Label(inv_win, text=p, font=("Arial", 12), bg="#FFF5E6")
        lbl.place(x=20, y=y)

        q_ent = tk.Entry(inv_win, width=8, bg="#FFF1E6", bd=2)
        q_ent.place(x=250, y=y)
        q_ent.insert(0, str(inventory[p]["qty"]))
        qty_entries[p] = q_ent

        pr_ent = tk.Entry(inv_win, width=8, bg="#FFF1E6", bd=2)
        pr_ent.place(x=350, y=y)
        pr_ent.insert(0, str(int(inventory[p]["price"])))
        price_entries[p] = pr_ent

    def save_changes():
        for name in products:
            try:
                q = int(qty_entries[name].get())
            except:
                q = 0
            try:
                pr = float(price_entries[name].get())
            except:
                pr = 0.0
            inventory[name]["qty"] = q
            inventory[name]["price"] = pr
        save_inventory_dict(inventory)
        messagebox.showinfo("Saved", "Inventory updated successfully.")
        inv_win.destroy()

    save_btn = tk.Button(inv_win, text="Save Inventory", font=("Arial", 14), bg="#FF8C42", fg="white", bd=0, command=save_changes)
    save_btn.place(x=200, y=520)

# ---------- Customer / Purchase window ----------
def open_store_window(username_display):
    inv = load_inventory()
    store = tk.Toplevel()
    store.title(f"Welcome to {APP_TITLE}")
    store.geometry("720x650")
    store.configure(bg="#FFF7EE")

    header = tk.Label(store, text=f"Welcome, {username_display}", font=("Arial", 18), bg="#FFB07C", fg="white")
    header.pack(pady=10)

    # Container
    container = tk.Frame(store, bg="#FFF7EE")
    container.pack(padx=10, pady=10)

    product_vars = {}
    qty_entries = {}
    stored_photos = []

    cols = 4
    for idx, (name, data) in enumerate(inv.items()):
        r = idx // cols
        c = idx % cols

        frame = tk.Frame(container, bg="#FFF7EE", bd=1, relief="raised")
        frame.grid(row=r, column=c, padx=10, pady=10)

        imgfile = PRODUCT_IMAGE_MAP.get(name, DEFAULT_IMG)
        if not os.path.exists(imgfile):
            imgfile = DEFAULT_IMG if os.path.exists(DEFAULT_IMG) else None

        if imgfile:
            try:
                im = Image.open(imgfile).resize((90, 90))
                ph = ImageTk.PhotoImage(im)
                stored_photos.append(ph)
                tk.Label(frame, image=ph, bg="#FFF7EE").pack(pady=(6, 4))
            except Exception:
                tk.Label(frame, text="[Image]", bg="#FFF7EE").pack(pady=(6,4))
        else:
            tk.Label(frame, text="[Image]", bg="#FFF7EE").pack(pady=(6,4))

        price_text = f"Toman {int(data['price']):,}"
        tk.Label(frame, text=price_text, font=("Arial", 11), bg="#FFF7EE", fg="#663300").pack()

        var = tk.BooleanVar()
        product_vars[name] = var
        tk.Checkbutton(frame, text=name, variable=var, bg="#FFEFD5", font=("Arial", 12)).pack(pady=(4,0))

        qty_frame = tk.Frame(frame, bg="#FFF7EE")
        qty_frame.pack(pady=(6,4))
        tk.Label(qty_frame, text="Qty:", font=("Arial", 11), bg="#FFF7EE").pack(side="right", padx=3)
        q_ent = tk.Entry(qty_frame, width=5, justify="center", bg="#FFF1E6", bd=2)
        q_ent.pack(side="left")
        qty_entries[name] = q_ent

    def checkout():
        over = []
        bought = []
        total = 0
        # refresh inventory
        current_inv = load_inventory()
        for name, sel in product_vars.items():
            if sel.get():
                try:
                    q = int(qty_entries[name].get())
                except:
                    q = 0
                if q <= 0:
                    # ignore zero or negative
                    continue
                if name not in current_inv:
                    over.append(f"{name} (not found)")
                    continue
                if q > current_inv[name]["qty"]:
                    over.append(f"{name} (ordered {q} / stock {current_inv[name]['qty']})")
                else:
                    price = current_inv[name]["price"]
                    bought.append(f"{name} x{q} - {int(price*q):,} Toman")
                    total += q * price
                    current_inv[name]["qty"] -= q

        if over:
            messagebox.showwarning("Stock Error", "Some items exceed stock:\n" + "\n".join(over))
            return

        # Save updated stock
        save_inventory_dict(current_inv)

        if bought:
            invoice_text = "Items purchased:\n" + "\n".join(bought) + f"\n\nTotal: {int(total):,} Toman"
            messagebox.showinfo("Invoice", invoice_text)
        else:
            messagebox.showinfo("No items", "No valid items were selected.")

    checkout_btn = tk.Button(store, text="Checkout", font=("Arial", 14), bg="#FF8C42", fg="white", bd=0, command=checkout)
    checkout_btn.pack(side="bottom", pady=20)

# ---------- Authentication handlers ----------
def handle_login():
    username = username_entry.get().strip()
    password = password_entry.get().strip()

    if username == "" or password == "":
        status_label.config(text="Please enter username and password.", fg="#CC3300")
        status_label.place(x=200, y=280)
        return

    # Admin login shortcut
    if username == ADMIN_USER and password == ADMIN_PASS:
        status_label.config(text="Admin login successful.", fg="#006400")
        status_label.place(x=200, y=280)
        open_admin_panel()
        return

    # normal user
    if check_user(username, password):
        status_label.config(text="Login successful ✅", fg="#006400")
        status_label.place(x=220, y=280)
        open_store_window(username)
    else:
        status_label.config(text="User not found or wrong password ❌", fg="#8B0000")
        status_label.place(x=170, y=280)

def open_signup_window():
    su = tk.Toplevel()
    su.title("Sign Up")
    su.geometry("520x380")
    su.configure(bg="#FFF5E6")

    tk.Label(su, text="Create a new account", font=("Arial", 18), bg="#FFB07C", fg="white").pack(pady=16)

    frame = tk.Frame(su, bg="#FFF5E6")
    frame.pack(pady=20)

    tk.Label(frame, text="Username:", font=("Arial", 14), bg="#FFF5E6").grid(row=0, column=0, padx=10, pady=10)
    un_ent = tk.Entry(frame, font=("Arial", 13), bg="#FFF1E6", bd=2)
    un_ent.grid(row=0, column=1, padx=10, pady=10)

    tk.Label(frame, text="Password:", font=("Arial", 14), bg="#FFF5E6").grid(row=1, column=0, padx=10, pady=10)
    pw_ent = tk.Entry(frame, show="*", font=("Arial", 13), bg="#FFF1E6", bd=2)
    pw_ent.grid(row=1, column=1, padx=10, pady=10)

    def do_signup():
        u = un_ent.get().strip()
        p = pw_ent.get().strip()
        if not u or not p:
            messagebox.showwarning("Empty", "Please fill username and password.")
            return
        add_user(u, p)
        messagebox.showinfo("Signed up", "Account created successfully ✅")
        su.destroy()

    tk.Button(su, text="Sign Up", font=("Arial", 14), bg="#FFB07C", fg="white", bd=0, command=do_signup).pack(pady=20)

# Buttons on main window
login_btn = tk.Button(root, text="Login", font=("Arial", 14), bg="#FFB07C", fg="white", bd=0, width=14, command=handle_login)
signup_btn = tk.Button(root, text="Sign Up", font=("Arial", 14), bg="#FF8C42", fg="white", bd=0, width=14, command=open_signup_window)

canvas.create_window(180, 330, window=login_btn)
canvas.create_window(420, 330, window=signup_btn)

# Ensure files exist for first-run
ensure_users_file()
ensure_stock_file()

root.mainloop()
