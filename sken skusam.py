import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import winsound
import csv
import os
import openpyxl

CSV_FILE = r"C:\tmp\LIS sken\ZbieranieVah.csv"
BACKUP_FILE = r"C:\tmp\LIS sken\ZbieranieVah_BACKUP.csv"
EXCEL_FILE = r"C:\tmp\LIS sken\ZbieranieVah.xlsm"
MASTER_SHEET = "MASTERDATA"

scan_done = False
selected_nas_id = None

# ===============================================================
# TOAST
# ===============================================================
def show_toast(message):
    toast = tk.Toplevel(root)
    toast.overrideredirect(True)
    toast.geometry(f"280x40+{root.winfo_x()+50}+{root.winfo_y()+root.winfo_height()-80}")
    toast.configure(bg="black")
    tk.Label(toast, text=message, fg="white", bg="black",
             font=("Segoe UI", 10)).pack(expand=True, fill="both")
    toast.after(2000, toast.destroy)

def set_status(color, text, error=False):
    entry_qr.configure(background=color)
    status_label.config(text=text, foreground="red" if error else "green")

# ===============================================================
# MASTERDATA – NAS OPTIONS BY SAP
# ===============================================================
def get_nas_options_by_sap(sap, entry_qr):
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True, keep_vba=True)
    sh = wb[MASTER_SHEET]

    after_star = entry_qr.split("*")[1]
    two_digits = after_star[3:5]
    result = two_digits[1] if two_digits[0] == "0" else two_digits

    #print(result)

    options = []
    for r in sh.iter_rows(min_row=2, max_col=10, values_only=True):
        if str(r[2]) == str(sap):
            if str(r[6]) == str(result):
                options.append({
                    "id": r[0],
                    "cav": r[4],
                    "imm": r[6],
                    "min": r[7],
                    "max": r[8],
                    "part": r[5]
                })

    wb.close()
    return options

# ===============================================================
# NAS SELECTION WINDOW
# ===============================================================
def ask_nas_selection(nas_list):
    dialog = tk.Toplevel(root)
    dialog.title("Výber NAS")
    dialog.geometry("675x450")
    dialog.configure(bg="#3e3e3e")
    dialog.grab_set()

    tk.Label(dialog, text="Vyber NAS variant",
             font=("Segoe UI", 18, "bold"),
             fg="yellow", bg="#3e3e3e").pack(pady=10)

    lb = tk.Listbox(dialog, font=("Segoe UI", 14), width=100, height=10)
    lb.pack(pady=10)

    for n in nas_list:
        lb.insert(tk.END, f"{n['id']} | CAV {n['cav']} | IMM {n['imm']} | {n['min']}–{n['max']} | {n['part']}")

    result = {"value": None}

    def confirm():
        sel = lb.curselection()
        if sel:
            result["value"] = nas_list[sel[0]]
            dialog.destroy()

    tk.Button(dialog, text="POTVRDIŤ",
              font=("Segoe UI", 16, "bold"),
              bg="#4caf50", fg="white",
              command=confirm).pack(pady=20)

    dialog.wait_window()
    return result["value"]

# ===============================================================
# WEIGHT LIMITS BY NAS
# ===============================================================
def compute_weight_limits_by_nas(nas_id):
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True, keep_vba=True)
    sh = wb[MASTER_SHEET]

    for r in sh.iter_rows(min_row=2, max_col=10, values_only=True):
        if r[0] == nas_id:
            wb.close()
            return r[7], r[8]

    wb.close()
    return None, None

# ===============================================================
# CSV HELPERS
# ===============================================================
def find_qr_in_csv(qr):
    if not os.path.exists(CSV_FILE):
        return None
    with open(CSV_FILE, newline="", encoding="utf-8") as f:
        for row in csv.reader(f):
            if row and row[0] == qr:
                return row
    return None

def backup_old_row(row):
    exists = os.path.exists(BACKUP_FILE)
    with open(BACKUP_FILE, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if not exists:
            w.writerow(["QR", "SAP", "LAST_UPDATE", "CAV", "IMM", "WEIGHT", "NAS", "BACKUP_TIME"])
        w.writerow(row + [datetime.now().strftime("%Y-%m-%d %H:%M:%S")])

def overwrite_row_in_csv(qr, new_row):
    with open(CSV_FILE, newline="", encoding="utf-8") as f:
        rows = list(csv.reader(f))

    new_rows = [rows[0]]
    for r in rows[1:]:
        if r[0] == qr:
            backup_old_row(r)
            new_rows.append(new_row)
        else:
            new_rows.append(r)

    with open(CSV_FILE, "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(new_rows)

# ===============================================================
# WEIGHT CHECK
# ===============================================================
def check_weight_ok():
    if not selected_nas_id:
        weight_status_label.config(text="", fg="yellow")
        return

    try:
        w = float(entry_weight.get())
    except:
        weight_status_label.config(text="NOK", fg="red")
        return

    minw, maxw = compute_weight_limits_by_nas(selected_nas_id)
    if minw <= w <= maxw:
        weight_status_label.config(text=f"OK ({minw}-{maxw})", fg="#18da18")
    else:
        weight_status_label.config(text=f"NOK ({minw}-{maxw})", fg="red")

# ===============================================================
# PROCESS SCAN
# ===============================================================
def process_scan(event=None):
    global scan_done, selected_nas_id

    if scan_done:
        return

    raw = qr_var.get().strip()
    if not raw:
        return

    scan_done = True
    entry_qr.delete(0, tk.END)
    entry_qr.insert(0, raw)
    entry_sap.config(state="normal")
    entry_sap.delete(0, tk.END)
    entry_sap.insert(0, raw[:8])
    entry_sap.config(state="readonly")

    entry_last_update.config(state="normal")
    entry_last_update.delete(0, tk.END)
    entry_last_update.insert(0, datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    entry_last_update.config(state="readonly")

    sap = entry_sap.get().strip()
    nas_options = get_nas_options_by_sap(sap, entry_qr.get()) #TUTO ZMENA POZOR

    if not nas_options:
        set_status("#ffb3b3", "SAP nenájdené v MASTERDATA", True)
        return

    if len(nas_options) > 1:
        chosen = ask_nas_selection(nas_options)
        if not chosen:
            set_status("#ffb3b3", "Nevybraný NAS", True)
            return
    else:
        chosen = nas_options[0]

    selected_nas_id = chosen["id"]
    cav_var.set(str(chosen["cav"]))
    imm_var.set(str(chosen["imm"]))

    winsound.Beep(600, 200)
    set_status("#18da18", f"Vybraný {selected_nas_id}", False)
    save_button.config(state="normal")
    entry_weight.focus()

# ===============================================================
# SAVE
# ===============================================================
def save_data():
    global scan_done
    raw = qr_var.get().strip()
    if not raw:
        return

    new_row = [
        raw,
        entry_sap.get(),
        entry_last_update.get(),
        cav_var.get(),
        imm_var.get(),
        entry_weight.get(),
        selected_nas_id
    ]

    existing = find_qr_in_csv(raw)
    if existing:
        ans = messagebox.askyesno("Duplikát", f"QR kód {raw} už existuje. Chceš prepisovať?")
        if not ans:
            show_toast("Uloženie zrušené")
            reset_gui()
            return
        overwrite_row_in_csv(raw, new_row)
    else:
        exists = os.path.exists(CSV_FILE)
        with open(CSV_FILE, "a", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            if not exists:
                w.writerow(["QR", "SAP", "LAST_UPDATE", "CAV", "IMM", "WEIGHT", "NAS"])
            w.writerow(new_row)

    show_toast("Uložené")
    reset_gui()

# ===============================================================
# RESET
# ===============================================================
def reset_gui():
    global scan_done, selected_nas_id
    scan_done = False
    selected_nas_id = None
    qr_var.set("")
    entry_weight.delete(0, tk.END)
    cav_var.set("1")
    imm_var.set("11")
    save_button.config(state="disabled")
    status_label.config(text="")
    weight_status_label.config(text="")
    entry_qr.focus()

# ===============================================================
# GUI
# ===============================================================
root = tk.Tk()
root.title("ZAPISOVANIE VÁH")
root.geometry("980x480")
root.configure(bg="#4d4d4d")
root.resizable(False, False)

qr_var = tk.StringVar()
cav_var = tk.StringVar(value="1")
imm_var = tk.StringVar(value="11")

BIG = ("Segoe UI", 16, "bold")

main = tk.Frame(root, bg="#4d4d4d")
main.pack(padx=30, pady=30)

col1 = tk.Frame(main, bg="#4d4d4d")
col1.grid(row=0, column=0, padx=40)

col2 = tk.Frame(main, bg="#4d4d4d")
col2.grid(row=0, column=1, padx=40)

tk.Label(col1, text="QR KÓD", font=BIG, fg="yellow", bg="#4d4d4d").pack(anchor="w")
entry_qr = ttk.Entry(col1, textvariable=qr_var, font=BIG, width=35)
entry_qr.pack(pady=10)

status_label = tk.Label(col1, font=BIG, bg="#4d4d4d")
status_label.pack(pady=10)

tk.Label(col1, text="SAP", font=BIG, fg="yellow", bg="#4d4d4d").pack(anchor="w")
entry_sap = ttk.Entry(col1, font=BIG, width=35, state="readonly")
entry_sap.pack(pady=10)

tk.Label(col1, text="ČAS", font=BIG, fg="yellow", bg="#4d4d4d").pack(anchor="w")
entry_last_update = ttk.Entry(col1, font=BIG, width=35, state="readonly")
entry_last_update.pack(pady=10)

tk.Label(col2, text="CAV", font=BIG, fg="yellow", bg="#4d4d4d").pack(anchor="w")
tk.OptionMenu(col2, cav_var, "1", "1", "2", "3", "4").pack(anchor="w")

tk.Label(col2, text="IMM", font=BIG, fg="yellow", bg="#4d4d4d").pack(anchor="w")
tk.OptionMenu(col2, imm_var, "11", "11", "24", "25", "41", "3").pack(anchor="w")

tk.Label(col2, text="VÁHA", font=BIG, fg="yellow", bg="#4d4d4d").pack(anchor="w")
entry_weight = ttk.Entry(col2, font=BIG, width=20)
entry_weight.pack(pady=10)
entry_weight.bind("<KeyRelease>", lambda e: check_weight_ok())

weight_status_label = tk.Label(col2, font=BIG, bg="#4d4d4d")
weight_status_label.pack(pady=10)

save_button = ttk.Button(col2, text="ULOŽIŤ", command=save_data, state="disabled")
save_button.pack(pady=10)

reset_button = ttk.Button(col2, text="RESET", command=reset_gui)
reset_button.pack(pady=10)

qr_var.trace_add("write", lambda *_: root.after(700, process_scan))
entry_qr.focus()
root.mainloop()
