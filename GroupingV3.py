# Grouping Custom Header, and right Click
import os
import sys
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import winreg

HISTORY_LIMIT = 10
HISTORY_FILE = "history.txt"


# =========================
# Utilities: History
# =========================
def load_history():
    if not os.path.exists(HISTORY_FILE):
        return []
    with open(HISTORY_FILE, "r", encoding="utf-8") as f:
        return [line.strip() for line in f.readlines() if line.strip()]


def save_history(history):
    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        for item in history[-HISTORY_LIMIT:]:
            f.write(item + "\n")


def update_history_list(history_list):
    history_list.delete(0, tk.END)
    for item in load_history()[-HISTORY_LIMIT:]:
        history_list.insert(tk.END, item)


# =========================
# UI: Picker kolom grouping
# =========================
def pick_group_column(parent, headers, preset=None):
    """
    Tampilkan dialog modal untuk memilih kolom grouping.
    Return: nama kolom (str) atau None jika dibatalkan.
    """
    # Jika cuma 1 kolom, langsung pakai
    if len(headers) == 1:
        return headers[0]

    dialog = tk.Toplevel(parent)
    dialog.title("Pilih Kolom untuk Grouping")
    dialog.resizable(False, False)
    dialog.grab_set()  # modal

    tk.Label(dialog, text="-== WE LOVE PHY ==-", font=("Segoe UI", 6)).pack(padx=5)
    tk.Label(dialog, text="Pilih Group", font=("Segoe UI", 11)).pack(padx=12, pady=(12, 6))

    selected = tk.StringVar(value=preset or (headers[0] if headers else ""))

    combo = ttk.Combobox(dialog, textvariable=selected, values=headers, state="readonly", font=("Segoe UI", 10), width=40)
    combo.pack(padx=12, pady=6)

    btn_frame = tk.Frame(dialog)
    btn_frame.pack(pady=12)

    result = {"value": None}

    def on_ok():
        result["value"] = selected.get()
        dialog.destroy()

    def on_cancel():
        result["value"] = None
        dialog.destroy()

    tk.Button(btn_frame, text="Pilih dan Proses", width=18, command=on_ok).pack(side=tk.LEFT, padx=6)
    tk.Button(btn_frame, text="Batal", width=12, command=on_cancel).pack(side=tk.LEFT, padx=6)

    dialog.bind("<Return>", lambda e: on_ok())
    dialog.bind("<Escape>", lambda e: on_cancel())

    parent.wait_window(dialog)
    return result["value"]


# =========================
# Core: Grouping Excel
# =========================
def sanitize_sheet_name(name: str) -> str:
    # Maks 31 char, hilangkan karakter ilegal: : \ / ? * [ ]
    invalid = r':\/?*[]'
    safe = ''.join(c for c in str(name) if c not in invalid)
    safe = safe.strip()
    return (safe if safe else "EMPTY")[:31]


def group_excel_interactive(file_path, parent, log_box=None):
    """
    Baca Excel, minta user pilih kolom untuk grouping, lalu simpan hasil.
    parent: root/toplevel untuk dialog.
    log_box: optional scrolledtext untuk log.
    """
    try:
        if log_box:
            log_box.insert(tk.END, f"Memproses file: {file_path}\n")
            log_box.update()

        # Baca semua sheet, ambil sheet pertama (konsisten dengan kode lama)
        book = pd.read_excel(file_path, sheet_name=None)
        if not book:
            messagebox.showerror("Error", "File Excel kosong atau tidak bisa dibaca.")
            return None

        first_sheet = list(book.keys())[0]
        df = book[first_sheet]

        if df.empty:
            messagebox.showerror("Error", f"Sheet pertama '{first_sheet}' kosong.")
            return None

        headers = list(df.columns)
        if not headers:
            messagebox.showerror("Error", "Tidak ditemukan header di sheet pertama.")
            return None

        # Tampilkan picker kolom
        group_col = pick_group_column(parent, headers, preset=("INSPECTION_ORG_CD" if "INSPECTION_ORG_CD" in headers else None))
        if not group_col:
            if log_box:
                log_box.insert(tk.END, "Dibatalkan oleh pengguna.\n\n")
                log_box.see(tk.END)
            return None

        # Grouping
        grouped = df.groupby(group_col, dropna=False)

        out_file = os.path.splitext(file_path)[0] + f"_grouped_by_{group_col}.xlsx"
        with pd.ExcelWriter(out_file, engine="openpyxl") as writer:
            for key, gdf in grouped:
                sheet_name = sanitize_sheet_name("UNKNOWN" if pd.isna(key) else key)
                gdf.to_excel(writer, sheet_name=sheet_name, index=False)

        if log_box:
            log_box.insert(tk.END, f"Selesai! Disimpan: {out_file}\n\n")
            log_box.see(tk.END)
        else:
            messagebox.showinfo("Selesai", f"File berhasil di-group berdasarkan '{group_col}'.\nDisimpan di:\n{out_file}")

        return out_file

    except Exception as e:
        if log_box:
            log_box.insert(tk.END, f"Error: {e}\n\n")
            log_box.see(tk.END)
        else:
            messagebox.showerror("Error", str(e))
        return None


# =========================
# GUI: pilih file manual
# =========================
def pilih_file(log_box, history_list, parent):
    file_path = filedialog.askopenfilename(
        parent=parent,
        filetypes=[("Excel Files", "*.xls *.xlsx")],
        title="Pilih File Excel"
    )
    if file_path:
        out_file = group_excel_interactive(file_path, parent, log_box)
        if out_file:
            history = load_history()
            history.append(file_path)
            save_history(history)
            update_history_list(history_list)


# =========================
# Registry context menu
# =========================
def register_context_menu():
    """
    Daftarkan klik kanan di Explorer.
    - Jika EXE (sys.frozen True): jalankan EXE langsung.
    - Jika .py: jalankan via python.exe.
    """
    try:
        if getattr(sys, 'frozen', False):
            # Jalankan EXE langsung
            exe_path = sys.executable
            cmd = f'"{exe_path}" "%1"'
        else:
            # Jalankan python script
            exe_path = sys.executable
            script_path = os.path.abspath(__file__)
            cmd = f'"{exe_path}" "{script_path}" "%1"'

        key = winreg.CreateKey(winreg.HKEY_CLASSES_ROOT, r'*\shell\ConvertExcelGrouping')
        winreg.SetValue(key, '', winreg.REG_SZ, 'Convert Excel Grouping')
        command_key = winreg.CreateKey(key, r'command')
        winreg.SetValue(command_key, '', winreg.REG_SZ, cmd)
        winreg.CloseKey(command_key)
        winreg.CloseKey(key)
    except Exception as e:
        print("Gagal registrasi context menu:", e)


# =========================
# Main
# =========================
def main():
    # Jika dipanggil dari klik kanan Explorer → argumen path ada
    if len(sys.argv) > 1:
        file_path = sys.argv[1]
        # Buat root tersembunyi untuk dialog pemilihan kolom
        root = tk.Tk()
        root.withdraw()
        group_excel_interactive(file_path, root, log_box=None)
        root.destroy()
        sys.exit(0)

    # GUI standby
    root = tk.Tk()
    root.title("Excel Group Tab - PHY")
    root.geometry("600x420")

    frame = tk.Frame(root)
    frame.pack(fill="both", expand=True, padx=10, pady=10)

    log_box = scrolledtext.ScrolledText(frame, height=10, wrap="word")
    log_box.pack(fill="both", expand=True, pady=(0, 8))

    tk.Label(frame, text="History").pack()
    history_list = tk.Listbox(frame, height=8)
    history_list.pack(fill="both", expand=True, pady=(0, 8))

    btn = tk.Button(frame, text="Pilih File Excel", font=("Segoe UI", 10, "bold"),
                    command=lambda: pilih_file(log_box, history_list, root))
    btn.pack(pady=4)

    update_history_list(history_list)

    # Daftarkan context menu klik kanan
    register_context_menu()

    root.mainloop()


if __name__ == "__main__":
    main()
