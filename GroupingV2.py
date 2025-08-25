# SELECT, KLIK KANAN, EXE
import os
import sys
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import winreg


HISTORY_LIMIT = 10
HISTORY_FILE = "history.txt"


def load_history():
    if not os.path.exists(HISTORY_FILE):
        return []
    with open(HISTORY_FILE, "r", encoding="utf-8") as f:
        return [line.strip() for line in f.readlines() if line.strip()]


def save_history(history):
    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        for item in history[-HISTORY_LIMIT:]:
            f.write(item + "\n")


def group_excel(file_path, log_box):
    try:
        log_box.insert(tk.END, f"Memproses file: {file_path}\n")
        log_box.update()

        df = pd.read_excel(file_path, sheet_name=None)

        # Ambil sheet pertama
        sheet_name = list(df.keys())[0]
        data = df[sheet_name]

        if "INSPECTION_ORG_CD" not in data.columns:
            messagebox.showerror("Error", "Kolom INSPECTION_ORG_CD tidak ditemukan!")
            return

        grouped = dict(tuple(data.groupby("INSPECTION_ORG_CD")))

        # Simpan ke Excel baru
        out_file = os.path.splitext(file_path)[0] + "_grouped.xlsx"
        with pd.ExcelWriter(out_file, engine="openpyxl") as writer:
            for key, gdf in grouped.items():
                gdf.to_excel(writer, sheet_name=str(key), index=False)

        log_box.insert(tk.END, f"Selesai! Hasil disimpan: {out_file}\n\n")
        log_box.see(tk.END)

        return out_file
    except Exception as e:
        messagebox.showerror("Error", str(e))


def pilih_file(log_box, history_list):
    file_path = filedialog.askopenfilename(
        filetypes=[("Excel Files", "*.xls *.xlsx")]
    )
    if file_path:
        out_file = group_excel(file_path, log_box)

        history = load_history()
        history.append(file_path)
        save_history(history)

        update_history_list(history_list)


def update_history_list(history_list):
    history_list.delete(0, tk.END)
    for item in load_history()[-HISTORY_LIMIT:]:
        history_list.insert(tk.END, item)


def register_context_menu():
    """Daftarkan klik kanan di Explorer"""
    try:
        if getattr(sys, 'frozen', False):
            # Kalau sudah jadi EXE
            exe_path = sys.executable
            cmd = f'"{exe_path}" "%1"'
        else:
            # Kalau masih Python script
            exe_path = sys.executable
            script_path = os.path.abspath(__file__)
            cmd = f'"{exe_path}" "{script_path}" "%1"'

        key = winreg.CreateKey(winreg.HKEY_CLASSES_ROOT,
                               r'*\shell\ConvertExcelGrouping')
        winreg.SetValue(key, '', winreg.REG_SZ, 'Convert Excel Grouping')

        command_key = winreg.CreateKey(key, r'command')
        winreg.SetValue(command_key, '', winreg.REG_SZ, cmd)

        winreg.CloseKey(command_key)
        winreg.CloseKey(key)
    except Exception as e:
        print("Gagal registrasi context menu:", e)


def main():
    # Jika dijalankan lewat klik kanan
    if len(sys.argv) > 1:
        file_path = sys.argv[1]
        root = tk.Tk()
        root.withdraw()
        group_excel(file_path, tk.Text())  # dummy log
        sys.exit(0)

    # GUI standby
    root = tk.Tk()
    root.title("Excel Grouping - Physical Testing")
    root.geometry("600x400")

    frame = tk.Frame(root)
    frame.pack(fill="both", expand=True, padx=10, pady=10)

    btn = tk.Button(frame, text="Pilih File Excel", font=("Segoe UI", 10, "bold"),
                    command=lambda: pilih_file(log_box, history_list))
    btn.pack(pady=5)

    log_box = scrolledtext.ScrolledText(frame, height=10, wrap="word")
    log_box.pack(fill="both", expand=True, pady=5)

    tk.Label(frame, text="History").pack()
    history_list = tk.Listbox(frame, height=8)
    history_list.pack(fill="both", expand=True)

    update_history_list(history_list)

    # Daftarkan context menu klik kanan
    register_context_menu()

    root.mainloop()


if __name__ == "__main__":
    main()
