# DRAG DROP, SELECT, KLIK KANAN
import sys
import os
import pandas as pd
import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox
import winreg

# ini registrinya
def register_context_menu(exe_path):
    try:
        # Daftar tipe file Excel modern & lama
        excel_classes = [
            r"Excel.Sheet.12",  # Excel 2007+
            r"Excel.Sheet.8",   # Excel 97-2003
        ]

        for cls in excel_classes:
            key_path = fr"{cls}\shell\Convert Excel Grouper\command"
            with winreg.CreateKey(winreg.HKEY_CLASSES_ROOT, key_path) as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, f'"{exe_path}" "%1"')

        print("Context menu berhasil didaftarkan.")
        return True
    except Exception as e:
        print(f"Gagal daftar registry: {e}")
        return False

def convert_file(file_path, log_widget=None):
    try:
        if not os.path.exists(file_path):
            msg = f"File tidak ditemukan: {file_path}"
            if log_widget: log_widget.insert(tk.END, msg + "\n")
            return

        # Baca Excel
        df = pd.read_excel(file_path)

        if "INSPECTION_ORG_CD" not in df.columns:
            msg = "Kolom 'INSPECTION_ORG_CD' tidak ditemukan!"
            if log_widget: log_widget.insert(tk.END, msg + "\n")
            return

        # Output
        output_file = os.path.splitext(file_path)[0] + "_grouped.xlsx"

        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            for name, group in df.groupby("INSPECTION_ORG_CD"):
                group.to_excel(writer, sheet_name=str(name), index=False)

        msg = f"Selesai! File tersimpan di:\n{output_file}"
        if log_widget: log_widget.insert(tk.END, msg + "\n")
        else: messagebox.showinfo("Selesai", msg)

    except Exception as e:
        msg = f"Error: {str(e)}"
        if log_widget: log_widget.insert(tk.END, msg + "\n")
        else: messagebox.showerror("Error", msg)

def pilih_file(log_box):
    file_path = filedialog.askopenfilename(
        title="Pilih File / Dragdrop ",
        filetypes=[("Excel Files", "*.xlsx *.xls")]
    )
    if file_path:
        log_box.insert(tk.END, f" Dipilih manual: {file_path}\n")
        convert_file(file_path, log_box)

def drag_and_drop(event, log_box):
    file_path = event.data.strip("{}")  # handle path dengan spasi
    if os.path.isfile(file_path):
        log_box.insert(tk.END, f" DragDrop: {file_path}\n")
        convert_file(file_path, log_box)

def main():
    root = tk.Tk()
    root.title("Excel Grouper")
    root.geometry("350x250")

    lbl = tk.Label(root, text="Excel Group by INSPECTION_ORG_CD", 
                   font=("Segoe UI", 12, "bold"))
    lbl.pack(pady=10)

    btn = tk.Button(root, text=" Pilih File Excel", font=("Segoe UI", 11),
                    command=lambda: pilih_file(log_box))
    btn.pack(pady=5)

    log_box = scrolledtext.ScrolledText(root, wrap=tk.WORD, width=75, height=20, 
                                        font=("Consolas", 10))
    log_box.pack(padx=10, pady=10, fill=tk.BOTH, expand=True)

    # support drag-drop (butuh TkinterDnD2 diinstall)
    try:
        from tkinterdnd2 import DND_FILES, TkinterDnD
        root.destroy()
        root = TkinterDnD.Tk()
        root.title("Excel Grouper (DragDrop Enabled)")
        root.geometry("350x250")

        lbl = tk.Label(root, text="Excel Group by INSPECTION_ORG_CD", 
                       font=("Segoe UI", 10, "bold"))
        lbl.pack(pady=10)

        btn = tk.Button(root, text="Pilih File Excel", font=("Segoe UI", 8),
                        command=lambda: pilih_file(log_box))
        btn.pack(pady=5)

        log_box = scrolledtext.ScrolledText(root, wrap=tk.WORD, width=75, height=20, 
                                            font=("Consolas", 8))
        log_box.pack(padx=10, pady=10, fill=tk.BOTH, expand=True)

        log_box.drop_target_register(DND_FILES)
        log_box.dnd_bind('<<Drop>>', lambda e: drag_and_drop(e, log_box))
    except:
        log_box.insert(tk.END, "Modul drag-drop (tkinterdnd2) tidak ada, hanya bisa Browse & Klik kanan.\n")

    # kalau dibuka via klik kanan Explorer
    if len(sys.argv) > 1:
        file_path = sys.argv[1]
        log_box.insert(tk.END, f"Klik kanan: {file_path}\n")
        root.after(500, lambda: convert_file(file_path, log_box))

    root.mainloop()

if __name__ == "__main__":
    exe_path = os.path.abspath(sys.argv[0])
    register_context_menu(exe_path)  # otomatis daftar klik kanan
    main()
