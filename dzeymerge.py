import customtkinter as ctk
from tkinter import filedialog, messagebox
import os
from PyPDF2 import PdfMerger
from docx import Document
from PIL import Image
import pandas as pd

# App setup
ctk.set_appearance_mode("light")  
ctk.set_default_color_theme("blue")

app = ctk.CTk()
app.title("DzeyMerge - File Merger Tool")
app.geometry("900x550")

selected_files = []
merged_file_path = None   

# === FUNCTIONS ===
def browse_files():
    files = filedialog.askopenfilenames(title="Select files to merge")
    if files:
        selected_files.extend(files)
        update_file_list()

def update_file_list():
    file_listbox.configure(state="normal")
    file_listbox.delete("1.0", "end")
    for f in selected_files:
        file_listbox.insert("end", f"{os.path.basename(f)}\n")
    file_listbox.configure(state="disabled")

def clear_list():
    selected_files.clear()
    update_file_list()

def merge_files():
    global merged_file_path
    if not selected_files:
        messagebox.showwarning("No Files", "Please select files to merge first.")
        return
    
    save_path = filedialog.asksaveasfilename(defaultextension="", filetypes=[
        ("PDF", "*.pdf"), ("Word Document", "*.docx"), ("Image (PNG)", "*.png"), ("Excel", "*.xlsx")
    ])
    if not save_path:
        return

    ext = os.path.splitext(save_path)[1].lower()

    try:
        if ext == ".pdf":
            merger = PdfMerger()
            for f in selected_files:
                merger.append(f)
            merger.write(save_path)
            merger.close()

        elif ext == ".docx":
            merged_doc = Document()
            for f in selected_files:
                if f.endswith(".docx"):
                    doc = Document(f)
                    for p in doc.paragraphs:
                        merged_doc.add_paragraph(p.text)
            merged_doc.save(save_path)

        elif ext == ".png":
            imgs = [Image.open(f).convert("RGB") for f in selected_files if f.lower().endswith(('.png', '.jpg', '.jpeg'))]
            if imgs:
                imgs[0].save(save_path, save_all=True, append_images=imgs[1:])

        elif ext == ".xlsx":
            writer = pd.ExcelWriter(save_path, engine='openpyxl')
            for i, f in enumerate(selected_files):
                df = pd.read_excel(f) if f.endswith(".xlsx") else pd.read_csv(f)
                df.to_excel(writer, index=False, sheet_name=f"Sheet{i+1}")
            writer.close()

        else:
            messagebox.showerror("Error", "Unsupported file type selected.")
            return

        merged_file_path = save_path
        btn_open.configure(state="normal")
        messagebox.showinfo("Success", f"Files merged successfully!\nSaved to:\n{save_path}")

    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {e}")

def open_merged_file():
    if merged_file_path and os.path.exists(merged_file_path):
        os.startfile(merged_file_path)
    else:
        messagebox.showerror("Error", "File does not exist or not merged yet.")

# === UI DESIGN ===
title = ctk.CTkLabel(app, text="DzeyMerge", font=("Poppins", 30, "bold"))
title.pack(pady=10)

subtitle = ctk.CTkLabel(app, text="✨ Merge PDFs, Word, Images, or CSV files easily.", font=("Poppins", 14))
subtitle.pack(pady=5)

frame = ctk.CTkFrame(app, corner_radius=20)
frame.pack(pady=10, padx=20, fill="both", expand=True)

btn_frame = ctk.CTkFrame(frame, fg_color="transparent")
btn_frame.pack(pady=10)

btn_browse = ctk.CTkButton(btn_frame, text="📂 Browse Files", width=150, command=browse_files)
btn_browse.grid(row=0, column=0, padx=10)

btn_merge = ctk.CTkButton(btn_frame, text="🌀 Merge", width=120, fg_color="#2C74B3", hover_color="#205295", command=merge_files)
btn_merge.grid(row=0, column=1, padx=10)

btn_open = ctk.CTkButton(btn_frame, text="📂 Open File", width=120, fg_color="#28A745",
                         hover_color="#1E7E34", command=open_merged_file, state="disabled")
btn_open.grid(row=0, column=2, padx=10)

btn_clear = ctk.CTkButton(btn_frame, text="🧹 Clear", width=120, fg_color="#8E8FFA", hover_color="#655DBB", command=clear_list)
btn_clear.grid(row=0, column=3, padx=10)

file_listbox = ctk.CTkTextbox(frame, height=300)
file_listbox.pack(padx=20, pady=10, fill="both", expand=True)
file_listbox.insert("end", "Selected files will appear here…")
file_listbox.configure(state="disabled")

footer = ctk.CTkLabel(app, text="© 2025 Dzey Arcel | Clean & Simple File Merger", font=("Poppins", 12))
footer.pack(side="bottom", pady=10)

app.mainloop()
