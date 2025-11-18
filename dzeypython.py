import tkinter as tk
import tkinter.filedialog as fd 
import os 
import sys 
import subprocess 
from copy import deepcopy

try:
    from PIL import Image
    PILLOW_AVAILABLE = True
except ImportError:
    PILLOW_AVAILABLE = False
    print("Pillow library not found. Image stitching functionality is disabled. Run 'pip install Pillow' to enable.")

try:
    from docx import Document
    from docx.enum.text import WD_BREAK
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("Python-docx library not found. DOCX merging functionality is disabled. Run 'pip install python-docx' to enable.")

try:
    from pptx import Presentation
    from pptx.util import Inches
    from lxml import etree
    PPTSX_AVAILABLE = True
except ImportError:
    PPTSX_AVAILABLE = False
    print("Python-pptx or lxml library not found. PowerPoint merging functionality is disabled. Run 'pip install python-pptx lxml' to enable.")


def create_empty_window():
    root = tk.Tk()
    root.title("File Merger (PPTX, DOCX, Image, Text) - Lady_Damascus")
    root.geometry("550x500") 
    
    file_1_path_var = tk.StringVar(root, value="File 1: No file selected yet.")
    file_2_path_var = tk.StringVar(root, value="File 2: No file selected yet.")
    merged_file_path_var = tk.StringVar(root, value="") 
    status_var = tk.StringVar(root, value="")

    FILE_TYPES_LIST = [
        ("All files", "."),
        ("Word Documents", "*.docx"),
        ("PowerPoint Files", "*.pptx"),
        ("Images (JPEG/PNG)", (".jpg", ".jpeg", "*.png")),
        ("Text files", "*.txt"),
    ]

    def clear_selections_and_quit():
        file_1_path_var.set("File 1: No file selected yet.")
        file_2_path_var.set("File 2: No file selected yet.")
        merged_file_path_var.set("")
        status_var.set("Selections cleared. Goodbye!")
        root.quit()

    def select_file_1():
        status_var.set("") 
        merged_file_path_var.set("") 
        file_path = fd.askopenfilename(title="Select File 1", filetypes=FILE_TYPES_LIST)
        if file_path:
            file_1_path_var.set(f"File 1 Selected: {file_path}")
        else:
            file_1_path_var.set("File 1: File selection cancelled.")

    def select_file_2():
        status_var.set("") 
        merged_file_path_var.set("") 
        file_path = fd.askopenfilename(title="Select File 2", filetypes=FILE_TYPES_LIST)
        if file_path:
            file_2_path_var.set(f"File 2 Selected: {file_path}")
        else:
            file_2_path_var.set("File 2: File selection cancelled.")

    def read_file_as_text_safe(path, file_num):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                return f.read()
        except UnicodeDecodeError:
            return (f"\n\n--- [FILE {file_num} CONTENT SKIPPED: Binary File Detected ({os.path.basename(path)})] --- "
                        "Cannot read this file type as plain text. Please use compatible file types for text merge. ---\n\n")
        except Exception as e:
            return f"\n\n--- [FILE {file_num} READ ERROR: {e}] ---\n\n"
    
    def merge_pptx_files(path1, path2, output_path):
        prs1 = Presentation(path1)
        prs2 = Presentation(path2)
        base_layout = prs1.slide_layouts[0] 
        for slide_source in prs2.slides:
            new_slide = prs1.slides.add_slide(base_layout)
            slide_source_tree = slide_source.element
            sp_tree = slide_source_tree.xpath("./p:cSld/p:spTree")[0]
            slide_target_tree = new_slide.element
            sp_tree_target = slide_target_tree.xpath("./p:cSld/p:spTree")[0]
            for child in list(sp_tree_target):
                sp_tree_target.remove(child)
            for child in list(sp_tree):
                sp_tree_target.append(deepcopy(child))
            for rId in slide_source.part.rels:
                if "image" in slide_source.part.rels[rId].target_ref or slide_source.part.rels[rId].is_external:
                    try:
                        new_slide.part.rels.get_or_add(slide_source.part.rels[rId].target_part)
                    except:
                        pass
        prs1.save(output_path)
        return True

    def merge_docx_files(path1, path2, output_path):
        if not DOCX_AVAILABLE:
            raise ImportError("python-docx library not available for DOCX merge.")
        doc1 = Document(path1)
        doc2 = Document(path2)
        doc1.add_page_break() 
        separator_para = doc1.add_paragraph()
        run = separator_para.add_run("======== START OF MERGED DOCUMENT 2 ========")
        run.bold = True
        run.italic = True
        doc1.add_page_break()
        for element in doc2.element.body:
            new_element = deepcopy(element)
            doc1.element.body.append(new_element) 
        doc1.save(output_path)
        return True

    def merge_images_stitch(path1, path2, output_path):
        if not PILLOW_AVAILABLE:
            raise ImportError("Pillow library not available for image merge.")
        img1 = Image.open(path1)
        img2 = Image.open(path2)
        if img1.mode != img2.mode:
            img1 = img1.convert('RGB')
            img2 = img2.convert('RGB')
        new_width = img1.width + img2.width
        new_height = max(img1.height, img2.height)
        merged_img = Image.new(img1.mode, (new_width, new_height))
        merged_img.paste(img1, (0, 0))
        merged_img.paste(img2, (img1.width, 0)) 
        merged_img.save(output_path)
        return True

    def smart_merge():
        merged_file_path_var.set("") 
        path1 = file_1_path_var.get().replace("File 1 Selected: ", "")
        path2 = file_2_path_var.get().replace("File 2 Selected: ", "")
        if "No file selected" in path1 or "File selection cancelled" in path1 or \
           "No file selected" in path2 or "File selection cancelled" in path2:
            status_var.set("Error: Please select both File 1 and File 2 first.")
            return
        ext1 = os.path.splitext(path1)[1].lower()
        ext2 = os.path.splitext(path2)[1].lower()
        def get_output_path(ext, types, title, cancel_msg):
            output = fd.asksaveasfilename(defaultextension=ext, filetypes=types, title=title)
            if not output:
                status_var.set(cancel_msg)
                return None
            return output
        if PPTSX_AVAILABLE and ext1 == ".pptx" and ext2 == ".pptx":
            status_var.set("Merging PowerPoint presentations...")
            output_path = get_output_path(".pptx",[("PowerPoint Presentation", "*.pptx")],"Save Merged Presentation As","PPTX merge cancelled (No output path provided).")
            if not output_path: return
            try:
                merge_pptx_files(path1, path2, output_path)
                merged_file_path_var.set(output_path)
                status_var.set(f"✅ PPTX merged and saved to: {output_path}")
            except Exception as e:
                status_var.set(f"❌ PPTX merge error: {e}")
            return
        if DOCX_AVAILABLE and ext1 == ".docx" and ext2 == ".docx":
            status_var.set("Merging Word documents...")
            output_path = get_output_path(".docx",[("Word Document", "*.docx")],"Save Merged Document As","DOCX merge cancelled (No output path provided).")
            if not output_path: return
            try:
                merge_docx_files(path1, path2, output_path)
                merged_file_path_var.set(output_path)
                status_var.set(f"✅ DOCX merged and saved to: {output_path}")
            except Exception as e:
                status_var.set(f"❌ DOCX merge error: {e}")
            return
        if PILLOW_AVAILABLE and ext1 in (".png", ".jpg", ".jpeg") and ext2 in (".png", ".jpg", ".jpeg"):
            status_var.set("Merging images side by side...")
            output_path = get_output_path(".png",[("PNG Image", ".png"), ("JPEG Image", ".jpg")],"Save Merged Image As","Image merge cancelled (No output path provided).")
            if not output_path: return
            try:
                merge_images_stitch(path1, path2, output_path)
                merged_file_path_var.set(output_path)
                status_var.set(f"✅ Images stitched side by side: {output_path}")
            except Exception as e:
                status_var.set(f"❌ Image merge error: {e}")
            return
        status_var.set("Merging as text documents...")
        output_path = get_output_path(".txt",[("Text Files", ".txt"), ("All Files", ".*")],"Save Merged Text File As","Merge cancelled (No output path provided).")
        if not output_path: return
        try:
            content1 = read_file_as_text_safe(path1, 1)
            content2 = read_file_as_text_safe(path2, 2)
            separator = "\n\n======== END OF FILE 1 / START OF FILE 2 ========\n\n"
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(content1 + separator + content2)
            merged_file_path_var.set(output_path)
            status_var.set(f"✅ Text files merged and saved to: {output_path}")
        except Exception as e:
            status_var.set(f"❌ Text merge error: {e}")

    def view_merged_file():
        last_merged_path = merged_file_path_var.get()
        if not last_merged_path:
            status_var.set("Error: Please merge two files first to view the output file.")
            return
        status_var.set(f"Attempting to open: {os.path.basename(last_merged_path)}...")
        try:
            if sys.platform.startswith('win'):
                os.startfile(last_merged_path)
            elif sys.platform.startswith('darwin'):
                subprocess.call(('open', last_merged_path))
            else:
                subprocess.call(('xdg-open', last_merged_path))
            status_var.set(f"✅ File opened successfully: {os.path.basename(last_merged_path)}")
        except Exception as e:
            status_var.set(f"❌ Error opening file: {e}")

    path_label_1 = tk.Label(root, textvariable=file_1_path_var, fg="black", wraplength=530, justify=tk.LEFT)
    path_label_1.pack(pady=(10, 5)) 
    path_label_2 = tk.Label(root, textvariable=file_2_path_var, fg="black", wraplength=530, justify=tk.LEFT)
    path_label_2.pack(pady=(5, 20)) 
    button_details = [
        {"label": "Select File 1", "command": select_file_1, "color": "#ffffff"},
        {"label": "Select File 2", "command": select_file_2, "color": "#ffffff"}, 
        {"label": "Merge Files", "command": smart_merge, "color": "#ffffff"}, 
        {"label": "View Last Merged File", "command": view_merged_file, "color": "#ffffff"} 
    ]
    for detail in button_details:
        button = tk.Button(root, text=detail["label"], width=40, height=2, bg=detail["color"], fg="black", command=detail["command"])
        button.pack(pady=7) 
    status_label = tk.Label(root, textvariable=status_var, fg="#dc3545", font=("Arial", 10, "bold"), wraplength=530, justify=tk.CENTER)
    status_label.pack(pady=20) 
    tk.Button(root, text="Clear Files & Quit", command=clear_selections_and_quit, width=15, bg="#6c757d", fg="white").pack(pady=10)
    root.mainloop()


# ✅ FIXED ENTRY POINT
if __name__ == "__main__":
    create_empty_window()
