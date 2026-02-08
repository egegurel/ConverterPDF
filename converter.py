import os
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox
from PIL import Image, ImageTk
from tkinterdnd2 import DND_FILES, TkinterDnD 

from docx import Document
from pypdf import PdfReader
from openpyxl import Workbook
import re
import camelot
 
import fitz  # PyMuPDF




# 👇 If LibreOffice is not in PATH, set full path here:
# Example for Windows:
# SOFFICE_PATH = r"C:\Program Files\LibreOffice\program\soffice.exe"
   # assume it's in PATH
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SOFFICE_PATH = os.path.join(BASE_DIR, "libreoffice", "program", "soffice.exe")


def make_scrollable_page(parent, bg="#0f0f14"):
    """
    Returns: (outer_frame, canvas, inner_frame)
    Put all your page widgets into inner_frame (NOT directly into parent).
    """
    outer = tk.Frame(parent, bg=bg)
    outer.pack(fill="both", expand=True)

    canvas = tk.Canvas(outer, bg=bg, highlightthickness=0, bd=0)
    vbar = tk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=vbar.set)

    vbar.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)

    inner = tk.Frame(canvas, bg=bg)
    window_id = canvas.create_window((0, 0), window=inner, anchor="nw")

    # keep scrollregion updated
    def _on_configure(event=None):
        canvas.configure(scrollregion=canvas.bbox("all"))

    inner.bind("<Configure>", _on_configure)

    # make inner width follow canvas width (so widgets expand nicely)
    def _on_canvas_configure(event):
        canvas.itemconfig(window_id, width=event.width)

    canvas.bind("<Configure>", _on_canvas_configure)

    # mousewheel scrolling (Windows)
    def _on_mousewheel(event):
        canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    canvas.bind_all("<MouseWheel>", _on_mousewheel)

    return outer, canvas, inner


print("Using LibreOffice at:", SOFFICE_PATH)

def convert_to_pdf(input_path, output_dir=None):
    if not os.path.exists(input_path):
        raise FileNotFoundError("Input file not found.")

    input_path = os.path.abspath(input_path)

    if not output_dir:
        output_dir = os.path.dirname(input_path)

    output_dir = os.path.abspath(output_dir)
    print("Output directory:", output_dir)
    # Make sure output directory exists
    os.makedirs(output_dir, exist_ok=True)

    # LibreOffice command
    command = [
        SOFFICE_PATH,
        "--headless",
        "--convert-to", "pdf",
        "--outdir", output_dir,
        input_path
    ]

    # Run LibreOffice conversion
    subprocess.run(command, check=True)

    # Predicted output path (same name, .pdf extension)
    base = os.path.splitext(os.path.basename(input_path))[0]
    output_pdf_path = os.path.join(output_dir, base + ".pdf")
    output_dir_var.set(output_dir)
    return output_pdf_path

 


def convert_to_pdf28(input_path, output_dir=None):
    if not os.path.exists(input_path):
        raise FileNotFoundError("Input file not found.")

    input_path = os.path.abspath(input_path)

    if not output_dir:
        output_dir = os.path.dirname(input_path)

    output_dir = os.path.abspath(output_dir)
    print("Output directory:", output_dir)
    # Make sure output directory exists
    os.makedirs(output_dir, exist_ok=True)

    # LibreOffice command
    command = [
        SOFFICE_PATH,
        "--headless",
        "--convert-to", "pdf",
        "--outdir", output_dir,
        input_path
    ]

    # Run LibreOffice conversion
    subprocess.run(command, check=True)

    # Predicted output path (same name, .pdf extension)
    base = os.path.splitext(os.path.basename(input_path))[0]
    output_pdf_path = os.path.join(output_dir, base + ".pdf")
    multi_output_dir_var.set(output_dir)
    return output_pdf_path









##------ Convert full folder to PDF -------
count = 0
def convert_to_pdf_1(input_path, output_dir, number_of_files):
    global count
    if not os.path.exists(input_path):
        raise FileNotFoundError("Input file not found.")
    if not output_dir:
        output_dir = os.path.dirname(input_path)
    input_path = os.path.abspath(input_path)

 

    output_dir = os.path.abspath(output_dir)
    
    # Make sure output directory exists
    os.makedirs(output_dir, exist_ok=True)

    # LibreOffice command
    command = [
        SOFFICE_PATH,
        "--headless",
        "--convert-to", "pdf",
        "--outdir", output_dir,
        input_path
    ]

    # Run LibreOffice conversion
    subprocess.run(command, check=True)

    # Predicted output path (same name, .pdf extension)
    base = os.path.splitext(os.path.basename(input_path))[0]
    output_pdf_path = os.path.join(output_dir, base + ".pdf")
    print("Converted:", output_pdf_path)
    count += 1
    print("Count:", count)
    print("Number of files:", number_of_files)
    if count == number_of_files:
        put_frame_after_converted()
        count = 0  # reset for next batch
    output_dir_var2.set(output_dir)
    return output_pdf_path


def browse_output_folder():
    folder = filedialog.askdirectory(title="Select output folder")
    if not folder:
        return  # user cancelled

    # normalize + store in the Entry (because Entry is bound to output_dir_var)
    output_dir_var2.set(os.path.normpath(folder))




def open_batch_output_folder(event=None):
    folder = output_dir_var.get().strip()

    if not folder:
        messagebox.showwarning("No output folder", "Please select an output folder first.")
        return

    folder = os.path.abspath(folder)

    if not os.path.isdir(folder):
        messagebox.showerror("Error", f"Output folder does not exist:\n{folder}")
        return

    try:
        os.startfile(folder)  # Windows Explorer
    except Exception as e:
        messagebox.showerror("Error", f"Could not open folder:\n{e}")

def add_hover_clickable(widget, normal_bg, hover_bg, cursor="hand2"):
    widget.bind("<Enter>", lambda e: widget.config(bg=hover_bg, cursor=cursor))
    widget.bind("<Leave>", lambda e: widget.config(bg=normal_bg, cursor=""))
batch_done_icon_ref = None


def put_frame_after_converted():
    normal_bg = "#4949d2"
    hover_bg = "#3e3eb3"
    global batch_done_icon_ref

    batch_done_frame = tk.Frame(controls_frame, bg="#4949d2")
    batch_done_frame.pack(fill="x", padx=pad, pady=(10, 20))

    batch_done_icon_ref = load_icon(
        r"C:\Users\ege_g\OneDrive\Masaüstü\AnyDoc_to_PDF\icons\foldericon.png",
        size=(32, 32)
    )


    row = tk.Frame(batch_done_frame, bg="#4949d2")
    row.pack(pady=10)

    icon_label = tk.Label(row, image=batch_done_icon_ref, bg="#4949d2")
    icon_label.pack(side="left", padx=(0, 10))
    for w in (batch_done_frame, row, icon_label):
        add_hover_clickable(w, normal_bg, hover_bg)
        w.bind("<Button-1>", open_batch_output_folder)


#----------- Multiple files in a folder to PDF ---------



def convert_multiple_to_pdf(input_paths, output_dir):
    if not input_paths:
        raise ValueError("No input files provided.")

    if not output_dir:
        output_dir = os.path.dirname(input_paths[0])

    output_dir = os.path.abspath(output_dir)

    # Make sure output directory exists
    os.makedirs(output_dir, exist_ok=True)

    for input_path in input_paths:
        if not os.path.exists(input_path):
            print(f"Warning: Input file not found: {input_path}")
            continue

        input_path = os.path.abspath(input_path)

        # LibreOffice command
        command = [
            SOFFICE_PATH,
            "--headless",
            "--convert-to", "pdf",
            "--outdir", output_dir,
            input_path
        ]

        # Run LibreOffice conversion
        subprocess.run(command, check=True)

    print("Batch conversion completed.")






#-----------Load ICON----------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ICONS_DIR = os.path.join(BASE_DIR, "icons")

def load_icon(filename, size=(64, 64)):
    """Load an icon PNG from the icons folder and return a PhotoImage."""
    path = os.path.join(ICONS_DIR, filename)
    img = Image.open(path).resize(size, Image.LANCZOS)
    # root already exists when this is called
    return ImageTk.PhotoImage(img, master=root)
path1 = None
def save_path_for_extension(path):
    global path1
    root, ext = os.path.splitext(path)    
    path1 = root + ".pdf" 
     
   
 
 
def image_for_extension(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".doc", ".docx"):
        return ICONS["word"]
    if ext in (".ppt", ".pptx"):
        return ICONS["powerpoint"]
    if ext in (".xls", ".xlsx"):
        return ICONS["excel"]
    if ext in (".txt",):
        return ICONS["text"]
    if ext in (".pdf",):
        return ICONS["pdf"]
    return ICONS["file"]  # default
# ---------- GUI PART ----------

def select_input_file():
    filetypes = [
   
        ("Word documents", "*.doc *.docx"),
        ("PowerPoint", "*.ppt *.pptx"),
        ("Excel", "*.xls *.xlsx"),
        ("Text files", "*.txt"),
     
    ]
    filename = filedialog.askopenfilename(title="Select a document", filetypes=filetypes)
    if filename:
        input_path_var.set(filename)
        # update LEFT box
        left_name_var.set(os.path.basename(filename))
        img = image_for_extension(filename)
        left_icon_label.config(image=img)
        left_icon_label.image = img 
        save_path_for_extension(filename)

def select_output_folder():
    foldername = filedialog.askdirectory(title="Select output folder")
    if foldername:
        output_dir_var.set(foldername)

converted_check = False
def on_convert_click():
    global converted_check
    input_path = input_path_var.get().strip()
    output_dir = output_dir_var.get().strip()

    if not input_path:
        messagebox.showwarning("No file", "Please select a file to convert.")
        return

    status_var.set("Converting... Please wait.")
    root.update_idletasks()

    try:
        output_pdf_path = convert_to_pdf(input_path, output_dir)
        status_var.set("✔ Conversion completed successfully.")
        messagebox.showinfo("Success", "PDF created successfully!")
        filename1 = path1
        img = image_for_extension(filename1)
        
        right_icon_label.config(image=img)
        right_icon_label.image = img 
        # update RIGHT box
        right_name_var.set(os.path.basename(output_pdf_path))
        
        converted_check = True
        right_box.unbind("<Enter>")
        right_box.unbind("<Leave>")
        add_hover_output_folder(right_box)
        right_box.bind("<Button-1>", open_output_folder)
    except FileNotFoundError as e:
        status_var.set("Error: " + str(e))
        messagebox.showerror(
            "Error",
            "Could not find LibreOffice or input file.\n\n"
            "If LibreOffice is installed, set SOFFICE_PATH at the top of the script."
        )
    except subprocess.CalledProcessError as e:
        status_var.set("Conversion failed.")
        messagebox.showerror("Conversion failed", f"LibreOffice error:\n{e}")
    except Exception as e:
        status_var.set("Unexpected error.")
        messagebox.showerror("Error", f"Unexpected error:\n{e}")

BAR_BG = "#0f0f14"
SHADE_RADIUS = 70
# Create main window
root = TkinterDnD.Tk()
root.title("Document to PDF Converter")
root.geometry("")
root.minsize(1024, 800)    # optional

root.resizable(True, True)
root.config(bg=BAR_BG)

 
 

mode_bar = tk.Frame(root, bg=BAR_BG, height=40)
mode_bar.pack(side="top", fill="x", pady=(20, 0))  # <-- pushes it down
mode_bar.pack_propagate(False)

# ---------- MODE TOGGLE (SEGMENTED) ----------
mode_var = tk.StringVar(value="doc2pdf")  # default page

mode_bar = tk.Frame(root, bg=BAR_BG, height=48)
mode_bar.pack(fill="x")
mode_bar.pack_propagate(False)

# center container so it stays in the middle
mode_center = tk.Frame(mode_bar, bg=BAR_BG)
mode_center.pack(expand=True)

def on_mode_change(*_):
    if mode_var.get() == "doc2pdf":
        show_doc2pdf_page()
    else:
        show_pdf2doc_page()

mode_var.trace_add("write", on_mode_change)

# style colors
SEG_BG = "#23251c"      # background of the pill
SEL_BG = "#4949d2"      # selected segment
TXT = "white"
UNSEL_FG = "#cfd3ff"
BORDER   = "#6d6df2"  
pill = tk.Frame(mode_center, bg="#afbec4", bd=0, relief='flat')
pill.pack(pady=8, padx=8)

tab1 = tk.Radiobutton(
    pill,
    text="DOC → PDF",
    variable=mode_var,
    value="doc2pdf",
    indicatoron=0,       # makes it look like a button
    bd=0,
    padx=32, pady=10,
    font=("Segoe UI", 11, "bold"),
    fg=TXT,
    selectcolor=SEL_BG,
    bg=SEG_BG,
    activebackground=SEG_BG,
    activeforeground=TXT,
)

tab2 = tk.Radiobutton(
    pill,
    text="PDF → Word/Excel",
    variable=mode_var,
    value="pdf2doc",
    indicatoron=0,
    bd=0,
    padx=32, pady=10,
    font=("Segoe UI", 11, "bold"),
    fg=TXT,
    selectcolor=SEL_BG,
    bg=SEG_BG,
    activebackground=SEG_BG,
    activeforeground=TXT,
)
whiteborder = tk.Frame(pill, bg=BORDER, width=20)
tab1.pack(side="left", padx=(0))  # <-- segment margins
whiteborder.pack(side="left", padx=(0))
tab2.pack(side="right", padx=(0))

 
pages_container = tk.Frame(root, bg=BAR_BG)
pages_container.pack(side="top", fill="both", expand=True)


page_doc2pdf = tk.Frame(pages_container, bg="#4949d2")   # your existing UI will go inside this
page_pdf2doc = tk.Frame(pages_container, bg="#0f0f14")  
page_doc2pdf.pack(fill="both", expand=True)
# --- Make ONLY page_pdf2doc scrollable ---
pdf2_outer, pdf2_canvas, pdf2_inner = make_scrollable_page(page_pdf2doc, bg="#0f0f14")

 
def show_doc2pdf_page():
    page_pdf2doc.pack_forget()
    page_doc2pdf.pack(fill="both", expand=True)

def show_pdf2doc_page():
    page_doc2pdf.pack_forget()
    page_pdf2doc.pack(fill="both", expand=True)
 




ICONS = {
  
    "word":       load_icon("word.png"),
    "powerpoint": load_icon("powerpoint.png"),
    "excel":      load_icon("excel.png"),
    "text":       load_icon("text.png"),
    "pdf":        load_icon("pdf.png"),
}
# ---- custom visual title strip (inside window, NOT OS bar) ----
titlebar = tk.Frame(page_doc2pdf, bg=BAR_BG, height=32)
titlebar.pack(fill="x", side="top")

# Canvas for the circular shade on title
shade_canvas = tk.Canvas(
    titlebar, bg=BAR_BG, highlightthickness=0, bd=0
)
shade_canvas.place(x=0, y=0, relwidth=1, relheight=1)


def update_shade(event):
    # mouse position in screen coords
    pointer_x = root.winfo_pointerx()
    pointer_y = root.winfo_pointery()

    # titlebar origin in screen coords
    bar_x = titlebar.winfo_rootx()
    bar_y = titlebar.winfo_rooty()

    # convert to titlebar-local coords
    x = pointer_x - bar_x
    y = pointer_y - bar_y

    shade_canvas.delete("shade")
    shade_canvas.create_oval(
        x - SHADE_RADIUS, y - SHADE_RADIUS,
        x + SHADE_RADIUS, y + SHADE_RADIUS,
        fill="#262338", outline="", tags="shade"
    )


def clear_shade(event=None):
    shade_canvas.delete("shade")


for w in (titlebar, shade_canvas):
    w.bind("<Motion>", update_shade)
    w.bind("<Leave>", clear_shade)

# ========== VARIABLES ==========
input_path_var = tk.StringVar()
output_dir_var = tk.StringVar()
output_dir_var2 = tk.StringVar()
status_var = tk.StringVar(value="Select a file and click Convert.")

left_name_var = tk.StringVar(value="No input selected")
right_name_var = tk.StringVar(value="No PDF yet")

pad = 8

# ========== INPUT / OUTPUT BARS ==========
frame_input = tk.Frame(page_doc2pdf, bg="#70eae8")
frame_input.pack(fill="x", padx=pad, pady=(pad, 0))

tk.Label(frame_input, text="Input file:", bg="#70eae8", font=("Segoe UI", 12)).pack(side="left")
entry_input = tk.Entry(frame_input, textvariable=input_path_var, width=60)
entry_input.pack(side="left", padx=(3, 3))
btn_browse_input = tk.Button(frame_input, text="Browse...", command=select_input_file)
btn_browse_input.pack(side="left")

# --- small row under input bar ---
hint_row = tk.Frame(page_doc2pdf, bg="#70eae8")
hint_row.pack(anchor="center", pady=(10, 0))   # no fill, no expand

or_drag_label = tk.Label(
    hint_row,
    text="or drag and drop a file here",
    bg="#70eae8",
    fg="black",
    justify="center",
       font=("Segoe UI", 15, "italic"),
)
or_drag_label.pack(anchor="center")

# Enable drag-and-drop on the hint row
def handle_drop(event):
    """
    Handle a file dropped onto the drop zone.
    event.data is a string like:
      '{C:\\path\\to file.docx}' or 'C:\\path\\file1.docx C:\\path\\file2.docx'
    We'll just take the first file.
    """
    # tkinter's splitlist handles quoted/brace paths nicely
    paths = root.splitlist(event.data)
    if not paths:
        return

    filename = paths[0]
    allowed_exts = (".doc", ".docx", ".ppt", ".pptx", ".xls", ".xlsx", ".txt")

    ext = os.path.splitext(filename)[1].lower()

    if ext not in allowed_exts:
        messagebox.showerror(
            "Unsupported file",
            "Only these formats are supported:\n\n"
            ".doc, .docx\n.ppt, .pptx\n.xls, .xlsx\n.txt"
        )
        status_var.set("❌ Unsupported file dropped.")
        return 
    # update input path
    input_path_var.set(filename)

    # update LEFT box (icon + name)
    left_name_var.set(os.path.basename(filename))
    img = image_for_extension(filename)
    left_icon_label.config(image=img)
    left_icon_label.image = img

    # optional: status text
    status_var.set("File selected via drag & drop.")


drop_row = tk.Frame(page_doc2pdf, bg="#70eae8")
drop_row.pack(pady=(8, 12))   # space below the text

drop_box = tk.Label(
    drop_row,
    text="Drop your document here",
    bg="#76a3a2",
    fg="black",
    width=40,
    height=4,
    relief="ridge",
    bd=2,
    font=("Segoe UI", 11)
)
drop_box.pack()

# register this label as a drop target
drop_box.drop_target_register(DND_FILES)
drop_box.dnd_bind("<<Drop>>", handle_drop)








frame_output = tk.Frame(page_doc2pdf, bg="#6befec")
frame_output.pack(fill="x", padx=pad, pady=(pad, 0))

tk.Label(frame_output, text="Output folder (optional):", bg="#6befec", font=("Segoe UI", 12)).pack(side="left")
entry_output = tk.Entry(frame_output, textvariable=output_dir_var, width=45)
entry_output.pack(side="left", padx=(5, 5))
btn_browse_output = tk.Button(frame_output, text="Browse...", command=select_output_folder)
btn_browse_output.pack(side="left")

frame_buttons = tk.Frame(page_doc2pdf, bg="#6befec")
frame_buttons.pack(fill="x", padx=pad, pady=(pad, 0))

btn_convert = tk.Button(frame_buttons, text="Convert to PDF", command=on_convert_click, width=20)
btn_convert.pack(pady=(5, 5))

# Status label
label_status = tk.Label(page_doc2pdf, textvariable=status_var, anchor="w", fg="blue", bg="#70eae8")
label_status.pack(fill="x", padx=pad, pady=(0, pad))

# ========== NEW: PREVIEW BOXES ROW ==========
boxes_frame = tk.Frame(page_doc2pdf, bg="#4d4dff")
boxes_frame.pack(fill="x", padx=pad, pady=(pad, pad))

# Left box (input doc)
left_box = tk.Frame(
    boxes_frame,
    bg="#111111",
    width=350,
    height=140,
    highlightbackground="#4d4dff",
    highlightthickness=2
)
left_box.pack(side="left", expand=True, fill="both", padx=(0, pad))
left_box.pack_propagate(False)  # keep it large

left_icon_label = tk.Label(left_box, text="📄", font=("Segoe UI Emoji", 36),
                           bg="#111111", fg="white")
left_icon_label.pack(pady=(15, 5))

left_name_label = tk.Label(left_box, textvariable=left_name_var,
                           bg="#111111", fg="white", wraplength=320)
left_name_label.pack(pady=(0, 10))

# Right box (output PDF)
right_box = tk.Frame(
    boxes_frame,
    bg="#111111",
    width=350,
    height=140,
    highlightbackground="#4d4dff",
    highlightthickness=2
)
right_box.pack(side="left", expand=True, fill="both", padx=(pad, 0))
right_box.pack_propagate(False)

right_icon_label = tk.Label(right_box, text="📕", font=("Segoe UI Emoji", 36),
                            bg="#111111", fg="white")
right_icon_label.pack(pady=(15, 5))

right_name_label = tk.Label(right_box, textvariable=right_name_var,
                            bg="#111111", fg="white", wraplength=320)
right_name_label.pack(pady=(0, 10))

# ========== MAIN SHADE CANVAS ==========
APP_BG = "#0f0f14"
content_canvas = tk.Canvas(page_doc2pdf, bg=APP_BG, highlightthickness=0, bd=0)
content_canvas.pack(fill="both", expand=True)

controls_frame = tk.Frame(content_canvas, bg=APP_BG)
content_canvas.create_window((0, 0), window=controls_frame, anchor="nw")





## Batch conversion variables and functions



batch_folder_var = tk.StringVar()

def browse_batch_folder():
    folder = filedialog.askdirectory(title="Select folder with documents")
    if folder:
        batch_folder_var.set(folder)





def select_multiple_files():
    filetypes = [
        ("Supported", "*.doc *.docx *.ppt *.pptx *.xls *.xlsx *.txt"),
        ("Word", "*.doc *.docx"),
        ("PowerPoint", "*.ppt *.pptx"),
        ("Excel", "*.xls *.xlsx"),
        ("Text", "*.txt"),
    ]
    files = filedialog.askopenfilenames(
        title="Select documents to convert",
        filetypes=filetypes
    )
    if files:
        batch_folder_var.set(files)
        



def convert_folder_click():
    folder = batch_folder_var.get().strip()
    if not folder:
        messagebox.showwarning("No folder", "Please select a folder first.")
        return

    if not os.path.isdir(folder):
        messagebox.showerror("Error", "Selected folder does not exist.")
        return

    # same allowed extensions as elsewhere
    allowed_exts = (".doc", ".docx", ".ppt", ".pptx", ".xls", ".xlsx", ".txt")

    # list files in folder
    files = [
        f for f in os.listdir(folder)
        if os.path.isfile(os.path.join(folder, f))
        and os.path.splitext(f)[1].lower() in allowed_exts
    ]

    if not files:
        messagebox.showinfo("No documents", "No supported documents found in this folder.")
        return

    status_var_1.set(f"Converting {len(files)} file(s)...")
    root.update_idletasks()

    errors = []
    converted_count = 0
    number_of_files = len(files)
    

    for fname in files:
        in_path = os.path.join(folder, fname)
        try:
            # you can choose output dir:
            #   - same folder: convert_to_pdf(in_path, folder)
            #   - or a subfolder "PDFs" inside that folder:
            # out_dir = os.path.join(folder, "PDFs")
            # convert_to_pdf(in_path, out_dir)
            output_folder = output_dir_var2.get().strip()

            convert_to_pdf_1(in_path, output_folder,number_of_files)
            converted_count += 1
        except Exception as e:
            errors.append(f"{fname}: {e}")

    if errors:
        msg = f"Converted {converted_count} file(s), but some failed:\n\n"
        msg += "\n".join(errors[:10])
        if len(errors) > 10:
            msg += f"\n...and {len(errors)-10} more."
        messagebox.showwarning("Completed with errors", msg)
    else:
        messagebox.showinfo("Done", f"Successfully converted {converted_count} file(s) to PDF.")

    status_var_1.set("Batch conversion finished.")

 

below_bar = tk.Frame(controls_frame, bg=BAR_BG, height=32)
below_bar.pack(fill="x", side="top")
below_bar_label = tk.Label(
    below_bar, text="Convert a folder to any format", bg=BAR_BG, fg="white", font=("Segoe UI", 19)
)
below_bar_label.pack()
##

# ---- batch conversion controls ----
batch_frame = tk.Frame(controls_frame, bg="#1a1a1f")
batch_frame.pack(fill="x", padx=pad, pady=(10, 20))

# row: folder label + entry + browse button
batch_row = tk.Frame(batch_frame, bg="#1a1a1f")
batch_row.pack(fill="x", padx=pad, pady=(5, 5))

tk.Label(
    batch_row,
    text="Folder:",
    bg="#1a1a1f",
    fg="white",
    font=("Segoe UI", 11)
).pack(side="left")

icon = load_icon("C:\\Users\\ege_g\\OneDrive\\Masaüstü\\AnyDoc_to_PDF\\icons\\foldericon.png", size=(28, 28))

icon_label12 = tk.Label(
    batch_row,
    image=icon,
    bg="#1a1a1f"
)
icon_label12.pack(side="left", padx=(5, 0))
batch_entry = tk.Entry(batch_row, textvariable=batch_folder_var, width=60)
batch_entry.pack(side="left", padx=(5, 5))

batch_browse_btn = tk.Button(
    batch_row,
    text="Browse input folder",
    command=lambda:  browse_batch_folder()
)
batch_browse_btn.pack(side="left")

# row: Convert all button
 


# UI for output select of batch conversion
 

output_dir_select_frame = tk.Frame(batch_frame,  bg="#1a1a1f")
output_dir_select_frame.pack(fill="x", padx=pad, pady=(5, 5))
btw_label = tk.Label(
    output_dir_select_frame,
    text="Output folder (Required):",
    bg="#1a1a1f"    ,
    fg="white",         
    font=("Segoe UI", 11)
)
btw_label.pack(side="left")

icon2 = load_icon("C:\\Users\\ege_g\\OneDrive\\Masaüstü\\AnyDoc_to_PDF\\icons\\foldericon.png", size=(28, 28))

icon_label13 = tk.Label(
    output_dir_select_frame,
    image=icon2,
    bg="#1a1a1f"
)
icon_label13.pack(side="left", padx=(5, 0))
 


output_dir_entry = tk.Entry(output_dir_select_frame, textvariable=output_dir_var2, width=45)
output_dir_entry.pack(side="left", padx=(15, 15), pady=(0, 0))



btn_browse_output2 = tk.Button(output_dir_select_frame, text="Browse output folder", command=browse_output_folder)
btn_browse_output2.pack(side="left")



## Convert all folder button row

batch_buttons_row = tk.Frame(batch_frame, bg="#1a1a1f")
batch_buttons_row.pack(fill="x", padx=pad, pady=(5, 5))

batch_convert_btn = tk.Button(
    batch_buttons_row,
    text="Convert ALL documents in this folder",
    command=lambda: convert_folder_click(),
    width=35
)
batch_convert_btn.pack(pady=(3, 3))


status_var_1 = tk.StringVar(value="Status: Ready for batch conversion.")


status_for_folder = tk.Label(batch_frame, textvariable=status_var_1, anchor="w", fg="blue", bg="#dff5f4")
status_for_folder.pack(fill="x", padx=2, pady=(2, 3))











def update_layout(event=None):
    canvas_width = content_canvas.winfo_width()
    content_canvas.itemconfig("controls_window", width=canvas_width)


content_canvas.delete("all")
controls_window = content_canvas.create_window(
    (0, 0), window=controls_frame, anchor="nw", tags=("controls_window",)
)


def update_shade_main(event):
    pointer_x = root.winfo_pointerx()
    pointer_y = root.winfo_pointery()

    canvas_x = content_canvas.winfo_rootx()
    canvas_y = content_canvas.winfo_rooty()

    x = pointer_x - canvas_x
    y = pointer_y - canvas_y

    content_canvas.delete("shade_main")
    content_canvas.create_oval(
        x - SHADE_RADIUS, y - SHADE_RADIUS,
        x + SHADE_RADIUS, y + SHADE_RADIUS,
        fill="#262338", outline="", tags="shade_main"
    )
    content_canvas.tag_lower("shade_main", "controls_window")


def clear_shade_main(event=None):
    content_canvas.delete("shade_main")


content_canvas.bind("<Motion>", update_shade_main)
content_canvas.bind("<Leave>", clear_shade_main)
content_canvas.bind("<Configure>", update_layout)


def add_hover_cursor(widget, cursor="hand2", bg_hover="gray"):
    widget.bind("<Enter>", lambda e: widget.config(cursor=cursor, bg=bg_hover))
    widget.bind("<Leave>", lambda e: widget.config(cursor="", bg="gray90"))
 
def add_hover_cursor2(widget, cursor="hand2", bg_hover="#d1e7e7"):
    widget.bind("<Enter>", lambda e: widget.config(cursor=cursor, bg=bg_hover))
    widget.bind("<Leave>", lambda e: widget.config(cursor="", bg="#76a3a2")) 
def add_hover_cursor3(widget, cursor="hand2"):
    widget.bind("<Enter>", lambda e: widget.config(cursor=cursor))
    widget.bind("<Leave>", lambda e: widget.config(cursor="")) 

 
def add_hover_output_folder(widget, cursor="hand2"):
    def on_enter(e):
        if converted_check:  # only active after success
            widget.config(cursor=cursor, bg="gray")

    def on_leave(e):
        if converted_check:
            widget.config(cursor="", bg="#111111")  # or original color

    widget.bind("<Enter>", on_enter)
    widget.bind("<Leave>", on_leave)



add_hover_cursor(btn_browse_input)
add_hover_cursor(btn_browse_output)
add_hover_cursor(btn_convert)
add_hover_cursor2(drop_box)
add_hover_cursor3(left_box)
add_hover_cursor3(right_box)

def open_output_folder(event=None):
    global path1, converted_check

    if not converted_check or not path1:
        messagebox.showinfo("No PDF yet", "Please convert a file first.")
        return

    folder = os.path.dirname(path1)

    if not os.path.isdir(folder):
        messagebox.showerror("Error", "Output folder does not exist.")
        return

    try:
        # Windows: opens folder in Explorer
        os.startfile(folder)
    except Exception as e:
        messagebox.showerror("Error", f"Could not open folder:\n{e}")
 

 


# ===================== MULTI-FILE (SELECTED FILES) SECTION =====================
# Purpose: user selects multiple specific files (e.g., 5 out of 7) and converts them to PDF.
# This is separate from "single file" and "convert whole folder".

# ---- Vars (put near your other tk.StringVar definitions) ----
selected_files_var = tk.StringVar(value="")   # what you display in Entry
selected_files_list = []                      # actual list of selected file paths
multi_output_dir_var = tk.StringVar(value="") # output folder for this section
status_var_2 = tk.StringVar(value="Status: Ready for selected-files conversion.")

# ---- Functions (put with your other functions) ----
def select_multiple_specific_files():
    """Pick multiple individual files (not a folder)."""
    global selected_files_list

    filetypes = [
        ("Supported", "*.doc *.docx *.ppt *.pptx *.xls *.xlsx *.txt"),
        ("Word", "*.doc *.docx"),
        ("PowerPoint", "*.ppt *.pptx"),
        ("Excel", "*.xls *.xlsx"),
        ("Text", "*.txt"),
    ]
    files = filedialog.askopenfilenames(
        title="Select documents to convert (multiple)",
        filetypes=filetypes
    )
    if not files:
        return

    selected_files_list = list(files)

    # Display something readable in Entry
    if len(selected_files_list) <= 3:
        selected_files_var.set(" | ".join(selected_files_list))
    else:
        # show count + first filename (nice UX)
        selected_files_var.set(f"{len(selected_files_list)} files selected (e.g. {os.path.basename(selected_files_list[0])})")

    status_var_2.set(f"Selected {len(selected_files_list)} file(s).")

def browse_multi_output_folder():
    """Pick output folder for selected-files conversion."""
    folder = filedialog.askdirectory(title="Select output folder")
    if folder:
        multi_output_dir_var.set(os.path.normpath(folder))

def open_multi_output_folder(event=None):
    """Open selected-files output folder."""
    folder = multi_output_dir_var.get().strip()
    if not folder:
        messagebox.showwarning("No output folder", "Please select an output folder first.")
        return
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        messagebox.showerror("Error", f"Output folder does not exist:\n{folder}")
        return
    try:
        os.startfile(folder)
    except Exception as e:
        messagebox.showerror("Error", f"Could not open folder:\n{e}")

def convert_selected_files_click():
    """Convert only the selected individual files to PDF."""
    if not selected_files_list:
        messagebox.showwarning("No files", "Please select multiple files first.")
        return

    out_dir = multi_output_dir_var.get().strip()
    if not out_dir:
        out_dir = os.path.dirname(selected_files_list[0])

    allowed_exts = (".doc", ".docx", ".ppt", ".pptx", ".xls", ".xlsx", ".txt")
    files = [p for p in selected_files_list if os.path.splitext(p)[1].lower() in allowed_exts]

    if not files:
        messagebox.showinfo("No supported files", "No supported files were selected.")
        return

    status_var_2.set(f"Converting {len(files)} selected file(s)...")
    root.update_idletasks()

    errors = []
    converted = 0

    for p in files:
        try:
            convert_to_pdf28(p, out_dir)  # uses your existing convert_to_pdf()
            converted += 1
        except Exception as e:
            errors.append(f"{os.path.basename(p)}: {e}")

    if errors:
        msg = f"Converted {converted} file(s), but some failed:\n\n"
        msg += "\n".join(errors[:10])
        if len(errors) > 10:
            msg += f"\n...and {len(errors)-10} more."
        messagebox.showwarning("Completed with errors", msg)
        status_var_2.set("Finished (with errors).")
    else:
        messagebox.showinfo("Done", f"Successfully converted {converted} file(s) to PDF.")
        status_var_2.set("Finished successfully.")

def clear_selected_files():
    """Clear selection (nice UX)."""
    global selected_files_list
    selected_files_list = []
    selected_files_var.set("")
    status_var_2.set("Selection cleared.")

# ---- UI (put where you build your controls_frame UI, near the bottom) ----
multiple_file_row = tk.Frame(controls_frame, bg="yellow", height=32)
multiple_file_row.pack(fill="x", pady=(15, 8))
multiple_file_row.pack_propagate(False)

tk.Label(
    multiple_file_row,
    text="Convert multiple selected files to PDF",
    bg="yellow",
    fg="black",
    font=("Segoe UI", 19)
).pack(expand=True)

multi_frame = tk.Frame(controls_frame, bg="#1a1a1f")
multi_frame.pack(fill="x", padx=pad, pady=(0, 20))

# Selected files row
multi_input_row = tk.Frame(multi_frame, bg="#1a1a1f")
multi_input_row.pack(fill="x", padx=pad, pady=6)

path_for_image = "docicon1.png"
imgx = load_icon(path_for_image, size=(28, 28))
tk.Label(
    multi_input_row,
    text="Selected files:",
    image=imgx,
    compound="right",
    bg="#1a1a1f",
    fg="white",
    font=("Segoe UI", 11)
).pack(side="left")

multi_files_entry = tk.Entry(multi_input_row, textvariable=selected_files_var, width=55)
multi_files_entry.pack(side="left", padx=8)

choose_button = tk.Button(
    multi_input_row,
    text="Choose files...",
    command=select_multiple_specific_files
)
choose_button.pack(side="left", padx=(0, 6))
clear_button = tk.Button(
    multi_input_row,
    text="Clear",
    command=clear_selected_files
)
clear_button.pack(side="left")
# Output folder row
multi_output_row = tk.Frame(multi_frame, bg="#1a1a1f")
multi_output_row.pack(fill="x", padx=pad, pady=6)





icon3 = load_icon("foldericon.png", size=(28, 28))

tk.Label(
    multi_output_row,
    text="Output folder:",
    bg="#1a1a1f",
    image=icon3,
    compound="right",
    fg="white",
    
    font=("Segoe UI", 11)
).pack(side="left")

multi_out_entry = tk.Entry(multi_output_row, textvariable=multi_output_dir_var, width=55)
multi_out_entry.pack(side="left", padx=8)

browse_button_= tk.Button(
    multi_output_row,
    text="Browse...",
    command=browse_multi_output_folder
)
browse_button_.pack(side="left", padx=(0, 6))
open_button_ = tk.Button(
    multi_output_row,
    text="Open",
    command=open_multi_output_folder
)
open_button_.pack(side="left")
# Convert button + status
button_convert = tk.Button(
    multi_frame,
    text="Convert SELECTED files to PDF",
    command=convert_selected_files_click,
    width=35
)
button_convert.pack(pady=(10, 5))

tk.Label(
    multi_frame,
    textvariable=status_var_2,
    anchor="w",
    fg="blue",
    bg="#dff5f4"
).pack(fill="x", padx=2, pady=(2, 3))
# =================== END MULTI-FILE (SELECTED FILES) SECTION ===================




def add_button_hover(btn, normal_bg, hover_bg, normal_fg=None, hover_fg=None, cursor="hand2"):
    # Read current colors if not provided
    if normal_fg is None:
        normal_fg = btn.cget("fg")
    if hover_fg is None:
        hover_fg = normal_fg

    def on_enter(e):
        btn.config(bg=hover_bg, fg=hover_fg, cursor=cursor)

    def on_leave(e):
        btn.config(bg=normal_bg, fg=normal_fg, cursor="")

    btn.config(bg=normal_bg, fg=normal_fg)
    btn.bind("<Enter>", on_enter)
    btn.bind("<Leave>", on_leave)

add_button_hover(button_convert, normal_bg="gray90", hover_bg="gray")
add_button_hover(browse_button_, normal_bg="gray90", hover_bg="gray")
add_button_hover(open_button_, normal_bg="gray90", hover_bg="gray")
add_button_hover(choose_button, normal_bg="gray90", hover_bg="gray")
add_button_hover(clear_button, normal_bg="gray90", hover_bg="gray")
add_button_hover(batch_browse_btn, normal_bg="gray90", hover_bg="gray")

add_button_hover(btn_browse_output2, normal_bg="gray90", hover_bg="gray")
add_button_hover(batch_convert_btn, normal_bg="gray90", hover_bg="gray")


 


def add_tab_hover(tab):
    def enter(e):
        # only hover if NOT selected
      
        tab.config(bg="#2a2a36", fg=TXT, cursor="hand2")
    def leave(e):
        if mode_var.get() != tab.cget("value"):
            tab.config(bg=SEG_BG, fg=UNSEL_FG)

    tab.config(fg=UNSEL_FG)  # default for unselected
    tab.bind("<Enter>", enter)
    tab.bind("<Leave>", leave)

add_tab_hover(tab1)
add_tab_hover(tab2)


 



# ---------- PAGE CONTAINERS ----------
  # new page UI will go inside this


# ===================== PDF -> WORD / EXCEL (PAGE 2) =====================

pdf_input_var = tk.StringVar(value="")
pdf_outdir_var = tk.StringVar(value="")
pdf_status_var = tk.StringVar(value="Select a PDF and convert to Word or Excel.")
pdf_left_name_var = tk.StringVar(value="No PDF selected")
pdf_right_name_var = tk.StringVar(value="No output yet")

pdf_converted_path = None
pdf_converted_ok = False

def select_pdf_file():
    filename = filedialog.askopenfilename(
        title="Select a PDF",
        filetypes=[("PDF", "*.pdf")]
    )
    if not filename:
        return
    pdf_input_var.set(filename)
    pdf_left_name_var.set(os.path.basename(filename))

    # left icon
    img = ICONS["pdf"]
    pdf_left_icon_label.config(image=img)
    pdf_left_icon_label.image = img

    pdf_status_var.set("PDF selected.")

def browse_pdf_output_folder():
    folder = filedialog.askdirectory(title="Select output folder")
    if not folder:
        return
    pdf_outdir_var.set(os.path.normpath(folder))

def open_pdf_output_folder(event=None):
    global pdf_converted_ok, pdf_converted_path

    # if converted -> open containing folder of file, else open chosen output folder
    if pdf_converted_ok and pdf_converted_path:
        folder = os.path.dirname(pdf_converted_path)
    else:
        folder = pdf_outdir_var.get().strip()

    if not folder:
        messagebox.showwarning("No output folder", "Please select an output folder first.")
        return
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        messagebox.showerror("Error", f"Folder does not exist:\n{folder}")
        return
    try:
        os.startfile(folder)
    except Exception as e:
        messagebox.showerror("Error", f"Could not open folder:\n{e}")

def extract_pdf_text(pdf_path: str) -> str:
    reader = PdfReader(pdf_path)
    chunks = []
    for page in reader.pages:
        txt = page.extract_text() or ""
        if txt.strip():
            chunks.append(txt)
    return "\n\n".join(chunks).strip()



def convert_pdf_to_xlsx(pdf_path: str, output_dir: str) -> str:
    """
    Offline PDF -> XLSX:
    1) If camelot is available, try extracting tables into separate sheets.
    2) Fallback: write extracted text lines into column A (always works).
    """
    if not os.path.exists(pdf_path):
        raise FileNotFoundError("Input PDF not found.")
    if not output_dir:
        raise FileNotFoundError("Output folder not specified.")

    pdf_path = os.path.abspath(pdf_path)
    output_dir = os.path.abspath(output_dir)
    os.makedirs(output_dir, exist_ok=True)

    base = os.path.splitext(os.path.basename(pdf_path))[0]
    out_path = os.path.join(output_dir, base + ".xlsx")

    wb = Workbook()
    # remove default sheet later if we add table sheets
    default_ws = wb.active
    default_ws.title = "PDF_Text"

    wrote_any_table = False

    # --- Try Camelot tables first (best for real tables) ---
    if camelot is not None:
        try:
            # "stream" works for whitespace-separated tables
            # "lattice" works when there are cell borders/lines
            # We'll try stream then lattice as fallback.
            tables = None
            try:
                tables = camelot.read_pdf(pdf_path, pages="all", flavor="stream")
            except Exception:
                tables = None

            if not tables or tables.n == 0:
                try:
                    tables = camelot.read_pdf(pdf_path, pages="all", flavor="lattice")
                except Exception:
                    tables = None

            if tables and tables.n > 0:
                # create one sheet per table
                for idx, t in enumerate(tables, start=1):
                    ws = wb.create_sheet(title=f"Table_{idx}")
                    df = t.df  # pandas DataFrame
                    for r in range(df.shape[0]):
                        for c in range(df.shape[1]):
                            val = df.iat[r, c]
                            ws.cell(row=r + 1, column=c + 1, value=str(val) if val is not None else "")
                wrote_any_table = True
                pdf2_folder_out_var.set(output_dir)
        except Exception:
            # table extraction failed, we'll fallback to text lines
            wrote_any_table = False

    # --- Fallback: text lines in column A (always works) ---
    text = extract_pdf_text_pymupdf(pdf_path)
    if not text and not wrote_any_table:
        raise ValueError(
            "No extractable text found and no tables detected. This PDF is likely scanned (image-based). "
            "For scanned PDFs you need OCR (e.g., Tesseract/EasyOCR) or a cloud converter."
        )

    if text:
        lines = _clean_lines(text)
        for i, ln in enumerate(lines, start=1):
            default_ws.cell(row=i, column=1, value=ln)

    # If we created table sheets, keep the text sheet too (useful debugging),
    # but if it’s empty you can remove it:
    if wrote_any_table and default_ws.max_row == 1 and (default_ws["A1"].value in (None, "")):
        wb.remove(default_ws)

    wb.save(out_path)
    return out_path





def convert_pdf_to_target(pdf_path: str, output_dir: str, target: str) -> str:
    """target: 'docx' or 'xlsx'"""
    target = target.lower().strip()
    if target == "docx":
        return convert_pdf_to_docx(pdf_path, output_dir)
    if target == "xlsx":
        return convert_pdf_to_xlsx(pdf_path, output_dir)
    raise ValueError("Unknown target (use 'docx' or 'xlsx').")




def convert_pdf_to_docx3(pdf_path: str, output_dir: str) -> str:

    if not os.path.exists(pdf_path):
        raise FileNotFoundError("Input PDF not found.")
    if not output_dir:
        raise FileNotFoundError("Output folder not specified.")

    pdf_path = os.path.abspath(pdf_path)
    output_dir = os.path.abspath(output_dir)
    os.makedirs(output_dir, exist_ok=True)

    text = extract_pdf_text_pymupdf(pdf_path)
    if not text:
        raise ValueError(
            "No extractable text found. This PDF is likely scanned (image-based). "
            "For scanned PDFs you need OCR (e.g., Tesseract/EasyOCR) or a cloud converter."
        )

    base = os.path.splitext(os.path.basename(pdf_path))[0]
    out_path = os.path.join(output_dir, base + ".docx")

    docx = Document()
    # Write as paragraphs (simple + stable)
    for para in text.split("\n"):
        p = para.strip()
        if p:
            docx.add_paragraph(p)
        else:
            # preserve empty lines lightly
            docx.add_paragraph("")
    docx.save(out_path)
    folderpath = out_path.rsplit("\\", 1)[0]

    pdf_outdir_var.set(folderpath)
    return out_path




def convert_pdf_to_xlsx3(pdf_path: str, output_dir: str) -> str:
    """
    Offline PDF -> XLSX:
    1) If camelot is available, try extracting tables into separate sheets.
    2) Fallback: write extracted text lines into column A (always works).
    """
    if not os.path.exists(pdf_path):
        raise FileNotFoundError("Input PDF not found.")
    if not output_dir:
        raise FileNotFoundError("Output folder not specified.")

    pdf_path = os.path.abspath(pdf_path)
    output_dir = os.path.abspath(output_dir)
    os.makedirs(output_dir, exist_ok=True)

    base = os.path.splitext(os.path.basename(pdf_path))[0]
    out_path = os.path.join(output_dir, base + ".xlsx")

    wb = Workbook()
    # remove default sheet later if we add table sheets
    default_ws = wb.active
    default_ws.title = "PDF_Text"

    wrote_any_table = False

    # --- Try Camelot tables first (best for real tables) ---
    if camelot is not None:
        try:
            # "stream" works for whitespace-separated tables
            # "lattice" works when there are cell borders/lines
            # We'll try stream then lattice as fallback.
            tables = None
            try:
                tables = camelot.read_pdf(pdf_path, pages="all", flavor="stream")
            except Exception:
                tables = None

            if not tables or tables.n == 0:
                try:
                    tables = camelot.read_pdf(pdf_path, pages="all", flavor="lattice")
                except Exception:
                    tables = None

            if tables and tables.n > 0:
                # create one sheet per table
                for idx, t in enumerate(tables, start=1):
                    ws = wb.create_sheet(title=f"Table_{idx}")
                    df = t.df  # pandas DataFrame
                    for r in range(df.shape[0]):
                        for c in range(df.shape[1]):
                            val = df.iat[r, c]
                            ws.cell(row=r + 1, column=c + 1, value=str(val) if val is not None else "")
                wrote_any_table = True
                pdf_outdir_var.set(output_dir)
        except Exception:
            # table extraction failed, we'll fallback to text lines
            wrote_any_table = False

    # --- Fallback: text lines in column A (always works) ---
    text = extract_pdf_text_pymupdf(pdf_path)
    if not text and not wrote_any_table:
        raise ValueError(
            "No extractable text found and no tables detected. This PDF is likely scanned (image-based). "
            "For scanned PDFs you need OCR (e.g., Tesseract/EasyOCR) or a cloud converter."
        )

    if text:
        lines = _clean_lines(text)
        for i, ln in enumerate(lines, start=1):
            default_ws.cell(row=i, column=1, value=ln)

    # If we created table sheets, keep the text sheet too (useful debugging),
    # but if it’s empty you can remove it:
    if wrote_any_table and default_ws.max_row == 1 and (default_ws["A1"].value in (None, "")):
        wb.remove(default_ws)

    wb.save(out_path)
    return out_path











def do_pdf_convert(target: str):
    """
    target: "word" or "excel"
    """
    global pdf_converted_ok, pdf_converted_path

    pdf_path = pdf_input_var.get().strip()
    out_dir = pdf_outdir_var.get().strip()

    if not pdf_path:
        messagebox.showwarning("No PDF", "Please select a PDF first.")
        return
    if not os.path.isfile(pdf_path):
        messagebox.showerror("Error", "Selected PDF does not exist.")
        return
    if not out_dir:
        out_dir = os.path.dirname(pdf_path)

    os.makedirs(out_dir, exist_ok=True)

    pdf_status_var.set("Converting... Please wait.")
    root.update_idletasks()

    try:
        if target == "word":
            out_path = convert_pdf_to_docx3(pdf_path, out_dir)
        else:
            out_path = convert_pdf_to_xlsx3(pdf_path, out_dir)

        pdf_converted_ok = True
        pdf_converted_path = out_path

        pdf_status_var.set("✔ Conversion completed successfully.")

        # right icon + name
        if out_path.lower().endswith(".docx"):
            img = ICONS["word"]
        else:
            img = ICONS["excel"]

        pdf_right_icon_label.config(image=img)
        pdf_right_icon_label.image = img
        pdf_right_name_var.set(os.path.basename(out_path))

        # make right box clickable to open folder
        pdf_right_box.bind("<Button-1>", open_pdf_output_folder)
        
        messagebox.showinfo("Success", f"Created:\n{out_path}")

    except Exception as e:
        pdf_status_var.set("❌ Conversion failed.")
        messagebox.showerror("Conversion failed", str(e))







# ===================== UI: PAGE PDF -> WORD/EXCEL =====================

pad2 = 8

# top title row inside page_pdf2doc
pdf_title = tk.Frame(pdf2_inner, bg=BAR_BG, height=32)
pdf_title.pack(fill="x", side="top")
pdf_title.pack_propagate(False)

tk.Label(
    pdf_title,
    text="PDF → Word / Excel",
    bg=BAR_BG,
    fg="white",
    font=("Segoe UI", 14, "bold")
).pack(pady=4)

# input bar
pdf_in_frame = tk.Frame(pdf2_inner, bg="#70eae8")
pdf_in_frame.pack(fill="x", padx=pad2, pady=(pad2, 0))

tk.Label(pdf_in_frame, text="Input PDF:", bg="#70eae8", font=("Segoe UI", 12)).pack(side="left")
pdf_in_entry = tk.Entry(pdf_in_frame, textvariable=pdf_input_var, width=60)
pdf_in_entry.pack(side="left", padx=(5, 5))
pdf_in_btn = tk.Button(pdf_in_frame, text="Browse...", command=select_pdf_file)
pdf_in_btn.pack(side="left")

# output folder bar
pdf_out_frame = tk.Frame(pdf2_inner, bg="#6befec")
pdf_out_frame.pack(fill="x", padx=pad2, pady=(pad2, 0))

label01 = tk.Label(pdf_out_frame, text="Output folder (required):", bg="#6befec", font=("Segoe UI", 12))
label01.pack(side="left")
pdf_out_entry = tk.Entry(pdf_out_frame, textvariable=pdf_outdir_var, width=45)
pdf_out_entry.pack(side="left", padx=(5, 5))
pdf_out_btn = tk.Button(pdf_out_frame, text="Browse...", command=browse_pdf_output_folder)
pdf_out_btn.pack(side="left")
pdf_open_btn = tk.Button(pdf_out_frame, text="Open", command=open_pdf_output_folder)
pdf_open_btn.pack(side="left", padx=(8, 0))

# buttons row
pdf_btns = tk.Frame(pdf2_inner, bg="#6befec")
pdf_btns.pack(fill="x", padx=pad2, pady=(pad2, 0))

btn_to_word = tk.Button(pdf_btns, text="Convert to Word (.docx)", width=25, command=lambda: do_pdf_convert("word"))
btn_to_word.pack(side="left", padx=(0, 10), pady=6)

btn_to_excel = tk.Button(pdf_btns, text="Convert to Excel (.xlsx)", width=25, command=lambda: do_pdf_convert("excel"))
btn_to_excel.pack(side="left", pady=6)

# status
pdf_status_lbl = tk.Label(pdf2_inner, textvariable=pdf_status_var, anchor="w", fg="blue", bg="#70eae8")
pdf_status_lbl.pack(fill="x", padx=pad2, pady=(0, pad2))

# preview boxes row
pdf_boxes = tk.Frame(pdf2_inner, bg="#4d4dff")
pdf_boxes.pack(fill="x", padx=pad2, pady=(pad2, pad2))

pdf_left_box = tk.Frame(pdf_boxes, bg="#111111", width=350, height=140, highlightbackground="#4d4dff", highlightthickness=2)
pdf_left_box.pack(side="left", expand=True, fill="both", padx=(0, pad2))
pdf_left_box.pack_propagate(False)

pdf_left_icon_label = tk.Label(pdf_left_box, image=ICONS["pdf"], bg="#111111")
pdf_left_icon_label.pack(pady=(18, 6))
pdf_left_name_label = tk.Label(pdf_left_box, textvariable=pdf_left_name_var, bg="#111111", fg="white", wraplength=320)
pdf_left_name_label.pack(pady=(0, 10))

pdf_right_box = tk.Frame(pdf_boxes, bg="#111111", width=350, height=140, highlightbackground="#4d4dff", highlightthickness=2)
pdf_right_box.pack(side="left", expand=True, fill="both", padx=(pad2, 0))
pdf_right_box.pack_propagate(False)

pdf_right_icon_label = tk.Label(pdf_right_box, text="📄", font=("Segoe UI Emoji", 36), bg="#111111", fg="white")
pdf_right_icon_label.pack(pady=(18, 6))
pdf_right_name_label = tk.Label(pdf_right_box, textvariable=pdf_right_name_var, bg="#111111", fg="white", wraplength=320)
pdf_right_name_label.pack(pady=(0, 10))

# make right box feel clickable after conversion (hover optional)
def add_hover_box(box, on_bg="#1b1b24", off_bg="#111111"):
    def enter(e):
        box.config(bg=on_bg, cursor="hand2")
    def leave(e):
        box.config(bg=off_bg, cursor="")
    box.bind("<Enter>", enter)
    box.bind("<Leave>", leave)

add_hover_box(pdf_right_box)

# reuse your hover function for buttons
add_button_hover(pdf_in_btn, normal_bg="gray90", hover_bg="gray")
add_button_hover(pdf_out_btn, normal_bg="gray90", hover_bg="gray")
add_button_hover(pdf_open_btn, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_to_word, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_to_excel, normal_bg="gray90", hover_bg="gray")




# ===================== PDF -> WORD/EXCEL (LibreOffice) =====================




def extract_pdf_text_pymupdf(pdf_path: str) -> str:
    """
    Reliable text extraction for text-based PDFs.
    Returns "" if no extractable text (e.g., scanned image PDFs).
    """
    doc = fitz.open(pdf_path)
    parts = []
    for page in doc:
        txt = page.get_text("text") or ""
        txt = txt.strip()
        if txt:
            parts.append(txt)
    doc.close()
    return "\n\n".join(parts).strip()


def _clean_lines(text: str) -> list[str]:
    # normalize whitespace but keep lines
    lines = []
    for ln in text.splitlines():
        ln = re.sub(r"\s+", " ", ln).strip()
        if ln:
            lines.append(ln)
    return lines



def convert_pdf_to_docx(pdf_path: str, output_dir: str) -> str:

    if not os.path.exists(pdf_path):
        raise FileNotFoundError("Input PDF not found.")
    if not output_dir:
        raise FileNotFoundError("Output folder not specified.")

    pdf_path = os.path.abspath(pdf_path)
    output_dir = os.path.abspath(output_dir)
    os.makedirs(output_dir, exist_ok=True)

    text = extract_pdf_text_pymupdf(pdf_path)
    if not text:
        raise ValueError(
            "No extractable text found. This PDF is likely scanned (image-based). "
            "For scanned PDFs you need OCR (e.g., Tesseract/EasyOCR) or a cloud converter."
        )

    base = os.path.splitext(os.path.basename(pdf_path))[0]
    out_path = os.path.join(output_dir, base + ".docx")

    docx = Document()
    # Write as paragraphs (simple + stable)
    for para in text.split("\n"):
        p = para.strip()
        if p:
            docx.add_paragraph(p)
        else:
            # preserve empty lines lightly
            docx.add_paragraph("")
    docx.save(out_path)
    folderpath = out_path.rsplit("\\", 1)[0]

    pdf2_folder_out_var.set(folderpath)
    return out_path



def convert_pdf_to_docx2(pdf_path: str, output_dir: str) -> str:

    if not os.path.exists(pdf_path):
        raise FileNotFoundError("Input PDF not found.")
    if not output_dir:
        raise FileNotFoundError("Output folder not specified.")

    pdf_path = os.path.abspath(pdf_path)
    output_dir = os.path.abspath(output_dir)
    os.makedirs(output_dir, exist_ok=True)

    text = extract_pdf_text_pymupdf(pdf_path)
    if not text:
        raise ValueError(
            "No extractable text found. This PDF is likely scanned (image-based). "
            "For scanned PDFs you need OCR (e.g., Tesseract/EasyOCR) or a cloud converter."
        )

    base = os.path.splitext(os.path.basename(pdf_path))[0]
    out_path = os.path.join(output_dir, base + ".docx")

    docx = Document()
    # Write as paragraphs (simple + stable)
    for para in text.split("\n"):
        p = para.strip()
        if p:
            docx.add_paragraph(p)
        else:
            # preserve empty lines lightly
            docx.add_paragraph("")
    docx.save(out_path)
    folderpath = out_path.rsplit("\\", 1)[0]

    pdf2_selected_out_var.set(folderpath)
    return out_path


def convert_pdf_to_xlsx2(pdf_path: str, output_dir: str) -> str:
    """
    Offline PDF -> XLSX:
    1) If camelot is available, try extracting tables into separate sheets.
    2) Fallback: write extracted text lines into column A (always works).
    """
    if not os.path.exists(pdf_path):
        raise FileNotFoundError("Input PDF not found.")
    if not output_dir:
        raise FileNotFoundError("Output folder not specified.")

    pdf_path = os.path.abspath(pdf_path)
    output_dir = os.path.abspath(output_dir)
    os.makedirs(output_dir, exist_ok=True)

    base = os.path.splitext(os.path.basename(pdf_path))[0]
    out_path = os.path.join(output_dir, base + ".xlsx")

    wb = Workbook()
    # remove default sheet later if we add table sheets
    default_ws = wb.active
    default_ws.title = "PDF_Text"

    wrote_any_table = False

    # --- Try Camelot tables first (best for real tables) ---
    if camelot is not None:
        try:
            # "stream" works for whitespace-separated tables
            # "lattice" works when there are cell borders/lines
            # We'll try stream then lattice as fallback.
            tables = None
            try:
                tables = camelot.read_pdf(pdf_path, pages="all", flavor="stream")
            except Exception:
                tables = None

            if not tables or tables.n == 0:
                try:
                    tables = camelot.read_pdf(pdf_path, pages="all", flavor="lattice")
                except Exception:
                    tables = None

            if tables and tables.n > 0:
                # create one sheet per table
                for idx, t in enumerate(tables, start=1):
                    ws = wb.create_sheet(title=f"Table_{idx}")
                    df = t.df  # pandas DataFrame
                    for r in range(df.shape[0]):
                        for c in range(df.shape[1]):
                            val = df.iat[r, c]
                            ws.cell(row=r + 1, column=c + 1, value=str(val) if val is not None else "")
                wrote_any_table = True
                pdf2_selected_out_var.set(output_dir)
        except Exception:
            # table extraction failed, we'll fallback to text lines
            wrote_any_table = False

    # --- Fallback: text lines in column A (always works) ---
    text = extract_pdf_text_pymupdf(pdf_path)
    if not text and not wrote_any_table:
        raise ValueError(
            "No extractable text found and no tables detected. This PDF is likely scanned (image-based). "
            "For scanned PDFs you need OCR (e.g., Tesseract/EasyOCR) or a cloud converter."
        )

    if text:
        lines = _clean_lines(text)
        for i, ln in enumerate(lines, start=1):
            default_ws.cell(row=i, column=1, value=ln)

    # If we created table sheets, keep the text sheet too (useful debugging),
    # but if it’s empty you can remove it:
    if wrote_any_table and default_ws.max_row == 1 and (default_ws["A1"].value in (None, "")):
        wb.remove(default_ws)

    wb.save(out_path)
    return out_path

















def convert_pdf_to_target2(pdf_path, output_dir, target):
    """target: 'docx' or 'xlsx' """
    if target == "docx":
        return convert_pdf_to_docx2(pdf_path, output_dir)
    elif target == "xlsx":
        return convert_pdf_to_xlsx2(pdf_path, output_dir)
    else:
        raise ValueError("Unknown target.")







# ===================== PDF -> WORD/EXCEL (UI + LOGIC) =====================

pdf2_target_var = tk.StringVar(value="docx")   # docx / xlsx

pdf2_input_var = tk.StringVar(value="")
pdf2_out_var = tk.StringVar(value="")
pdf2_status_var = tk.StringVar(value="Status: Ready (PDF → Word/Excel).")

pdf2_folder_var = tk.StringVar(value="")
pdf2_folder_out_var = tk.StringVar(value="")
pdf2_folder_status_var = tk.StringVar(value="Status: Ready for folder conversion.")

pdf2_selected_var = tk.StringVar(value="")
pdf2_selected_out_var = tk.StringVar(value="")
pdf2_selected_status_var = tk.StringVar(value="Status: Ready for selected-PDF conversion.")
pdf2_selected_list = []


def pdf2_browse_input_pdf():
    filetypes = [("PDF files", "*.pdf")]
    f = filedialog.askopenfilename(title="Select a PDF", filetypes=filetypes)
    if f:
        pdf2_input_var.set(f)
        pdf2_status_var.set("PDF selected.")


def pdf2_browse_output_folder_single():
    folder = filedialog.askdirectory(title="Select output folder")
    if folder:
        pdf2_out_var.set(os.path.normpath(folder))


def pdf2_open_output_folder_single():
    folder = pdf2_out_var.get().strip()
    if not folder:
        messagebox.showwarning("No output folder", "Please select an output folder first.")
        return
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        messagebox.showerror("Error", f"Output folder does not exist:\n{folder}")
        return
    os.startfile(folder)


def pdf2_convert_single_click():
    pdf_path = pdf2_input_var.get().strip()
    out_dir = pdf2_out_var.get().strip()
    target = pdf2_target_var.get().strip()

    if not pdf_path:
        messagebox.showwarning("No PDF", "Please select a PDF first.")
        return
    if not out_dir:
        messagebox.showwarning("No output folder", "Please select an output folder first.")
        return

    pdf2_status_var.set("Converting... Please wait.")
    root.update_idletasks()

    try:
        out_file = convert_pdf_to_target2(pdf_path, out_dir, target)
        pdf2_status_var.set("✔ Conversion completed successfully.")
        messagebox.showinfo("Success", f"Created:\n{out_file}")
    except subprocess.CalledProcessError as e:
        pdf2_status_var.set("Conversion failed.")
        messagebox.showerror("Conversion failed", f"LibreOffice error:\n{e}")
    except Exception as e:
        pdf2_status_var.set("Unexpected error.")
        messagebox.showerror("Error", f"Unexpected error:\n{e}")


# ---------- Folder conversion (ALL PDFs in folder) ----------
def pdf2_browse_folder():
    folder = filedialog.askdirectory(title="Select folder with PDFs")
    if folder:
        pdf2_folder_var.set(os.path.normpath(folder))


def pdf2_browse_folder_output():
    folder = filedialog.askdirectory(title="Select output folder")
    if folder:
        pdf2_folder_out_var.set(os.path.normpath(folder))


def pdf2_open_folder_output():
    folder = pdf2_folder_out_var.get().strip()
    if not folder:
        messagebox.showwarning("No output folder", "Please select an output folder first.")
        return
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        messagebox.showerror("Error", f"Output folder does not exist:\n{folder}")
        return
    os.startfile(folder)


def pdf2_convert_folder_click():
    folder = pdf2_folder_var.get().strip()
    out_dir = pdf2_folder_out_var.get().strip()
    target = pdf2_target_var.get().strip()

    if not folder:
        messagebox.showwarning("No folder", "Please select a folder first.")
        return
    if not os.path.isdir(folder):
        messagebox.showerror("Error", "Selected folder does not exist.")
        return
    if not out_dir:
        out_dir = folder 

    pdfs = [
        os.path.join(folder, f)
        for f in os.listdir(folder)
        if os.path.isfile(os.path.join(folder, f)) and f.lower().endswith(".pdf")
    ]

    if not pdfs:
        messagebox.showinfo("No PDFs", "No PDF files found in this folder.")
        return

    pdf2_folder_status_var.set(f"Converting {len(pdfs)} PDF(s)...")
    root.update_idletasks()

    errors = []
    converted = 0

    for p in pdfs:
        try:
            convert_pdf_to_target(p, out_dir, target)
            converted += 1
        except Exception as e:
            errors.append(f"{os.path.basename(p)}: {e}")

    if errors:
        msg = f"Converted {converted} file(s), but some failed:\n\n"
        msg += "\n".join(errors[:10])
        if len(errors) > 10:
            msg += f"\n...and {len(errors)-10} more."
        messagebox.showwarning("Completed with errors", msg)
        pdf2_folder_status_var.set("Finished (with errors).")
    else:
        messagebox.showinfo("Done", f"Successfully converted {converted} file(s).")
        pdf2_folder_status_var.set("Finished successfully.")


# ---------- Selected PDFs conversion (multi-select) ----------
def pdf2_select_multiple_pdfs():
    global pdf2_selected_list
    files = filedialog.askopenfilenames(
        title="Select PDF files (multiple)",
        filetypes=[("PDF files", "*.pdf")]
    )
    if not files:
        return
    pdf2_selected_list = list(files)

    if len(pdf2_selected_list) <= 3:
        pdf2_selected_var.set(" | ".join(pdf2_selected_list))
    else:
        pdf2_selected_var.set(f"{len(pdf2_selected_list)} PDFs selected (e.g. {os.path.basename(pdf2_selected_list[0])})")

    pdf2_selected_status_var.set(f"Selected {len(pdf2_selected_list)} PDF(s).")


def pdf2_browse_selected_output():
    folder = filedialog.askdirectory(title="Select output folder")
    if folder:
        pdf2_selected_out_var.set(os.path.normpath(folder))


def pdf2_open_selected_output():
    folder = pdf2_selected_out_var.get().strip()
    if not folder:
        messagebox.showwarning("No output folder", "Please select an output folder first.")
        return
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        messagebox.showerror("Error", f"Output folder does not exist:\n{folder}")
        return
    os.startfile(folder)


def pdf2_clear_selected():
    global pdf2_selected_list
    pdf2_selected_list = []
    pdf2_selected_var.set("")
    pdf2_selected_status_var.set("Selection cleared.")


def pdf2_convert_selected_click():
    if not pdf2_selected_list:
        messagebox.showwarning("No PDFs", "Please choose multiple PDFs first.")
        return

    out_dir = pdf2_selected_out_var.get().strip()
    if not out_dir:
        out_dir = os.path.dirname(pdf2_selected_list[0])

    target = pdf2_target_var.get().strip()
    files = [p for p in pdf2_selected_list if p.lower().endswith(".pdf")]

    if not files:
        messagebox.showinfo("No PDFs", "No PDF files were selected.")
        return

    pdf2_selected_status_var.set(f"Converting {len(files)} selected PDF(s)...")
    root.update_idletasks()

    errors = []
    converted = 0

    for p in files:
        try:
            convert_pdf_to_target2(p, out_dir, target)
            converted += 1
        except Exception as e:
            errors.append(f"{os.path.basename(p)}: {e}")

    if errors:
        msg = f"Converted {converted} file(s), but some failed:\n\n"
        msg += "\n".join(errors[:10])
        if len(errors) > 10:
            msg += f"\n...and {len(errors)-10} more."
        messagebox.showwarning("Completed with errors", msg)
        pdf2_selected_status_var.set("Finished (with errors).")
    else:
        messagebox.showinfo("Done", f"Successfully converted {converted} file(s).")
        pdf2_selected_status_var.set("Finished successfully.")




# ===================== BUILD page_pdf2doc UI =====================

# Top title strip
pdf2_title = tk.Frame(pdf2_inner, bg=BAR_BG, height=40)
pdf2_title.pack(fill="x", pady=(10, 0))
pdf2_title.pack_propagate(False)

tk.Label(
    pdf2_title,
    text="PDF → Word / Excel",
    bg=BAR_BG,
    fg="white",
    font=("Segoe UI", 16, "bold")
).pack(pady=6)

# Target selector (docx/xlsx)
target_row = tk.Frame(pdf2_inner, bg="#0f0f14")
target_row.pack(fill="x", padx=pad, pady=(12, 8))

tk.Label(target_row, text="Convert to:", bg="#0f0f14", fg="white", font=("Segoe UI", 18)).pack(side="left")


rb_docx = tk.Radiobutton(target_row, text="Word (.docx)", variable=pdf2_target_var, value="docx",
                         bg="#0f0f14", fg="white", selectcolor="#4949d2", activebackground="#0f0f14",
                         indicatoron=0, padx=18, pady=8, bd=0)
rb_docx.pack(side="left", padx=(10, 8))

rb_xlsx = tk.Radiobutton(target_row, text="Excel (.xlsx)", variable=pdf2_target_var, value="xlsx",
                         bg="#0f0f14", fg="white", selectcolor="#4949d2", activebackground="#0f0f14",
                         indicatoron=0, padx=18, pady=8, bd=0)
rb_xlsx.pack(side="left")

# -------- Single PDF section --------
single_frame = tk.Frame(pdf2_inner, bg="#1a1a1f")
single_frame.pack(fill="x", padx=pad, pady=(8, 12))

# input row
row_in = tk.Frame(single_frame, bg="#2020A9")
row_in.pack(fill="x", padx=pad, pady=6)



# output row


# -------- Folder section --------
folder_header = tk.Frame(pdf2_inner, bg=BAR_BG, height=32)
folder_header.pack(fill="x", padx=pad, pady=(10, 0))
folder_header.pack_propagate(False)

tk.Label(folder_header, text="Convert ALL PDFs in a folder", bg=BAR_BG, fg="white", font=("Segoe UI", 14, "bold")).pack(pady=4)

folder_frame = tk.Frame(pdf2_inner, bg="#1a1a1f")
folder_frame.pack(fill="x", padx=pad, pady=(8, 12))

row_f1 = tk.Frame(folder_frame, bg="#1a1a1f")
row_f1.pack(fill="x", padx=pad, pady=6)
folder_icon = load_icon("foldericon.png", size=(20, 20))

tk.Label(row_f1, text="Folder:", bg="#1a1a1f", fg="white", font=("Segoe UI", 11), image=folder_icon,compound="right").pack(side="left")

ent_f = tk.Entry(row_f1, textvariable=pdf2_folder_var, width=60)
ent_f.pack(side="left", padx=8)

btn_f = tk.Button(row_f1, text="Browse folder...", command=pdf2_browse_folder)
btn_f.pack(side="left")

row_f2 = tk.Frame(folder_frame, bg="#1a1a1f")
row_f2.pack(fill="x", padx=pad, pady=6)

output_folder_icon = load_icon("foldericon.png", size=(20, 20))
tk.Label(row_f2, text="Output:", bg="#1a1a1f", fg="white", font=("Segoe UI", 11), image=output_folder_icon, compound="right").pack(side="left")


ent_fout = tk.Entry(row_f2, textvariable=pdf2_folder_out_var, width=60)
ent_fout.pack(side="left", padx=8)


btn_fout = tk.Button(row_f2, text="Browse...", command=pdf2_browse_folder_output)
btn_fout.pack(side="left", padx=(0, 6))


btn_fopen = tk.Button(row_f2, text="Open", command=pdf2_open_folder_output)
btn_fopen.pack(side="left")


btn_folder_convert = tk.Button(folder_frame, text="Convert ALL PDFs in folder", command=pdf2_convert_folder_click, width=35)
btn_folder_convert.pack(pady=(8, 6))

tk.Label(folder_frame, textvariable=pdf2_folder_status_var, anchor="w", fg="blue", bg="#dff5f4").pack(fill="x", padx=2, pady=(2, 3))


# -------- Multi-select PDFs section --------
multi_header = tk.Frame(pdf2_inner, bg=BAR_BG, height=32)
multi_header.pack(fill="x", padx=pad, pady=(10, 0))
multi_header.pack_propagate(False)

pdficon2 = load_icon("pdf.png", size=(20, 20))
tk.Label(multi_header, text="Convert SELECTED PDFs", bg=BAR_BG, fg="white", font=("Segoe UI", 14, "bold")).pack(pady=4)

multi_frame2 = tk.Frame(pdf2_inner, bg="#1a1a1f")
multi_frame2.pack(fill="x", padx=pad, pady=(8, 18))

row_m1 = tk.Frame(multi_frame2, bg="#1a1a1f")
row_m1.pack(fill="x", padx=pad, pady=6)

tk.Label(row_m1, text="Selected PDFs:", bg="#1a1a1f", fg="white", image=pdficon2, compound="right", font=("Segoe UI", 11)).pack(side="left")
ent_m = tk.Entry(row_m1, textvariable=pdf2_selected_var, width=60)
ent_m.pack(side="left", padx=8)
btn_m = tk.Button(row_m1, text="Choose PDFs...", command=pdf2_select_multiple_pdfs)
btn_m.pack(side="left", padx=(0, 6))
btn_mclear = tk.Button(row_m1, text="Clear", command=pdf2_clear_selected)
btn_mclear.pack(side="left")

row_m2 = tk.Frame(multi_frame2, bg="#1a1a1f")
row_m2.pack(fill="x", padx=pad, pady=6)
output_folder_icon2 = load_icon("foldericon.png", size=(20, 20))
tk.Label(row_m2, text="Output:", bg="#1a1a1f", fg="white", font=("Segoe UI", 11), image=output_folder_icon2, compound="right").pack(side="left")
ent_mout = tk.Entry(row_m2, textvariable=pdf2_selected_out_var, width=60, font=("Segoe UI", 14) )
ent_mout.pack(side="left", padx=8)
btn_mout = tk.Button(row_m2, text="Browse...", command=pdf2_browse_selected_output)
btn_mout.pack(side="left", padx=(0, 6))
btn_mopen = tk.Button(row_m2, text="Open", command=pdf2_open_selected_output)
btn_mopen.pack(side="left")

btn_mconvert = tk.Button(multi_frame2, text="Convert SELECTED PDFs", command=pdf2_convert_selected_click, width=35)
btn_mconvert.pack(pady=(8, 6))

tk.Label(multi_frame2, textvariable=pdf2_selected_status_var, anchor="w", fg="blue", bg="#dff5f4").pack(fill="x", padx=2, pady=(2, 3))

# hover styling (reuse your existing hover function)

add_button_hover(btn_f, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_fout, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_fopen, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_folder_convert, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_m, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_mclear, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_mout, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_mopen, normal_bg="gray90", hover_bg="gray")
add_button_hover(btn_mconvert, normal_bg="gray90", hover_bg="gray")
add_button_hover(rb_xlsx, normal_bg="black", hover_bg="gray")
add_button_hover(rb_docx, normal_bg="black", hover_bg="gray")

 # Start GUI loop
root.mainloop()