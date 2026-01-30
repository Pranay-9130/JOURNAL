import tkinter as tk
from tkinter import messagebox, filedialog
from tkinter.scrolledtext import ScrolledText
from tkinter import ttk # Import ttk for Combobox
from fpdf import FPDF
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.shared import Inches, Pt, RGBColor
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.enum.section import WD_HEADER_FOOTER, WD_SECTION
from docx.table import Table, _Cell
from docx.oxml import OxmlElement
from docx.shared import Length 
from google import genai
import time
import os
import platform
import subprocess
import json
import re
# --- Configuration File Path ---
CONFIG_FILE = "journal_autofill_config.json"
# --- Base Default Data Structure (Removed 'assessment') ---
BASE_DEFAULTS = {
    "name": "",
    "reg": "",
    "level": "",
    "word_count": "600",
    "assessment_type": "Reflective Journal" 
}
# --- Assessment Types for Dropdown ---
ASSESSMENT_TYPES = [
    "Reflective Journal",
    "Free Writing",
    "Pre-Learning Journal"
]
# --- Persistent Data Loading/Saving Functions ---

def save_defaults(data=None):
    """Saves the current global AUTOFILLED_DEFAULTS to the JSON file."""
    global AUTOFILLED_DEFAULTS
    data_to_save = data if data is not None else AUTOFILLED_DEFAULTS
    try:
        with open(CONFIG_FILE, 'w') as f:
            json.dump(data_to_save, f, indent=4)
    except Exception as e:
        print(f"Error saving autofill configuration: {e}")

def load_defaults():
    """Loads defaults from a JSON file, or returns BASE_DEFAULTS if file is missing/invalid."""
    global BASE_DEFAULTS
    loaded_data = BASE_DEFAULTS.copy()
    try:
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, 'r') as f:
                
                loaded_data.update(json.load(f))
                return loaded_data
        else:
            
            save_defaults(BASE_DEFAULTS)
            return BASE_DEFAULTS
    except Exception as e:
        print(f"Error loading config file: {e}. Using base defaults.")
       
        save_defaults(BASE_DEFAULTS) 
        return BASE_DEFAULTS

AUTOFILLED_DEFAULTS = load_defaults()
BG_MAIN = '#ecf0f1'      
BG_FRAME = '#ffffff'     
FG_TEXT = '#2c3e50'        
BORDER_COLOR = '#bdc3c7'   
# Action Colors - Consistent, vibrant, and deep
BTN_GENERATE = '#16a085'   
BTN_SUCCESS = '#27ae60'    
BTN_UPDATE = '#34495e'     
BTN_DANGER = '#c0392b'     
BTN_SAVE = '#9b59b6'       
API_KEY = "AIzaSyD3qFTdAnKGkjNkLICzNdZwH3D1EAOFjLs" 
client = None
if API_KEY:
    try:
        
        client = genai.Client(api_key=API_KEY)
    except Exception as e:
        messagebox.showerror("Initialization Error", f"Failed to initialize Gemini Client: {e}")
# ---------- Utility Functions (Styled for new look, logic unchanged) ----------
def save_new_defaults(toplevel, new_name_var, new_reg_var, new_level_var, new_word_count_var, new_assessment_type_var):
    """Saves the values from the Toplevel window to the global defaults AND saves to file."""
    global AUTOFILLED_DEFAULTS
    
    # 1. Update the global dictionary
    AUTOFILLED_DEFAULTS["name"] = new_name_var.get()
    AUTOFILLED_DEFAULTS["reg"] = new_reg_var.get()
    AUTOFILLED_DEFAULTS["level"] = new_level_var.get()
    AUTOFILLED_DEFAULTS["word_count"] = new_word_count_var.get()
    AUTOFILLED_DEFAULTS["assessment_type"] = new_assessment_type_var.get() 

    # 2. Save the updated data to the JSON config file
    save_defaults()
    
    toplevel.destroy()
    messagebox.showinfo("Success", "Persistent autofill data saved successfully. It will load when you click the 'Autofill' button.")

def update_autofill_data():
    """Opens a new window to allow the user to configure the persistent autofill data."""
    global AUTOFILLED_DEFAULTS
    
    update_window = tk.Toplevel(root)
    update_window.title("Update Persistent Autofill Data")
    update_window.geometry("500x350") # Adjusted size
    update_window.config(bg=BG_MAIN) 
    update_window.transient(root) 
    update_window.grab_set() # Modal behavior
    
    tk.Label(update_window, text="Configure Persistent Autofill Defaults", 
             font=('Helvetica', 12, 'bold'), bg=BG_MAIN, fg=FG_TEXT).pack(pady=10)

    # Fields list (Removed 'assessment')
    fields = [
        ("Student Name:", "name", 'entry'),
        ("Reg. Number:", "reg", 'entry'),
        ("Study Level (UG/PG):", "level", 'entry'),
        ("Default Word Count:", "word_count", 'entry'),
        ("Default Assessment Type:", "assessment_type", 'combobox')
    ]
    
    entry_vars = {}
    
    # Create fields in the new window
    for i, (label_text, key, widget_type) in enumerate(fields):
        frame = tk.Frame(update_window, bg=BG_MAIN)
        frame.pack(fill='x', padx=20, pady=5)
        
        tk.Label(frame, text=label_text, width=20, anchor='w', bg=BG_MAIN, fg=FG_TEXT, font=('Helvetica', 10)).pack(side='left')
        
        var = tk.StringVar(update_window, value=AUTOFILLED_DEFAULTS.get(key, BASE_DEFAULTS.get(key, "")))
        
        if widget_type == 'entry':
            widget = tk.Entry(frame, textvariable=var, width=30, bg=BG_FRAME, fg=FG_TEXT, 
                             relief=tk.FLAT, bd=1, highlightbackground=BORDER_COLOR, highlightthickness=1)
            widget.pack(side='right', expand=True, fill='x')
        elif widget_type == 'combobox':
            widget = ttk.Combobox(frame, textvariable=var, values=ASSESSMENT_TYPES, state="readonly", width=28)
            if var.get() not in ASSESSMENT_TYPES:
                var.set(ASSESSMENT_TYPES[0])
            widget.pack(side='right', expand=True, fill='x')
        
        entry_vars[key] = var
        
    save_btn = tk.Button(
        update_window, 
        text="Save New Defaults", 
        command=lambda: save_new_defaults(
            update_window, 
            entry_vars["name"], 
            entry_vars["reg"], 
            entry_vars["level"], 
            entry_vars["word_count"],
            entry_vars["assessment_type"] 
        ),
        bg=BTN_SUCCESS, 
        fg="white", 
        font=('Helvetica', 10, 'bold'),
        relief=tk.FLAT,
        pady=8,
        bd=0
    )
    save_btn.pack(pady=20, padx=20, fill='x')
    update_window.wait_window(update_window)


def autofill_entries():
    """Autofills the specified fields with the current AUTOFILLED_DEFAULTS."""
    global AUTOFILLED_DEFAULTS
    
    name_entry.delete(0, tk.END)
    name_entry.insert(0, AUTOFILLED_DEFAULTS.get("name", ""))
    
    reg_entry.delete(0, tk.END)
    reg_entry.insert(0, AUTOFILLED_DEFAULTS.get("reg", ""))
    
    level_entry.delete(0, tk.END)
    level_entry.insert(0, AUTOFILLED_DEFAULTS.get("level", ""))

    word_count_entry.delete(0, tk.END)
    word_count_entry.insert(0, AUTOFILLED_DEFAULTS.get("word_count", "600"))
    
    assessment_type_var.set(AUTOFILLED_DEFAULTS.get("assessment_type", ASSESSMENT_TYPES[0]))
    
    messagebox.showinfo("Autofill Complete", "Student Name, Reg. Number, Study Level, Word Count, and Assessment Type have been loaded from your saved profile.")


def generate_content():   
    """Generates the reflective journal content using the Gemini API."""
    if not client:
        messagebox.showerror("Error", "Gemini API client not initialized. Please provide a valid API key.")
        return

    topic = topic_entry.get()
    word_count_str = word_count_entry.get()
    
    if not topic.strip():
        messagebox.showerror("Error", "Please enter a valid Topic.")
        return
    if not word_count_str.isdigit() or int(word_count_str) <= 0:
        messagebox.showerror("Error", "Please enter a valid number of words.")
        return
    
    word_count = int(word_count_str)
    
    content_text.delete('1.0', tk.END)
    content_text.insert(tk.END, "Generating content... Please wait.")
    root.update()

    # The prompt remains structured, as the generated content is edited in the GUI
    # and saved in the appropriate format later.
    prompt = (
        f"Write a reflective journal entry on the topic: '{topic}'. "
        f"The content must be approximately {word_count} words, written in clear, simple, human-readable language, "
        "and follow this exact structure:\n\n"
        "1. Experience (Class/Content):\n\n"
        "2. Feelings (Emotional Reactions):\n\n"
        "3. Learning (Key Insights):\n\n"
        "4. Application (Practical Use): Use **bullet points** for specific, actionable steps.\n\n"
        "Conclusion:"
    )

    try:
        for attempt in range(3):
            try:
                response = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=prompt
                )
                content_text.delete('1.0', tk.END)
                content_text.insert(tk.END, response.text)
                return
            except Exception as e:
                if attempt < 2:
                    time.sleep(2 ** attempt)
                else:
                    raise e
    except Exception as e:
        content_text.delete('1.0', tk.END)
        messagebox.showerror("API Error", f"Failed to generate content: {e}")

# ---------- File Open Utility (No Change) ----------
def open_file(file_path):
    """Open a file with the default system application."""
    try:
        if platform.system() == "Windows":
            os.startfile(file_path)
        elif platform.system() == "Darwin":  # macOS
            subprocess.run(["open", file_path])
        else:  # Linux and others
            subprocess.run(["xdg-open", file_path])
    except Exception as e:
        messagebox.showwarning("Open File", f"Could not open file automatically: {e}")

# ---------- Save Functions (Updated Word Doc Logic) ----------

def save_pdf():
    """Saves content to a PDF file at user-chosen location and opens it."""
    content = content_text.get('1.0', tk.END).strip()
    if not content and assessment_type_var.get() == "Reflective Journal":
        messagebox.showerror("Error", "No content to save. Generate content first.")
        return

    # Metadata list (Removed 'Assessment Name')
    metadata = [
        ("Student Name", name_entry.get()),
        ("Student Registration Number", reg_entry.get()),
        ("Study Level : UG/PG", level_entry.get()),
        ("Subject Name", subject_entry.get()),
        ("Date", date_entry.get()),
        ("Journal Entry Topic", topic_entry.get()),
        ("Assessment Type", assessment_type_var.get()),
    ]

    file_path = filedialog.asksaveasfilename(
        defaultextension=".pdf",
        filetypes=[("PDF Document", "*.pdf")],
        title="Save PDF As"
    )

    if not file_path:
        return

    try:
        pdf = FPDF()
        pdf.add_page()
        pdf.set_font("Arial", size=12)

        pdf.set_font("Arial", 'B', 14)
        pdf.cell(0, 10, "Journal Submission", ln=True, align='C')
        pdf.set_font("Arial", size=12)
        pdf.ln(5)

        for label, value in metadata:
            pdf.cell(0, 8, f"{label}: {value}", ln=True)
        pdf.ln(10)
        
        pdf.set_font("Arial", 'B', 12)
        pdf.cell(0, 8, "Entry Content:", ln=True)
        pdf.set_font("Arial", size=10)
        
        for line in content.split('\n'):
            pdf.multi_cell(0, 5, line)

        pdf.output(file_path)
        messagebox.showinfo("Saved", f"PDF saved successfully at:\n{file_path}")
        open_file(file_path)

    except Exception as e:
        messagebox.showerror("Save Error", f"Failed to save PDF: {e}")

def set_column_width(column, width):
    """Utility to set column width in DOCX, required for precise control."""
    column.width = width
    column.shading_fill = 'EAEAEA'
    column.shading_pattern = 'CLEAR'
    
    # Set the column width in the grid
    tcW = column._element.xpath('w:tcPr/w:tcW')[0]
    tcW.set(qn('w:w'), str(width.twips))

def save_word():
    """
    Saves content to a Word file with appropriate formatting based on Assessment Type.
    """
    content = content_text.get('1.0', tk.END).strip()
    assessment_type = assessment_type_var.get()
    
    if not content and assessment_type == "Reflective Journal":
        messagebox.showerror("Error", "No content to save. Generate content first for the Reflective Journal format.")
        return

    # Metadata list (Removed 'Assessment Name')
    metadata = [
        ("Student Name", name_entry.get()),
        ("Student Registration Number", reg_entry.get()),
        ("Study Level : UG/PG", level_entry.get()),
        ("Subject Name", subject_entry.get()),
        ("Date", date_entry.get()),
        ("Journal Entry Topic", topic_entry.get()),
        ("Assessment Type", assessment_type),
    ]

    file_path = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Word Document", "*.docx")],
        title="Save Word Document As"
    )

    if not file_path:
        return

    try:
        doc = Document()
        
        # --- 1. Set Default Styles (Times New Roman 12, 1.5 Line Spacing) ---
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Times New Roman'
        font.size = Pt(12)
        paragraph_format = style.paragraph_format
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE 
        
        # --- 2. Adjust Page Margins for Full Page Use (0.5 inches) ---
        section = doc.sections[0]
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.different_first_page_header_footer = False 

        # Add Header (Image Placeholder)
        header = section.header
        image_path = "HEADER.png"
        try:
            header.paragraphs[0].clear()
            run = header.paragraphs[0].add_run()
            run.add_picture(image_path, width=Inches(7.5)) 
        except Exception as img_e:
             header.paragraphs[0].text = f"[Image Placeholder: Could not load the header image '{image_path}'. Error: {img_e}]"

        
        # --- Metadata Section (Tabular) ---
        metadata_table = doc.add_table(rows=0, cols=2)
        metadata_table.autofit = True 
        metadata_table.style = 'Table Grid' 
        
        for label, value in metadata:
            row_cells = metadata_table.add_row().cells
            run_label = row_cells[0].paragraphs[0].add_run(f"{label}:")
            run_label.bold = True
            row_cells[1].paragraphs[0].text = value
            
        doc.add_paragraph() # Add a separator

        # --- Content Section based on Assessment Type ---
        
        if assessment_type == "Reflective Journal":
            doc.add_heading("Journal Entry Content:", level=3)
            doc.add_paragraph() 
            
            # Parsing Logic for the structured content
            sections = [
                "1. Experience (Class/Content):",
                "2. Feelings (Emotional Reactions):",
                "3. Learning (Key Insights):",
                "4. Application (Practical Use):",
                "Conclusion:",
            ]
            parsed_content = {}
            temp_delimiter = "---SECTION_SPLIT---"
            content_with_delimiters = content
            for section_title in sections:
                content_with_delimiters = content_with_delimiters.replace(section_title, f"\n{temp_delimiter}\n{section_title}\n", 1)
            segments = content_with_delimiters.split(temp_delimiter)
            for segment in segments:
                segment_lines = [line.strip() for line in segment.split('\n') if line.strip()]
                if not segment_lines: continue
                title_line = segment_lines[0]
                matched_title = next((s for s in sections if title_line.startswith(s.strip())), None)
                if matched_title:
                    body_content = '\n'.join(segment_lines[1:]).strip()
                    parsed_content[matched_title] = body_content 

            # Create and populate the structured table
            table = doc.add_table(rows=1, cols=2)
            table.autofit = False 
            table.allow_autofit = False
            table.style = 'Table Grid'
            
            # Set column widths (Journal Section 25%, Reflective Content 75%)
            col_widths = [Inches(1.875), Inches(5.625)]

            # Add Header Row
            hdr_cells = table.rows[0].cells
            hdr_cells[0].paragraphs[0].add_run("Journal Section").bold = True
            hdr_cells[1].paragraphs[0].add_run("Reflective Content").bold = True
            set_column_width(hdr_cells[0], col_widths[0])
            set_column_width(hdr_cells[1], col_widths[1])

            # Add Content Rows
            for section_title in sections:
                row_cells = table.add_row().cells
                set_column_width(row_cells[0], col_widths[0])
                set_column_width(row_cells[1], col_widths[1])
                
                display_title = section_title.replace(":", "").strip()
                run_title = row_cells[0].paragraphs[0].add_run(display_title)
                run_title.bold = True 

                body_content = parsed_content.get(section_title, "Content not found for this section.")
                
                if body_content:
                    first_para = row_cells[1].paragraphs[0]
                    first_para.clear() 
                    content_lines = body_content.split('\n')
                    
                    for i, line in enumerate(content_lines):
                        line_text = line.strip()
                        # Remove leading/trailing stars, spaces, and markdown bold/italic
                        line_text = re.sub(r'^[\*\-\s]+|[\*\-\s]+$', '', line_text)
                        if i == 0:
                            first_para.add_run(line_text)
                        else:
                            row_cells[1].add_paragraph(line_text)
                else:
                    row_cells[1].paragraphs[0].text = "Content not found for this section."

        else: # Free Writing or Pre-Learning Journal (Simple Paragraph Format - NO HEADINGS)
            
            # Insert the content as simple paragraphs
            if content:
                # Use a paragraph with a bold run to indicate the type, as a simple visual cue
                doc.add_paragraph().add_run(f"{assessment_type} Content:").bold = True
                
                for line in content.split('\n'):
                    if line.strip():
                        # Remove leading stars/hyphens, as requested
                        line_text = line.strip()
                        if line_text.startswith(' '): line_text = line_text[2:]
                        elif line_text.startswith(' '): line_text = line_text[2:]
                            
                        # Add as a plain paragraph, respecting TNR 12, 1.5 spacing
                        doc.add_paragraph(line_text)
            else:
                # Provide a large blank area for the user to manually fill in
                doc.add_paragraph(f"[NOTE: This is the space for your **{assessment_type}** text. Please delete this placeholder line and type your content here.]")
                doc.add_paragraph("____________________________________________________________________________________")
                doc.add_paragraph("____________________________________________________________________________________")
                doc.add_paragraph("____________________________________________________________________________________")
                doc.add_paragraph("____________________________________________________________________________________")
                doc.add_paragraph("____________________________________________________________________________________")
                doc.add_paragraph("____________________________________________________________________________________")


        doc.save(file_path)
        messagebox.showinfo("Saved", f"Word document saved successfully as '{assessment_type}' format at:\n{file_path}")
        open_file(file_path)

    except Exception as e:
        messagebox.showerror("Save Error", f"Failed to save Word document: {e}")

# ---------- GUI Setup (Advanced Look) ----------
root = tk.Tk()
root.title("AI-Powered Reflective Journal Generator")
root.geometry("1000x800") 
root.config(bg=BG_MAIN) 
main_canvas = tk.Canvas(root, bg=BG_MAIN, highlightthickness=0) 
main_canvas.pack(side="left", fill="both", expand=True, padx=10, pady=10) 
scrollbar = tk.Scrollbar(root, orient="vertical", command=main_canvas.yview)
scrollbar.pack(side="right", fill="y")
main_canvas.configure(yscrollcommand=scrollbar.set)
scrollable_frame = tk.Frame(main_canvas, bg=BG_MAIN) 
main_canvas.create_window((0, 0), window=scrollable_frame, anchor="nw", tags="scrollable_frame_tag")
def update_scroll_region(event):
    main_canvas.configure(scrollregion=main_canvas.bbox("all"))

scrollable_frame.bind("<Configure>", update_scroll_region)
def resize_frame(event):
    main_canvas.itemconfig("scrollable_frame_tag", width=event.width)

main_canvas.bind('<Configure>', resize_frame)
# Style variables
label_font = ('Helvetica', 10)
heading_font = ('Helvetica', 12, 'bold')
content_font = ('Helvetica', 11)

label_style = {'bg': BG_FRAME, 'fg': FG_TEXT, 'font': label_font}

entry_style = {
    'bg': BG_FRAME, 
    'fg': FG_TEXT, 
    'relief': tk.FLAT, 
    'bd': 1, 
    'font': content_font, 
    'highlightbackground': BORDER_COLOR, 
    'highlightthickness': 1,            
    'insertbackground': FG_TEXT          
}
frame_style = {
    'padx': 20, 
    'pady': 15, 
    'bg': BG_FRAME, 
    'fg': BTN_GENERATE, 
    'font': heading_font, 
    'relief': tk.RIDGE, 
    'bd': 1, 
    'highlightbackground': BORDER_COLOR,
    'highlightthickness': 1
}
# --- Student Info Frame ---
info_frame = tk.LabelFrame(scrollable_frame, text="Student Information", **frame_style)
info_frame.pack(fill="x", padx=15, pady=15)
# Student Name
tk.Label(info_frame, text="Student Name:", **label_style).grid(row=0, column=0, sticky='w', padx=15, pady=8)
name_entry = tk.Entry(info_frame, width=35, **entry_style)
name_entry.grid(row=0, column=1, padx=15, pady=8, sticky='ew')
# Reg. Number
tk.Label(info_frame, text="Reg. Number:", **label_style).grid(row=0, column=2, sticky='w', padx=15, pady=8)
reg_entry = tk.Entry(info_frame, width=35, **entry_style)
reg_entry.grid(row=0, column=3, padx=15, pady=8, sticky='ew')
# Study Level
tk.Label(info_frame, text="Study Level (UG/PG):", **label_style).grid(row=1, column=0, sticky='w', padx=15, pady=8)
level_entry = tk.Entry(info_frame, width=35, **entry_style)
level_entry.grid(row=1, column=1, padx=15, pady=8, sticky='ew')
# Subject Name
tk.Label(info_frame, text="Subject Name:", **label_style).grid(row=1, column=2, sticky='w', padx=15, pady=8)
subject_entry = tk.Entry(info_frame, width=35, **entry_style)
subject_entry.grid(row=1, column=3, padx=15, pady=8, sticky='ew')
# Date
tk.Label(info_frame, text="Date (DD/MM/YYYY):", **label_style).grid(row=2, column=0, sticky='w', padx=15, pady=8)
date_entry = tk.Entry(info_frame, width=35, **entry_style)
date_entry.grid(row=2, column=1, padx=15, pady=8, sticky='ew')
info_frame.grid_columnconfigure(1, weight=1)
info_frame.grid_columnconfigure(3, weight=1)
# --- Autofill Button Frame ---
autofill_btn_frame = tk.Frame(info_frame, bg=BG_FRAME)
autofill_btn_frame.grid(row=3, column=0, columnspan=4, pady=(15, 5), sticky='ew', padx=15)
# 1. STUDENT DATA Button (Saves/Edits Persistent Data)
student_data_btn = tk.Button(autofill_btn_frame, text="EDIT PERSISTENT STUDENT DATA", command=update_autofill_data, 
                             bg=BTN_UPDATE, fg="white", font=('Helvetica', 10, 'bold'), relief=tk.FLAT, bd=0, 
                             activebackground=BTN_UPDATE, activeforeground='white', pady=8)
student_data_btn.grid(row=0, column=0, sticky='ew', padx=5)
# 2. Autofill Button (Loads Persistent Data)
autofill_btn = tk.Button(autofill_btn_frame, text="AUTOFILL FROM SAVED DATA", command=autofill_entries, 
                          bg=BTN_SUCCESS, fg="white", font=('Helvetica', 10, 'bold'), relief=tk.FLAT, bd=0, 
                          activebackground=BTN_SUCCESS, activeforeground='white', pady=8)
autofill_btn.grid(row=0, column=1, sticky='ew', padx=5)
autofill_btn_frame.grid_columnconfigure(0, weight=1)
autofill_btn_frame.grid_columnconfigure(1, weight=1)
# --- Journal Details Frame ---
journal_frame = tk.LabelFrame(scrollable_frame, text="Journal Content Configuration", **frame_style)
journal_frame.pack(fill="x", padx=15, pady=15)
# Row 0: Journal Topic and Assessment Type
tk.Label(journal_frame, text="Journal Topic:", **label_style).grid(row=0, column=0, sticky='w', padx=15, pady=10)
topic_entry = tk.Entry(journal_frame, width=40, **entry_style)
topic_entry.grid(row=0, column=1, padx=15, pady=10, sticky='ew')
tk.Label(journal_frame, text="Assessment Type:", **label_style).grid(row=0, column=2, sticky='w', padx=15, pady=10)
assessment_type_var = tk.StringVar(root)
assessment_type_var.set(AUTOFILLED_DEFAULTS.get("assessment_type", ASSESSMENT_TYPES[0])) # Default value
assessment_type_combo = ttk.Combobox(journal_frame, textvariable=assessment_type_var, values=ASSESSMENT_TYPES, state="readonly", width=30)
assessment_type_combo.grid(row=0, column=3, sticky='ew', padx=15, pady=10)

# Row 1: Word Count and Generate Button
tk.Label(journal_frame, text="Target Word Count:", **label_style).grid(row=1, column=0, sticky='w', padx=15, pady=10)
word_count_entry = tk.Entry(journal_frame, width=15, **entry_style)
word_count_entry.grid(row=1, column=1, sticky='w', padx=15, pady=10)
word_count_entry.insert(0, AUTOFILLED_DEFAULTS.get("word_count", "600")) # Initialize here

generate_btn = tk.Button(journal_frame, text="GENERATE JOURNAL DRAFT (Structured Content)", command=generate_content, 
                          bg=BTN_GENERATE, fg="white", font=('Helvetica', 10, 'bold'), relief=tk.FLAT, bd=0, 
                          activebackground=BTN_GENERATE, activeforeground='white', pady=10)
generate_btn.grid(row=1, column=2, columnspan=2, pady=10, sticky='ew', padx=15)
journal_frame.grid_columnconfigure(1, weight=1)
journal_frame.grid_columnconfigure(3, weight=1)

# --- Content Preview Frame ---
preview_frame = tk.LabelFrame(scrollable_frame, text="Generated Journal Entry (Review & Edit Here)", **frame_style)
preview_frame.pack(fill="both", expand=True, padx=15, pady=15) 

content_text = ScrolledText(preview_frame, wrap=tk.WORD, width=80, height=20, 
                             font=('Times New Roman', 12), bg=BG_MAIN, fg=FG_TEXT, 
                             relief=tk.FLAT, bd=0, padx=10, pady=10, 
                             highlightbackground=BORDER_COLOR, highlightthickness=1)
content_text.pack(padx=10, pady=10, fill="both", expand=True) 

# --- Action Buttons ---
action_frame = tk.Frame(scrollable_frame, bg=BG_MAIN)
action_frame.pack(pady=20, fill='x', padx=15)
action_frame.grid_columnconfigure(0, weight=1)
action_frame.grid_columnconfigure(1, weight=1)
action_frame.grid_columnconfigure(2, weight=1)
regenerate_btn = tk.Button(action_frame, text="REGENERATE DRAFT", command=generate_content, 
                             bg=BTN_DANGER, fg="white", font=('Helvetica', 12, 'bold'), relief=tk.FLAT, bd=0, 
                             activebackground=BTN_DANGER, activeforeground='white', pady=10)
regenerate_btn.grid(row=0, column=0, padx=10, sticky='ew')
save_word_btn = tk.Button(action_frame, text="SAVE as Word (DOCX)", command=save_word, 
                          bg=BTN_SAVE, fg="white", font=('Helvetica', 12, 'bold'), relief=tk.FLAT, bd=0, 
                          activebackground=BTN_SAVE, activeforeground='white', pady=10)
save_word_btn.grid(row=0, column=2, padx=10, sticky='ew')
root.mainloop()