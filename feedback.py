from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
import pandas as pd
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import sys
import ctypes
from copy import deepcopy

def get_application_path():
    """
    Get the directory where the application is running from.
    Works for both script mode and PyInstaller bundled EXE.
    """
    if getattr(sys, 'frozen', False):
        # Running as compiled EXE - PyInstaller extracts to _MEIPASS
        return sys._MEIPASS
    else:
        # Running as script - use script directory
        return os.path.dirname(os.path.abspath(__file__))

# Set DPI awareness for better scaling on high-DPI displays
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)  # Windows 8.1 or later
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()  # Windows 7 fallback
    except Exception:
        pass

def launch_gui():
    selected_files = []  # Store multiple selected files
    
    def select_file():
        file_paths = filedialog.askopenfilenames(filetypes=[("Excel files", "*.xlsx")])
        if file_paths:
            selected_files.clear()
            selected_files.extend(file_paths)
            entry_file.delete(0, tk.END)
            if len(file_paths) == 1:
                entry_file.insert(0, file_paths[0])
            else:
                entry_file.insert(0, f"{len(file_paths)} files selected")

    def generate_report():
        if not selected_files:
            messagebox.showwarning("Missing File", "Please select at least one Excel file to proceed.")
            return

        # Create a progress bar
        progress = ttk.Progressbar(container, mode='indeterminate')
        progress.pack(pady=10)
        progress.start()  # Start the progress bar

        success_count = 0
        failed_files = []
        
        try:
            for filepath in selected_files:
                try:
                    generate_feedback_report(filepath)
                    success_count += 1
                except Exception as e:
                    failed_files.append((os.path.basename(filepath), str(e)))
                    print(f"\n❌ Error processing {os.path.basename(filepath)}: {str(e)}")
            
            # Show results
            if success_count == len(selected_files):
                messagebox.showinfo("Success", f"All {success_count} report(s) generated successfully!")
            elif success_count > 0:
                error_details = "\n".join([f"• {name}: {err}" for name, err in failed_files])
                messagebox.showwarning("Partial Success", 
                    f"{success_count} report(s) generated successfully.\n\n"
                    f"Failed files ({len(failed_files)}):\n{error_details}")
            else:
                error_details = "\n".join([f"• {name}: {err}" for name, err in failed_files])
                messagebox.showerror("Error", 
                    f"Failed to generate any reports.\n\nErrors:\n{error_details}")
        finally:
            progress.stop()  # Stop the progress bar
            progress.destroy()  # Remove the progress bar from the GUI

    # Create root window
    root = tk.Tk()
    root.title("SJEC Feedback Report Generator")
    root.geometry("650x420")  # Increased for better spacing
    root.configure(bg="#f4f4f4")
    root.resizable(False, False)
    root.eval('tk::PlaceWindow . center')  # Center the window

    # Try loading icon
    try:
        icon_path = os.path.join(get_application_path(), "icon.ico")
        if os.path.exists(icon_path):
            root.iconbitmap(icon_path)
    except Exception:
        pass

    # Style settings
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure("TButton", font=("Segoe UI", 10), padding=6)
    style.configure("TLabel", background="#f4f4f4", font=("Segoe UI", 11))
    style.configure("TEntry", font=("Segoe UI", 10))

    # --- Layout Begins ---
    container = ttk.Frame(root, padding=20, style="TFrame")
    container.pack(fill="both", expand=True)

    # Header
    header = tk.Label(container, text="📋 Feedback Report Generator", font=("Segoe UI", 16, "bold"), bg="#f4f4f4", fg="#333")
    header.pack(pady=(10, 20))

    # File Selection Frame
    file_frame = ttk.LabelFrame(container, text="Step 1: Select Excel File(s)", padding=(20, 15))
    file_frame.pack(fill="x", padx=10, pady=10)

    entry_file = ttk.Entry(file_frame, width=40)
    entry_file.pack(side="left", padx=(0, 10), pady=5)

    browse_button = ttk.Button(file_frame, text="📁 Browse", command=select_file)
    browse_button.pack(side="left", padx=(0, 5))
    
    def clear_selection():
        selected_files.clear()
        entry_file.delete(0, tk.END)
    
    clear_button = ttk.Button(file_frame, text="🗑 Clear", command=clear_selection)
    clear_button.pack(side="left")

    # Tip label
    tip_label = tk.Label(container, text="💡 Tip: Hold Ctrl to select multiple files for batch processing", 
                        font=("Segoe UI", 9, "italic"), bg="#f4f4f4", fg="#666")
    tip_label.pack(pady=(5, 15))
    
    # Generate Button
    generate_button = ttk.Button(container, text="📊 Generate Report", command=generate_report)
    generate_button.pack(pady=15)

    # Footer
    footer = tk.Label(root, text="Developed by Shalton Menezes & Luke Noronha", font=("Segoe UI", 11, "italic"), fg="#444", bg="#f4f4f4")
    footer.pack(side="bottom", anchor="center", pady=(10, 5))

    root.mainloop()

def clean_value(val):
    if not isinstance(val, str):
        return False
    s_clean = val.strip().lower()
    return s_clean not in ["", ".", "-", "nan", "none", "no", "nothing", "na", "nil", "ni", "ntg", "no response", "nop", "not applicable", "-not applicable-", "nothing", "-nil-"]

def clean_question_text(question):
    """
    Cleans feedback question text by removing prefix numbering:
    '1.1 The facilities provided...' -> 'The facilities provided...'
    '3.2 The process of applying...' -> 'The process of applying...'
    Removes numbering for cleaner display.
    """
    import re
    if not isinstance(question, str):
        return question
    
    # Remove prefix numbering pattern like "1.1", "2.3", etc.
    cleaned = re.sub(r'^\d+\.\d+\s*', '', question)
    
    # Also handle old format: Remove "Feedback [" or "Active Learning Feedback ["
    cleaned = re.sub(r'^(?:Feedback|Active Learning Feedback)\s*\[', '', cleaned)
    
    # Remove trailing patterns: ].2, ].1, ], ] .2, etc.
    cleaned = re.sub(r'\s*\]\s*\.?\d*\s*$', '', cleaned)
    
    return cleaned.strip()

def extract_facility_name(col_name):
    if not isinstance(col_name, str):
        return 'Unknown Facility'

    col_lower = col_name.lower().strip()
    prefix = col_lower.split('.')[0]  # e.g., '5' from '5.1 Physical Education'

    # First: Check known prefixes
    prefix_map = {
        '1': 'Department',
        '2': 'Main Office',
        '3': 'Examination Section',
        '4': 'Library',
        '5': 'CCC',
        '6': 'Sports',  # Physical Education
        '7': 'Hostel',
        '8': 'Canteen/Coffee Shop',
        '9': 'General Facilities'
    }
    if prefix in prefix_map:
        return prefix_map[prefix]

    # Fallback: keyword-based detection
    facility_keywords = {
        'department': 'Department',
        'library': 'Library',
        'sports': 'Sports',
        'physical education': 'Sports',
        'ccc': 'CCC',
        'canteen': 'Canteen/Coffee Shop',
        'coffee shop': 'Canteen/Coffee Shop',
        'hostel': 'Hostel',
        'main office': 'Main Office',
        'general facility': 'General Facilities',
        'general facilities': 'General Facilities'
    }
    for keyword, name in facility_keywords.items():
        if keyword in col_lower:
            return name

    return 'Unknown Facility'


def set_narrow_margins(document):
    sections = document.sections
    for section in sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)


def set_table_grid_borders(table):
    """Manually apply grid borders to a table"""
    tbl = table._element
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
    
    # Add table borders
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')
        tblBorders.append(border)
    tblPr.append(tblBorders)


def add_signature_block(doc):
    # Add a bit of spacing before signature block
    for _ in range(2):
        doc.add_paragraph()

    # Create the signature table
    table = doc.add_table(rows=1, cols=2)
    table.autofit = False
    table.allow_autofit = False
    table.columns[0].width = Inches(3.5)
    table.columns[1].width = Inches(3.5)
    set_table_grid_borders(table)

    # HOD signature (left cell)
    hod_cell = table.cell(0, 0)
    hod_cell.vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    para_hod = hod_cell.paragraphs[0]
    para_hod.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run_hod = para_hod.add_run("\n\n________________________\nSignature of HOD with date")
    run_hod.font.size = Pt(10)

    # Faculty signature (right cell)
    faculty_cell = table.cell(0, 1)
    faculty_cell.vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    para_faculty = faculty_cell.paragraphs[0]
    para_faculty.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run_faculty = para_faculty.add_run("\n\n________________________\nSignature of Faculty with date")
    run_faculty.font.size = Pt(10)

    # Set vertical alignment to bottom explicitly
    for cell in table.row_cells(0):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        vAlign = OxmlElement('w:vAlign')
        vAlign.set(qn('w:val'), 'bottom')
        tcPr.append(vAlign)


def generate_feedback_report(filepath):
    if not filepath.endswith('.xlsx'):
        raise ValueError("❌ Invalid file format. Please provide a .xlsx Excel file.")

    try:
        df = pd.read_excel(filepath, header=0)
    except Exception as e:
        print(f"Error reading file {os.path.basename(filepath)}: {e}")
        messagebox.showerror("Error", f"Failed to read file {os.path.basename(filepath)}:\\n{str(e)}\\n\\nThis file will be skipped.")
        return None
    
    if df.empty:
        raise ValueError("❌ The Excel file is empty. Please provide a file with data.")

    base_name = os.path.splitext(os.path.basename(filepath))[0]
    
    # Use SJEC Word File.docx as template
    template_path = os.path.join(get_application_path(), "SJEC Word File.docx")
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"❌ Template file not found: {template_path}\n\nPlease ensure 'SJEC Word File.docx' is in the same folder as this script.")
    
    doc = Document(template_path)
    set_narrow_margins(doc)

    # Example: Add first 5 rows to show it's working
    table = doc.add_table(rows=1, cols=len(df.columns))
    hdr_cells = table.rows[0].cells
    for i, col_name in enumerate(df.columns):
        hdr_cells[i].text = str(col_name)

    for _, row in df.head(5).iterrows():
        row_cells = table.add_row().cells
        for i, value in enumerate(row):
            row_cells[i].text = str(value)

    add_signature_block(doc)

    # Define the output path for the report
    output_path = os.path.join(os.path.dirname(filepath), f"{base_name}.docx")
    doc.save(output_path)

    # Create a new document for detailed report generation using template
    doc = Document(template_path)
    set_narrow_margins(doc)
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)

    col_names = list(df.columns)

    if any("faculty" in col.lower() for col in col_names):
        # Faculty Feedback Report - Process blocks and group by unique faculty within each block
        blocks = []
        general_year_value = None

        # Check for any general year column outside the blocks
        general_year_col = next((col for col in df.columns if "year" in col.lower()), None)
        if general_year_col:
            val = df[general_year_col].dropna().astype(str).iloc[0] if not df[general_year_col].dropna().empty else None
            if val:
                general_year_value = val

        i = 0
        while i < len(col_names):
            if "faculty" in col_names[i].lower():
                if (i + 14 < len(col_names) and "year" in col_names[i + 2].lower() and "active learning" in col_names[i + 9].lower()):
                    block = col_names[i:i + 15]  # 15-column (year + active learning)
                elif (i + 13 < len(col_names) and "active learning" in col_names[i + 9].lower()):
                    block = col_names[i:i + 14]  # 14-column (active learning)
                elif (i + 8 < len(col_names) and "year" in col_names[i + 2].lower()):
                    block = col_names[i:i + 9]   # 9-column (year only)
                else:
                    block = col_names[i:i + 8]   # 8-column (basic)
                blocks.append(block)
                i += len(block)
            else:
                i += 1

        report_count = 0
        for block in blocks:
            faculty_col = next((col for col in block if "faculty" in col.lower()), None)
            course_col = next((col for col in block if "course" in col.lower()), None)
            year_col = next((col for col in block if "year" in col.lower()), None)
            suggestion_col = next((col for col in block if "suggestion" in col.lower() or "comment" in col.lower()), None)

            if not faculty_col:
                continue

            # Get unique faculty names in this block
            unique_faculties = df[faculty_col].dropna().unique()

            for faculty_name in unique_faculties:
                # Filter rows for this specific faculty
                faculty_rows = df[df[faculty_col] == faculty_name]
                sub_df = faculty_rows[block].dropna(how='all')

                if sub_df.empty:
                    continue

                faculty = str(faculty_name).strip()
                course = sub_df[course_col].dropna().astype(str).iloc[0] if course_col and not sub_df[course_col].dropna().empty else "N/A"
                year = None

                if year_col and not sub_df[year_col].dropna().empty:
                    year = sub_df[year_col].dropna().astype(str).iloc[0]
                elif general_year_value:
                    year = general_year_value

                # Add signature block and page break for subsequent reports
                if report_count > 0:
                    add_signature_block(doc)
                    doc.add_page_break()
                    # Add template header/logo from base file before report title
                    template_doc = Document(template_path)
                    # Copy first 10 paragraphs from template (includes logo and header)
                    for i, para in enumerate(template_doc.paragraphs):
                        if i >= 10:
                            break
                        # Add paragraph directly to maintain correct order
                        new_para = doc.add_paragraph()
                        # Replace with cloned element to preserve images
                        new_para._element.getparent().replace(new_para._element, deepcopy(para._element))
                
                report_count += 1
                
                # Add report title
                para = doc.add_paragraph()
                para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                run = para.add_run("Student Feedback Report")
                run.bold = True
                run.font.size = Pt(22)

                if year:
                    para = doc.add_paragraph()
                    para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    run = para.add_run(str(year))
                    run.bold = True
                    run.font.size = Pt(16)

                # Faculty heading in darker blue
                para_faculty = doc.add_paragraph()
                run_faculty = para_faculty.add_run(f"Faculty: {faculty}")
                run_faculty.bold = True
                run_faculty.font.size = Pt(14)
                run_faculty.font.color.rgb = RGBColor(31, 73, 125)  # Darker blue
                
                # Course heading in darker blue  
                para_course = doc.add_paragraph()
                run_course = para_course.add_run(f"Course: {course}")
                run_course.bold = True
                run_course.font.size = Pt(14)
                run_course.font.color.rgb = RGBColor(31, 73, 125)  # Darker blue

                normal_feedback = []
                active_feedback = []
                suggestions = []

                for col in block:
                    if col in [faculty_col, course_col, year_col]:
                        continue

                    col_data = sub_df[col].dropna().astype(str).map(str.strip)

                    if suggestion_col and col == suggestion_col:
                        suggestions += [val for val in col_data if clean_value(val)]
                        continue

                    try:
                        numeric_vals = pd.to_numeric(col_data, errors='coerce').dropna()
                        if not numeric_vals.empty:
                            avg_rating = round(numeric_vals.mean(), 2)
                            if "active learning" in col.lower():
                                active_feedback.append((col, avg_rating))
                            else:
                                normal_feedback.append((col, avg_rating))
                    except Exception:
                        continue

                if normal_feedback:
                    doc.add_paragraph()  # Blank line before Feedback Ratings
                    
                    # Section heading in blue
                    para_section = doc.add_paragraph()
                    run_section = para_section.add_run("Feedback Ratings")
                    run_section.bold = True
                    run_section.font.size = Pt(13)
                    run_section.font.color.rgb = RGBColor(0, 70, 173)
                    table = doc.add_table(rows=1, cols=2)
                    set_table_grid_borders(table)
                    hdr_cells = table.rows[0].cells
                    hdr_cells[0].text = 'Feedback Question'
                    hdr_cells[1].text = 'Average Rating'
                    for q, avg in normal_feedback:
                        row_cells = table.add_row().cells
                        row_cells[0].text = clean_question_text(q)
                        row_cells[1].text = str(avg)

                if active_feedback:
                    doc.add_paragraph()  # Blank line before Active Learning
                    
                    # Section heading in blue
                    para_section = doc.add_paragraph()
                    run_section = para_section.add_run("Active Learning Feedback")
                    run_section.bold = True
                    run_section.font.size = Pt(13)
                    run_section.font.color.rgb = RGBColor(0, 70, 173)
                    table = doc.add_table(rows=1, cols=2)
                    set_table_grid_borders(table)
                    hdr_cells = table.rows[0].cells
                    hdr_cells[0].text = 'Active Learning Question'
                    hdr_cells[1].text = 'Average Rating'
                    for q, avg in active_feedback:
                        row_cells = table.add_row().cells
                        row_cells[0].text = clean_question_text(q)
                        row_cells[1].text = str(avg)

                all_ratings = [r for _, r in normal_feedback + active_feedback]
                if all_ratings:
                    overall_avg = round(sum(all_ratings) / len(all_ratings), 2)
                    para = doc.add_paragraph()
                    run = para.add_run(f"\nOverall Average Rating: {overall_avg}")
                    run.bold = True
                    doc.add_paragraph(f"Total Number of Responses: {len(sub_df)}")

                if suggestions:
                    # Section heading in blue
                    para_section = doc.add_paragraph()
                    run_section = para_section.add_run("Suggestions")
                    run_section.bold = True
                    run_section.font.size = Pt(13)
                    run_section.font.color.rgb = RGBColor(0, 70, 173)
                    for s in suggestions:
                        doc.add_paragraph(f"• {s}")

        # Add footer after the entire Faculty report
        add_signature_block(doc)

    elif any(col.startswith('1.') for col in col_names):
        # Facility Feedback Report
        blocks = []
        i = 0
        while i < len(col_names):
            if "." in col_names[i]:
                facility_block = []
                while i < len(col_names) and '.' in col_names[i]:
                    facility_block.append(col_names[i])
                    i += 1
                if i < len(col_names):
                    facility_block.append(col_names[i])  # Add suggestion
                blocks.append(facility_block)
            else:
                i += 1

        # Try to get year value if present
        year_value = ""
        if 'Year' in df.columns:
            year_col = df['Year'].dropna().astype(str).values
            if len(year_col) > 0:
                year_value = year_col[0]

        for idx, block in enumerate(blocks):
            sub_df = df[block].dropna(how='all')
            facility_name = extract_facility_name(block[0])
            feedback_cols = [col for col in block if 'suggestion' not in col.lower()]
            suggestion_col = next((col for col in block if 'suggestion' in col.lower()), None)

            suggestions = []
            feedback = []

            # Add signature block and page break for subsequent reports
            if idx > 0:
                add_signature_block(doc)
                doc.add_page_break()
                # Add template header/logo from base file before report title
                template_doc = Document(template_path)
                # Copy first 10 paragraphs from template (includes logo and header)
                for i, para in enumerate(template_doc.paragraphs):
                    if i >= 10:
                        break
                    # Add paragraph directly to maintain correct order
                    new_para = doc.add_paragraph()
                    # Replace with cloned element to preserve images
                    new_para._element.getparent().replace(new_para._element, deepcopy(para._element))
            
            # Add Title & Facility Name
            para = doc.add_paragraph()
            para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            run = para.add_run("Facility Feedback Report")
            run.bold = True
            run.font.size = Pt(22)
            
            # Facility name - center aligned with darker blue color
            para_facility = doc.add_paragraph()
            para_facility.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            run_facility = para_facility.add_run(f"Facility: {facility_name}")
            run_facility.bold = True
            run_facility.font.size = Pt(16)
            run_facility.font.color.rgb = RGBColor(31, 73, 125)  # Darker blue

            if year_value:
                para = doc.add_paragraph()
                para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                run = para.add_run(f"{year_value}")
                run.bold = True
                run.font.size = Pt(14)
                run.font.name = 'Times New Roman'

            # Feedback Ratings
            for col in feedback_cols:
                col_data = sub_df[col].dropna().astype(str).map(str.strip)
                try:
                    numeric_vals = pd.to_numeric(col_data, errors='coerce').dropna()
                    if not numeric_vals.empty:
                        avg_rating = round(numeric_vals.mean(), 2)
                        feedback.append((col, avg_rating))
                except Exception:
                    continue

            if feedback:
                doc.add_paragraph()  # Blank line before Feedback Ratings
                
                # Section heading in blue
                para_section = doc.add_paragraph()
                run_section = para_section.add_run("Feedback Ratings")
                run_section.bold = True
                run_section.font.size = Pt(13)
                run_section.font.color.rgb = RGBColor(0, 70, 173)
                table = doc.add_table(rows=1, cols=2)
                set_table_grid_borders(table)
                hdr_cells = table.rows[0].cells
                hdr_cells[0].text = 'Feedback Question'
                hdr_cells[1].text = 'Average Rating'
                for idx, (q, avg) in enumerate(feedback, 1):
                    row_cells = table.add_row().cells
                    row_cells[0].text = f"{idx}. {clean_question_text(q)}"
                    row_cells[1].text = str(avg)

            # Overall rating
            all_ratings = [r for _, r in feedback]
            if all_ratings:
                overall_avg = round(sum(all_ratings) / len(all_ratings), 2)
                para = doc.add_paragraph()
                run = para.add_run(f"\nOverall Average Rating: {overall_avg}")
                run.bold = True
                doc.add_paragraph(f"Total Number of Responses: {len(sub_df)}")

                # Suggestions
            if suggestion_col:
                suggestion_data = sub_df[suggestion_col].dropna().astype(str).map(str.strip)
                suggestions = [s for s in suggestion_data if clean_value(s)]

            if suggestions:
                # Section heading in blue
                para_section = doc.add_paragraph()
                run_section = para_section.add_run("Suggestions")
                run_section.bold = True
                run_section.font.size = Pt(13)
                run_section.font.color.rgb = RGBColor(0, 70, 173)
                for s in suggestions:
                    doc.add_paragraph(f"• {s}")

        # Add footer after the entire Facility report
        add_signature_block(doc)

    else:
        # Provide detailed error message about column format and STOP processing
        col_preview = ", ".join([f'"{col}"' for col in col_names[:5]])
        if len(col_names) > 5:
            col_preview += "..."
        error_msg = (
            f"❌ EXCEL FORMAT ERROR\n\n"
            f"The Excel file does not match the expected format.\n\n"
            f"Found columns: {col_preview}\n\n"
            f"Expected format:\n"
            f"• For Faculty Feedback: Columns should contain 'Faculty', 'Course', etc.\n"
            f"• For Facility Feedback: Columns should start with '1.', '2.', '3.', etc.\n\n"
            f"Please check your Google Form export format."
        )
        print(error_msg)
        messagebox.showerror("Format Error", error_msg + "\\n\\nThis file will be skipped.")
        return None  # Skip this file

    # Save the final document (only reached if format is correct)
    output_path = os.path.join(os.path.dirname(filepath), f"{os.path.splitext(os.path.basename(filepath))[0]}.docx")
    doc.save(output_path)
    print(f"\n✅ Final Report Saved: {output_path}")
    return output_path

# Entry point
if __name__ == "__main__":
    launch_gui()