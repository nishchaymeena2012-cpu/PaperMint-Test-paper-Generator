
import os
import io
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from PIL import Image as PILImage

# Get the exact folder where this script is running from
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

def cleanup_old_testing_images():
    """
    Automatically cleans up the leftover dummy testing images 
    so your dump folder stays perfectly clean.
    """
    for filename in ["cell_structure.png", "velocity_graph.png"]:
        full_path = os.path.join(SCRIPT_DIR, filename)
        if os.path.exists(full_path):
            try:
                os.remove(full_path)
                print(f"[CLEANUP] Removed old testing file: {filename}")
            except Exception:
                pass

def generate_exam_paper(file_name, school_name, exam_title, metadata, paper_data):
    """
    Generates a beautifully formatted Word Document (.docx) safely.
    """
    doc = Document()
    
    # Page Margins
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    # School Header
    header_p = doc.add_paragraph()
    header_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    header_p.paragraph_format.space_after = Pt(2)
    
    header_run = header_p.add_run(f"{school_name.upper()}\n")
    header_run.bold = True
    header_run.font.size = Pt(14)
    header_run.font.name = 'Arial'
    
    title_run = header_p.add_run(exam_title)
    title_run.bold = True
    title_run.font.size = Pt(12)
    title_run.font.name = 'Arial'

    # Metadata Block
    meta_table = doc.add_table(rows=2, cols=2)
    meta_table.autofit = False
    
    meta_table.cell(0, 0).text = f"Class: {metadata['class']}"
    meta_table.cell(1, 0).text = f"Subject: {metadata['subject']}"
    meta_table.cell(0, 1).text = f"Max Marks: {metadata['max_marks']}"
    meta_table.cell(0, 1).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    meta_table.cell(1, 1).text = f"Time Allowed: {metadata['time']}"
    meta_table.cell(1, 1).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    for row in meta_table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(11)
                    run.font.name = 'Arial'
                    run.bold = True

    # Divider line
    divider_p = doc.add_paragraph()
    divider_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    divider_p.paragraph_format.space_after = Pt(6)
    divider_p.add_run("_" * 70).font.color.rgb = None

    # General Instructions
    inst_p = doc.add_paragraph()
    inst_p.paragraph_format.space_before = Pt(6)
    inst_p.paragraph_format.space_after = Pt(12)
    
    inst_title = inst_p.add_run("General Instructions:\n")
    inst_title.bold = True
    inst_title.font.size = Pt(11)
    
    for i, instruction in enumerate(metadata['instructions'], 1):
        inst_p.add_run(f"{i}. {instruction}\n")
    
    # Sections and Questions
    q_counter = 1
    for section_name, questions in paper_data.items():
        sec_p = doc.add_paragraph()
        sec_p.paragraph_format.space_before = Pt(16)
        sec_p.paragraph_format.space_after = Pt(8)
        sec_run = sec_p.add_run(section_name.upper())
        sec_run.bold = True
        sec_run.font.size = Pt(12)
        sec_run.underline = True
        
        for q_text, q_marks, q_image in questions:
            qp = doc.add_paragraph()
            qp.paragraph_format.space_after = Pt(6)
            qp.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
            
            qp.add_run(f"Q.{q_counter}  {q_text}")
            qp.add_run(f"\t[{q_marks} Mark(s)]")
            
            if q_image:
                full_image_path = os.path.join(SCRIPT_DIR, q_image)
                if os.path.exists(full_image_path):
                    image_p = doc.add_paragraph()
                    image_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    image_p.paragraph_format.space_before = Pt(6)
                    image_p.paragraph_format.space_after = Pt(12)
                    
                    try:
                        with PILImage.open(full_image_path) as img:
                            if img.mode in ('RGBA', 'LA') or (img.mode == 'P' and 'transparency' in img.info):
                                background = PILImage.new("RGB", img.size, (255, 255, 255))
                                background.paste(img, mask=img.convert("RGBA").split()[3])
                                img = background
                            else:
                                img = img.convert("RGB")
                            
                            clean_image_stream = io.BytesIO()
                            img.save(clean_image_stream, format="JPEG", quality=95)
                            clean_image_stream.seek(0)
                            
                            image_run = image_p.add_run()
                            image_run.add_picture(clean_image_stream, width=Inches(3.2))
                            print(f"[SUCCESS] Processed and embedded image: {q_image}")
                            
                    except Exception as error_message:
                        print(f"[ERROR] Could not parse image file format: {error_message}")
                        err_run = image_p.add_run(f"\n[⚠️ Image Error: Clean configuration failed for '{q_image}']")
                        err_run.font.italic = True
            
            q_counter += 1

    # Force save inside script folder
    absolute_save_path = os.path.join(SCRIPT_DIR, file_name)
    doc.save(absolute_save_path)
    print(f"\n[SUCCESS] Exam paper saved directly to: {absolute_save_path}")


if __name__ == "__main__":
    # 1. Clear out the unwanted dummy files from the folder automatically
    cleanup_old_testing_images()
    
    # 2. Paper Parameters Setup
    school_name_input = "Kendriya Vidyalaya kadapa"
    exam_title_input = "Half-Yearly Examination (2026-27)"

    metadata_config = {
        "class": "X",
        "subject": "Social science",
        "max_marks": "60",
        "time": "2 Hours",
        "instructions": [
            "All questions are mandatory to attempt.",
            "Section A contains 1-mark factual questions.",
            "Section B contains 3-mark diagrammatic evaluations."
        ]
    }

    # 3. Your tailored question database (No dummy images referenced here)
    questions_database = {
        "Section A (Conceptual Evaluation)": [
            ("State the universal law of gravitation.", "", "Diagram_of_the_human_heart_(cropped).png"),
            ("What is the structural and functional unit of a living organism?", "1", None)
        ],
        "Section B (Diagram & Analytical Analysis)": [
            ("Draw and label the chambers of the human heart as indicated in the reference image.", "3", "Diagram_of_the_human_heart_(cropped).png"),
            ("Analyze the changes in physical states of matter during temperature variation.", "3", "Diagram_of_the_human_heart_(cropped).png")
        ],
        "Section C (Short Answer Type)": [
            ("What is the mean of a diagram.", "5", None)
        ]

    }

    # 4. Generate the final word file cleanly
    generate_exam_paper(
        "Final_Class_9_Science_Paper1.docx", 
        school_name_input, 
        exam_title_input, 
        metadata_config, 
        questions_database
    )