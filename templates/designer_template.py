from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from .resume_helper import *

def create_resume(data: dict, output_path: str):
    """Modern designer template - clean, contemporary design with blue accent"""
    doc = Document()
    style_config = STYLES['modern']
    setup_document_layout(doc, margins=0.5)
    
    # Modern header with centered layout
    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name_run = name_para.add_run(data.get('name', 'Your Name').upper())
    set_run_font(name_run, size=22, bold=True, name=style_config['header_font'],
                color=style_config['primary_color'])
    
    if data.get('title'):
        title_para = doc.add_paragraph()
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title_para.add_run(data.get('title', ''))
        set_run_font(title_run, size=14, italic=True, name=style_config['body_font'],
                    color=style_config['accent_color'])
    
    create_contact_section(doc, data, style_config)
    add_separator(doc, style_config)
    
    # Summary section
    if data.get('summary'):
        add_section_header(doc, "PROFILE", style_config)
        summary_para = doc.add_paragraph()
        summary_para.paragraph_format.space_after = Pt(12)
        summary_run = summary_para.add_run(data['summary'])
        set_run_font(summary_run, size=10, name=style_config['body_font'])
    
    # Two-column layout for skills and experience
    create_skills_section(doc, data, style_config)
    create_experience_section(doc, data, style_config)
    create_projects_section(doc, data, style_config)
    create_education_section(doc, data, style_config)
    create_additional_sections(doc, data, style_config)
    
    doc.save(output_path)