from docx import Document
from .resume_helper import *

def create_resume(data: dict, output_path: str):
    """Specialist designer template - focused on specific expertise areas"""
    doc = Document()
    style_config = STYLES['modern']
    setup_document_layout(doc, margins=0.6)
    
    create_header(doc, data, style_config)
    create_contact_section(doc, data, style_config)
    add_separator(doc, style_config)
    
    # Specialist focus areas
    if data.get('summary'):
        add_section_header(doc, "SPECIALIZATION", style_config)
        summary_para = doc.add_paragraph()
        summary_run = summary_para.add_run(data['summary'])
        set_run_font(summary_run, size=10, name=style_config['body_font'])
    
    # Deep skills focus
    create_skills_section(doc, data, style_config)
    
    # Key projects highlighting specialization
    create_projects_section(doc, data, style_config)
    
    # Relevant experience only
    create_experience_section(doc, data, style_config)
    
    # Certifications and achievements highlighted
    create_additional_sections(doc, data, style_config)
    
    create_education_section(doc, data, style_config)
    
    doc.save(output_path)