from docx import Document
from .resume_helper import *

def create_resume(data: dict, output_path: str):
    """Technical designer template - focused on technical skills and projects"""
    doc = Document()
    style_config = STYLES['modern']
    setup_document_layout(doc, margins=0.5)
    
    # Technical-focused header
    create_header(doc, data, style_config)
    create_contact_section(doc, data, style_config)
    add_separator(doc, style_config)
    
    # Summary for technical roles
    if data.get('summary'):
        add_section_header(doc, "TECHNICAL PROFILE", style_config)
        summary_para = doc.add_paragraph()
        summary_run = summary_para.add_run(data['summary'])
        set_run_font(summary_run, size=10, name=style_config['body_font'])
    
    # Technical skills first (most important for this template)
    create_skills_section(doc, data, style_config)
    create_projects_section(doc, data, style_config)
    create_experience_section(doc, data, style_config)
    
    # Technical certifications highlighted
    if data.get('certifications'):
        add_section_header(doc, "TECHNICAL CERTIFICATIONS", style_config)
        for cert in data['certifications']:
            cert_para = doc.add_paragraph()
            cert_para.paragraph_format.left_indent = Pt(15)
            cert_run = cert_para.add_run(f"• {cert}")
            set_run_font(cert_run, size=9, name=style_config['technical_font'])
    
    create_education_section(doc, data, style_config)
    create_additional_sections(doc, data, style_config)
    
    doc.save(output_path)