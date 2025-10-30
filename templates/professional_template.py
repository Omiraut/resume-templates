from docx import Document
from .resume_helper import *

def create_resume(data: dict, output_path: str):
    """Professional designer template - formal, corporate-friendly"""
    doc = Document()
    style_config = STYLES['professional']
    setup_document_layout(doc, margins=1.0)
    
    # Traditional header
    create_header(doc, data, style_config)
    create_contact_section(doc, data, style_config)
    add_separator(doc, style_config)
    
    # Professional summary
    if data.get('summary'):
        add_section_header(doc, "PROFESSIONAL SUMMARY", style_config)
        summary_para = doc.add_paragraph()
        summary_run = summary_para.add_run(data['summary'])
        set_run_font(summary_run, size=10, name=style_config['body_font'])
    
    # Experience first (most important for professional roles)
    create_experience_section(doc, data, style_config)
    create_skills_section(doc, data, style_config)
    create_education_section(doc, data, style_config)
    
    # Professional development emphasized
    if data.get('certifications'):
        add_section_header(doc, "PROFESSIONAL DEVELOPMENT", style_config)
        for cert in data['certifications']:
            cert_para = doc.add_paragraph()
            cert_para.paragraph_format.left_indent = Pt(15)
            cert_run = cert_para.add_run(f"• {cert}")
            set_run_font(cert_run, size=9, name=style_config['body_font'])
    
    create_additional_sections(doc, data, style_config)
    
    doc.save(output_path)