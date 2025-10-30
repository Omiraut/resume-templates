from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from .resume_helper import *

def create_resume(data: dict, output_path: str):
    """Minimal designer template - clean, sparse, focused on content"""
    doc = Document()
    style_config = STYLES['minimal']
    setup_document_layout(doc, margins=0.8)
    
    # Ultra-minimal header
    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name_run = name_para.add_run(data.get('name', 'Your Name').upper())
    set_run_font(name_run, size=16, bold=True, name=style_config['header_font'])
    
    if data.get('title'):
        title_para = doc.add_paragraph()
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title_para.add_run(data.get('title', ''))
        set_run_font(title_run, size=11, name=style_config['body_font'])
    
    # Simple contact info
    contact_para = doc.add_paragraph()
    contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    contact_info = []
    contact_data = data.get('contact', {})
    if contact_data.get('email'):
        contact_info.append(contact_data['email'])
    if contact_data.get('phone'):
        contact_info.append(contact_data['phone'])
    
    if contact_info:
        contact_run = contact_para.add_run(' | '.join(contact_info))
        set_run_font(contact_run, size=9, name=style_config['body_font'])
    
    # No separators, minimal spacing
    doc.add_paragraph().paragraph_format.space_after = Pt(12)
    
    # Essential sections only
    create_experience_section(doc, data, style_config)
    create_education_section(doc, data, style_config)
    
    # Skills condensed
    skills_data = data.get('skills', {})
    if skills_data:
        add_section_header(doc, "SKILLS", style_config)
        skills_para = doc.add_paragraph()
        
        if isinstance(skills_data, dict) and skills_data.get('technical'):
            skills_text = " • ".join(skills_data['technical'])
        elif isinstance(skills_data, list):
            skills_text = " • ".join(skills_data)
        else:
            skills_text = ""
            
        if skills_text:
            skills_run = skills_para.add_run(skills_text)
            set_run_font(skills_run, size=9, name=style_config['body_font'])
    
    doc.save(output_path)