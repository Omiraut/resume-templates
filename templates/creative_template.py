from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from .resume_helper import *

def create_resume(data: dict, output_path: str):
    """Creative designer template - artistic with purple accent and elegant fonts"""
    doc = Document()
    style_config = STYLES['creative']
    setup_document_layout(doc, margins=0.7)
    
    # Creative header with larger margins
    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name_run = name_para.add_run(data.get('name', 'Your Name'))
    set_run_font(name_run, size=24, bold=True, name=style_config['header_font'],
                color=style_config['primary_color'])
    
    if data.get('title'):
        title_para = doc.add_paragraph()
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title_para.add_run(data.get('title', '').upper())
        set_run_font(title_run, size=12, name=style_config['body_font'],
                    color=style_config['accent_color'])
    
    create_contact_section(doc, data, style_config)
    add_separator(doc, style_config)
    
    # Emphasis on portfolio and projects for creative roles
    if data.get('portfolio_links'):
        add_section_header(doc, "PORTFOLIO", style_config)
        portfolio_para = doc.add_paragraph()
        for link in data['portfolio_links']:
            portfolio_run = portfolio_para.add_run(f"• {link}\n")
            set_run_font(portfolio_run, size=9, name=style_config['body_font'])
    
    if data.get('summary'):
        add_section_header(doc, "ARTISTIC STATEMENT", style_config)
        summary_para = doc.add_paragraph()
        summary_run = summary_para.add_run(data['summary'])
        set_run_font(summary_run, size=10, italic=True, name=style_config['body_font'])
    
    create_projects_section(doc, data, style_config)
    create_experience_section(doc, data, style_config)
    create_skills_section(doc, data, style_config)
    create_education_section(doc, data, style_config)
    
    doc.save(output_path)