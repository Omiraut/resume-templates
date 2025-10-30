from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Common styling configurations
STYLES = {
    'modern': {
        'primary_color': RGBColor(41, 128, 185),
        'secondary_color': RGBColor(127, 140, 141),
        'accent_color': RGBColor(52, 152, 219),
        'body_font': 'Calibri',
        'header_font': 'Calibri',
        'technical_font': 'Consolas'
    },
    'creative': {
        'primary_color': RGBColor(155, 89, 182),
        'secondary_color': RGBColor(149, 165, 166),
        'accent_color': RGBColor(142, 68, 173),
        'body_font': 'Segoe UI',
        'header_font': 'Georgia',
        'technical_font': 'Courier New'
    },
    'professional': {
        'primary_color': RGBColor(44, 62, 80),
        'secondary_color': RGBColor(127, 140, 141),
        'accent_color': RGBColor(52, 73, 94),
        'body_font': 'Times New Roman',
        'header_font': 'Times New Roman',
        'technical_font': 'Courier New'
    },
    'minimal': {
        'primary_color': RGBColor(0, 0, 0),
        'secondary_color': RGBColor(100, 100, 100),
        'accent_color': RGBColor(50, 50, 50),
        'body_font': 'Arial',
        'header_font': 'Arial',
        'technical_font': 'Arial'
    }
}

def set_run_font(run, size=11, bold=False, italic=False, name='Calibri', color=None):
    """Set font properties for a run"""
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = name
    if color:
        run.font.color.rgb = color

def add_section_header(doc, title, style_config):
    """Add a section header with styling"""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(12)
    para.paragraph_format.space_after = Pt(6)
    
    run = para.add_run(title.upper())
    set_run_font(run, size=11, bold=True, name=style_config['header_font'], 
                color=style_config['primary_color'])
    
    # Add bottom border
    p = para._p
    pPr = p.get_or_add_pPr()
    bottom_border = OxmlElement('w:pBdr')
    pPr.append(bottom_border)
    
    border_bottom = OxmlElement('w:bottom')
    border_bottom.set(qn('w:val'), 'single')
    border_bottom.set(qn('w:sz'), '4')
    border_bottom.set(qn('w:space'), '1')
    border_bottom.set(qn('w:color'), f"{style_config['primary_color'].rgb:06x}")
    bottom_border.append(border_bottom)
    
    return para

def add_separator(doc, style_config, length=80):
    """Add a horizontal separator line"""
    para = doc.add_paragraph()
    para.paragraph_format.space_after = Pt(8)
    run = para.add_run("_" * length)
    run.font.color.rgb = RGBColor(200, 200, 200)
    run.font.size = Pt(6)

def create_contact_section(doc, data, style_config):
    """Create contact information section"""
    contact_para = doc.add_paragraph()
    contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    contact_info = []
    contact_data = data.get('contact', {})
    
    # Essential contact info
    if contact_data.get('email'):
        contact_info.append(contact_data['email'])
    if contact_data.get('phone'):
        contact_info.append(contact_data['phone'])
    if contact_data.get('location'):
        contact_info.append(contact_data['location'])
    
    # Professional links
    if contact_data.get('linkedin'):
        contact_info.append(f"LinkedIn: {contact_data['linkedin']}")
    if contact_data.get('github'):
        contact_info.append(f"GitHub: {contact_data['github']}")
    
    # Portfolio links
    portfolio_links = data.get('portfolio_links', [])
    for portfolio in portfolio_links[:2]:  # Limit to 2 portfolio links
        contact_info.append(portfolio)
    
    if contact_info:
        contact_run = contact_para.add_run(' • '.join(contact_info))
        set_run_font(contact_run, size=9, name=style_config['body_font'], 
                    color=style_config['secondary_color'])

def create_skills_section(doc, data, style_config):
    """Create skills section with flexible formatting"""
    skills_data = data.get('skills', {})
    if not skills_data:
        return
    
    # Determine section title based on profession
    profession = data.get('profession_category', 'technical')
    section_title = "TECHNICAL SKILLS" if profession == 'technical' else "SKILLS & COMPETENCIES"
    
    add_section_header(doc, section_title, style_config)
    
    if isinstance(skills_data, dict) and any(skills_data.values()):
        # Categorized skills
        for category, skills_list in skills_data.items():
            if skills_list:
                category_para = doc.add_paragraph()
                category_para.paragraph_format.space_after = Pt(4)
                
                category_run = category_para.add_run(f"{category.title()}: ")
                set_run_font(category_run, size=10, bold=True, name=style_config['body_font'])
                
                skills_text = " • ".join(skills_list)
                skills_run = category_para.add_run(skills_text)
                font_name = style_config['technical_font'] if category.lower() == 'technical' else style_config['body_font']
                set_run_font(skills_run, size=9, name=font_name)
    elif isinstance(skills_data, list) and skills_data:
        # Flat skills list
        skills_para = doc.add_paragraph()
        skills_text = " • ".join(skills_data)
        skills_run = skills_para.add_run(skills_text)
        font_name = style_config['technical_font'] if profession == 'technical' else style_config['body_font']
        set_run_font(skills_run, size=9, name=font_name)

def create_experience_section(doc, data, style_config):
    """Create professional experience section"""
    if not data.get('experience'):
        return
        
    add_section_header(doc, "PROFESSIONAL EXPERIENCE", style_config)
    
    for exp in data['experience']:
        # Header with company, role, and duration
        exp_header = doc.add_paragraph()
        exp_header.paragraph_format.space_after = Pt(2)
        
        company_run = exp_header.add_run(exp.get('company', ''))
        set_run_font(company_run, size=10, bold=True, name=style_config['body_font'])
        
        exp_header.add_run(" | ")
        
        role_run = exp_header.add_run(exp.get('role', ''))
        set_run_font(role_run, size=10, name=style_config['body_font'])
        
        exp_header.add_run("\t")
        duration_run = exp_header.add_run(exp.get('duration', ''))
        set_run_font(duration_run, size=9, italic=True, name=style_config['body_font'],
                    color=style_config['secondary_color'])
        
        # Experience details
        if exp.get('details'):
            if isinstance(exp['details'], list):
                for detail in exp['details']:
                    detail_para = doc.add_paragraph()
                    detail_para.paragraph_format.left_indent = Pt(15)
                    detail_para.paragraph_format.space_after = Pt(2)
                    detail_run = detail_para.add_run(f"• {detail}")
                    set_run_font(detail_run, size=9, name=style_config['body_font'])
        
        doc.add_paragraph().paragraph_format.space_after = Pt(6)

def create_projects_section(doc, data, style_config):
    """Create projects section"""
    if not data.get('projects'):
        return
        
    add_section_header(doc, "PROJECTS", style_config)
    
    for project in data['projects']:
        proj_header = doc.add_paragraph()
        proj_header.paragraph_format.space_after = Pt(2)
        
        name_run = proj_header.add_run(project.get('name', ''))
        set_run_font(name_run, size=10, bold=True, name=style_config['body_font'])
        
        if 'technologies' in project:
            proj_header.add_run(" | ")
            tech_run = proj_header.add_run(", ".join(project['technologies']))
            set_run_font(tech_run, size=9, name=style_config['technical_font'],
                        color=style_config['secondary_color'])
        
        if project.get('description'):
            desc_para = doc.add_paragraph()
            desc_para.paragraph_format.left_indent = Pt(15)
            desc_para.paragraph_format.space_after = Pt(6)
            desc_run = desc_para.add_run(project['description'])
            set_run_font(desc_run, size=9, name=style_config['body_font'])

def create_education_section(doc, data, style_config):
    """Create education section"""
    if not data.get('education'):
        return
        
    add_section_header(doc, "EDUCATION", style_config)
    
    for edu in data['education']:
        edu_para = doc.add_paragraph()
        edu_para.paragraph_format.space_after = Pt(4)
        
        degree_run = edu_para.add_run(edu.get('degree', ''))
        set_run_font(degree_run, size=10, bold=True, name=style_config['body_font'])
        
        edu_para.add_run(", ")
        institute_run = edu_para.add_run(edu.get('institute', ''))
        set_run_font(institute_run, size=10, name=style_config['body_font'])
        
        edu_para.add_run("\t")
        year_run = edu_para.add_run(edu.get('year', ''))
        set_run_font(year_run, size=9, italic=True, name=style_config['body_font'],
                    color=style_config['secondary_color'])

def create_additional_sections(doc, data, style_config):
    """Create optional additional sections"""
    sections = {
        'certifications': 'CERTIFICATIONS',
        'achievements': 'ACHIEVEMENTS',
        'awards': 'AWARDS & HONORS',
        'publications': 'PUBLICATIONS',
        'volunteer_experience': 'VOLUNTEER EXPERIENCE'
    }
    
    for section_key, section_title in sections.items():
        section_data = data.get(section_key)
        if section_data:
            add_section_header(doc, section_title, style_config)
            
            if isinstance(section_data, list):
                for item in section_data:
                    if isinstance(item, str):
                        item_para = doc.add_paragraph()
                        item_para.paragraph_format.left_indent = Pt(15)
                        item_run = item_para.add_run(f"• {item}")
                        set_run_font(item_run, size=9, name=style_config['body_font'])

def setup_document_layout(doc, margins=0.5):
    """Set up document margins and basic layout"""
    sections = doc.sections
    margin_size = Inches(margins)
    for section in sections:
        section.top_margin = margin_size
        section.bottom_margin = margin_size
        section.left_margin = margin_size
        section.right_margin = margin_size

def create_header(doc, data, style_config, alignment='left'):
    """Create document header with name and title"""
    header_table = doc.add_table(rows=1, cols=2)
    header_table.autofit = False
    header_table.columns[0].width = Inches(4)
    header_table.columns[1].width = Inches(2)
    
    # Name cell
    name_cell = header_table.cell(0, 0)
    name_para = name_cell.paragraphs[0]
    name_run = name_para.add_run(data.get('name', 'Your Name').upper())
    set_run_font(name_run, size=20, bold=True, name=style_config['header_font'],
                color=style_config['primary_color'])
    
    # Title cell
    title_cell = header_table.cell(0, 1)
    title_para = title_cell.paragraphs[0]
    title_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    title_run = title_para.add_run(data.get('title', ''))
    set_run_font(title_run, size=12, italic=True, name=style_config['body_font'],
                color=style_config['secondary_color'])