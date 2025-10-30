from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def set_run_font(run, size=11, bold=False, italic=False, name='Times New Roman'):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = name

def add_section_header(doc, title):
    """Add a section header with accent color and bottom border"""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(12)
    para.paragraph_format.space_after = Pt(6)
    
    run = para.add_run(title)
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor(41, 128, 185)
    run.bold = True
    run.font.name = 'Calibri'
    
    # Add bottom border
    p = para._p
    pPr = p.get_or_add_pPr()
    bottom_border = OxmlElement('w:pBdr')
    pPr.append(bottom_border)
    
    border_bottom = OxmlElement('w:bottom')
    border_bottom.set(qn('w:val'), 'single')
    border_bottom.set(qn('w:sz'), '4')
    border_bottom.set(qn('w:space'), '1')
    border_bottom.set(qn('w:color'), '2D5C8A')
    bottom_border.append(border_bottom)

def add_separator(doc):
    """Add a horizontal separator line"""
    para = doc.add_paragraph()
    para.paragraph_format.space_after = Pt(8)
    run = para.add_run("_" * 80)
    run.font.color.rgb = RGBColor(200, 200, 200)
    run.font.size = Pt(6)

def create_resume(data: dict, output_path: str):
    doc = Document()
    
    # Set page margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
    
    # Header with name and title
    header_table = doc.add_table(rows=1, cols=2)
    header_table.autofit = False
    header_table.columns[0].width = Inches(4)
    header_table.columns[1].width = Inches(2)
    
    # Name cell
    name_cell = header_table.cell(0, 0)
    name_para = name_cell.paragraphs[0]
    name_run = name_para.add_run(data.get('name', 'Your Name').upper())
    set_run_font(name_run, size=20, bold=True, name='Calibri')
    name_run.font.color.rgb = RGBColor(41, 128, 185)
    
    # Title cell
    title_cell = header_table.cell(0, 1)
    title_para = title_cell.paragraphs[0]
    title_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    title_run = title_para.add_run(data.get('title', ''))
    set_run_font(title_run, size=12, italic=True, name='Calibri')
    title_run.font.color.rgb = RGBColor(127, 140, 141)
    
    # Contact information - UPDATED for new fields
    contact_para = doc.add_paragraph()
    contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    contact_info = []
    contact_data = data.get('contact', {})
    if 'email' in contact_data:
        contact_info.append(contact_data['email'])
    if 'phone' in contact_data:
        contact_info.append(contact_data['phone'])
    if 'location' in contact_data:
        contact_info.append(contact_data['location'])
    if 'linkedin' in contact_data:
        contact_info.append(contact_data['linkedin'])
    if 'github' in contact_data:
        contact_info.append(contact_data['github'])
    
    # Add portfolio links from contact OR top level
    portfolio_links = data.get('portfolio_links', [])
    if portfolio_links:
        contact_info.extend(portfolio_links)
    
    contact_run = contact_para.add_run(' • '.join(contact_info))
    set_run_font(contact_run, size=9, name='Calibri')
    contact_run.font.color.rgb = RGBColor(100, 100, 100)
    
    # Add separator line
    add_separator(doc)
    
    # SUMMARY SECTION
    if data.get('summary'):
        add_section_header(doc, "PROFESSIONAL SUMMARY")
        summary_para = doc.add_paragraph()
        summary_para.paragraph_format.space_after = Pt(8)
        summary_run = summary_para.add_run(data['summary'])
        set_run_font(summary_run, size=10, name='Calibri')
    
    # SKILLS SECTION - UPDATED for new structure
    skills_data = data.get('skills', {})
    if skills_data:
        # Determine if it's the new nested structure or old flat structure
        if isinstance(skills_data, dict) and any(skills_data.values()):
            add_section_header(doc, "SKILLS & COMPETENCIES")
            
            for category, skills_list in skills_data.items():
                if skills_list:  # Only add category if it has skills
                    # Category subheader
                    category_para = doc.add_paragraph()
                    category_para.paragraph_format.space_after = Pt(4)
                    category_run = category_para.add_run(f"{category.title()}: ")
                    set_run_font(category_run, size=10, bold=True, name='Calibri')
                    
                    # Skills list
                    skills_text = " • ".join(skills_list)
                    skills_run = category_para.add_run(skills_text)
                    # Use Consolas for technical skills, Calibri for others
                    font_name = 'Consolas' if category.lower() == 'technical' else 'Calibri'
                    set_run_font(skills_run, size=9, name=font_name)
        elif isinstance(skills_data, list) and skills_data:
            # Handle old flat array format
            section_title = "TECHNICAL SKILLS" if data.get('profession_category') == 'technical' else "SKILLS"
            add_section_header(doc, section_title)
            skills_para = doc.add_paragraph()
            skills_text = " • ".join(skills_data)
            skills_run = skills_para.add_run(skills_text)
            font_name = 'Consolas' if section_title == "TECHNICAL SKILLS" else 'Calibri'
            set_run_font(skills_run, size=9, name=font_name)
    
    # PROFESSIONAL EXPERIENCE SECTION
    if data.get('experience'):
        add_section_header(doc, "PROFESSIONAL EXPERIENCE")
        
        for exp in data['experience']:
            # Company and role line
            exp_header = doc.add_paragraph()
            exp_header.paragraph_format.space_after = Pt(2)
            
            # Company name (bold)
            company_run = exp_header.add_run(exp.get('company', ''))
            set_run_font(company_run, size=10, bold=True, name='Calibri')
            
            # Separator
            exp_header.add_run(" | ")
            
            # Role
            role_run = exp_header.add_run(exp.get('role', ''))
            set_run_font(role_run, size=10, name='Calibri')
            
            # Duration (aligned right)
            exp_header.add_run("\t")
            duration_run = exp_header.add_run(exp.get('duration', ''))
            set_run_font(duration_run, size=9, italic=True, name='Calibri')
            duration_run.font.color.rgb = RGBColor(127, 140, 141)
            
            # Experience details
            if exp.get('details'):
                if isinstance(exp['details'], list):
                    for detail in exp['details']:
                        detail_para = doc.add_paragraph()
                        detail_para.paragraph_format.left_indent = Pt(15)
                        detail_para.paragraph_format.space_after = Pt(2)
                        detail_run = detail_para.add_run(f"• {detail}")
                        set_run_font(detail_run, size=9, name='Calibri')
                else:
                    details_para = doc.add_paragraph(exp['details'])
                    details_para.paragraph_format.space_after = Pt(8)
                    details_para.paragraph_format.left_indent = Pt(15)
                    for run in details_para.runs:
                        set_run_font(run, size=9, name='Calibri')
            
            # Add small space between experiences
            doc.add_paragraph().paragraph_format.space_after = Pt(6)
    
    # PROJECTS SECTION
    if data.get('projects'):
        add_section_header(doc, "PROJECTS")
        
        for project in data['projects']:
            # Project name and tech stack
            proj_header = doc.add_paragraph()
            proj_header.paragraph_format.space_after = Pt(2)
            
            # Project name (bold)
            name_run = proj_header.add_run(project.get('name', ''))
            set_run_font(name_run, size=10, bold=True, name='Calibri')
            
            # Tech stack
            if 'technologies' in project:
                proj_header.add_run(" | ")
                tech_run = proj_header.add_run(", ".join(project['technologies']))
                set_run_font(tech_run, size=9, name='Consolas')
                tech_run.font.color.rgb = RGBColor(127, 140, 141)
            
            # Project description
            if 'description' in project:
                desc_para = doc.add_paragraph()
                desc_para.paragraph_format.left_indent = Pt(15)
                desc_para.paragraph_format.space_after = Pt(6)
                desc_run = desc_para.add_run(project['description'])
                set_run_font(desc_run, size=9, name='Calibri')
    
    # NEW: ACHIEVEMENTS SECTION (separate from projects)
    if data.get('achievements'):
        add_section_header(doc, "ACHIEVEMENTS")
        for achievement in data['achievements']:
            if isinstance(achievement, str):
                achievement_para = doc.add_paragraph()
                achievement_para.paragraph_format.left_indent = Pt(15)
                achievement_run = achievement_para.add_run(f"• {achievement}")
                set_run_font(achievement_run, size=9, name='Calibri')
    
    # EDUCATION SECTION
    if data.get('education'):
        add_section_header(doc, "EDUCATION")
        
        for edu in data['education']:
            edu_para = doc.add_paragraph()
            edu_para.paragraph_format.space_after = Pt(4)
            
            # Degree (bold)
            degree_run = edu_para.add_run(edu.get('degree', ''))
            set_run_font(degree_run, size=10, bold=True, name='Calibri')
            
            # Institute
            edu_para.add_run(", ")
            institute_run = edu_para.add_run(edu.get('institute', ''))
            set_run_font(institute_run, size=10, name='Calibri')
            
            # Year (right aligned)
            edu_para.add_run("\t")
            year_run = edu_para.add_run(edu.get('year', ''))
            set_run_font(year_run, size=9, italic=True, name='Calibri')
            year_run.font.color.rgb = RGBColor(127, 140, 141)
    
    # CERTIFICATIONS SECTION
    if data.get('certifications'):
        add_section_header(doc, "CERTIFICATIONS")
        
        cert_para = doc.add_paragraph()
        cert_text = " • ".join(data['certifications'])
        cert_run = cert_para.add_run(cert_text)
        set_run_font(cert_run, size=9, name='Calibri')
    
    # NEW: AWARDS SECTION
    if data.get('awards'):
        add_section_header(doc, "AWARDS & HONORS")
        for award in data['awards']:
            if isinstance(award, str):
                award_para = doc.add_paragraph()
                award_para.paragraph_format.left_indent = Pt(15)
                award_run = award_para.add_run(f"• {award}")
                set_run_font(award_run, size=9, name='Calibri')
    
    # NEW: PUBLICATIONS SECTION
    if data.get('publications'):
        add_section_header(doc, "PUBLICATIONS")
        for publication in data['publications']:
            if isinstance(publication, str):
                pub_para = doc.add_paragraph()
                pub_para.paragraph_format.left_indent = Pt(15)
                pub_run = pub_para.add_run(f"• {publication}")
                set_run_font(pub_run, size=9, name='Calibri')
    
    # NEW: VOLUNTEER EXPERIENCE SECTION
    if data.get('volunteer_experience'):
        add_section_header(doc, "VOLUNTEER EXPERIENCE")
        for volunteer in data['volunteer_experience']:
            if isinstance(volunteer, str):
                volunteer_para = doc.add_paragraph()
                volunteer_para.paragraph_format.left_indent = Pt(15)
                volunteer_run = volunteer_para.add_run(f"• {volunteer}")
                set_run_font(volunteer_run, size=9, name='Calibri')
    
    # NEW: PERFORMANCE METRICS SECTION
    performance_metrics = data.get('performance_metrics', {})
    if performance_metrics and any(performance_metrics.values()):
        add_section_header(doc, "PERFORMANCE METRICS")
        for metric, value in performance_metrics.items():
            if value:  # Only show if value is not empty
                metric_para = doc.add_paragraph()
                metric_para.paragraph_format.left_indent = Pt(15)
                metric_name = metric.replace('_', ' ').title()
                metric_run = metric_para.add_run(f"• {metric_name}: {value}")
                set_run_font(metric_run, size=9, name='Calibri')
    
    # Save the document
    doc.save(output_path)