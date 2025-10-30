# templates/developer_template.py
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def create_resume(data: dict, output_path: str):
    """
    Developer-focused resume template with clean, technical layout.
    Features a prominent skills section, project highlights, and modern typography.
    """
    
    doc = Document()
    
    # Set page margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
    
    # Add header with name and title
    header_table = doc.add_table(rows=1, cols=2)
    header_table.autofit = False
    header_table.columns[0].width = Inches(4)
    header_table.columns[1].width = Inches(2)
    
    # Name cell
    name_cell = header_table.cell(0, 0)
    name_para = name_cell.paragraphs[0]
    name_run = name_para.add_run(data['name'].upper())
    name_run.font.size = Pt(20)
    name_run.font.color.rgb = RGBColor(41, 128, 185)  # Blue color
    name_run.font.name = 'Calibri'
    name_run.bold = True
    
    # Title cell
    title_cell = header_table.cell(0, 1)
    title_para = title_cell.paragraphs[0]
    title_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    title_run = title_para.add_run(data['title'])
    title_run.font.size = Pt(12)
    title_run.font.color.rgb = RGBColor(127, 140, 141)  # Gray color
    title_run.font.name = 'Calibri'
    title_run.italic = True
    
    # Add contact information in a compact format
    contact_para = doc.add_paragraph()
    contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    contact_info = []
    if 'contact' in data:
        if 'email' in data['contact']:
            contact_info.append(data['contact']['email'])
        if 'phone' in data['contact']:
            contact_info.append(data['contact']['phone'])
        if 'location' in data['contact']:
            contact_info.append(data['contact']['location'])
        if 'linkedin' in data['contact']:
            contact_info.append(data['contact']['linkedin'])
        if 'github' in data['contact']:
            contact_info.append(data['contact']['github'])
    
    contact_run = contact_para.add_run(' • '.join(contact_info))
    contact_run.font.size = Pt(9)
    contact_run.font.color.rgb = RGBColor(100, 100, 100)
    
    # Add separator line
    # add_separator(doc)
    
    # SUMMARY SECTION
    if 'summary' in data and data['summary']:
        add_section_header(doc, "SUMMARY")
        summary_para = doc.add_paragraph()
        summary_para.paragraph_format.space_after = Pt(8)
        summary_run = summary_para.add_run(data['summary'])
        summary_run.font.size = Pt(10)
        summary_run.font.name = 'Calibri'
    
    # TECHNICAL SKILLS SECTION - Prominent for developers
    if 'skills' in data and data['skills']:
        add_section_header(doc, "TECHNICAL SKILLS")
        
        # Group skills into categories if provided as dict, otherwise use list
        if isinstance(data['skills'], dict):
            skills_table = doc.add_table(rows=1, cols=len(data['skills']))
            skills_table.autofit = False
            
            for i, (category, skills_list) in enumerate(data['skills'].items()):
                cell = skills_table.cell(0, i)
                
                # Category title
                cat_para = cell.paragraphs[0]
                cat_run = cat_para.add_run(category.upper())
                cat_run.font.size = Pt(9)
                cat_run.font.color.rgb = RGBColor(41, 128, 185)
                cat_run.bold = True
                cat_para.paragraph_format.space_after = Pt(4)
                
                # Skills list
                for skill in skills_list:
                    skill_para = cell.add_paragraph()
                    skill_para.paragraph_format.left_indent = Pt(10)
                    skill_para.paragraph_format.space_after = Pt(2)
                    skill_run = skill_para.add_run(f"• {skill}")
                    skill_run.font.size = Pt(9)
                    skill_run.font.name = 'Consolas'
        else:
            # Simple list format
            skills_para = doc.add_paragraph()
            skills_text = " • ".join(data['skills'])
            skills_run = skills_para.add_run(skills_text)
            skills_run.font.size = Pt(9)
            skills_run.font.name = 'Consolas'
    
    # EXPERIENCE SECTION with technical focus
    if 'experience' in data and data['experience']:
        add_section_header(doc, "EXPERIENCE")
        
        for exp in data['experience']:
            # Company and role line
            exp_header = doc.add_paragraph()
            exp_header.paragraph_format.space_after = Pt(2)
            
            # Company name (bold)
            company_run = exp_header.add_run(exp.get('company', ''))
            company_run.font.size = Pt(10)
            company_run.bold = True
            
            # Separator
            exp_header.add_run(" | ")
            
            # Role
            role_run = exp_header.add_run(exp.get('role', ''))
            role_run.font.size = Pt(10)
            
            # Duration (aligned right)
            exp_header.add_run("\t")
            duration_run = exp_header.add_run(exp.get('duration', ''))
            duration_run.font.size = Pt(9)
            duration_run.font.color.rgb = RGBColor(127, 140, 141)
            duration_run.italic = True
            
            # Experience details
            if 'details' in exp:
                if isinstance(exp['details'], list):
                    for detail in exp['details']:
                        detail_para = doc.add_paragraph()
                        detail_para.paragraph_format.left_indent = Pt(15)
                        detail_para.paragraph_format.space_after = Pt(2)
                        detail_run = detail_para.add_run(f"• {detail}")
                        detail_run.font.size = Pt(9)
                else:
                    details_para = doc.add_paragraph(exp['details'])
                    details_para.paragraph_format.space_after = Pt(8)
                    details_para.paragraph_format.left_indent = Pt(15)
                    for run in details_para.runs:
                        run.font.size = Pt(9)
            
            # Add small space between experiences
            doc.add_paragraph().paragraph_format.space_after = Pt(6)
    
    # PROJECTS SECTION - Important for developers
    if 'projects' in data and data['projects']:
        add_section_header(doc, "PROJECTS")
        
        for project in data['projects']:
            # Project name and tech stack
            proj_header = doc.add_paragraph()
            proj_header.paragraph_format.space_after = Pt(2)
            
            # Project name (bold)
            name_run = proj_header.add_run(project.get('name', ''))
            name_run.font.size = Pt(10)
            name_run.bold = True
            
            # Tech stack
            if 'technologies' in project:
                proj_header.add_run(" | ")
                tech_run = proj_header.add_run(", ".join(project['technologies']))
                tech_run.font.size = Pt(9)
                tech_run.font.name = 'Consolas'
                tech_run.font.color.rgb = RGBColor(127, 140, 141)
            
            # Project description
            if 'description' in project:
                desc_para = doc.add_paragraph()
                desc_para.paragraph_format.left_indent = Pt(15)
                desc_para.paragraph_format.space_after = Pt(6)
                desc_run = desc_para.add_run(project['description'])
                desc_run.font.size = Pt(9)
    
    # EDUCATION SECTION - Clean and simple
    if 'education' in data and data['education']:
        add_section_header(doc, "EDUCATION")
        
        for edu in data['education']:
            edu_para = doc.add_paragraph()
            edu_para.paragraph_format.space_after = Pt(4)
            
            # Degree (bold)
            degree_run = edu_para.add_run(edu.get('degree', ''))
            degree_run.font.size = Pt(10)
            degree_run.bold = True
            
            # Institute
            edu_para.add_run(", ")
            institute_run = edu_para.add_run(edu.get('institute', ''))
            institute_run.font.size = Pt(10)
            
            # Year (right aligned)
            edu_para.add_run("\t")
            year_run = edu_para.add_run(edu.get('year', ''))
            year_run.font.size = Pt(9)
            year_run.font.color.rgb = RGBColor(127, 140, 141)
            year_run.italic = True
    
    # CERTIFICATIONS SECTION - Optional for developers
    if 'certifications' in data and data['certifications']:
        add_section_header(doc, "CERTIFICATIONS")
        
        cert_para = doc.add_paragraph()
        cert_text = " • ".join(data['certifications'])
        cert_run = cert_para.add_run(cert_text)
        cert_run.font.size = Pt(9)
        cert_run.font.name = 'Calibri'
    
    # Save the document
    doc.save(output_path)

def add_section_header(doc, title):
    """Add a section header with accent color and bottom border"""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(12)
    para.paragraph_format.space_after = Pt(6)
    
    run = para.add_run(title)
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor(41, 128, 185)  # Blue accent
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
    run = para.add_run("_" * 80)  # Simple line separator
    run.font.color.rgb = RGBColor(200, 200, 200)
    run.font.size = Pt(6)