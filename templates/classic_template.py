from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def set_run_font(run, size=11, bold=False, italic=False, name='Times New Roman'):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = name


def create_resume(data, filename='resume_classic.docx'):
    doc = Document()
    doc.styles['Normal'].font.name = 'Times New Roman'
    doc.styles['Normal'].font.size = Pt(11)

    # Header
    p = doc.add_paragraph()
    run = p.add_run(data.get('name', 'Your Name'))
    set_run_font(run, size=18, bold=True)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    if data.get('title'):
        p = doc.add_paragraph(data.get('title'))
        set_run_font(p.runs[0], size=12, italic=True)

    # Contact
    doc.add_paragraph(f"Email: {data.get('email', '')} | Phone: {data.get('phone', '')} | LinkedIn: {data.get('linkedin', '')}")

    if data.get('summary'):
        doc.add_heading('Summary', level=2)
        doc.add_paragraph(data['summary'])

    if data.get('experiences'):
        doc.add_heading('Experience', level=2)
        for exp in data['experiences']:
            p = doc.add_paragraph()
            p.add_run(f"{exp.get('role')} — {exp.get('company')} ({exp.get('start')} - {exp.get('end')})").bold = True
            for b in exp.get('bullets', []):
                doc.add_paragraph(b, style='List Bullet')

    if data.get('education'):
        doc.add_heading('Education', level=2)
        for edu in data['education']:
            doc.add_paragraph(f"{edu.get('degree')} — {edu.get('institution')} ({edu.get('start')} - {edu.get('end')})")

    if data.get('skills'):
        doc.add_heading('Skills', level=2)
        doc.add_paragraph(', '.join(data['skills']))

    doc.save(filename)
