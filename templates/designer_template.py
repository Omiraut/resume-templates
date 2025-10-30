from docx import Document
from docx.shared import Pt

def create_resume(data, filename='resume_designer.docx'):
    doc = Document()
    p = doc.add_paragraph()
    run = p.add_run(data.get('name', 'Your Name') + '\n')
    run.bold = True
    run.font.size = Pt(24)
    p.add_run(data.get('title', 'Title'))

    doc.add_paragraph('_' * 80)
    doc.add_paragraph(f"{data.get('email', '')} | {data.get('phone', '')} | {data.get('linkedin', '')}")

    doc.add_paragraph('About', style='Heading 2')
    doc.add_paragraph(data.get('summary', ''))

    doc.add_paragraph('Experience', style='Heading 2')
    for exp in data.get('experiences', []):
        p = doc.add_paragraph(f"{exp.get('role')} — {exp.get('company')}")
        for b in exp.get('bullets', []):
            doc.add_paragraph(b, style='List Number')

    doc.add_paragraph('Skills', style='Heading 2')
    doc.add_paragraph(', '.join(data.get('skills', [])))

    doc.save(filename)

