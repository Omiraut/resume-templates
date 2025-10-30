from docx import Document
from docx.shared import Pt

def create_resume(data, filename='resume_minimal.docx'):
    doc = Document()
    p = doc.add_paragraph()
    run = p.add_run(data.get('name', 'Your Name'))
    run.bold = True
    run.font.size = Pt(16)

    if data.get('title'):
        doc.add_paragraph(data['title'])

    doc.add_paragraph(f"{data.get('email', '')} | {data.get('phone', '')} | {data.get('linkedin', '')}")

    if data.get('summary'):
        doc.add_paragraph(data['summary'])

    if data.get('experiences'):
        doc.add_paragraph('Experience', style='Heading 2')
        for exp in data['experiences']:
            doc.add_paragraph(f"{exp.get('role')} — {exp.get('company')}")
            for b in exp.get('bullets', []):
                doc.add_paragraph(b, style='List Bullet')

    if data.get('skills'):
        doc.add_paragraph('Skills', style='Heading 2')
        doc.add_paragraph(', '.join(data['skills']))

    doc.save(filename)

