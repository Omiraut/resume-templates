from docx import Document
from docx.shared import Pt, Inches

def create_resume(data, filename='resume_modern.docx'):
    doc = Document()
    doc.styles['Normal'].font.name = 'Calibri'
    doc.styles['Normal'].font.size = Pt(11)

    p = doc.add_paragraph()
    p.add_run(data.get('name', 'Your Name')).bold = True
    p.runs[0].font.size = Pt(20)

    if data.get('title'):
        doc.add_paragraph(data['title'])

    # Two-column layout
    table = doc.add_table(rows=1, cols=2)
    table.columns[0].width = Inches(2)
    table.columns[1].width = Inches(4.5)

    left, right = table.rows[0].cells
    left.add_paragraph('Contact')
    left.add_paragraph(data.get('email', ''))
    left.add_paragraph(data.get('phone', ''))
    left.add_paragraph(data.get('linkedin', ''))

    if data.get('skills'):
        left.add_paragraph('Skills')
        for s in data['skills']:
            left.add_paragraph(s, style='List Bullet')

    right.add_paragraph('Summary', style='Heading 2')
    right.add_paragraph(data.get('summary', ''))

    if data.get('experiences'):
        right.add_paragraph('Experience', style='Heading 2')
        for exp in data['experiences']:
            right.add_paragraph(f"{exp.get('role')} — {exp.get('company')}")
            for b in exp.get('bullets', []):
                right.add_paragraph(b, style='List Bullet')

    doc.save(filename)
