from templates.classic_template import create_resume as create_classic
from templates.modern_template import create_resume as create_modern
from templates.designer_template import create_resume as create_designer
from templates.minimal_template import create_resume as create_minimal
from templates.developer_template import create_resume as create_developer
from data.sample_data import sample_data
from data.sample_new import sample_new

data = sample_data

if __name__ == '__main__':
    create_classic(data, 'resume_classic.docx')
    create_modern(data, 'resume_modern.docx')
    create_designer(data, 'resume_designer.docx')
    create_minimal(data, 'resume_minimal.docx')
    create_developer(data, 'resume_developer.docx')
    print('All resumes generated successfully.')