import json
import subprocess
import os
from docx import Document

with open('input.json', 'r') as f:
    data = json.load(f)

templates_dir = '/var/www/treasury/templates'
output_dir = os.getcwd()

def replace_placeholders(doc, replacements):
    for p in doc.paragraphs:
        for key, val in replacements.items():
            if key in p.text:
                p.text = p.text.replace(key, str(val))
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for key, val in replacements.items():
                    if key in cell.text:
                        cell.text = cell.text.replace(key, str(val))

replacements = {
    '{{DEBTOR}}': data.get('debtor', ''),
    '{{CREDITOR}}': data.get('creditor', ''),
    '{{SSN}}': data.get('ssn', ''),
    '{{DOB}}': data.get('dob', ''),
    '{{ADDRESS}}': data.get('address', ''),
    '{{CITY}}': data.get('city', ''),
    '{{STATE}}': data.get('state', ''),
    '{{ZIP}}': data.get('zip', ''),
}

pdfs = []
for template in sorted(os.listdir(templates_dir)):
    if template.endswith('.docx'):
        doc = Document(os.path.join(templates_dir, template))
        replace_placeholders(doc, replacements)
        filled = os.path.join(output_dir, 'filled_' + template)
        doc.save(filled)
        subprocess.run(['libreoffice', '--headless', '--convert-to', 'pdf', filled], capture_output=True)
        pdf = filled.replace('.docx', '.pdf')
        if os.path.exists(pdf):
            pdfs.append(pdf)

subprocess.run(['pdfunite'] + pdfs + ['TreasuryPackage.pdf'], capture_output=True)
print('Generated TreasuryPackage.pdf')
