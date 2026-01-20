import re
import docx
import pypdf

def extract_placeholders_docx(path):
    doc = docx.Document(path)
    text = ""
    for para in doc.paragraphs:
        text += para.text + "\n"
    
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                text += cell.text + "\n"
                
    # Regex to find {{ something }}
    pattern = r'\{\{\s*(.*?)\s*\}\}'
    matches = re.findall(pattern, text)
    return sorted(list(set(matches)))

def extract_placeholders_pdf(path):
    reader = pypdf.PdfReader(path)
    text = ""
    for page in reader.pages:
        text += page.extract_text() + "\n"
        
    pattern = r'\{\{\s*(.*?)\s*\}\}'
    matches = re.findall(pattern, text)
    return sorted(list(set(matches)))
