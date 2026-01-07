import CRFChecklistFuncForDoc as tool
import pdfplumber

targetPDF = tool.getFileLoc("PDF")
pdf = pdfplumber.open(targetPDF[0])
for page in pdf.pages:
    content = page.extract_text()
    lines = content.splitlines()
    for line in lines:
        print(line)