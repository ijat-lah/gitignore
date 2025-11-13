from docx import Document

doc = Document('/vercel/sandbox/uploads/SOAL TUGAS TUTORIAL IISTTP4103 25.2.docx')

full_text = []
for para in doc.paragraphs:
    if para.text.strip():
        full_text.append(para.text)

for line in full_text:
    print(line)
