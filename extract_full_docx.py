from docx import Document

doc = Document('/vercel/sandbox/uploads/SOAL TUGAS TUTORIAL IISTTP4103 25.2.docx')

print("=" * 80)
print("SOAL TUGAS TUTORIAL II - STTP4103")
print("=" * 80)
print()

# Extract from tables
for i, table in enumerate(doc.tables):
    print(f"\n--- Soal {i+1} ---\n")
    for row in table.rows:
        for cell in row.cells:
            text = cell.text.strip()
            if text:
                print(text)
    print()

# Also extract any paragraphs outside tables
print("\n--- Paragraf Tambahan ---\n")
for para in doc.paragraphs:
    if para.text.strip():
        print(para.text)
