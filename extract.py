import PyPDF2
import docx
import sys

pdf_path = r"C:\Users\jaira\OneDrive\Área de Trabalho\Projetos 2026\Projetos 2026\04- Dra. Érica Thais\Arquivos\Curriculo-Erica.pdf"
docx_path = r"C:\Users\jaira\OneDrive\Área de Trabalho\Projetos 2026\Projetos 2026\04- Dra. Érica Thais\Site\Exemplo de página\Exemplo 01.docx"

with open("output_text.txt", "w", encoding="utf-8") as out_f:
    out_f.write("=== PDF CONTENT ===\n")
    try:
        with open(pdf_path, "rb") as f:
            reader = PyPDF2.PdfReader(f)
            for page in reader.pages:
                out_f.write(page.extract_text() + "\n")
    except Exception as e:
        out_f.write(f"Error reading PDF: {e}\n")

    out_f.write("\n=== DOCX CONTENT ===\n")
    try:
        doc = docx.Document(docx_path)
        for p in doc.paragraphs:
            out_f.write(p.text + "\n")
    except Exception as e:
        out_f.write(f"Error reading DOCX: {e}\n")
