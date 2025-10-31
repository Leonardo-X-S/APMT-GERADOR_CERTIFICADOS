from reportlab.pdfgen import canvas
from reportlab.lib.colors import HexColor
from PyPDF2 import PdfReader, PdfWriter
import os

TEMPLATE_PDF = "certificado.pdf"
OUTPUT_DIR = "output/"
os.makedirs(OUTPUT_DIR, exist_ok=True)

def gerar_grade():
    # Pegar dimensões reais do PDF modelo
    reader = PdfReader(TEMPLATE_PDF)
    base_page = reader.pages[0]
    w, h = float(base_page.mediabox.width), float(base_page.mediabox.height)

    # Criar overlay com grade
    overlay_file = OUTPUT_DIR + "overlay_grade.pdf"
    c = canvas.Canvas(overlay_file, pagesize=(w, h))

    # Linhas verticais e numeração X
    for x in range(0, int(w), 50):
        c.setStrokeColor(HexColor("#cccccc"))
        c.line(x, 0, x, h)
        c.setFillColor(HexColor("#000000"))
        c.setFont("Helvetica", 6)
        c.drawString(x+2, 10, str(x))

    # Linhas horizontais e numeração Y
    for y in range(0, int(h), 50):
        c.setStrokeColor(HexColor("#cccccc"))
        c.line(0, y, w, y)
        c.setFillColor(HexColor("#000000"))
        c.setFont("Helvetica", 6)
        c.drawString(2, y+2, str(y))

    # Exemplos de marcação (ajuste conforme necessário)
    c.setFont("Helvetica-Bold", 14)
    c.setFillColor(HexColor("#d32f2f"))
    c.drawString(160, 500, "← Nome aqui")
    c.drawString(260, 440, "← Data aqui")
    c.drawString(400, 440, "← Igreja aqui")

    c.save()

    # Mesclar overlay com template
    overlay_reader = PdfReader(overlay_file)
    writer = PdfWriter()

    base_page.merge_page(overlay_reader.pages[0])
    writer.add_page(base_page)

    output_file = OUTPUT_DIR + "certificado_debug.pdf"
    with open(output_file, "wb") as f_out:
        writer.write(f_out)

    print(f"✅ Arquivo de debug gerado: {output_file}")
    print("Abra esse PDF e veja as coordenadas para alinhar os textos.")

if __name__ == "__main__":
    gerar_grade()
