import os
from datetime import datetime

from PyPDF2 import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


BASE_DOCX = "test_carta_pdf_temp.docx"
OUTPUT_DIR = "output"
# Base em D:\projeto\carta.base.pdf para não ser apagado na limpeza
BASE_PDF = os.path.join(os.path.dirname(__file__), "carta.base.pdf")
RESULT_PDF = os.path.join(OUTPUT_DIR, "carta_overlay_test.pdf")


def ensure_output_dir():
    os.makedirs(OUTPUT_DIR, exist_ok=True)


def convert_docx_to_pdf(docx_path: str, pdf_path: str) -> bool:
    """Converte DOCX para PDF usando docx2pdf, se disponível."""
    try:
        from docx2pdf import convert  # type: ignore
    except Exception as e:
        print(f"[WARN] docx2pdf indisponível ({e}). Coloque manualmente um PDF base em: {pdf_path}")
        return False

    try:
        convert(docx_path, pdf_path)
        return True
    except Exception as e:
        print(f"[WARN] Falha ao converter DOCX->PDF via docx2pdf: {e}")
        return False


def overlay_name_and_date(base_pdf: str, result_pdf: str, nome: str, data_str: str) -> None:
    """Sobrepõe nome e data ao PDF base, mantendo o restante intacto."""
    reader = PdfReader(base_pdf)
    page = reader.pages[0]
    w = float(page.mediabox.width)
    h = float(page.mediabox.height)

    writer = PdfWriter()

    # cria overlay
    overlay_path = os.path.join(OUTPUT_DIR, "carta_overlay_temp.pdf")
    c = canvas.Canvas(overlay_path, pagesize=(w, h))

    # Fonte: tentar Arial Narrow 11; fallback para Helvetica 11
    font_name = "ArialNarrow"
    font_size = 11
    arial_narrow_candidates = [
        r"C:\\Windows\\Fonts\\arialn.ttf",
        r"C:\\Windows\\Fonts\\ARIALN.TTF",
        r"/usr/share/fonts/truetype/msttcorefonts/Arial_Narrow.ttf",
    ]
    registered = False
    for path in arial_narrow_candidates:
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont(font_name, path))
                registered = True
                break
            except Exception:
                pass
    if not registered:
        font_name = "Helvetica"

    # Posições independentes para nome e data
    nome_x = w * 0.13 + 10  # empurra um pouco para a direita
    nome_y = h * 0.74 - 15  # posição base do nome

    data_y = nome_y + 59     # data um pouco acima do nome

    # "Olá {nome}" topo-esquerda (levemente à direita)
    c.setFont(font_name, font_size)
    c.drawString(nome_x, nome_y, f"Olá {nome}")

    # "São Paulo, dd/mm/aaaa" topo-direita (um pouco mais acima)
    c.setFont(font_name, font_size)
    texto_data = f"São Paulo, {data_str}"
    text_width = c.stringWidth(texto_data, font_name, font_size)
    c.drawString(w * 0.90 - text_width, data_y, texto_data)

    c.save()

    # mescla
    overlay = PdfReader(overlay_path)
    page.merge_page(overlay.pages[0])
    writer.add_page(page)

    with open(result_pdf, "wb") as f_out:
        writer.write(f_out)

    try:
        if os.path.exists(overlay_path):
            os.remove(overlay_path)
    except Exception:
        pass


def main():
    ensure_output_dir()

    if not os.path.exists(BASE_DOCX):
        print(f"[ERRO] Template não encontrado: {BASE_DOCX}")
        return

    # 1) Converter DOCX->PDF (se possível)
    base_ok = False
    if not os.path.exists(BASE_PDF):
        base_ok = convert_docx_to_pdf(BASE_DOCX, BASE_PDF)
    else:
        base_ok = True

    if not base_ok:
        print(
            f"[ATENÇÃO] Conversão não executada. Se tiver um PDF do template, salve como '{BASE_PDF}' e rode novamente."
        )
        return

    # 2) Sobrepor nome e data
    nome = "Nome de Teste"
    hoje = datetime.now()
    data_str = f"{hoje.day:02d}/{hoje.month:02d}/{hoje.year}"

    overlay_name_and_date(BASE_PDF, RESULT_PDF, nome, data_str)

    print(f"[OK] Carta gerada para teste em: {RESULT_PDF}")


if __name__ == "__main__":
    main()


