import pandas as pd
from reportlab.pdfgen import canvas
from reportlab.lib.colors import HexColor
from PyPDF2 import PdfReader, PdfWriter
import unicodedata
import os
from docx import Document
from docx.shared import Inches
from datetime import datetime

# Caminhos dos arquivos
INPUT_EXCEL = "data.xlsx"
TEMPLATE_PDF = "certificado.pdf"
CARTA_TEMPLATE = "test_carta_pdf_temp.docx"  # usado para gerar PDF base
OUTPUT_DIR = "output/"

# Criar diretório de saída se não existir
os.makedirs(OUTPUT_DIR, exist_ok=True)


def gerar_carta_executiva(nome_participante, evento, data, igreja, endereco_formatado, output_file=None):
    """Gera carta por overlay em PDF base do template com logo."""
    try:
        if not output_file:
            safe = (str(nome_participante) or "carta").strip().replace(" ", "_").replace("/", "_").replace("\\", "_")
            output_file = os.path.join(OUTPUT_DIR, f"carta_{safe}.pdf")

        # PDF base fora de 'output' para não ser excluído ao limpar
        base_pdf = os.path.join(os.path.dirname(__file__), "carta.base.pdf")
        if not os.path.exists(base_pdf):
            if os.path.exists(CARTA_TEMPLATE):
                try:
                    from docx2pdf import convert  # opcional
                    convert(CARTA_TEMPLATE, base_pdf)
                except Exception:
                    print("⚠️ Não foi possível converter DOCX->PDF. Gere manualmente 'carta.base.pdf' na raiz do projeto.")
                    return False
            else:
                print("⚠️ Template DOCX com logo não encontrado e PDF base ausente.")
                return False

        from PyPDF2 import PdfReader, PdfWriter
        from reportlab.pdfgen import canvas
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont

        reader = PdfReader(base_pdf)
        page = reader.pages[0]
        w = float(page.mediabox.width)
        h = float(page.mediabox.height)
        writer = PdfWriter()

        overlay_path = os.path.join(OUTPUT_DIR, "carta_overlay_temp.pdf")
        c = canvas.Canvas(overlay_path, pagesize=(w, h))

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

        nome_x = w * 0.13 + 10
        nome_y = h * 0.74 - 15
        data_y = nome_y + 59
        data_dx = 0

        # Nome
        c.setFont(font_name, font_size)
        c.drawString(nome_x, nome_y, f"Olá {nome_participante}")

        # Data
        if data and str(data).strip():
            try:
                data_obj = pd.to_datetime(data, dayfirst=True, errors="coerce")
                if pd.isna(data_obj):
                    data_str = str(data)
                else:
                    data_str = f"{int(data_obj.day):02d}/{int(data_obj.month):02d}/{int(data_obj.year)}"
            except Exception:
                data_str = str(data)
        else:
            d = datetime.now()
            data_str = f"{d.day:02d}/{d.month:02d}/{d.year}"

        c.setFont(font_name, font_size)
        texto_data = f"São Paulo, {data_str}"
        text_width = c.stringWidth(texto_data, font_name, font_size)
        c.drawString(w * 0.90 - text_width + data_dx, data_y, texto_data)

        c.save()

        overlay = PdfReader(overlay_path)
        page.merge_page(overlay.pages[0])
        writer.add_page(page)
        with open(output_file, "wb") as f_out:
            writer.write(f_out)
        try:
            if os.path.exists(overlay_path):
                os.remove(overlay_path)
        except Exception:
            pass

        return True
    except Exception as e:
        print("❌ Erro ao gerar carta executiva:", e)
        return False
        
    except Exception as e:
        print("❌ Erro ao gerar carta executiva:", e)
        return False


def gerar_certificado(nome_participante, evento, data, igreja, endereco_formatado, output_file=None):
    try:
        # fallback: se não passar output_file, cria um nome seguro
        if not output_file:
            safe = (str(nome_participante) or "certificado").strip().replace(" ", "_").replace("/", "_").replace("\\", "_")
            output_file = os.path.join(OUTPUT_DIR, f"certificado_{safe}.pdf")
        reader = PdfReader(TEMPLATE_PDF)
        base_page = reader.pages[0]

        # largura/altura reais do PDF
        w = float(base_page.mediabox.width)
        h = float(base_page.mediabox.height)

        writer = PdfWriter()
        packet_file = os.path.join(OUTPUT_DIR, "temp_overlay.pdf")

        # Criar camada overlay com MESMO tamanho do template
        c = canvas.Canvas(packet_file, pagesize=(w, h))

        # Cor azul média-escura (menos escura que a anterior)
        dark_blue = HexColor("#0e3a66")
        c.setFillColor(dark_blue)

        # === CAMPOS ===
        # Nome do participante
        c.setFont("Helvetica-Bold", 24)
        c.drawCentredString(w / 2, h * 0.59, nome_participante)

        # Data (vermelho)
        if pd.notna(data):
            try:
                # Tenta interpretar como dia primeiro
                data_obj = pd.to_datetime(data, dayfirst=True, errors="coerce")
                if pd.isna(data_obj):
                    data_formatada = str(data)
                else:
                    # Formato por extenso em PT-BR
                    meses = [
                        "janeiro", "fevereiro", "março", "abril", "maio", "junho",
                        "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"
                    ]
                    dia = f"{int(data_obj.day):02d}"
                    mes = meses[int(data_obj.month) - 1]
                    ano = str(int(data_obj.year))
                    data_formatada = f"{dia} de {mes} de {ano}"
            except Exception:
                data_formatada = str(data)
        else:
            data_formatada = ""
        c.setFont("Helvetica", 14)
        # Ajuste fino: +1px em X (direita) e +1px em Y (cima) ~ 1pt
        c.drawString(w * 0.69 + 1, h * 0.54 + 1, data_formatada)

        # Igreja / Local (preto)
        if pd.notna(igreja) and str(igreja).strip() != "":
            igreja_nome = str(igreja).strip()
            # Adiciona vírgula ao final do nome da igreja, se não houver
            if not igreja_nome.endswith(","):
                igreja_nome = f"{igreja_nome},"
        else:
            igreja_nome = ""
        c.setFont("Helvetica-Bold", 16)
        c.drawCentredString(w / 2, h * 0.47, igreja_nome)

        # Endereço (logo abaixo do nome da igreja)
        if pd.notna(endereco_formatado) and str(endereco_formatado).strip() != "":
            endereco_texto = str(endereco_formatado).strip()
            # Capitalizar cada palavra (primeira letra maiúscula)
            def _capitalize_words(s: str) -> str:
                partes = s.split()
                partes_cap = [p[:1].upper() + p[1:].lower() if p else p for p in partes]
                return " ".join(partes_cap)
            endereco_texto = _capitalize_words(endereco_texto)
            # Adicionar ponto final
            if not endereco_texto.endswith("."):
                endereco_texto = f"{endereco_texto}."
            # Estado em maiúsculo (última palavra antes do ponto)
            if endereco_texto.endswith("."):
                partes = endereco_texto[:-1].split(" - ")
                if len(partes) >= 1:
                    estado = partes[-1].strip().upper()
                    partes[-1] = estado
                    endereco_texto = " - ".join(partes) + "."
        else:
            endereco_texto = ""

        # Ajuste simples de tamanho para evitar estouro
        fonte_endereco = 18
        if len(endereco_texto) > 95:
            fonte_endereco = 10
        elif len(endereco_texto) > 80:
            fonte_endereco = 11
        c.setFont("Helvetica-Bold", fonte_endereco)
        c.drawCentredString(w / 2, h * 0.41, endereco_texto)

        # Finaliza overlay
        c.save()

        # Mesclar overlay com o template
        overlay = PdfReader(packet_file)
        base_page.merge_page(overlay.pages[0])
        writer.add_page(base_page)

        with open(output_file, "wb") as f_out:
            writer.write(f_out)

        # Remover temporário
        if os.path.exists(packet_file):
            os.remove(packet_file)

        return True

    except Exception as e:
        print("❌ Erro ao gerar certificado:", e)
        return False


def main():
    print("🎓 Gerador de Certificados APMT")
    print("=" * 40)

    # Carregar dados do Excel
    df = pd.read_excel(INPUT_EXCEL)

    # Utilidades para leitura robusta de colunas (trim e sem acentos)
    def _normalize(text: str) -> str:
        if not isinstance(text, str):
            text = str(text)
        text = text.strip().lower()
        text = unicodedata.normalize('NFD', text)
        text = ''.join(ch for ch in text if unicodedata.category(ch) != 'Mn')
        return text

    # Mapa: chave normalizada -> nome original da coluna
    normalized_to_original = { _normalize(col): col for col in df.columns }

    def get_col(row, *preferred_keys):
        for key in preferred_keys:
            norm = _normalize(key)
            if norm in normalized_to_original:
                original = normalized_to_original[norm]
                return row.get(original, "")
        return ""

    # Limitar a 5 certificados para teste
    max_certificados = 5
    certificados_gerados = 0

    for idx, row in df.iterrows():
        if certificados_gerados >= max_certificados:
            break

        nome = row["Nome Completo do Participante"]
        evento = row["Qual evento participou"]
        data = row["Data de Realização (XX/XX/2023)"]
        # Concatena igreja e organizadores com " - ", ignorando vazios
        partes_igreja = []
        col_igreja = "Nome da Igreja onde aconteceu o curso"
        col_org = "Nome do Organizador"
        col_org_igreja = "Nome da Igreja ou do Presbitério que organizou"
        if col_igreja in row and pd.notna(row[col_igreja]) and str(row[col_igreja]).strip() != "":
            partes_igreja.append(str(row[col_igreja]).strip())
        if col_org in row and pd.notna(row[col_org]) and str(row[col_org]).strip() != "":
            partes_igreja.append(str(row[col_org]).strip())
        if col_org_igreja in row and pd.notna(row[col_org_igreja]) and str(row[col_org_igreja]).strip() != "":
            partes_igreja.append(str(row[col_org_igreja]).strip())
        igreja = " - ".join(partes_igreja)

        # Campos de endereço (tratando ausências)
        endereco = get_col(row, "Endereço", "Endereco")
        bairro = get_col(row, "Bairro")
        cidade = get_col(row, "Cidade")
        estado = get_col(row, "Estado")

        # Monta endereço formatado no padrão desejado:
        # "Endereço, <numero> - Bairro - Estado"
        endereco_formatado = ""
        if pd.notna(endereco) and str(endereco).strip() != "":
            endereco_str = str(endereco).strip()
            # Se não houver vírgula, tenta inserir vírgula antes do último bloco numérico
            if "," not in endereco_str:
                import re
                m = re.match(r"^(.*?)(\d+.*)$", endereco_str)
                if m:
                    parte_logradouro = m.group(1).strip()
                    parte_numero = m.group(2).strip()
                    if parte_logradouro and parte_numero:
                        endereco_str = f"{parte_logradouro}, {parte_numero}"
            endereco_formatado = endereco_str
        # Bairro em seguida, separado por hífen
        if pd.notna(bairro) and str(bairro).strip() != "":
            if endereco_formatado:
                endereco_formatado += " - "
            endereco_formatado += str(bairro).strip()
        # Estado por último, também com hífen
        if pd.notna(estado) and str(estado).strip() != "":
            if endereco_formatado:
                endereco_formatado += " - "
            endereco_formatado += str(estado).strip()

        if pd.isna(nome) or str(nome).strip() == "":
            print(f"⚠️  Linha {idx+1}: Nome vazio, pulando...")
            continue

        print(f"📝 Gerando certificado {certificados_gerados + 1}/5 para: {nome}")

        nome_arquivo = (
            str(nome).replace(" ", "_").replace("/", "_").replace("\\", "_")
        )
        output_file = f"{OUTPUT_DIR}certificado_{idx+1}_{nome_arquivo}.pdf"

        if gerar_certificado(nome, evento, data, igreja, endereco_formatado, output_file):
            certificados_gerados += 1
            print(f"✅ Certificado gerado: {output_file}")
        else:
            print(f"❌ Falha ao gerar certificado para: {nome}")

    print("\n" + "=" * 40)
    print(f"🎉 Processo concluído!")
    print(f"📁 Certificados gerados em: {OUTPUT_DIR}")
    print(f"📊 Total de certificados gerados: {certificados_gerados}/{max_certificados}")


if __name__ == "__main__":
    main()
    main()