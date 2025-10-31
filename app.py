from flask import Flask, render_template, request, send_file, jsonify, flash
import pandas as pd
import os
import zipfile
from werkzeug.utils import secure_filename
import tempfile
import shutil
from datetime import datetime
import threading
import time
import json
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from config import EMAIL_CONFIG, SYSTEM_CONFIG
import unicodedata
from docx import Document

app = Flask(__name__)
app.secret_key = 'your-secret-key-here'

# Configurações
UPLOAD_FOLDER = SYSTEM_CONFIG['upload_folder']
OUTPUT_FOLDER = SYSTEM_CONFIG['output_folder']
ALLOWED_EXTENSIONS = SYSTEM_CONFIG['allowed_extensions']
MAX_FILE_SIZE = SYSTEM_CONFIG['max_file_size']

# Criar diretórios se não existirem
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# Variável global para armazenar o progresso atual
current_progress = {
    'is_processing': False,
    'total_participants': 0,
    'processed_count': 0,
    'current_participant': '',
    'status': 'idle',
    'message': ''
}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def update_progress(processed, total, current_name, status, message):
    """Atualiza o progresso global"""
    global current_progress
    current_progress.update({
        'is_processing': True,
        'total_participants': total,
        'processed_count': processed,
        'current_participant': current_name,
        'status': status,
        'message': message
    })

def gerar_carta_executiva(nome_participante, evento, data, igreja, endereco_formatado, output_file=None):
    """
    Gera carta a partir de um PDF base (gerado do DOCX com logo) e sobrepõe nome e data.
    - Se não houver o PDF base em output/carta_base.pdf, tenta converter test_carta_pdf_temp.docx via docx2pdf.
    - Se não conseguir, retorna False.
    """
    try:
        if not output_file:
            safe = (str(nome_participante) or "carta").strip().replace(" ", "_").replace("/", "_").replace("\\", "_")
            output_file = os.path.join(OUTPUT_FOLDER, f"carta_{safe}.pdf")

        base_docx = "test_carta_pdf_temp.docx"
        # PDF base fora de 'output' para não ser removido ao limpar
        base_pdf = os.path.join(os.path.dirname(__file__), "carta.base.pdf")

        # Garantir PDF base
        if not os.path.exists(base_pdf):
            if os.path.exists(base_docx):
                try:
                    from docx2pdf import convert  # opcional
                    convert(base_docx, base_pdf)
                except Exception:
                    print("⚠️ Não foi possível converter DOCX->PDF. Gere manualmente 'carta.base.pdf' na raiz do projeto.")
                    return False
            else:
                print("⚠️ Template DOCX com logo não encontrado e PDF base ausente.")
                return False

        # Abrir PDF base e sobrepor camadas
        from PyPDF2 import PdfReader, PdfWriter
        from reportlab.pdfgen import canvas
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont

        reader = PdfReader(base_pdf)
        page = reader.pages[0]
        w = float(page.mediabox.width)
        h = float(page.mediabox.height)
        writer = PdfWriter()

        overlay_path = os.path.join(OUTPUT_FOLDER, "carta_overlay_temp.pdf")
        c = canvas.Canvas(overlay_path, pagesize=(w, h))

        # Fonte: tenta Arial Narrow 11; fallback para Helvetica 11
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

        # Posições (ajustáveis): nome e data independentes
        nome_x = w * 0.13 + 10
        nome_y = h * 0.74 - 15
        data_y = nome_y + 59
        data_dx = 0  # ajuste horizontal opcional da data

        # Desenhar nome
        c.setFont(font_name, font_size)
        c.drawString(nome_x, nome_y, f"Olá {nome_participante}")

        # Preparar data
        from datetime import datetime as _dt
        if data and str(data).strip():
            try:
                import pandas as _pd
                data_obj = _pd.to_datetime(data, dayfirst=True, errors="coerce")
                if _pd.isna(data_obj):
                    data_str = str(data)
                else:
                    data_str = f"{int(data_obj.day):02d}/{int(data_obj.month):02d}/{int(data_obj.year)}"
            except Exception:
                data_str = str(data)
        else:
            d = _dt.now()
            data_str = f"{d.day:02d}/{d.month:02d}/{d.year}"

        # Desenhar data à direita, com ajuste horizontal
        c.setFont(font_name, font_size)
        texto_data = f"São Paulo, {data_str}"
        text_width = c.stringWidth(texto_data, font_name, font_size)
        c.drawString(w * 0.90 - text_width + data_dx, data_y, texto_data)

        c.save()

        # Merge overlay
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


def send_individual_email(participant_email, nome_participante, certificado_path, carta_path):
    """Envia email individual para um participante com certificado e carta"""
    try:
        # Criar mensagem
        msg = MIMEMultipart()
        msg['From'] = EMAIL_CONFIG['sender_email']
        msg['To'] = participant_email
        msg['Subject'] = f'Certificado e Carta Executiva - Curso COMIL - {nome_participante}'

        # Corpo do email
        body = f"""
        Prezado(a) {nome_participante},

        É com grande satisfação que enviamos seus documentos relacionados ao Curso COMIL.

        📎 Anexos:
        - Certificado de Participação
        - Carta Executiva

        Parabéns pela sua participação no curso! Esperamos que tenha sido uma experiência enriquecedora.

        Caso tenha alguma dúvida ou precise de esclarecimentos adicionais, não hesite em nos contatar.

        Atenciosamente,
        Equipe APMT - Curso COMIL
        """

        msg.attach(MIMEText(body, 'plain', 'utf-8'))

        # Anexar certificado
        if os.path.exists(certificado_path):
            with open(certificado_path, "rb") as attachment:
                part = MIMEBase('application', 'pdf')
                part.set_payload(attachment.read())
            encoders.encode_base64(part)
            part.add_header(
                'Content-Disposition',
                f'attachment; filename= "Certificado_{nome_participante.replace(" ", "_")}.pdf"'
            )
            msg.attach(part)

        # Anexar carta executiva
        if os.path.exists(carta_path):
            with open(carta_path, "rb") as attachment:
                part = MIMEBase('application', 'pdf')
                part.set_payload(attachment.read())
            encoders.encode_base64(part)
            part.add_header(
                'Content-Disposition',
                f'attachment; filename= "Carta_Executiva_{nome_participante.replace(" ", "_")}.pdf"'
            )
            msg.attach(part)

        # Enviar email
        server = smtplib.SMTP(EMAIL_CONFIG['smtp_server'], EMAIL_CONFIG['smtp_port'])
        server.starttls()
        server.login(EMAIL_CONFIG['sender_email'], EMAIL_CONFIG['sender_password'])
        text = msg.as_string()
        server.sendmail(EMAIL_CONFIG['sender_email'], participant_email, text)
        server.quit()

        return True, f"Email enviado com sucesso para {participant_email}!"

    except Exception as e:
        return False, f"Erro ao enviar email para {participant_email}: {str(e)}"


def send_email_with_certificates(zip_path, certificate_count):
    """Envia email com certificados anexados"""
    try:
        # Criar mensagem
        msg = MIMEMultipart()
        msg['From'] = EMAIL_CONFIG['sender_email']
        msg['To'] = EMAIL_CONFIG['recipient_email']
        msg['Subject'] = f'Certificados APMT - {certificate_count} certificados gerados'

        # Corpo do email
        body = f"""
        Olá!

        Os certificados foram gerados com sucesso pelo sistema APMT.

        📊 Detalhes:
        - Total de certificados: {certificate_count}
        - Data de geração: {datetime.now().strftime('%d/%m/%Y às %H:%M')}
        - Sistema: APMT - Gerador de Certificados

        📎 Anexo: certificados.zip

        Os certificados estão prontos para distribuição aos participantes.

        Atenciosamente,
        Sistema APMT
        """

        msg.attach(MIMEText(body, 'plain', 'utf-8'))

        # Anexar arquivo ZIP
        with open(zip_path, "rb") as attachment:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(attachment.read())

        encoders.encode_base64(part)
        part.add_header(
            'Content-Disposition',
            f'attachment; filename= "certificados_APMT_{datetime.now().strftime("%Y%m%d_%H%M")}.zip"'
        )

        msg.attach(part)

        # Enviar email
        server = smtplib.SMTP(EMAIL_CONFIG['smtp_server'], EMAIL_CONFIG['smtp_port'])
        server.starttls()
        server.login(EMAIL_CONFIG['sender_email'], EMAIL_CONFIG['sender_password'])
        text = msg.as_string()
        server.sendmail(EMAIL_CONFIG['sender_email'], EMAIL_CONFIG['recipient_email'], text)
        server.quit()

        return True, "Email enviado com sucesso!"

    except Exception as e:
        return False, f"Erro ao enviar email: {str(e)}"

def generate_certificates(excel_file, progress_callback=None):
    """Função para gerar certificados em background"""
    global current_progress
    
    try:
        # Reset progress
        update_progress(0, 0, '', 'starting', 'Iniciando processamento...')
        
        # Carregar dados do Excel
        df = pd.read_excel(excel_file)

        # Normalização robusta de nomes de colunas (ignora acentos e símbolos, inclusive "-")
        def _normalize(text: str) -> str:
            if not isinstance(text, str):
                text = str(text)
            text = text.strip().lower()
            text = unicodedata.normalize('NFD', text)
            text = ''.join(ch for ch in text if unicodedata.category(ch) != 'Mn')
            # remove caracteres não alfanuméricos
            text = ''.join(ch if ch.isalnum() or ch.isspace() else ' ' for ch in text)
            # colapsa espaços
            text = ' '.join(text.split())
            return text

        normalized_to_original = {_normalize(col): col for col in df.columns}

        def get_col_value(row, *aliases):
            for alias in aliases:
                key = _normalize(alias)
                if key in normalized_to_original:
                    original = normalized_to_original[key]
                    return row.get(original, "")
            return ""
        
        # Verificar coluna essencial (nome). Aceita com/sem "----------"
        name_norm = _normalize("Nome Completo do Participante")
        alt_name_norm = _normalize("Nome do Participante")
        if name_norm not in normalized_to_original and alt_name_norm not in normalized_to_original:
            update_progress(0, 0, '', 'error', "Coluna 'Nome Completo do Participante' não encontrada")
            return False, "Coluna 'Nome Completo do Participante' não encontrada"
        
        # Contar participantes válidos
        name_col = normalized_to_original[name_norm] if name_norm in normalized_to_original else normalized_to_original.get(alt_name_norm)
        valid_participants = df[df[name_col].notna() & (df[name_col].astype(str).str.strip() != "")]
        
        if len(valid_participants) == 0:
            update_progress(0, 0, '', 'error', "Nenhum participante válido encontrado no arquivo")
            return False, "Nenhum participante válido encontrado no arquivo"
        
        # Inicializar progresso
        total_participants = len(valid_participants)
        update_progress(0, total_participants, '', 'processing', f'Iniciando geração de {total_participants} certificados...')
        
        # Gerar certificados
        generated_count = 0
        for idx, row in valid_participants.iterrows():
            try:
                nome = get_col_value(row, "Nome Completo do Participante", "Nome do Participante")
                evento = get_col_value(row, "Qual evento participou")
                data = get_col_value(row, "Data de Realização (XX/XX/2023)", "Data de Realizacao (XX/XX/2023)")

                # Função para tratar IP/IPB
                def tratar_ip_ipb(texto):
                    if pd.notna(texto):
                        texto_str = str(texto).strip()
                        # Se o texto é exatamente "IP" ou "IPB"
                        if texto_str == "IP" or texto_str == "IPB":
                            return "Igreja Presbiteriana"
                        
                        # Substituir IP ou IPB por Igreja Presbiteriana (com espaços)
                        texto_str = texto_str.replace(" IP ", " Igreja Presbiteriana ")
                        texto_str = texto_str.replace(" IPB ", " Igreja Presbiteriana ")
                        
                        # Substituir IP ou IPB no início da string
                        if texto_str.startswith("IP "):
                            texto_str = texto_str.replace("IP ", "Igreja Presbiteriana ", 1)
                        if texto_str.startswith("IPB "):
                            texto_str = texto_str.replace("IPB ", "Igreja Presbiteriana ", 1)
                        
                        # Substituir IP ou IPB no final da string
                        if texto_str.endswith(" IP"):
                            texto_str = texto_str.replace(" IP", " Igreja Presbiteriana")
                        if texto_str.endswith(" IPB"):
                            texto_str = texto_str.replace(" IPB", " Igreja Presbiteriana")
                        
                        # Substituir IP ou IPB com pontos
                        texto_str = texto_str.replace(" IP.", " Igreja Presbiteriana.")
                        texto_str = texto_str.replace(" IPB.", " Igreja Presbiteriana.")
                        
                        # Substituir IP ou IPB no início com pontos
                        if texto_str.startswith("IP."):
                            texto_str = texto_str.replace("IP.", "Igreja Presbiteriana.", 1)
                        if texto_str.startswith("IPB."):
                            texto_str = texto_str.replace("IPB.", "Igreja Presbiteriana.", 1)
                        
                        return texto_str
                    return ""

                # Nome da Igreja
                nome_igreja = tratar_ip_ipb(get_col_value(row, "Nome da Igreja", "Nome da Igreja ----------", "Nome da Igreja onde aconteceu o curso"))
                
                # Montagem do endereço usando as colunas específicas
                endereco = get_col_value(row, "Endereço")  # Coluna J
                bairro = get_col_value(row, "Bairro ")     # Coluna L (tem espaço no final)
                cidade = get_col_value(row, "Cidade")      # Coluna M
                estado = get_col_value(row, "Estado")      # Coluna N
                
                # Formatar endereço completo
                endereco_formatado = ""
                if pd.notna(endereco) and str(endereco).strip() != "":
                    endereco_str = str(endereco).strip()
                    if "," not in endereco_str:
                        import re
                        m = re.match(r"^(.*?)(\d+.*)$", endereco_str)
                        if m:
                            parte_log = m.group(1).strip()
                            parte_num = m.group(2).strip()
                            if parte_log and parte_num:
                                endereco_str = f"{parte_log}, {parte_num}"
                    endereco_formatado = endereco_str
                
                if pd.notna(bairro) and str(bairro).strip() != "":
                    if endereco_formatado:
                        endereco_formatado += " - "
                    endereco_formatado += str(bairro).strip()
                
                if pd.notna(cidade) and str(cidade).strip() != "":
                    if endereco_formatado:
                        endereco_formatado += " - "
                    endereco_formatado += str(cidade).strip()
                
                if pd.notna(estado) and str(estado).strip() != "":
                    if endereco_formatado:
                        endereco_formatado += " - "
                    endereco_formatado += str(estado).strip()
                
                # Usar nome da igreja como igreja
                igreja = nome_igreja
                
                # Atualizar progresso
                update_progress(
                    idx + 1, 
                    total_participants, 
                    nome, 
                    'processing', 
                    f'Gerando certificado para {nome} ({idx + 1}/{total_participants})'
                )
                
                # Gerar certificado
                success = generate_single_certificate(nome, evento, data, igreja, endereco_formatado, idx)
                if success:
                    generated_count += 1
                    
                    # Gerar carta executiva
                    nome_arquivo = str(nome).replace(" ", "_").replace("/", "_").replace("\\", "_")
                    carta_file = os.path.join(OUTPUT_FOLDER, f"carta_{idx+1}_{nome_arquivo}.pdf")
                    carta_ok = gerar_carta_executiva(nome, evento, data, igreja, endereco_formatado, carta_file)
                    if carta_ok:
                        print(f"✅ Carta gerada: {carta_file}")
                    else:
                        print(f"❌ Falha ao gerar carta: {carta_file}")
                
                # Pequena pausa para não sobrecarregar o sistema
                time.sleep(0.1)
                    
            except Exception as e:
                print(f"Erro ao gerar certificado para linha {idx}: {e}")
                continue
        
        # Finalizar progresso
        if generated_count == total_participants:
            update_progress(total_participants, total_participants, '', 'completed', 
                          f'Processamento concluído! {generated_count} certificados gerados com sucesso.')
        else:
            update_progress(generated_count, total_participants, '', 'completed', 
                          f'Processamento concluído! {generated_count}/{total_participants} certificados gerados.')
        
        return True, f"Certificados gerados com sucesso: {generated_count}/{total_participants}"
        
    except Exception as e:
        update_progress(0, 0, '', 'error', f"Erro ao processar arquivo: {str(e)}")
        return False, f"Erro ao processar arquivo: {str(e)}"

def generate_single_certificate(nome, evento, data, igreja, endereco_formatado, idx):
    """Gera um certificado individual"""
    try:
        from main import gerar_certificado
        
        # Criar nome do arquivo de saída
        nome_arquivo = str(nome).replace(" ", "_").replace("/", "_").replace("\\", "_")
        output_file = os.path.join(OUTPUT_FOLDER, f"certificado_{idx+1}_{nome_arquivo}.pdf")
        
        # Gerar certificado (passando endereço formatado)
        return gerar_certificado(nome, evento, data, igreja, endereco_formatado, output_file)
        
    except Exception as e:
        print(f"Erro ao gerar certificado: {e}")
        return False


def send_individual_emails(excel_file):
    """Envia emails individuais para todos os participantes"""
    global current_progress
    
    try:
        # Reset progress
        update_progress(0, 0, '', 'starting', 'Iniciando envio de emails individuais...')
        
        # Carregar dados do Excel
        df = pd.read_excel(excel_file)

        # Normalização robusta de nomes de colunas (ignora acentos e símbolos)
        def _normalize(text: str) -> str:
            if not isinstance(text, str):
                text = str(text)
            text = text.strip().lower()
            text = unicodedata.normalize('NFD', text)
            text = ''.join(ch for ch in text if unicodedata.category(ch) != 'Mn')
            text = ''.join(ch if ch.isalnum() or ch.isspace() else ' ' for ch in text)
            text = ' '.join(text.split())
            return text

        normalized_to_original = {_normalize(col): col for col in df.columns}

        def get_col_value(row, *aliases):
            for alias in aliases:
                key = _normalize(alias)
                if key in normalized_to_original:
                    original = normalized_to_original[key]
                    return row.get(original, "")
            return ""
        
        # Verificar colunas essenciais
        name_norm = _normalize("Nome Completo do Participante")
        alt_name_norm = _normalize("Nome do Participante")
        email_norm = _normalize("E-mail do Participante (Caso o participante não tenha e-mail, pode colocar o e-mail do Organizador do Curso).")
        
        if name_norm not in normalized_to_original and alt_name_norm not in normalized_to_original:
            update_progress(0, 0, '', 'error', "Coluna 'Nome Completo do Participante' não encontrada")
            return False, "Coluna 'Nome Completo do Participante' não encontrada"
        
        if email_norm not in normalized_to_original:
            update_progress(0, 0, '', 'error', "Coluna de email não encontrada")
            return False, "Coluna de email não encontrada"
        
        # Filtrar participantes válidos com email
        name_col = normalized_to_original[name_norm] if name_norm in normalized_to_original else normalized_to_original.get(alt_name_norm)
        email_col = normalized_to_original[email_norm]
        
        valid_participants = df[
            df[name_col].notna() & 
            (df[name_col].astype(str).str.strip() != "") &
            df[email_col].notna() & 
            (df[email_col].astype(str).str.strip() != "")
        ]
        
        if len(valid_participants) == 0:
            update_progress(0, 0, '', 'error', "Nenhum participante válido com email encontrado")
            return False, "Nenhum participante válido com email encontrado"
        
        # Inicializar progresso
        total_participants = len(valid_participants)
        update_progress(0, total_participants, '', 'processing', f'Iniciando envio de emails para {total_participants} participantes...')
        
        # Enviar emails individuais
        emails_enviados = 0
        emails_falharam = 0
        
        for idx, row in valid_participants.iterrows():
            try:
                nome = get_col_value(row, "Nome Completo do Participante", "Nome do Participante")
                email = get_col_value(row, "E-mail do Participante (Caso o participante não tenha e-mail, pode colocar o e-mail do Organizador do Curso).")
                evento = get_col_value(row, "Qual evento participou")
                data = get_col_value(row, "Data de Realização (XX/XX/2023)", "Data de Realizacao (XX/XX/2023)")

                # Concatenação da linha da igreja/organização
                igreja_partes = []
                val_igreja = get_col_value(row, "Nome da Igreja onde aconteceu o curso")
                val_org = get_col_value(row, "Nome do Organizador")
                val_org_igreja = get_col_value(row, "Nome da Igreja ou do Presbitério que organizou")
                for v in (val_igreja, val_org, val_org_igreja):
                    if pd.notna(v) and str(v).strip() != "":
                        igreja_partes.append(str(v).strip())
                igreja = " - ".join(igreja_partes)

                # Montagem do endereço
                endereco = get_col_value(row, "Endereço", "Endereco")
                bairro = get_col_value(row, "Bairro")
                estado = get_col_value(row, "Estado")
                endereco_formatado = ""
                if pd.notna(endereco) and str(endereco).strip() != "":
                    endereco_str = str(endereco).strip()
                    if "," not in endereco_str:
                        import re
                        m = re.match(r"^(.*?)(\d+.*)$", endereco_str)
                        if m:
                            parte_log = m.group(1).strip()
                            parte_num = m.group(2).strip()
                            if parte_log and parte_num:
                                endereco_str = f"{parte_log}, {parte_num}"
                    endereco_formatado = endereco_str
                if pd.notna(bairro) and str(bairro).strip() != "":
                    if endereco_formatado:
                        endereco_formatado += " - "
                    endereco_formatado += str(bairro).strip()
                if pd.notna(estado) and str(estado).strip() != "":
                    if endereco_formatado:
                        endereco_formatado += " - "
                    endereco_formatado += str(estado).strip()
                
                # Atualizar progresso
                update_progress(
                    idx + 1, 
                    total_participants, 
                    nome, 
                    'processing', 
                    f'Enviando email para {nome} ({idx + 1}/{total_participants})'
                )
                
                # Caminhos dos arquivos
                nome_arquivo = str(nome).replace(" ", "_").replace("/", "_").replace("\\", "_")
                certificado_path = os.path.join(OUTPUT_FOLDER, f"certificado_{idx+1}_{nome_arquivo}.pdf")
                carta_path = os.path.join(OUTPUT_FOLDER, f"carta_{idx+1}_{nome_arquivo}.pdf")
                
                # Verificar se os arquivos existem
                if os.path.exists(certificado_path) and os.path.exists(carta_path):
                    # Enviar email individual
                    success, message = send_individual_email(email, nome, certificado_path, carta_path)
                    if success:
                        emails_enviados += 1
                        print(f"✅ Email enviado para {nome} ({email})")
                    else:
                        emails_falharam += 1
                        print(f"❌ Falha ao enviar email para {nome} ({email}): {message}")
                else:
                    emails_falharam += 1
                    print(f"❌ Arquivos não encontrados para {nome}")
                
                # Pequena pausa para não sobrecarregar o servidor de email
                time.sleep(1)
                    
            except Exception as e:
                emails_falharam += 1
                print(f"Erro ao enviar email para linha {idx}: {e}")
                continue
        
        # Finalizar progresso
        update_progress(total_participants, total_participants, '', 'completed', 
                      f'Envio concluído! {emails_enviados} emails enviados, {emails_falharam} falharam.')
        
        return True, f"Emails individuais enviados: {emails_enviados}/{total_participants} (falharam: {emails_falharam})"
        
    except Exception as e:
        update_progress(0, 0, '', 'error', f"Erro ao enviar emails individuais: {str(e)}")
        return False, f"Erro ao enviar emails individuais: {str(e)}"

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    global current_progress
    
    try:
        # Verificar se já está processando
        if current_progress['is_processing']:
            return jsonify({'success': False, 'message': 'Já existe um processamento em andamento. Aguarde a conclusão.'})
        
        # Verificar se o arquivo foi enviado
        if 'file' not in request.files:
            return jsonify({'success': False, 'message': 'Nenhum arquivo selecionado'})
        
        file = request.files['file']
        
        # Verificar se o arquivo tem nome
        if file.filename == '':
            return jsonify({'success': False, 'message': 'Nenhum arquivo selecionado'})
        
        # Verificar extensão
        if not allowed_file(file.filename):
            return jsonify({'success': False, 'message': 'Tipo de arquivo não permitido. Use apenas .xlsx ou .xls'})
        
        # Verificar tamanho
        file.seek(0, 2)  # Ir para o final do arquivo
        file_size = file.tell()
        file.seek(0)  # Voltar para o início
        
        if file_size > MAX_FILE_SIZE:
            return jsonify({'success': False, 'message': 'Arquivo muito grande. Tamanho máximo: 10MB'})
        
        # Salvar arquivo
        filename = secure_filename(file.filename)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{timestamp}_{filename}"
        filepath = os.path.join(UPLOAD_FOLDER, filename)
        file.save(filepath)
        
        # Iniciar geração de certificados em background
        def generate_in_background():
            global current_progress
            success, message = generate_certificates(filepath)
            print(f"Geração concluída: {message}")
            # Manter o progresso por um tempo para o usuário ver
            time.sleep(5)
            current_progress['is_processing'] = False
        
        thread = threading.Thread(target=generate_in_background)
        thread.daemon = True
        thread.start()
        
        return jsonify({
            'success': True, 
            'message': 'Arquivo enviado com sucesso! Iniciando geração de certificados...',
            'filename': filename
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Erro: {str(e)}'})

@app.route('/progress')
def get_progress():
    """Retorna o progresso atual da geração de certificados"""
    global current_progress
    
    # Calcular porcentagem
    if current_progress['total_participants'] > 0:
        percentage = (current_progress['processed_count'] / current_progress['total_participants']) * 100
    else:
        percentage = 0
    
    return jsonify({
        'success': True,
        'is_processing': current_progress['is_processing'],
        'total_participants': current_progress['total_participants'],
        'processed_count': current_progress['processed_count'],
        'current_participant': current_progress['current_participant'],
        'status': current_progress['status'],
        'message': current_progress['message'],
        'percentage': round(percentage, 1)
    })

@app.route('/download')
def download_certificates():
    """Faz download de todos os certificados em um arquivo ZIP"""
    global current_progress
    
    try:
        # Verificar se o processamento foi concluído
        if current_progress['is_processing']:
            return jsonify({'success': False, 'message': 'Processamento ainda em andamento. Aguarde a conclusão.'})
        
        # Verificar se há certificados
        pdf_files = [f for f in os.listdir(OUTPUT_FOLDER) if f.endswith('.pdf')]
        if not pdf_files:
            return jsonify({'success': False, 'message': 'Nenhum certificado encontrado para download.'})
        
        # Verificar se o número de certificados corresponde ao esperado
        if current_progress['total_participants'] > 0 and len(pdf_files) < current_progress['total_participants']:
            return jsonify({
                'success': False, 
                'message': f'Processamento incompleto. Gerados {len(pdf_files)} de {current_progress["total_participants"]} certificados.'
            })
        
        # Criar arquivo ZIP
        zip_path = os.path.join(OUTPUT_FOLDER, 'certificados.zip')
        
        with zipfile.ZipFile(zip_path, 'w') as zipf:
            for filename in pdf_files:
                file_path = os.path.join(OUTPUT_FOLDER, filename)
                zipf.write(file_path, filename)
        
        return send_file(zip_path, as_attachment=True, download_name='certificados.zip')
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Erro ao criar arquivo ZIP: {str(e)}'})

@app.route('/send-email', methods=['POST'])
def send_certificates_email():
    """Envia certificados por email"""
    global current_progress
    
    try:
        # Verificar se o processamento foi concluído
        if current_progress['is_processing']:
            return jsonify({'success': False, 'message': 'Processamento ainda em andamento. Aguarde a conclusão.'})
        
        # Verificar se há certificados
        pdf_files = [f for f in os.listdir(OUTPUT_FOLDER) if f.endswith('.pdf')]
        if not pdf_files:
            return jsonify({'success': False, 'message': 'Nenhum certificado encontrado para envio.'})
        
        # Verificar se o número de certificados corresponde ao esperado
        if current_progress['total_participants'] > 0 and len(pdf_files) < current_progress['total_participants']:
            return jsonify({
                'success': False, 
                'message': f'Processamento incompleto. Gerados {len(pdf_files)} de {current_progress["total_participants"]} certificados.'
            })
        
        # Criar arquivo ZIP se não existir
        zip_path = os.path.join(OUTPUT_FOLDER, 'certificados.zip')
        if not os.path.exists(zip_path):
            with zipfile.ZipFile(zip_path, 'w') as zipf:
                for filename in pdf_files:
                    file_path = os.path.join(OUTPUT_FOLDER, filename)
                    zipf.write(file_path, filename)
        
        # Enviar email
        success, message = send_email_with_certificates(zip_path, len(pdf_files))
        
        if success:
            return jsonify({
                'success': True, 
                'message': f'Email enviado com sucesso para {EMAIL_CONFIG["recipient_email"]}! {len(pdf_files)} certificados anexados.'
            })
        else:
            return jsonify({'success': False, 'message': message})
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Erro ao enviar email: {str(e)}'})


@app.route('/send-individual-emails', methods=['POST'])
def send_individual_emails_route():
    """Envia emails individuais para todos os participantes"""
    global current_progress
    
    try:
        # Verificar se já está processando
        if current_progress['is_processing']:
            return jsonify({'success': False, 'message': 'Já existe um processamento em andamento. Aguarde a conclusão.'})
        
        # Verificar se há certificados e cartas
        pdf_files = [f for f in os.listdir(OUTPUT_FOLDER) if f.endswith('.pdf')]
        
        if not pdf_files:
            return jsonify({'success': False, 'message': 'Certificados ou cartas não encontrados. Gere os documentos primeiro.'})
        
        # Encontrar o arquivo Excel mais recente
        excel_files = [f for f in os.listdir(UPLOAD_FOLDER) if f.endswith(('.xlsx', '.xls'))]
        if not excel_files:
            return jsonify({'success': False, 'message': 'Nenhum arquivo Excel encontrado.'})
        
        # Pegar o arquivo mais recente
        latest_excel = max(excel_files, key=lambda x: os.path.getctime(os.path.join(UPLOAD_FOLDER, x)))
        excel_path = os.path.join(UPLOAD_FOLDER, latest_excel)
        
        # Iniciar envio de emails em background
        def send_emails_in_background():
            global current_progress
            success, message = send_individual_emails(excel_path)
            print(f"Envio de emails concluído: {message}")
            # Manter o progresso por um tempo para o usuário ver
            time.sleep(5)
            current_progress['is_processing'] = False
        
        thread = threading.Thread(target=send_emails_in_background)
        thread.daemon = True
        thread.start()
        
        return jsonify({
            'success': True, 
            'message': 'Iniciando envio de emails individuais...',
            'filename': latest_excel
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Erro: {str(e)}'})

@app.route('/status')
def get_status():
    """Retorna o status dos certificados gerados"""
    global current_progress
    
    try:
        pdf_files = [f for f in os.listdir(OUTPUT_FOLDER) if f.endswith('.pdf')]
        
        # Verificar se pode fazer download
        can_download = (
            not current_progress['is_processing'] and 
            len(pdf_files) > 0 and 
            (current_progress['total_participants'] == 0 or 
             len(pdf_files) >= current_progress['total_participants'])
        )
        
        return jsonify({
            'success': True,
            'certificates_count': len(pdf_files),
            'has_certificates': len(pdf_files) > 0,
            'can_download': can_download,
            'is_processing': current_progress['is_processing'],
            'total_expected': current_progress['total_participants']
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})

@app.route('/clear')
def clear_certificates():
    """Limpa todos os certificados gerados"""
    global current_progress
    
    try:
        # Verificar se está processando
        if current_progress['is_processing']:
            return jsonify({'success': False, 'message': 'Não é possível limpar durante o processamento.'})
        
        for filename in os.listdir(OUTPUT_FOLDER):
            if filename.endswith('.pdf'):
                os.remove(os.path.join(OUTPUT_FOLDER, filename))
        
        # Remover ZIP se existir
        zip_path = os.path.join(OUTPUT_FOLDER, 'certificados.zip')
        if os.path.exists(zip_path):
            os.remove(zip_path)
        
        # Reset progress
        current_progress.update({
            'is_processing': False,
            'total_participants': 0,
            'processed_count': 0,
            'current_participant': '',
            'status': 'idle',
            'message': ''
        })
        
        return jsonify({'success': True, 'message': 'Certificados removidos com sucesso'})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})

if __name__ == '__main__':
    app.run(debug=SYSTEM_CONFIG['debug_mode'], host='0.0.0.0', port=5000)
