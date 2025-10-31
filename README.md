# 🎓 APMT - Gerador de Certificados

Sistema automatizado para geração de certificados e cartas executivas a partir de dados do Google Forms em arquivos Excel, com envio automático de emails individuais.

## ✨ Funcionalidades

- **Interface Web Amigável**: Upload simples de arquivos Excel
- **Processamento Automático**: Geração em lote de certificados e cartas executivas
- **Envio de Emails Individuais**: Envio automático de certificado e carta para cada participante
- **Validação de Dados**: Verificação automática das colunas necessárias
- **Download em ZIP**: Todos os certificados em um arquivo compactado
- **Envio por Email**: Envio automático dos certificados por email
- **Design Responsivo**: Funciona em desktop e mobile

## 🚀 Como Usar

### 1. Instalação das Dependências

```bash
pip install -r requirements.txt
```

### 2. Configuração de Email (variáveis de ambiente)

Agora o `config.py` lê credenciais via variáveis de ambiente (recomendado):

```bash
# PowerShell (Windows)
$env:SMTP_SERVER="smtp.gmail.com"
$env:SMTP_PORT="587"
$env:SENDER_EMAIL="seu-email@gmail.com"
$env:SENDER_PASSWORD="sua-senha-de-app"
$env:RECIPIENT_EMAIL="destinatario@dominio.com"
```

Ou crie um `.env` (não versionado) e carregue manualmente antes de iniciar.

### 3. Executar a Aplicação Web

```bash
python app.py
```

### 4. Acessar no Navegador

Abra: `http://localhost:5000`

### 5. Upload do Arquivo Excel

- Arraste e solte o arquivo Excel (.xlsx ou .xls)
- Ou clique para selecionar o arquivo
- Aguarde o processamento automático
- Baixe todos os certificados em um arquivo ZIP ou envie por email

### 6. Envio de Emails Individuais

Após gerar os certificados e cartas executivas:
- Clique em "📬 Enviar Emails Individuais"
- O sistema enviará automaticamente para cada participante:
  - Certificado personalizado em PDF
  - Carta executiva personalizada em DOCX
- O progresso será mostrado em tempo real

## 📋 Estrutura do Arquivo Excel

O arquivo deve conter as seguintes colunas:

| Coluna | Descrição | Obrigatório | Uso |
|--------|-----------|-------------|-----|
| `Nome Completo do Participante ----------` | Nome completo do participante | ✅ | Certificado |
| `Qual evento participou` | Nome do evento/cursos | ✅ | Certificado |
| `Data de Realização (XX/XX/2023) -----------` | Data do evento | ✅ | Certificado |
| `Nome da Igreja ----------` | Nome da igreja (Coluna S) | ✅ | Certificado |
| `Endereço` | Endereço (Coluna J) | ✅ | Certificado |
| `Bairro ` | Bairro (Coluna L) | ✅ | Certificado |
| `Cidade` | Cidade (Coluna M) | ✅ | Certificado |
| `Estado` | Estado (Coluna N) | ✅ | Certificado |
| `E-mail do Participante (Caso o participante não tenha e-mail, pode colocar o e-mail do Organizador do Curso).` | Email do participante | ✅ | Envio individual |

### 🔄 Tratamento Automático de IP/IPB
O sistema converte automaticamente:
- `IP` → `Igreja Presbiteriana`
- `IPB` → `Igreja Presbiteriana`
- `Primeira IP` → `Primeira Igreja Presbiteriana`
- `IP Central` → `Igreja Presbiteriana Central`
- `IP. Central` → `Igreja Presbiteriana. Central`

## 🆕 Novas Funcionalidades

### Geração de Cartas Executivas
- Criação automática de cartas executivas personalizadas em PDF
- Personalização automática:
  - Nome do participante após "Olá" (extraído diretamente da planilha)
  - Data atual de geração no formato dd/mm/yyyy após "São Paulo,"
- Conteúdo completo da carta executiva do Curso COMIL
- Base do template com logo: `carta.base.pdf` na raiz do projeto (não é apagado ao limpar). Se não existir, converta o `test_carta_pdf_temp.docx` manualmente para `carta.base.pdf`.
- Overlay do nome e data (Arial Narrow 11, fallback Helvetica 11) em posições calibradas.

### Envio de Emails Individuais
- Envio automático para cada participante com email válido
- Anexos: certificado PDF + carta executiva PDF
- Controle de progresso em tempo real com barra visual
- Tratamento de erros e relatório de falhas
- Interface melhorada com feedback visual durante o envio

## 🏗️ Estrutura do Projeto

```
projeto/
├── app.py                          # Aplicação Flask principal
├── main.py                         # Funções de geração de certificados
├── config.py                       # Configurações do sistema
├── requirements.txt                # Dependências Python
├── templates/
│   └── index.html                  # Interface web
├── uploads/                        # Arquivos Excel enviados
├── output/                         # Certificados e cartas gerados
├── certificado.pdf                 # Template do certificado (opcional versionar)
├── test_carta_pdf_temp.docx        # Template da carta com logo (opcional versionar)
├── carta.base.pdf                  # PDF base do template com logo (recomendado deixar local)
└── data.xlsx                       # Arquivo de dados de exemplo
```

## 🔧 Dependências

- **pandas**: Manipulação de dados Excel
- **reportlab**: Geração de PDFs
- **PyPDF2**: Manipulação de PDFs
- **python-docx**: Geração de documentos Word
- **Flask**: Framework web
- **Werkzeug**: Utilitários web

## 📧 Configuração de Email

### Gmail
1. Ative a verificação em duas etapas
2. Gere uma senha de app
3. Configure no `config.py`:
```python
EMAIL_CONFIG = {
    'smtp_server': 'smtp.gmail.com',
    'smtp_port': 587,
    'sender_email': 'seu-email@gmail.com',
    'sender_password': 'sua-senha-de-app',
    'recipient_email': 'destino@email.com'
}
```

### Outlook/Hotmail
1. Ative a verificação em duas etapas
2. Gere uma senha de app
3. Configure no `config.py`:
```python
EMAIL_CONFIG = {
    'smtp_server': 'smtp-mail.outlook.com',
    'smtp_port': 587,
    'sender_email': 'seu-email@outlook.com',
    'sender_password': 'sua-senha-de-app',
    'recipient_email': 'destino@email.com'
}
```

## 🧪 Testes

Execute o arquivo de teste para verificar se tudo está funcionando:

```bash
python test_new_features.py
```

## 📝 Notas Importantes

1. **Template da Carta**: Certifique-se de que o arquivo "Carta Executivo ao participante do Curso COMIL-matriz (1) (1).docx" está presente no diretório raiz
2. **Coluna de Email**: O sistema procura pela coluna "E-mail (Se não tiver pode colocar o e-mail da Igreja, do Pastor, outro irmão)." no arquivo Excel
3. **Limite de Emails**: O sistema inclui uma pausa de 1 segundo entre envios para não sobrecarregar o servidor
4. **Backup**: Sempre mantenha backup dos arquivos gerados antes de limpar o sistema

## 🐛 Solução de Problemas

### Erro "Template da carta não encontrado"
- Verifique se o arquivo "Carta Executivo ao participante do Curso COMIL-matriz (1) (1).docx" está no diretório raiz

### Erro "Coluna não encontrada"
- Verifique se o arquivo Excel contém as colunas necessárias
- Use nomes exatos das colunas conforme especificado

### Erro de envio de email
- Verifique as credenciais no `config.py`
- Para Gmail/Outlook, use senhas de app em vez de senhas normais
- Verifique se a verificação em duas etapas está ativada

## 📞 Suporte

Para dúvidas ou problemas, verifique:
1. Os logs da aplicação no terminal
2. O arquivo de teste `test_new_features.py`
3. A documentação de configuração de email em `EMAIL_SETUP.md`
├── app.py              # Aplicação Flask
├── main.py             # Gerador de certificados
├── config.py           # Configurações de email e sistema
├── templates/
│   └── index.html      # Interface web
├── data.xlsx           # Dados de exemplo
├── certificado.pdf     # Template do certificado
├── output/             # Certificados gerados
├── uploads/            # Arquivos enviados
└── requirements.txt    # Dependências Python
```

## 🔧 Configurações

- **Porta**: 5000 (padrão)
- **Tamanho máximo de arquivo**: 10MB
- **Formatos suportados**: .xlsx, .xls
- **Processamento**: Em background (não bloqueia a interface)
- **Email**: Configurável via config.py

## 📱 Recursos da Interface

- **Drag & Drop**: Arraste arquivos diretamente na interface
- **Progress Bar**: Visualização do progresso do processamento
- **Alertas**: Notificações de sucesso e erro
- **Status em Tempo Real**: Contador de certificados gerados
- **Download Inteligente**: Só permite download quando todos os certificados estão prontos
- **Envio por Email**: Botão para enviar certificados diretamente por email
- **Responsivo**: Funciona em dispositivos móveis

## 🎨 Design

Interface moderna com:
- Gradientes e sombras
- Animações suaves
- Cores da identidade visual APMT
- Ícones intuitivos
- Layout limpo e profissional

## 📧 Configuração de Email

### Para Outlook/Hotmail:

1. **Ative a autenticação de dois fatores** na sua conta Microsoft
2. **Gere uma "Senha de App"**:
   - Vá para account.microsoft.com/security
   - Selecione "Senhas de app"
   - Gere uma nova senha para "Outlook"
3. **Configure no config.py**:
   ```python
   'sender_email': 'seu-email@outlook.com',
   'sender_password': 'sua-senha-de-app'
   ```

### Para Gmail:

1. **Ative a verificação em duas etapas**
2. **Gere uma senha de app**:
   - Vá para myaccount.google.com/apppasswords
   - Gere uma senha para "Email"
3. **Configure no config.py**:
   ```python
   'smtp_server': 'smtp.gmail.com',
   'smtp_port': 587,
   'sender_email': 'seu-email@gmail.com',
   'sender_password': 'sua-senha-de-app'
   ```

## 🚨 Solução de Problemas

### Erro de Dependências
```bash
pip install --upgrade pip
pip install -r requirements.txt
```

### Porta em Uso
```bash
# Altere a porta no config.py
SYSTEM_CONFIG = {
    'debug_mode': True,
    # outras configurações...
}
```

### Erro de Email
- Verifique se a autenticação de dois fatores está ativada
- Use uma "Senha de App" em vez da senha normal
- Verifique se o SMTP está correto para seu provedor

### Arquivo não Processado
- Verifique se as colunas estão corretas
- Confirme o formato do arquivo (.xlsx ou .xls)
- Verifique o tamanho do arquivo (máximo 10MB)

## 📞 Suporte

Para dúvidas ou problemas, verifique:
1. Console do navegador (F12)
2. Terminal onde a aplicação está rodando
3. Logs de erro na aplicação
4. Configurações de email no config.py

## 🔒 Segurança

- Validação de tipos de arquivo
- Limitação de tamanho de arquivo
- Sanitização de nomes de arquivo
- Processamento isolado em threads
- Configuração segura de email via senhas de app
