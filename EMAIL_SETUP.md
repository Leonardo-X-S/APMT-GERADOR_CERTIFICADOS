# 📧 Configuração de Email - APMT Certificados

Este guia explica como configurar o envio de certificados por email.

## 🔧 Configuração Rápida

1. **Edite o arquivo `config.py`**
2. **Configure suas credenciais de email**
3. **Teste o envio**

## 📧 Configuração para Outlook/Hotmail

### Passo 1: Ativar Autenticação de Dois Fatores
1. Acesse [account.microsoft.com/security](https://account.microsoft.com/security)
2. Clique em "Segurança avançada"
3. Ative a "Verificação em duas etapas"

### Passo 2: Gerar Senha de App
1. Na mesma página de segurança
2. Clique em "Senhas de app"
3. Selecione "Outlook" ou "Email"
4. Copie a senha gerada (16 caracteres)

### Passo 3: Configurar no Sistema
Edite o arquivo `config.py`:

```python
EMAIL_CONFIG = {
    'smtp_server': 'smtp-mail.outlook.com',
    'smtp_port': 587,
    'sender_email': 'leoxs@live.com',
    'sender_password': 'Z3U5N-JZDX7-YLXM2-VC6G8-NR8UP',  # Sua senha de app
    'recipient_email': 'leoxs@live.com'
}
```

## 📧 Configuração para Gmail

### Passo 1: Ativar Verificação em Duas Etapas
1. Acesse [myaccount.google.com/security](https://myaccount.google.com/security)
2. Ative a "Verificação em duas etapas"

### Passo 2: Gerar Senha de App
1. Vá para [myaccount.google.com/apppasswords](https://myaccount.google.com/apppasswords)
2. Selecione "Email" como aplicativo
3. Copie a senha gerada

### Passo 3: Configurar no Sistema
Edite o arquivo `config.py`:

```python
EMAIL_CONFIG = {
    'smtp_server': 'smtp.gmail.com',
    'smtp_port': 587,
    'sender_email': 'leoxs1683@gmail.com',
    'sender_password': 'prwu aktj zrad nqcp',  # Sua senha de app
    'recipient_email': 'leoxs@live.com'
}
```

## 🧪 Teste de Configuração

1. **Inicie a aplicação**: `python app.py`
2. **Faça upload de um arquivo Excel**
3. **Aguarde a geração dos certificados**
4. **Clique em "📧 Enviar por Email"**
5. **Verifique se o email foi recebido**

## ❌ Solução de Problemas

### Erro: "Authentication failed"
- Verifique se a autenticação de dois fatores está ativada
- Use a senha de app, não a senha normal
- Verifique se o email e senha estão corretos

### Erro: "SMTP server connection failed"
- Verifique se o servidor SMTP está correto:
  - Outlook: `smtp-mail.outlook.com`
  - Gmail: `smtp.gmail.com`
- Verifique se a porta está correta (587)

### Erro: "SSL/TLS required"
- O sistema já usa TLS por padrão
- Verifique se o firewall não está bloqueando a conexão

## 🔒 Segurança

- **Nunca** compartilhe sua senha de app
- **Nunca** comite o arquivo `config.py` no Git
- Use sempre senhas de app em vez de senhas normais
- Mantenha a autenticação de dois fatores ativada

## 📝 Exemplo de Email Enviado

```
Assunto: Certificados APMT - 593 certificados gerados

Olá!

Os certificados foram gerados com sucesso pelo sistema APMT.

📊 Detalhes:
- Total de certificados: 593
- Data de geração: 01/09/2025 às 12:30
- Sistema: APMT - Gerador de Certificados

📎 Anexo: certificados_APMT_20250901_1230.zip

Os certificados estão prontos para distribuição aos participantes.

Atenciosamente,
Sistema APMT
```

## 🎯 Próximos Passos

Após configurar o email:
1. Teste com um arquivo pequeno primeiro
2. Verifique se o email chega corretamente
3. Confirme que o anexo ZIP contém todos os certificados
4. Configure o email de destino final (se diferente de leoxs@live.com)
