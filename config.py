# Configurações de Email
EMAIL_CONFIG = {
    'smtp_server': 'smtp.gmail.com',  # Gmail
    'smtp_port': 587,
    'sender_email': 'leoxs1683@gmail.com',  # Configure seu email
    'sender_password': 'qafk ueqy sjct fodu',  # Configure sua senha
    'recipient_email': 'leoxs@live.com'  # Email de teste
}

# Configurações do Sistema
SYSTEM_CONFIG = {
    'upload_folder': 'uploads',
    'output_folder': 'output',
    'allowed_extensions': {'xlsx', 'xls'},
    'max_file_size': 10 * 1024 * 1024,  # 10MB
    'debug_mode': True
}
