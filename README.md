# Gerenciador de Certificados PFX

Este projeto automatiza a verificação e notificação de certificados digitais (PFX) usando Python.

## Funcionalidades

1. **Verifica certificados PFX**
   - Lê todos os certificados de uma pasta configurada.
   - Extrai Nome, CNPJ/CPF e data de validade.
   - Gera um Excel (`certificados.xlsx`) com os certificados válidos.
   - Gera log de erros para:
     - Arquivos não listados no JSON de senhas.
     - Senhas `NULL`.
     - Senhas incorretas ou problemas ao abrir o PFX.

2. **Envia e-mail via Outlook**
   - Envia relatório com:
     - Certificados vencidos (apenas nome do arquivo)
     - Certificados próximos a vencer (nome da empresa, CNPJ/CPF e data de validade)
   - Utiliza o Outlook instalado no Windows.

## Configuração

1. Crie um arquivo `config.json` com suas configurações:

```json
{
  "EMAIL_DESTINO": "meu_email@exemplo.com",
  "PASTA_CERTS": "",
  "ARQUIVO_EXCEL": "certificados.xlsx"
}

    Preencha o senhas.json com os arquivos e suas senhas:

{
  "certificado1.pfx": "senha1",
  "certificado2.pfx": null
}

    Use null para certificados que ainda não têm senha informada.

Instalação

python -m venv venv
# Ativar venv:
# Windows PowerShell
.\venv\Scripts\Activate.ps1
# ou Windows CMD
.\venv\Scripts\activate

pip install -r requirements.txt

Execução

    Gerar Excel e log de certificados:

python verifica_certificados.py

    Enviar e-mail via Outlook:

python enviar_certificados.py

Observações

    Certifique-se de que o Outlook esteja instalado e configurado no Windows.

    Todos os arquivos sensíveis (senhas.json, config.json, certificados, logs, Excel) estão no .gitignore.

    Logs e Excel são gerados na mesma pasta do projeto.