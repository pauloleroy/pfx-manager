# Gerenciador de Certificados PFX

Este projeto automatiza a verificação e notificação de certificados digitais (PFX) usando Python.

## Funcionalidades

### Verifica certificados PFX
- Lê todos os certificados de uma pasta configurada (`PASTA_CERTS` no `config.json`).  
- Extrai **Nome**, **CNPJ/CPF** e **data de validade**.  
- Gera um **Excel (`certificados.xlsx`)** com os certificados válidos.  
- Gera logs na pasta `logs/` para:  
  - Arquivos não listados no JSON de senhas (`senhas.json`).  
  - Senhas `NULL`.  
  - Senhas incorretas ou problemas ao abrir o PFX.

### Envia e-mail via Outlook
- Envia relatório com:  
  - Certificados vencidos (apenas o nome do arquivo).  
  - Certificados próximos a vencer (nome da empresa, CNPJ/CPF e data de validade).  
- Utiliza o Outlook instalado no Windows.

---

## Configuração

### `config.json`
Crie um arquivo `config.json` na raiz do projeto com suas configurações:

```json
{
  "EMAIL_DESTINO": "meu_email@exemplo.com",
  "PASTA_CERTS": "C:\\caminho\\para\\certificados"
}

senhas.json

Preencha com os arquivos PFX e suas senhas:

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
1. Gerar Excel e log de certificados:

python scripts/verificar_certificados.py

2. Enviar e-mail via Outlook:

python scripts/enviar_certificados.py

Observações

    Certifique-se de que o Outlook esteja instalado e configurado no Windows.

    Todos os arquivos sensíveis (senhas.json, config.json, certificados .pfx, logs, Excel) estão no .gitignore.

    Logs e Excel são gerados na raiz do projeto e na pasta logs/.

    Os scripts principais estão dentro da pasta scripts/.