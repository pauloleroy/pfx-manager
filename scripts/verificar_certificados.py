import os
import json
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.x509.oid import NameOID
import pandas as pd
from datetime import datetime

# --- BASE DIR ---
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# BASE_DIR aponta para a raiz do projeto (uma pasta acima de scripts/)

# --- CARREGA CONFIGURAÇÃO ---
config_path = os.path.join(BASE_DIR, "config.json")
with open(config_path, "r", encoding="utf-8") as f:
    config = json.load(f)

PASTA_CERTS = config["PASTA_CERTS"]
ARQUIVO_EXCEL = os.path.join(BASE_DIR, "certificados.xlsx")
ARQUIVO_JSON = os.path.join(BASE_DIR, "senhas.json")

# --- PASTA DE LOGS ---
LOG_DIR = os.path.join(BASE_DIR, "logs")
os.makedirs(LOG_DIR, exist_ok=True)
ARQUIVO_LOG = os.path.join(LOG_DIR, f"log_erros_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")


# --- CARREGA JSON DE SENHAS ---
if os.path.exists(ARQUIVO_JSON):
    with open(ARQUIVO_JSON, "r", encoding="utf-8") as f:
        senhas = json.load(f)
else:
    senhas = {}
    print(f"Atenção: {ARQUIVO_JSON} não encontrado. Nenhum certificado será processado.")

# --- LISTAS PARA DADOS E ERROS ---
dados = []
erros = []

# --- FUNÇÃO DE EXTRAÇÃO ---
def extrair_info(cert):
    """
    Extrai Nome e CNPJ/CPF do Common Name do certificado.
    Formato esperado: 'NomeDaEmpresa:CNPJouCPF'
    """
    subject = cert.subject
    nome = ""
    cnpj_cpf = ""
    
    for attr in subject:
        if attr.oid == NameOID.COMMON_NAME:
            common_name = attr.value
            if ":" in common_name:
                nome, cnpj_cpf = common_name.split(":", 1)
            else:
                nome = common_name
                cnpj_cpf = ""
            break
    return nome, cnpj_cpf

# --- VARRE CERTIFICADOS ---
for arquivo in os.listdir(PASTA_CERTS):
    if not arquivo.lower().endswith(".pfx"):
        continue

    caminho = os.path.join(PASTA_CERTS, arquivo)

    if arquivo not in senhas:
        erros.append(f"{arquivo}: não encontrado no JSON, senha não informada")
        continue

    senha = senhas.get(arquivo)
    if senha is None:
        erros.append(f"{arquivo}: senha não informada (NULL)")
        continue

    try:
        with open(caminho, "rb") as f:
            pfx_data = f.read()

        senha_bytes = senha.encode() if senha != "" else None

        try:
            private_key, cert, add_certs = pkcs12.load_key_and_certificates(pfx_data, senha_bytes)
        except Exception as e:
            erros.append(f"{arquivo}: senha incorreta ou erro ao abrir PFX ({e})")
            continue

        if cert:
            nome, cnpj_cpf = extrair_info(cert)
            validade = cert.not_valid_after

            dados.append({
                "Nome": nome,
                "CNPJ/CPF": cnpj_cpf,
                "Validade": validade,
                "Arquivo": arquivo
            })
        else:
            erros.append(f"{arquivo}: certificado não encontrado dentro do PFX")

    except Exception as e:
        erros.append(f"{arquivo}: erro ao abrir arquivo ({e})")

# --- GERA EXCEL ---
if dados:
    df = pd.DataFrame(dados)
    df.to_excel(ARQUIVO_EXCEL, index=False)
    print(f"Planilha '{ARQUIVO_EXCEL}' gerada com sucesso!")
else:
    print("Nenhum certificado válido encontrado para gerar planilha.")

# --- SALVA LOG DE ERROS EM TXT ---
if erros:
    with open(ARQUIVO_LOG, "w", encoding="utf-8") as f:
        for linha in erros:
            f.write(linha + "\n")
    print(f"Log de erros salvo em '{ARQUIVO_LOG}'")

