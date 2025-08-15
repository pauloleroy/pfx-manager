import os
import pandas as pd
from datetime import datetime, timedelta
import win32com.client as win32
import json

# --- BASE DIR ---
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# BASE_DIR aponta para a raiz do projeto

# --- CARREGA CONFIGURAÇÃO ---
config_path = os.path.join(BASE_DIR, "config.json")
with open(config_path, "r", encoding="utf-8") as f:
    config = json.load(f)

EMAIL_DESTINO = config["EMAIL_DESTINO"]
ARQUIVO_EXCEL = os.path.join(BASE_DIR, "certificados.xlsx")
DIAS_ANTES = 30  # próximos 30 dias

# --- CARREGA EXCEL ---
if not os.path.exists(ARQUIVO_EXCEL):
    print(f"Arquivo '{ARQUIVO_EXCEL}' não encontrado. Execute primeiro o script de certificados.")
    exit()

df = pd.read_excel(ARQUIVO_EXCEL)

# --- Datas ---
hoje = datetime.now()
data_limite = hoje + timedelta(days=DIAS_ANTES)

# --- Filtra vencidos e próximos a vencer ---
df['Validade'] = pd.to_datetime(df['Validade'])
vencidos = df[df['Validade'] < hoje]
proximos_vencer = df[(df['Validade'] >= hoje) & (df['Validade'] <= data_limite)]

# --- Monta corpo do e-mail ---
corpo = "<h2>Relatório de Certificados</h2>"

if not vencidos.empty:
    corpo += "<h3>Certificados Vencidos</h3><ul>"
    for arquivo in vencidos['Arquivo']:
        corpo += f"<li>{arquivo}</li>"
    corpo += "</ul>"
else:
    corpo += "<p>Não há certificados vencidos.</p>"

if not proximos_vencer.empty:
    corpo += "<h3>Certificados Próximos a Vencer (30 dias)</h3><ul>"
    for idx, row in proximos_vencer.iterrows():
        corpo += f"<li>{row['Nome']} | {row['CNPJ/CPF']} | Validade: {row['Validade'].strftime('%d/%m/%Y')}</li>"
    corpo += "</ul>"
else:
    corpo += "<p>Não há certificados próximos a vencer nos próximos 30 dias.</p>"

# --- Envia e-mail via Outlook ---
outlook = win32.Dispatch('outlook.application')
mail = outlook.CreateItem(0)  # 0 = olMailItem
mail.To = EMAIL_DESTINO
mail.Subject = f"Relatório de Certificados - {hoje.strftime('%d/%m/%Y')}"
mail.HTMLBody = corpo
mail.Send()

print("E-mail enviado com sucesso!")
