import os
import smtplib
from datetime import datetime
from email.message import EmailMessage

import pandas as pd


# =========================
# CONFIGURAÇÕES
# =========================

URL_GOOGLE_SHEETS = "https://docs.google.com/spreadsheets/d/1hvyhCLIjVxI-GU_wR5ehDUxpsnHISFLEnHT6T89epw4/export?format=csv"
NOME_RELATORIO = "relatorio_final.xlsx"


# =========================
# FUNÇÃO PARA FORMATAR MOEDA
# =========================

def formatar_moeda(valor):
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# =========================
# 1. LEITURA DOS DADOS
# =========================

df = pd.read_csv(URL_GOOGLE_SHEETS, skiprows=15, header=None)

df.columns = ["Data", "Tipo", "Investimento", "Valor", "Valor Ajustado", "Mês"]

df = df[df["Data"] != "Data"]
df = df.dropna(subset=["Data"])
df = df.reset_index(drop=True)


# =========================
# 2. TRATAMENTO DOS DADOS
# =========================

df["Valor"] = df["Valor"].astype(str)
df["Valor"] = df["Valor"].str.replace(".", "", regex=False)
df["Valor"] = df["Valor"].str.replace(",", ".", regex=False)
df["Valor"] = df["Valor"].astype(float)


# =========================
# 3. CÁLCULOS ANALÍTICOS
# =========================

entradas = df[df["Tipo"] == "Entrada"]["Valor"].sum()
saidas = df[df["Tipo"] == "Saída"]["Valor"].sum()
saldo = entradas - saidas

total_operacoes = len(df)
ticket_medio = df["Valor"].mean()

resumo_investimento = df.groupby("Investimento")["Valor"].sum().reset_index()

resumo_geral = pd.DataFrame({
    "Indicador": [
        "Total Entradas",
        "Total Saídas",
        "Saldo Final",
        "Total de Operações",
        "Ticket Médio"
    ],
    "Valor": [
        entradas,
        saidas,
        saldo,
        total_operacoes,
        ticket_medio
    ]
})


# =========================
# 4. EXPORTAÇÃO DO RELATÓRIO
# =========================

with pd.ExcelWriter(NOME_RELATORIO) as writer:
    df.to_excel(writer, sheet_name="Dados", index=False)
    resumo_geral.to_excel(writer, sheet_name="Resumo Geral", index=False)
    resumo_investimento.to_excel(writer, sheet_name="Por Investimento", index=False)


# =========================
# 5. PRINT NO TERMINAL
# =========================

agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

print("\n====================================")
print("RPA DE INVESTIMENTOS - G TECH")
print("Executado em:", agora)
print("====================================")

print("\nRESUMO EXECUTIVO:")
print("Entradas:", formatar_moeda(entradas))
print("Saídas:", formatar_moeda(saidas))
print("Saldo Final:", formatar_moeda(saldo))
print("Total de Operações:", total_operacoes)
print("Ticket Médio:", formatar_moeda(ticket_medio))

print("\nPOR INVESTIMENTO:")
print(resumo_investimento)

print("\nRelatório completo gerado com sucesso!")


# =========================
# 6. ENVIO DE EMAIL
# =========================

email_remetente = os.getenv("EMAIL_REMETENTE")
email_senha = os.getenv("EMAIL_SENHA_APP")
email_destino = os.getenv("EMAIL_DESTINO")

if email_remetente and email_senha and email_destino:
    msg = EmailMessage()

    msg["Subject"] = "Relatório Automático de Investimentos - RPA Python"
    msg["From"] = email_remetente
    msg["To"] = email_destino

    corpo_email = f"""
Olá,

Segue em anexo o relatório automático de investimentos gerado pelo RPA em Python.

Resumo executivo:

Entradas: {formatar_moeda(entradas)}
Saídas: {formatar_moeda(saidas)}
Saldo Final: {formatar_moeda(saldo)}
Total de Operações: {total_operacoes}
Ticket Médio: {formatar_moeda(ticket_medio)}

Este relatório foi gerado automaticamente a partir de dados conectados ao Google Sheets.

Atenciosamente,
RPA G Tech
"""

    msg.set_content(corpo_email)

    with open(NOME_RELATORIO, "rb") as arquivo:
        msg.add_attachment(
            arquivo.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=NOME_RELATORIO
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(email_remetente, email_senha)
        smtp.send_message(msg)

    print("Email enviado com sucesso!")
else:
    print("Email não enviado: variáveis de ambiente não configuradas.")