import pandas as pd
from datetime import datetime

url = "https://docs.google.com/spreadsheets/d/1hvyhCLIjVxI-GU_wR5ehDUxpsnHISFLEnHT6T89epw4/export?format=csv"

df = pd.read_csv(url, skiprows=15, header=None)

df.columns = ["Data", "Tipo", "Investimento", "Valor", "Valor Ajustado", "Mês"]

df = df[df["Data"] != "Data"]
df = df.dropna(subset=["Data"])
df = df.reset_index(drop=True)

df["Valor"] = df["Valor"].astype(str)
df["Valor"] = df["Valor"].str.replace(".", "", regex=False)
df["Valor"] = df["Valor"].str.replace(",", ".", regex=False)
df["Valor"] = df["Valor"].astype(float)

entradas = df[df["Tipo"] == "Entrada"]["Valor"].sum()
saidas = df[df["Tipo"] == "Saída"]["Valor"].sum()
saldo = entradas - saidas

resumo_por_investimento = df.groupby("Investimento")["Valor"].sum()

agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

print("====================================")
print("RPA DE INVESTIMENTOS - G TECH")
print("Executado em:", agora)
print("====================================")
print(f"Entradas: R$ {entradas:.2f}")
print(f"Saídas: R$ {saidas:.2f}")
print(f"Saldo: R$ {saldo:.2f}")
print("\nResumo por investimento:")
print(resumo_por_investimento)
print("====================================")

df.to_excel("relatorio_final.xlsx", index=False)

print("Relatório gerado com sucesso!")