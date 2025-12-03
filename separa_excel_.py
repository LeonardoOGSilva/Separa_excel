import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.styles import Alignment, numbers


excel = r'C:\Users\leonardo.silva\Downloads\PosicaoCotistaComeCotas (2).xlsx'
sheet = 'Sheet'

df = pd.read_excel(excel, sheet_name=sheet)
names = ["BTG PACTUAL SERVICOS FINANCEIROS SA DTVM",
"BNY MELLON SERVICOS FINANCEIROS DTVM AS",
"DAYCOVAL",
"BTG PACTUAL SERVICOS FINANCEIROS SA DTVM",
"INTRAG",
"NOVA FUTURA CTVM",
"BEM DTVM",
"SAFRA WEALTH DISTRIBUIDORA DE TITULOS",
"BB ASSET MANAGEMENT",
"BANCO B3 S.A.",
"BNY MELLON SERVICOS FINANCEIROS DTVM SA",
"S3 CACEIS BRASIL DTVM S A",
"SAFRA SERVICOS DE ADM FIDUCIARIA",
"az quest de",
"SINGULARE CORRETORA DE TITULOS E VALORES",
"VORTX DTVM LTDA"]

pasta = "ADMs"
os.makedirs(pasta, exist_ok=True)

for name in names:
    df_filtrado = df[df["ADM"] == name]

    if df_filtrado.empty:
        print(f"Nenhum registro encontrado.")
        continue

    arquivo_nome = name.replace("","_").replace("/","-") + ".xlsx"
    saida = os.path.join(pasta, arquivo_nome)

    df_filtrado.to_excel(saida, index=False)
    print(f"Arquivo criado: {saida}")