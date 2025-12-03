import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.styles import Alignment, numbers

# Caminho do arquivo Excel (substituído por placeholder)
excel = r'C:\Caminho\Para\Seu\Arquivo.xlsx'
sheet = 'Sheet1'

# Leitura do Excel
df = pd.read_excel(excel, sheet_name=sheet)

# Lista de nomes filtrados (substituídos por placeholders)
names = [
    "InstituicaoFinanceira1",
    "InstituicaoFinanceira2",
    "InstituicaoFinanceira3",
    "InstituicaoFinanceira4",
    "InstituicaoFinanceira5",
    "InstituicaoFinanceira6",
    "InstituicaoFinanceira7",
    "InstituicaoFinanceira8",
    "InstituicaoFinanceira9",
    "InstituicaoFinanceira10",
    "InstituicaoFinanceira11",
    "InstituicaoFinanceira12",
    "InstituicaoFinanceira13",
    "InstituicaoFinanceira14",
    "InstituicaoFinanceira15",
    "InstituicaoFinanceira16"
]

# Pasta de saída
pasta = "Filtrados"
os.makedirs(pasta, exist_ok=True)

# Filtragem e exportação
for name in names:
    df_filtrado = df[df["ADM"] == name]

    if df_filtrado.empty:
        print(f"Nenhum registro encontrado para: {name}")
        continue

    # Nome do arquivo sanitizado
    arquivo_nome = name.replace(" ", "_").replace("/", "-") + ".xlsx"
    saida = os.path.join(pasta, arquivo_nome)

    df_filtrado.to_excel(saida, index=False)
    print(f"Arquivo criado: {saida}")
