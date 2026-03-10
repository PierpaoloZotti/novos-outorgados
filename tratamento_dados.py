import pandas as pd
import os
import openpyxl
from openpyxl.utils import get_column_letter

# ler o arquivo excel "novos_outorgados.xlsx"
df = pd.read_excel("novos_outorgados.xlsx")

df= df.rename(columns={"Celular Principal SMS": "Celular"})

# Formatar coluna Celular como texto sem que apareça o .0
df["Celular"] = df["Celular"].astype(str).str.replace(".0", "")

# Eliminar colunas que não são necessárias
df = df.drop(columns=["Telefone Fixo","Celular secundário","Operadora","Telefone Contato","Número de Rol"])

# Ragrupar os dados por rede e criar um file excel para cada rede. O file deve ter esse nome: Setor_[rede].xlsx e devem ser salvo numa pasta chamada "Setores"
# Criar a pasta Setores se não existir

if not os.path.exists("Setores"):
    os.makedirs("Setores")

for rede in df["Rede"].unique():
    df_rede = df[df["Rede"] == rede]
    # Formatar como tabela excel os dados de cada setor garantindo que a largura das colunas contenha o conteúdo da coluna
    caminho = f"Setores/Setor_{rede}.xlsx"
    df_rede.to_excel(caminho, index=False, engine="openpyxl")

    # Ajustar automaticamente a largura das colunas de acordo com o conteúdo
    wb = openpyxl.load_workbook(caminho)
    ws = wb.active

    for col_idx, col_cells in enumerate(ws.columns, start=1):
        max_length = 0
        for cell in col_cells:
            value = cell.value
            if value is not None:
                value_len = len(str(value))
                if value_len > max_length:
                    max_length = value_len
        ws.column_dimensions[get_column_letter(col_idx)].width = max_length + 2

    wb.save(caminho)