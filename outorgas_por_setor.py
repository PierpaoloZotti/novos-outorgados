import os
import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter
import tkinter as tk
from tkinter import filedialog, messagebox


def processar():
    caminho_entrada = entry_entrada.get().strip()
    pasta_saida = entry_saida.get().strip()

    if not caminho_entrada:
        messagebox.showerror("Erro", "Selecione o arquivo de entrada.")
        return
    if not pasta_saida:
        messagebox.showerror("Erro", "Selecione a pasta de saída.")
        return

    try:
        # Garante que a pasta existe
        if not os.path.exists(pasta_saida):
            os.makedirs(pasta_saida)

        # Lê o Excel de entrada
        df = pd.read_excel(caminho_entrada)

        # Mesma lógica do seu script
        df = df.rename(columns={"Celular Principal SMS": "Celular"})
        df["Celular"] = df["Celular"].astype(str).str.replace(".0", "")
        df = df.drop(
            columns=[
                "Telefone Fixo",
                "Celular secundário",
                "Operadora",
                "Telefone Contato",
                "Número de Rol",
            ],
            errors="ignore",  # evita erro se alguma coluna não existir
        )

        # Cria subpasta "Setores" dentro da pasta escolhida
        pasta_setores = os.path.join(pasta_saida, "Setores")
        if not os.path.exists(pasta_setores):
            os.makedirs(pasta_setores)

        # Gera um arquivo por rede
        for rede in df["Rede"].unique():
            df_rede = df[df["Rede"] == rede]
            caminho = os.path.join(pasta_setores, f"Setor_{rede}.xlsx")
            df_rede.to_excel(caminho, index=False, engine="openpyxl")

            # Ajuste de largura de colunas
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

        messagebox.showinfo(
            "Concluído",
            f"Arquivos gerados em:\n{pasta_setores}",
        )

    except Exception as e:
        messagebox.showerror("Erro ao processar", str(e))


def escolher_entrada():
    caminho = filedialog.askopenfilename(
        title="Selecione o arquivo Excel de entrada",
        filetypes=[("Arquivos Excel", "*.xlsx *.xls")],
    )
    if caminho:
        entry_entrada.delete(0, tk.END)
        entry_entrada.insert(0, caminho)


def escolher_saida():
    pasta = filedialog.askdirectory(
        title="Selecione a pasta onde será criada a pasta Setores"
    )
    if pasta:
        entry_saida.delete(0, tk.END)
        entry_saida.insert(0, pasta)


# Janela principal
root = tk.Tk()
root.title("Gerador de Setores")

# Campo arquivo de entrada
frame_entrada = tk.Frame(root)
frame_entrada.pack(padx=10, pady=10, fill="x")

tk.Label(frame_entrada, text="Arquivo de entrada (Excel):").pack(anchor="w")
entry_entrada = tk.Entry(frame_entrada)
entry_entrada.pack(side="left", fill="x", expand=True)
btn_entrada = tk.Button(frame_entrada, text="Procurar...", command=escolher_entrada)
btn_entrada.pack(side="left", padx=5)

# Campo pasta de saída
frame_saida = tk.Frame(root)
frame_saida.pack(padx=10, pady=10, fill="x")

tk.Label(frame_saida, text="Pasta base para saída:").pack(anchor="w")
entry_saida = tk.Entry(frame_saida)
entry_saida.pack(side="left", fill="x", expand=True)
btn_saida = tk.Button(frame_saida, text="Procurar...", command=escolher_saida)
btn_saida.pack(side="left", padx=5)

# Botão processar
btn_processar = tk.Button(root, text="Gerar arquivos de setores", command=processar)
btn_processar.pack(padx=10, pady=15)

root.mainloop()