"""
Interface gráfica para geração de relatórios de gás e água em PDF.

Este script utiliza Tkinter para permitir ao usuário selecionar um arquivo Excel, mês, ano, bloco e unidade, e gerar relatórios em PDF para o Residencial Cedros.

Como usar:
    1. Execute o script.
    2. Selecione o arquivo de histórico (Excel).
    3. Escolha mês, ano, bloco e unidade.
    4. Clique em "Gerar Relatórios" para criar os PDFs de gás e água.
"""
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import pandas as pd
from gerar_relatorio import gerar_relatorio_pdf, gerar_relatorio_agua


def gerar_relatorios():
    mes = entry_mes.get()
    ano = combo_ano.get()
    bloco = combo_bloco.get()
    unidade = combo_unidade.get()
    arquivo = entry_arquivo.get()
    if not (mes and ano and bloco and unidade and arquivo):
        messagebox.showerror("Erro", "Preencha todos os campos!")
        return
    mes_referencia = f"{ano}-{mes.zfill(2)}"
    try:
        import os
        prefixo_pdf = "Relatorio_Residencial_Cedros"
        pasta_destino = os.path.dirname(arquivo) or os.getcwd()
        arquivo_pdf_gas = os.path.join(pasta_destino, f"{prefixo_pdf}_Gas.pdf")
        arquivo_pdf_agua = os.path.join(
            pasta_destino, f"{prefixo_pdf}_Agua.pdf")
        print(f"PDF Gás será salvo em: {arquivo_pdf_gas}")
        print(f"PDF Água será salvo em: {arquivo_pdf_agua}")
        # Garante que o diretório existe
        os.makedirs(pasta_destino, exist_ok=True)
        gerar_relatorio_pdf(arquivo, mes_referencia,
                            bloco, unidade, arquivo_pdf_gas)
        print(f"Relatório de Gás gerado com sucesso: {arquivo_pdf_gas}")
        gerar_relatorio_agua(arquivo, mes_referencia,
                             bloco, unidade, arquivo_pdf_agua)
        print(f"Relatório de Água gerado com sucesso: {arquivo_pdf_agua}")

        messagebox.showinfo(
            "Sucesso", f"Relatórios gerados para {mes_referencia}, bloco {bloco}, unidade {unidade}!")
    except Exception as e:
        messagebox.showerror("Erro", str(e))


def atualizar_unidades(event=None):
    bloco = combo_bloco.get()
    arquivo = entry_arquivo.get()
    if not bloco or not arquivo:
        combo_unidade['values'] = []
        return
    try:
        df = pd.read_excel(arquivo, sheet_name='Gas')
        unidades = sorted(df[df['Bloco'] == int(bloco)]['Unidade'].unique())
        combo_unidade['values'] = unidades
        if unidades:
            combo_unidade.current(0)
    except Exception:
        combo_unidade['values'] = [101, 102, 103, 104, 201, 202, 203, 204, 301, 302,
                                   303, 304, 401, 402, 403, 404]  # Valores padrão se não conseguir ler o arquivo


root = tk.Tk()
root.title("Gerar Relatórios Cedros")
root.geometry("400x300")

frame = ttk.Frame(root, padding=20)
frame.pack(fill=tk.BOTH, expand=True)

# Arquivo
label_arquivo = ttk.Label(frame, text="Arquivo Histórico:")
label_arquivo.grid(row=0, column=0, sticky=tk.W)
entry_arquivo = ttk.Entry(frame, width=28)
entry_arquivo.grid(row=0, column=1, sticky=tk.W)


def selecionar_arquivo():
    file_path = filedialog.askopenfilename(
        filetypes=[("Excel Files", "*.xlsx")])
    if file_path:
        entry_arquivo.delete(0, tk.END)
        entry_arquivo.insert(0, file_path)
        atualizar_blocos()
        atualizar_unidades()


btn_arquivo = ttk.Button(frame, text="Selecionar", command=selecionar_arquivo)
btn_arquivo.grid(row=0, column=2, padx=5)
# Mês
label_mes = ttk.Label(frame, text="Mês (01-12):")
label_mes.grid(row=1, column=0, sticky=tk.W)
entry_mes = ttk.Entry(frame, width=5)
entry_mes.grid(row=1, column=1, sticky=tk.W)

# Ano
label_ano = ttk.Label(frame, text="Ano:")
label_ano.grid(row=2, column=0, sticky=tk.W)
ano_atual = datetime.now().year
anos = [str(ano_atual-1), str(ano_atual)]
combo_ano = ttk.Combobox(frame, values=anos, width=8, state="readonly")
combo_ano.grid(row=2, column=1, sticky=tk.W)
combo_ano.current(1)

# Bloco
label_bloco = ttk.Label(frame, text="Bloco:")
label_bloco.grid(row=3, column=0, sticky=tk.W)
combo_bloco = ttk.Combobox(frame, width=8, state="readonly")


def atualizar_blocos():
    arquivo = entry_arquivo.get()
    if not arquivo:
        combo_bloco['values'] = []
        return
    try:
        df = pd.read_excel(arquivo, sheet_name='Gas')
        blocos = sorted(df['Bloco'].unique())
        combo_bloco['values'] = blocos
        if blocos:
            combo_bloco.current(0)
    except Exception:
        combo_bloco['values'] = [1, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22,
                                 # Valores padrão se não conseguir ler o arquivo
                                 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34]


combo_bloco.grid(row=3, column=1, sticky=tk.W)
combo_bloco.bind('<<ComboboxSelected>>', atualizar_unidades)

# Unidade
label_unidade = ttk.Label(frame, text="Unidade:")
label_unidade.grid(row=4, column=0, sticky=tk.W)
combo_unidade = ttk.Combobox(frame, width=8, state="readonly")
combo_unidade.grid(row=4, column=1, sticky=tk.W)

# Botão
btn_gerar = ttk.Button(frame, text="Gerar Relatórios",
                       command=gerar_relatorios)
btn_gerar.grid(row=6, column=0, columnspan=3, pady=20)

# Inicializar blocos e unidades
atualizar_blocos()
atualizar_unidades()

root.mainloop()
