# Função para gerar relatório da aba Agua
import pandas as pd
from datetime import datetime
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4


def gerar_relatorio_agua(arquivo_excel, mes_referencia, bloco, unidade, arquivo_pdf):
    """
    Gera um relatório em PDF do consumo de água para um determinado mês, bloco e unidade.

    Parâmetros:
        arquivo_excel (str): Caminho do arquivo Excel com os dados de consumo de água.
        mes_referencia (str): Mês de referência no formato 'YYYY-MM'.
        bloco (int): Número do bloco a ser filtrado.
        unidade (int): Número da unidade a ser filtrada.
        arquivo_pdf (str): Caminho do arquivo PDF de saída.

    O relatório inclui dados do mês selecionado e histórico dos 6 meses anteriores.
    """
    import pandas as pd
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from reportlab.lib.units import cm
    # Ler a planilha da aba Agua
    df = pd.read_excel(arquivo_excel, sheet_name='Agua')
    df = df.rename(columns={
        'MES': 'referencia',
        'bloco': 'bloco',
        'unidade': 'unidade',
        'leitura_anterior_hist': 'leitura_anterior',
        'leitura_atual_hist': 'leitura_atual',
        'Consumo_hist': 'consumo_m3',
        'Total a pagar_hist': 'valor_pago'
    })
    # Converter bloco e unidade para inteiro para garantir o filtro correto
    bloco = int(bloco)
    unidade = int(unidade)
    # Filtrar o mês, bloco e unidade
    df_mes = df[(df['referencia'] == mes_referencia) & (
        df['bloco'] == bloco) & (df['unidade'] == unidade)]
    if df_mes.empty:
        raise ValueError(
            f"Dados não encontrados para mês {mes_referencia}, bloco {bloco}, unidade {unidade}.")
    leitura_anterior = df_mes.iloc[0]['leitura_anterior']
    leitura_atual = df_mes.iloc[0]['leitura_atual']
    consumo_m3 = df_mes.iloc[0]['consumo_m3']
    valor_total = df_mes.iloc[0]['valor_pago']
    # Converter para float se necessário
    try:
        consumo_m3 = float(consumo_m3)
    except Exception:
        consumo_m3 = 0.0
    try:
        valor_total = float(str(valor_total).replace(
            'R$', '').replace(',', '.'))
    except Exception:
        valor_total = 0.0
    # Histórico dos 6 meses anteriores
    df['data_ref'] = pd.to_datetime(df['referencia'], errors='coerce')
    data_ref = pd.to_datetime(mes_referencia, errors='coerce')
    historico = df[(df['data_ref'] < data_ref) & (
        df['bloco'] == bloco) & (df['unidade'] == unidade)]
    historico = historico.sort_values('data_ref', ascending=False).head(6)

    # Criar PDF com layout igual ao do relatório de gás
    c = canvas.Canvas(arquivo_pdf, pagesize=A4)
    width, height = A4
    y = height - 2*cm
    # Cabeçalho
    c.setFillColorRGB(0.2, 0.4, 0.6)
    c.rect(0, y-0.5*cm, width, 1.5*cm, fill=1, stroke=0)
    c.setFillColorRGB(1, 1, 1)
    c.setFont("Helvetica-Bold", 18)
    c.drawCentredString(width/2, y+0.3*cm, "Residencial Cedros")
    c.setFont("Helvetica", 12)
    c.drawCentredString(width/2, y-0.4*cm,
                        f"Bloco: {bloco}   Unidade: {unidade}")
    c.setFillColorRGB(0, 0, 0)
    y -= 2*cm
    # Dados principais
    # Título do relatório centralizado acima do mês de referência
    c.setFont("Helvetica-Bold", 15)
    c.drawCentredString(width/2, y, "Relatório de Água")
    y -= 0.7*cm
    c.setFont("Helvetica-Bold", 12)
    # Ajustar mês referência para formato 'maio/2025' em português
    meses_pt = ["", "janeiro", "fevereiro", "março", "abril", "maio", "junho",
                "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
    try:
        ano, mes = mes_referencia.split('-')
        mes_nome = meses_pt[int(mes)]
        mes_ref_formatado = f"{mes_nome}/{ano}"
    except Exception:
        mes_ref_formatado = mes_referencia
    c.drawString(2*cm, y, f"MÊS REFERÊNCIA: {mes_ref_formatado}")
    y -= 0.7*cm
    c.setFont("Helvetica", 11)
    c.drawString(2*cm, y, f"Leitura Anterior:")
    c.drawRightString(width-2*cm, y, f"{leitura_anterior}")
    y -= 0.6*cm
    c.drawString(2*cm, y, f"Leitura Atual:")
    c.drawRightString(width-2*cm, y, f"{leitura_atual}")
    y -= 0.6*cm
    c.drawString(2*cm, y, f"Consumo (m³):")
    c.drawRightString(width-2*cm, y, f"{consumo_m3:.2f}")
    y -= 0.6*cm
    c.drawString(2*cm, y, f"Valor Pago:")
    c.drawRightString(width-2*cm, y, f"R$ {valor_total:.2f}")
    y -= 1.2*cm
    # Linha separadora
    c.setStrokeColorRGB(0.2, 0.4, 0.6)
    c.setLineWidth(2)
    c.line(2*cm, y, width-1.5*cm, y)
    y -= 0.8*cm
    # Título do histórico
    c.setFont("Helvetica-Bold", 12)
    c.setFillColorRGB(0.2, 0.4, 0.6)
    c.drawString(2*cm, y, "Histórico dos 6 meses anteriores:")
    c.setFillColorRGB(0, 0, 0)
    y -= 0.7*cm
    # Tabela do histórico
    c.setFont("Helvetica-Bold", 10)
    colunas = [
        "Mês/Ano",
        "leitura ant.",
        "leitura atual",
        "diferença m³",
        "valor pago"
    ]
    # Definir colunas mais estreitas e distribuídas igualmente na largura útil da página
    largura_util = width - 4*cm  # margens de 2cm de cada lado
    n_colunas = len(colunas)
    largura_col = largura_util / n_colunas
    col_x = [2*cm + i*largura_col for i in range(n_colunas+1)]
    for i, col in enumerate(colunas):
        c.drawCentredString(col_x[i] + (largura_col/2), y, col)
    y -= 0.4*cm
    c.setLineWidth(1)
    c.line(2*cm, y+0.2*cm, width-2*cm, y+0.2*cm)
    y -= 0.1*cm
    c.setFont("Helvetica", 10)
    meses_pt_hist = ["", "jan", "fev", "mar", "abr", "mai",
                     "jun", "jul", "ago", "set", "out", "nov", "dez"]
    for _, row in historico.iterrows():
        # Ajustar data para mês/ano em português
        if isinstance(row['data_ref'], pd.Timestamp):
            mes_num = row['data_ref'].month
            ano_num = row['data_ref'].year
        else:
            ano_str, mes_str = str(row['referencia'])[:7].split('-')
            mes_num = int(mes_str)
            ano_num = int(ano_str)
        mes_nome = meses_pt_hist[mes_num].capitalize()
        ref_str = f"{mes_nome}/{ano_num}"
        valor_pago_fmt = f"R$ {row['valor_pago']:.2f}"
        consumo_fmt = f"{row['consumo_m3']:.2f}" if row['consumo_m3'] else "0.00"
        dados = [
            ref_str,
            row['leitura_anterior'],
            row['leitura_atual'],
            consumo_fmt,
            valor_pago_fmt
        ]
        for i, dado in enumerate(dados):
            x_centro = col_x[i] + (largura_col/2)
            c.drawCentredString(x_centro, y, str(dado))
        y -= 0.35*cm
        if y < 2*cm:
            c.showPage()
            y = height - 2*cm
    c.save()


# Função para gerar o relatório em PDF


def gerar_relatorio_pdf(arquivo_excel, mes_referencia, bloco, unidade, arquivo_pdf):
    """
    Gera um relatório em PDF do consumo de gás para um determinado mês, bloco e unidade.

    Parâmetros:
        arquivo_excel (str): Caminho do arquivo Excel com os dados de consumo de gás.
        mes_referencia (str): Mês de referência no formato 'YYYY-MM'.
        bloco (int): Número do bloco a ser filtrado.
        unidade (int): Número da unidade a ser filtrada.
        arquivo_pdf (str): Caminho do arquivo PDF de saída.

    O relatório inclui dados do mês selecionado e histórico dos 6 meses anteriores.
    """
    # Ler a planilha
    df = pd.read_excel(arquivo_excel, sheet_name='Gas')
    # Converter bloco e unidade para inteiro para garantir o filtro correto
    bloco = int(bloco)
    unidade = int(unidade)
    # Filtrar o mês principal, bloco e unidade
    df_mes = df[(df['Mes'] == mes_referencia) & (
        df['Bloco'] == bloco) & (df['Unidade'] == unidade)]
    if df_mes.empty:
        raise ValueError(
            f"Dados não encontrados para mês {mes_referencia}, bloco {bloco}, unidade {unidade}.")

    leitura_anterior = df_mes.iloc[0]['leitura_anterior_hist']
    leitura_atual = df_mes.iloc[0]['leitura_atual_hist']
    diferenca = df_mes.iloc[0]['dif_m³_hist']
    kg = df_mes.iloc[0]['kg_hist']
    valor_gas = df_mes.iloc[0]['valor_gas_hist']
    valor_pago = df_mes.iloc[0]['valor_pago_hist']

    # Histórico dos 6 meses anteriores
    df['data_ref'] = pd.to_datetime(df['Mes'], errors='coerce')
    data_ref = pd.to_datetime(mes_referencia, errors='coerce')
    historico = df[(df['data_ref'] < data_ref) & (
        df['Bloco'] == bloco) & (df['Unidade'] == unidade)]
    historico = historico.sort_values('data_ref', ascending=False).head(6)

    # Criar PDF com formatação aprimorada
    c = canvas.Canvas(arquivo_pdf, pagesize=A4)
    width, height = A4
    y = height - 2*cm
    # Cabeçalho
    c.setFillColorRGB(0.2, 0.4, 0.6)
    c.rect(0, y-0.5*cm, width, 1.5*cm, fill=1, stroke=0)
    c.setFillColorRGB(1, 1, 1)
    c.setFont("Helvetica-Bold", 18)
    c.drawCentredString(width/2, y+0.3*cm, "Residencial Cedros")
    c.setFont("Helvetica", 12)
    c.drawCentredString(width/2, y-0.4*cm,
                        f"Bloco: {bloco}   Unidade: {unidade}")
    c.setFillColorRGB(0, 0, 0)
    y -= 2*cm
    # Dados principais (usando os campos corretos do Excel)
    # Título do relatório centralizado acima do mês de referência
    c.setFont("Helvetica-Bold", 15)
    c.drawCentredString(width/2, y, "Relatório de Gás")
    y -= 0.7*cm
    c.setFont("Helvetica-Bold", 12)
    # Ajustar mês referência para formato 'maio/2025' em português
    meses_pt = ["", "janeiro", "fevereiro", "março", "abril", "maio", "junho",
                "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
    try:
        ano, mes = mes_referencia.split('-')
        mes_nome = meses_pt[int(mes)]
        mes_ref_formatado = f"{mes_nome}/{ano}"
    except Exception:
        mes_ref_formatado = mes_referencia
    c.drawString(2*cm, y, f"MÊS REFERÊNCIA: {mes_ref_formatado}")
    y -= 0.7*cm
    c.setFont("Helvetica", 11)
    c.drawString(2*cm, y, f"Leitura Anterior:")
    c.drawRightString(width-2*cm, y, f"{leitura_anterior}")
    y -= 0.6*cm
    c.drawString(2*cm, y, f"Leitura Atual:")
    c.drawRightString(width-2*cm, y, f"{leitura_atual}")
    y -= 0.6*cm
    c.drawString(2*cm, y, f"Diferença m³:")
    c.drawRightString(width-2*cm, y, f"{diferenca}")
    y -= 0.6*cm
    c.drawString(2*cm, y, f"Convertido para kg: (1 m³ = 2.3 kg)")
    c.drawRightString(width-2*cm, y, f"{kg:.2f}")
    y -= 0.6*cm
    c.drawString(2*cm, y, f"Valor do Kg do Gás:")
    c.drawRightString(
        width-2*cm, y, f"R$ {valor_gas:.4f}" if valor_gas else "R$ 0,0000")
    y -= 0.6*cm
    c.drawString(2*cm, y, f"Valor Pago:")
    c.drawRightString(
        width-2*cm, y, f"R$ {valor_pago:.2f}" if valor_pago else "R$ 0,00")
    y -= 1.2*cm
    # Linha separadora
    c.setStrokeColorRGB(0.2, 0.4, 0.6)
    c.setLineWidth(2)
    c.line(2*cm, y, width-1.5*cm, y)  # Ajuste para ir até o final do texto
    y -= 0.8*cm
    # Título do histórico
    c.setFont("Helvetica-Bold", 12)
    c.setFillColorRGB(0.2, 0.4, 0.6)
    c.drawString(2*cm, y, "Histórico dos 6 meses anteriores:")
    c.setFillColorRGB(0, 0, 0)
    y -= 0.7*cm
    # Tabela do histórico
    c.setFont("Helvetica-Bold", 10)
    colunas = [
        "Mês/Ano",
        "leitura ant.",
        "leitura atual",
        "diferença m³",
        "kg",
        "valor do kg",
        "valor pago"
    ]
    # Definir colunas mais estreitas e distribuídas igualmente na largura útil da página
    largura_util = width - 4*cm  # margens de 2cm de cada lado
    n_colunas = len(colunas)
    largura_col = largura_util / n_colunas
    col_x = [2*cm + i*largura_col for i in range(n_colunas+1)]
    for i, col in enumerate(colunas):
        c.drawCentredString(
            col_x[i] + (largura_col/2), y, col)
    y -= 0.4*cm
    c.setLineWidth(1)
    c.line(2*cm, y+0.2*cm, width-2*cm, y+0.2*cm)
    y -= 0.1*cm  # Espaço extra menor antes da primeira linha do histórico
    c.setFont("Helvetica", 10)
    meses_pt = ["", "jan", "fev", "mar", "abr", "mai",
                "jun", "jul", "ago", "set", "out", "nov", "dez"]
    for _, row in historico.iterrows():
        # Ajustar data para mês/ano em português
        if isinstance(row['Mes'], pd.Timestamp):
            mes_num = row['Mes'].month
            ano_num = row['Mes'].year
        else:
            ano_str, mes_str = str(row['Mes'])[:7].split('-')
            mes_num = int(mes_str)
            ano_num = int(ano_str)
        mes_nome = meses_pt[mes_num].capitalize()
        ref_str = f"{mes_nome}/{ano_num}"
        # Formatar valores
        valor_gas_fmt = f"R$ {row['valor_gas_hist']:.4f}" if row['valor_gas_hist'] else "R$ 0,0000"
        valor_pago_fmt = f"R$ {row['valor_pago_hist']:.2f}" if row['valor_pago_hist'] else "R$ 0,00"
        kg_fmt = f"{row['kg_hist']:.2f}" if row['kg_hist'] else "0.00"
        dif_fmt = f"{row['dif_m³_hist']:.2f}" if row['dif_m³_hist'] else "0.00"
        dados = [
            ref_str,
            row['leitura_anterior_hist'],
            row['leitura_atual_hist'],
            dif_fmt,
            kg_fmt,
            valor_gas_fmt,
            valor_pago_fmt
        ]
        for i, dado in enumerate(dados):
            # Centralizar cada célula na coluna
            x_centro = col_x[i] + ((col_x[i+1] if i+1 <
                                   len(col_x) else width-2*cm) - col_x[i])/2
            c.drawCentredString(x_centro, y, str(dado))
        y -= 0.35*cm
        if y < 2*cm:
            c.showPage()
            y = height - 2*cm
    c.save()


# Exemplo de uso:
# gerar_relatorio_pdf(
#     arquivo_excel='HistoricoConsumo.xlsx',
#     mes_referencia='2025-06',
#     bloco=1,
#     unidade=101,
#     arquivo_pdf='Relatorio_Residencial_Cedros.pdf'
# )
