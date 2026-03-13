"""
Script para geração de relatório de gás em PDF a partir de um arquivo Excel.

Uso:
    python gerar_relatorio_script.py <arquivo_excel> <mes_referencia> <bloco> <unidade> <arquivo_pdf>

Exemplo:
    python gerar_relatorio_script.py HistoricoConsumo.xlsx 2025-06 1 101 Relatorio_Residencial_Cedros.pdf

Argumentos:
    arquivo_excel: Caminho do arquivo Excel com os dados de gás
    mes_referencia: Mês de referência no formato 'YYYY-MM'
    bloco: Número do bloco
    unidade: Número da unidade
    arquivo_pdf: Caminho do arquivo PDF de saída
"""
import sys
from gerar_relatorio import gerar_relatorio_pdf

if __name__ == "__main__":
    if len(sys.argv) != 6:
        print("Uso: python gerar_relatorio_script.py <arquivo_excel> <mes_referencia> <bloco> <unidade> <arquivo_pdf>")
        print("Exemplo: python gerar_relatorio_script.py HistoricoConsumo.xlsx 2025-06 1 101 Relatorio_Residencial_Cedros.pdf")
        sys.exit(1)
    arquivo_excel = sys.argv[1]
    mes_referencia = sys.argv[2]
    bloco = int(sys.argv[3])
    unidade = int(sys.argv[4])
    arquivo_pdf = sys.argv[5]
    try:
        gerar_relatorio_pdf(arquivo_excel, mes_referencia,
                            bloco, unidade, arquivo_pdf)
        print(f"Relatório gerado com sucesso: {arquivo_pdf}")
    except Exception as e:
        print(f"Erro ao gerar relatório: {e}")
