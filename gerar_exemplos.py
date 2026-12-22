"""
Monta a pasta exemplos/ com arquivos fictícios para o modo demonstração:

    python gerar_exemplos.py
    python funil.py --demo                     (rotina diária)
    python funil.py --demo --rotina primeiro-dia

Cria:
    exemplos/planilha/Funil - Escritorio Antigo -01 DU.xlsm
        a planilha do destinatário, ainda com o nome-base antigo (a automação
        acha pelo nome antigo e salva com o novo);
    exemplos/producao_diaria/<MES>_<ANO>/ (mês corrente e anterior)
        dois arquivos de Produção Diária com nomes-base diferentes; vence o
        de maior número de DU, que tem a aba com outro nome.
"""

import datetime
import os
import shutil
import sys

import openpyxl

import config
from funil import MESES_NUMERO_PARA_NOME_PT

CABECALHO_FUNIL = [
    "GESTOR", "MACRO", "SEGMENTO", "MES", "DIA ÚTIL", "ESCRITORIO", "CLIENTE", "CARTEIRA/BASE",
    "QTD DISCAGENS", "QTD CLIENTES DISCADOS", "$ DISCAGENS", "QTD ALO", "QTD CLIENTES ALO", "$ ALÔ",
    "QTD CPC", "$ CPC", "QTD CPC NOVO", "$ CPC NOVO", "QTD PROPOSTAS", "$ PROPOSTA MOVIMENTADAS",
    "QTD APROVAÇÃO", "$ APROVAÇÃO", "PAGOS", "CASH NOVO", "CONTÁBIL",
]

# A, B e C ficam fixas na planilha; a automação cola de D em diante.
LINHAS_FUNIL = [
    ("Gestor Exemplo 1", "Grande São Paulo", "Business Banking 1"),
    ("Gestor Exemplo 1", "SP Interior", "Business Banking 1"),
    ("Gestor Exemplo 2", "Grande São Paulo", "Business Banking 2"),
    ("Gestor Exemplo 2", "SP Interior", "Business Banking 2"),
]

CABECALHO_PD = ["CONTRATO", "MACRO REGIÃO", "SEGMENTO", "D.U DO ENVIO DA PROPOSTA",
                "SDO. CONTABIL / F6", "STATUS DAS PROPOSTAS", "CASH", "OPERADOR"]


def _propostas():
    """Linhas fictícias da Produção Diária: (macro, segmento, DU, saldo, status, cash)."""
    linhas = [
        ("Grande São Paulo", "Business Banking 1", 3, 85_000.00, "ACORDO IMPLANTADO", 9_000.00),
        ("Grande São Paulo", "Business Banking 1", 4, 120_000.00, "EM ANÁLISE", 0),
        ("Grande São Paulo", "Business Banking 1", "Balde", 999_999.00, "ACORDO IMPLANTADO", 99_999.00),
        ("SP Interior", "Business Banking 1", 2, 60_000.00, "ACORDO IMPLANTADO", 5_500.00),
        ("SP Interior", "Business Banking 1", 5, 45_000.00, "NEGADA", 0),
        ("SP Interior ", "business banking 1", 5, 30_000.00, "Acordo Implantado", 2_000.00),
        ("SP Interior", "Business Banking 2", 1, 2_150_000.00, "ACORDO IMPLANTADO", 150_000.00),
        ("SP Interior", "Business Banking 2", 4, 400_000.00, "EM ANÁLISE", 0),
    ]
    # 6 propostas para Grande SP / B2, contra 2 + 1 CPC no resultado da consulta
    for n in range(6):
        linhas.append(("Grande São Paulo", "Business Banking 2", 2 + n % 3, 12_000.00 + n * 1_000,
                       "ACORDO IMPLANTADO" if n % 2 == 0 else "EM ANÁLISE", 1_200.00 if n % 2 == 0 else 0))
    return linhas


def _salvar_xlsm(wb, caminho):
    """Grava como .xlsm habilitado para macro (reabrir com keep_vba acerta o tipo do arquivo)."""
    wb.save(caminho)
    com_vba = openpyxl.load_workbook(caminho, keep_vba=True)
    com_vba.save(caminho)
    com_vba.vba_archive.close()


def gerar_planilha(pasta):
    os.makedirs(pasta, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Funil"
    ws.append(CABECALHO_FUNIL)
    for gestor, macro, segmento in LINHAS_FUNIL:
        # valores "de ontem" nas colunas de D em diante, para mostrar que são substituídos
        ws.append([gestor, macro, segmento, "October", 1, "valor antigo"] + [1] * 19)
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 16
    antigo = config.NOMES_BASE_PLANILHA_BANCO_ANTIGOS[0] if config.NOMES_BASE_PLANILHA_BANCO_ANTIGOS \
        else config.NOME_BASE_PLANILHA_BANCO
    caminho = os.path.join(pasta, f"{antigo} -01 DU.xlsm")
    _salvar_xlsm(wb, caminho)
    return caminho


def gerar_producao_diaria(pasta_base, referencia):
    pasta_mes = os.path.join(pasta_base, f"{MESES_NUMERO_PARA_NOME_PT[referencia.month]}_{referencia.year}")
    os.makedirs(pasta_mes, exist_ok=True)
    nome_1, nome_2 = (config.NOMES_BASE_PRODUCAO_DIARIA + config.NOMES_BASE_PRODUCAO_DIARIA)[:2]

    # arquivo mais antigo (3º DU), com a aba no nome padrão
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PRODUÇÃO DIÁRIA"
    ws.append(CABECALHO_PD)
    ws.append(["000000000001", "Grande São Paulo", "Business Banking 1", 1, 1.0, "ACORDO IMPLANTADO", 1.0, "OP 01"])
    wb.save(os.path.join(pasta_mes, f"{nome_1} - 03 DU.xlsx"))

    # arquivo mais recente (5º DU), com outro nome-base e outra aba: é o que vale
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Planilha1"
    ws.append(CABECALHO_PD)
    for i, (macro, segmento, du, saldo, status, cash) in enumerate(_propostas(), start=1):
        ws.append([f"{i:012d}", macro, segmento, du, saldo, status, cash, f"OP {i % 4 + 1:02d}"])
    ws.append([None] * len(CABECALHO_PD))       # linha vazia no fim, como nas exportações
    wb.save(os.path.join(pasta_mes, f"{nome_2} 05 DU.xlsx"))
    return pasta_mes


def gerar(hoje=None):
    hoje = hoje or datetime.date.today()
    for pasta in (config.PASTA_PLANILHA_BANCO, config.PASTA_BASE_PRODUCAO_DIARIA):
        shutil.rmtree(pasta, ignore_errors=True)
    os.makedirs(config.PASTA_PADRAO_SAIDA, exist_ok=True)
    planilha = gerar_planilha(config.PASTA_PLANILHA_BANCO)
    mes_anterior = hoje.replace(day=1) - datetime.timedelta(days=1)
    pastas = [gerar_producao_diaria(config.PASTA_BASE_PRODUCAO_DIARIA, d) for d in (hoje, mes_anterior)]
    print(f"Planilha: {planilha}")
    for p in pastas:
        print(f"Produção Diária: {p}")


if __name__ == "__main__":
    gerar()
    sys.exit(0)
