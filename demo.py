"""
Resultado fictício das consultas, no mesmo formato que o banco devolve.

Usado pelo modo demonstração (python funil.py --demo) e pelos testes. As
quatro linhas estão na ordem do ORDER BY das consultas (GESTOR, MACRO) e
cada uma provoca uma situação diferente nas regras de validação.
"""

import datetime

import pandas as pd

COLUNAS = [
    "GESTOR", "MACRO", "SEGMENTO", "MES", "DIA_UTIL", "ESCRITORIO", "CLIENTE", "CARTEIRA_BASE",
    "QTD_DISCAGENS", "QTD_CLIENTES_DISCADOS", "DISCAGENS_VALOR", "QTD_ALO", "QTD_CLIENTES_ALO",
    "ALO_VALOR", "QTD_CPC", "CPC_VALOR", "QTD_CPC_NOVO", "CPC_NOVO_VALOR",
]

#  CLIENTE, CARTEIRA, DISCAGENS, CLI_DISC, $DISC, ALO, CLI_ALO, $ALO, CPC, $CPC, CPC_NOVO, $CPC_NOVO
LINHAS = [
    # dentro de todas as regras
    ("Gestor Exemplo 1", "GRANDE_SP", "B1", 410, 8_250_000.00, 1_900, 380, 7_600_000.00, 260, 205,
     4_100_000.00, 60, 1_250_000.00, 25, 480_000.00),
    # CPC + CPC NOVO acima do ALÔ (em quantidade e em valor) e, depois da correção, ALÔ acima dos discados
    ("Gestor Exemplo 1", "INTERIOR_SP", "B1", 320, 5_400_000.00, 1_200, 150, 2_700_000.00, 150, 140,
     2_500_000.00, 120, 2_300_000.00, 40, 610_000.00),
    # a Produção Diária traz mais propostas do que CPC (QTD CPC é corrigido)
    ("Gestor Exemplo 2", "GRANDE_SP", "B2", 280, 6_100_000.00, 1_050, 260, 5_700_000.00, 180, 160,
     3_300_000.00, 2, 40_000.00, 1, 15_000.00),
    # a Produção Diária traz mais valor em propostas do que $ CPC + $ CPC NOVO ($ CPC é corrigido)
    ("Gestor Exemplo 2", "INTERIOR_SP", "B2", 190, 3_800_000.00, 700, 175, 3_500_000.00, 120, 100,
     2_000_000.00, 30, 90_000.00, 8, 20_000.00),
]


def resultado_consulta(nome_rotina=None, hoje=None):
    """DataFrame com as colunas e a ordem das consultas de queries.py."""
    from funil import NOME_ROTINA_PRIMEIRO_DIA
    import config

    hoje = hoje or datetime.date.today()
    referencia = hoje
    if nome_rotina == NOME_ROTINA_PRIMEIRO_DIA:
        referencia = hoje.replace(day=1) - datetime.timedelta(days=1)
    meses = ["January", "February", "March", "April", "May", "June", "July", "August",
             "September", "October", "November", "December"]
    mes = meses[referencia.month - 1]        # o MONTHNAME() do MySQL devolve em inglês
    dia = (hoje - datetime.timedelta(days=1)).day

    registros = []
    for gestor, macro, segmento, *numeros in LINHAS:
        registros.append([gestor, macro, segmento, mes, dia, config.ESCRITORIO, *numeros])
    return pd.DataFrame(registros, columns=COLUNAS)
