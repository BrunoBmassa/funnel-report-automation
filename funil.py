# -*- coding: utf-8 -*-
"""
Relatório Funil: núcleo da automação (sem interface).

Roda a consulta escolhida no banco de cobrança, cola o resultado na planilha
do dia, cruza a Produção Diária e aplica as regras de validação que o
destinatário cobra antes de aceitar o arquivo. A janela fica em
app_relatorios.py; aqui está tudo o que pode rodar e ser testado sem ela.

Modo demonstração (sem banco e sem janela):
    python gerar_exemplos.py
    python funil.py --demo
"""

import os
import glob
import re
import shutil
import threading
import datetime

import openpyxl
import holidays
import pandas as pd

try:
    import mysql.connector
    from mysql.connector import Error
except ImportError:  # o modo --demo e os testes rodam sem o driver do banco
    mysql = None

    class Error(Exception):
        """Substituto quando o mysql-connector não está instalado."""

from config import (
    PASTA_PLANILHA_BANCO,
    NOME_BASE_PLANILHA_BANCO,
    NOMES_BASE_PLANILHA_BANCO_ANTIGOS,
    PASTA_BASE_PRODUCAO_DIARIA,
    NOMES_BASE_PRODUCAO_DIARIA,
)


def _todos_nomes_base_planilha_banco():
    """Nome-base atual + antigos (usado só para LOCALIZAR arquivos, nunca para salvar)."""
    return [NOME_BASE_PLANILHA_BANCO] + list(NOMES_BASE_PLANILHA_BANCO_ANTIGOS)


def montar_nome_planilha_banco(numero_dia_util):
    """Monta o nome do arquivo no padrão '<nome-base> -03 DU.xlsm'."""
    return f"{NOME_BASE_PLANILHA_BANCO} -{numero_dia_util:02d} DU.xlsm"


def localizar_planilha_banco_atual(pasta):
    """
    Procura na pasta por qualquer arquivo que siga o padrão
    '<nome-base> -NN DU.xlsm' - com o nome-base atual ou um dos antigos
    (config.NOMES_BASE_PLANILHA_BANCO_ANTIGOS) - e retorna o
    mais recentemente modificado (caso existam vários). Retorna None se não
    encontrar nenhum.
    """
    candidatos = []
    for nome_base in _todos_nomes_base_planilha_banco():
        padrao = os.path.join(pasta, f"{nome_base} -*DU.xlsm")
        candidatos.extend(glob.glob(padrao))
    if not candidatos:
        return None
    return max(candidatos, key=os.path.getmtime)


def buscar_planilha_banco_em_subpastas(pasta):
    """
    Busca APENAS DIAGNÓSTICA (um nível de profundidade): quando a planilha do
    banco não é encontrada na pasta principal, dá uma espiada nas subpastas
    diretas em busca de arquivos que batam com o padrão - útil quando alguém
    move os arquivos '-NN DU.xlsm' pra uma subpasta de arquivamento (ex:
    'Agosto') sem deixar uma cópia base pra planilha continuar sendo aberta.

    Importante: essa função NUNCA escolhe um arquivo automaticamente para uso -
    ela só ajuda a apontar onde os arquivos foram parar, pra decisão manual.
    Retorna uma lista de caminhos encontrados (pode ser vazia).
    """
    encontrados = []
    try:
        subpastas = [
            os.path.join(pasta, nome) for nome in os.listdir(pasta)
            if os.path.isdir(os.path.join(pasta, nome))
        ]
    except Exception:
        return encontrados

    for subpasta in subpastas:
        for nome_base in _todos_nomes_base_planilha_banco():
            padrao = os.path.join(subpasta, f"{nome_base} -*DU.xlsm")
            encontrados.extend(glob.glob(padrao))

    return encontrados


# Nome do mês em português maiúsculo, usado para montar a subpasta mensal
# do caminho de Produção Diária (ex: "JULHO_2026").
MESES_NUMERO_PARA_NOME_PT = {
    1: "JANEIRO", 2: "FEVEREIRO", 3: "MARÇO", 4: "ABRIL", 5: "MAIO", 6: "JUNHO",
    7: "JULHO", 8: "AGOSTO", 9: "SETEMBRO", 10: "OUTUBRO", 11: "NOVEMBRO", 12: "DEZEMBRO",
}

# Pasta e nomes-base do arquivo de "Produção Diária" (gerado por outro processo,
# organizado em subpastas por mês: MES_ANO) ficam em config.py. O time salva
# esse arquivo com MAIS DE UM nome-base; a busca considera todos e escolhe o
# maior número de DU entre eles.


def montar_pasta_mes_atual(pasta_base, referencia=None):
    """
    Monta o caminho da subpasta do mês/ano de referência (hoje, por padrão)
    dentro da pasta base informada, no padrão 'MES_ANO' (ex:
    '...\\PRODUÇÃO DIÁRIA\\JULHO_2026').
    """
    referencia = referencia or datetime.date.today()
    nome_mes = MESES_NUMERO_PARA_NOME_PT[referencia.month]
    return os.path.join(pasta_base, f"{nome_mes}_{referencia.year}")


def extrair_numero_du(nome_arquivo):
    """Extrai o número que precede 'DU' no nome do arquivo (ex: '18 DU' -> 18)."""
    m = re.search(r'(\d+)\s*DU', nome_arquivo, re.IGNORECASE)
    return int(m.group(1)) if m else None


def localizar_producao_diaria_mais_recente(pasta_base, nomes_base_arquivo, log_callback=None, referencia=None):
    """
    Dentro da subpasta do mês de 'referencia' (hoje, por padrão), localiza o
    arquivo de Produção Diária com o MAIOR número de DU no nome - esse é
    considerado o mais recente daquele mês. 'nomes_base_arquivo' pode ser um
    texto ou uma lista de nomes-base: arquivos de TODOS os nomes entram na
    disputa (empate no DU é decidido pela data de modificação mais recente). Loga (via log_callback, se
    informado) a pasta pesquisada e o arquivo escolhido, com diagnósticos
    detalhados em cada ponto de falha possível. Retorna
    (caminho_encontrado_ou_None, pasta_pesquisada).

    NÃO cai automaticamente para outro mês se a pasta de 'referencia' não
    existir ou estiver vazia - cada rotina decide explicitamente QUAL mês
    pesquisar, passando o 'referencia' adequado:
    - Rotina Diária: referencia=None (hoje) -> mês corrente, sem fallback -
      se ainda não houver dado, as colunas ficam zeradas (nunca usa um mês
      inteiro anterior como se fosse o incremento de hoje).
    - Rotina do 1º Dia do Mês: referencia = mês anterior (o mês que está
      sendo fechado) -> usa o ÚLTIMO arquivo desse mês, que é exatamente o
      fechamento que a rotina representa.
    """
    pasta_mes = montar_pasta_mes_atual(pasta_base, referencia)

    if log_callback:
        log_callback(f"[Produção Diária] Procurando na pasta: {pasta_mes}")

    if not os.path.isdir(pasta_mes):
        if log_callback:
            log_callback(
                f"[Produção Diária] A pasta '{pasta_mes}' não foi encontrada. As colunas de "
                f"Produção Diária (S a Y) ficarão em branco/zero para esta execução."
            )
        return None, pasta_mes

    if isinstance(nomes_base_arquivo, str):
        nomes_base_arquivo = [nomes_base_arquivo]

    candidatos = []
    for nome_base in nomes_base_arquivo:
        padrao = os.path.join(pasta_mes, f"{nome_base}*DU*")
        encontrados = glob.glob(padrao)
        if log_callback:
            log_callback(
                f"[Produção Diária] Padrão '{nome_base}*DU*': {len(encontrados)} arquivo(s)."
            )
        for caminho in encontrados:
            if caminho not in candidatos:
                candidatos.append(caminho)

    if log_callback:
        log_callback(f"[Produção Diária] {len(candidatos)} arquivo(s) no total bateram com os padrões.")

    padroes_texto = " / ".join(f"'{n}*DU*'" for n in nomes_base_arquivo)

    if not candidatos:
        # Lista o que de fato existe na pasta, para comparar com o padrão esperado
        # (ajuda a identificar diferença de acento/espaço/extensão no nome real).
        if log_callback:
            try:
                todos_arquivos = os.listdir(pasta_mes)
            except Exception as e:
                log_callback(f"[Produção Diária] Não foi possível listar o conteúdo da pasta: {e}")
                todos_arquivos = []
            if todos_arquivos:
                amostra = "; ".join(todos_arquivos[:20])
                if len(todos_arquivos) > 20:
                    amostra += f"; ... (+{len(todos_arquivos) - 20} arquivo(s))"
                log_callback(
                    f"[Produção Diária] ERRO: nenhum arquivo bateu com {padroes_texto}. "
                    f"Arquivos encontrados na pasta: {amostra}"
                )
            else:
                log_callback(f"[Produção Diária] ERRO: a pasta '{pasta_mes}' está vazia ou inacessível.")
        return None, pasta_mes

    candidatos_com_numero = []
    for caminho in candidatos:
        numero = extrair_numero_du(os.path.basename(caminho))
        if numero is not None:
            candidatos_com_numero.append((numero, caminho))
        elif log_callback:
            log_callback(
                f"[Produção Diária] Aviso: não consegui extrair o número de DU de "
                f"'{os.path.basename(caminho)}' - ignorando esse arquivo."
            )

    if not candidatos_com_numero:
        if log_callback:
            log_callback(
                "[Produção Diária] ERRO: arquivos foram encontrados, mas nenhum tinha um "
                "número de DU reconhecível no nome."
            )
        return None, pasta_mes

    # Maior DU vence; empate (mesmo DU salvo com dois nomes) -> o modificado por último.
    numero_escolhido, caminho_escolhido = max(
        candidatos_com_numero, key=lambda item: (item[0], os.path.getmtime(item[1]))
    )

    if log_callback:
        log_callback(
            f"[Produção Diária] Arquivo mais recente encontrado: "
            f"'{os.path.basename(caminho_escolhido)}' ({numero_escolhido}º DU)."
        )

    return caminho_escolhido, pasta_mes


# Faixa de células onde os dados são colados na planilha do banco.
# As colunas A (GESTOR), B (MACRO) e C (SEGMENTO) NÃO são coladas - ficam
# intactas na planilha do banco. A colagem começa na coluna D (MES).
CELULA_INICIAL_COLAGEM = (2, 4)    # D2
QTD_COLUNAS_IGNORADAS_INICIO = 3   # GESTOR, MACRO, SEGMENTO (colunas A, B, C do df)
COLUNA_MES_COLAGEM = 4             # coluna D
COLUNA_DIA_UTIL_COLAGEM = 5        # coluna E

# De-para entre os códigos devolvidos pela consulta SQL (MACRO/SEGMENTO) e os
# textos fixos das colunas B e C da aba Funil. Usado pela trava que confere,
# ANTES de colar, se a ordem das linhas do df bate com a ordem da planilha
# (a colagem de D em diante é por posição). Chaves e valores já normalizados
# (minúsculas, sem espaços nas pontas) - ajuste se a grafia do Funil mudar.
DE_PARA_MACRO_SQL_PARA_FUNIL = {
    "grande_sp": "grande são paulo",
    "interior_sp": "sp interior",
}
DE_PARA_SEGMENTO_SQL_PARA_FUNIL = {
    "b1": "business banking 1",
    "b2": "business banking 2",
}

# Regra de validação existente na planilha do banco (roda via VBA quando o
# arquivo é salvo manualmente pelo Excel, mas NÃO roda quando salvamos via
# openpyxl): a soma de '$ CPC' com '$ CPC NOVO' não pode ser maior que '$ ALÓ'.
# Se violar, corrigimos automaticamente '$ ALÓ' para a soma das duas colunas.
COLUNA_ALO_LETRA = "N"
COLUNA_CPC_LETRA = "P"
COLUNA_CPC_NOVO_LETRA = "R"

# Regra equivalente à acima, mas para as colunas de QUANTIDADE (contagem de
# clientes), não de valor monetário: a soma de 'QTD CPC' com 'QTD CPC NOVO'
# não pode ser maior que 'QTD CLIENTES ALO'. Se violar, corrigimos
# automaticamente 'QTD CLIENTES ALO' para a soma das duas colunas.
COLUNA_QTD_CLIENTES_ALO_LETRA = "M"
COLUNA_QTD_CPC_LETRA = "O"
COLUNA_QTD_CPC_NOVO_LETRA = "Q"

# Cabeçalho (linha 1 da aba Funil) da coluna de clientes discados - localizada
# pelo nome, usada na regra 'QTD CLIENTES ALO' <= 'QTD CLIENTES DISCADOS'.
CABECALHO_QTD_CLIENTES_DISCADOS = "QTD CLIENTES DISCADOS"

# Colunas monetárias vindas diretamente da consulta SQL (coladas no bloco
# principal, D em diante) que recebem o formato de moeda R$.
COLUNA_CARTEIRA_BASE_LETRA = "H"
COLUNA_DISCAGENS_VALOR_LETRA = "K"

# Formato de moeda no padrão contábil brasileiro: "R$ 1.234,56" para valores
# positivos, "-R$ 1.234,56" para negativos, e "R$ -" para zero.
FORMATO_MOEDA_BRL = '"R$ "#,##0.00;-"R$ "#,##0.00;"R$ -"'

# Colunas que recebem o formato de moeda R$ na planilha do banco (as vindas
# da Produção Diária - $ PROPOSTA MOVIMENTADAS, $ APROVAÇÃO, CASH NOVO,
# CONTÁBIL - recebem o mesmo formato dentro de _alimentar_colunas_producao_diaria).
COLUNAS_MOEDA_LETRAS = [
    COLUNA_CARTEIRA_BASE_LETRA,          # CARTEIRA/BASE
    COLUNA_DISCAGENS_VALOR_LETRA,        # $ DISCAGENS
    COLUNA_ALO_LETRA,                    # $ ALÔ
    COLUNA_CPC_LETRA,                    # $ CPC
    COLUNA_CPC_NOVO_LETRA,               # $ CPC NOVO
]


def aplicar_formato_moeda(ws, linha_inicial, linha_final, letras_colunas, formato=FORMATO_MOEDA_BRL):
    """Aplica um number_format a um conjunto de colunas (por letra), para um intervalo de linhas."""
    for letra in letras_colunas:
        coluna = openpyxl.utils.column_index_from_string(letra)
        for i in range(linha_inicial, linha_final + 1):
            ws.cell(row=i, column=coluna).number_format = formato


# A planilha "Funil" sempre tem 4 linhas de dados (2 gestores x 2 macros:
# INTERIOR_SP/GRANDE_SP). As verificações das
# regras de validação sempre rodam nessas 4 linhas, independente de quantas
# linhas o df da consulta trouxer.
QTD_LINHAS_FUNIL = 4

# Feriados municipais/estaduais que a biblioteca "holidays" (só feriados nacionais)
# não cobre. Adicione aqui como datetime.date(ano, mes, dia).
FERIADOS_EXTRAS = set()
# Exemplo de como adicionar um feriado municipal:
# FERIADOS_EXTRAS.add(datetime.date(2026, 11, 20))

MESES_NOME_PARA_NUMERO = {
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5, "june": 6,
    "july": 7, "august": 8, "september": 9, "october": 10, "november": 11, "december": 12,
    "janeiro": 1, "fevereiro": 2, "março": 3, "marco": 3, "abril": 4, "maio": 5, "junho": 6,
    "julho": 7, "agosto": 8, "setembro": 9, "outubro": 10, "novembro": 11, "dezembro": 12,
}


def interpretar_valor_como_data(valor):
    """
    Converte o valor de uma célula (datetime, número serial do Excel ou texto
    com nome do mês) em um objeto date, para permitir comparação com a data atual.
    Retorna None se não for possível interpretar.
    """
    if valor is None:
        return None
    if isinstance(valor, datetime.datetime):
        return valor.date()
    if isinstance(valor, datetime.date):
        return valor
    if isinstance(valor, (int, float)):
        try:
            # Sistema de datas do Excel: dia 0 = 30/12/1899
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(valor))
        except (OverflowError, ValueError, OSError):
            return None
    if isinstance(valor, str):
        texto = valor.strip().lower()
        mes_num = MESES_NOME_PARA_NUMERO.get(texto)
        if mes_num:
            hoje = datetime.date.today()
            return datetime.date(hoje.year, mes_num, 1)
    return None


def obter_feriados(ano):
    """
    Retorna o conjunto de feriados nacionais (via biblioteca holidays) do ano
    informado e do ano anterior (para cobrir virada de ano/mês corretamente),
    somado aos feriados extras cadastrados manualmente.
    """
    feriados = set(holidays.Brazil(years=[ano, ano - 1]).keys())
    feriados |= FERIADOS_EXTRAS
    return feriados


def eh_dia_util(data, feriados):
    """Retorna True se a data não for sábado, domingo nem feriado."""
    return data.weekday() < 5 and data not in feriados


def calcular_ultimo_dia_util(referencia, feriados):
    """Retorna o último dia útil ANTES da data de referência (normalmente hoje)."""
    dia = referencia - datetime.timedelta(days=1)
    while not eh_dia_util(dia, feriados):
        dia -= datetime.timedelta(days=1)
    return dia


def calcular_numero_dia_util_no_mes(data_referencia, feriados):
    """Conta quantos dias úteis existem do dia 1º do mês até data_referencia (inclusive)."""
    primeiro_dia = datetime.date(data_referencia.year, data_referencia.month, 1)
    contador = 0
    dia = primeiro_dia
    while dia <= data_referencia:
        if eh_dia_util(dia, feriados):
            contador += 1
        dia += datetime.timedelta(days=1)
    return contador


def obter_ultimo_dia_util_e_numero(referencia=None):
    """
    Calcula o último dia útil antes da referência (hoje, por padrão) e a
    posição sequencial desse dia dentro do seu próprio mês (1º dia útil,
    2º dia útil, etc.), descontando fins de semana e feriados.

    Usada por AMBAS as rotinas: na Rotina Diária, representa "ontem" dentro
    do mês corrente; na Rotina do 1º Dia do Mês (rodada no dia 1), representa
    o ÚLTIMO DIA ÚTIL DO MÊS ANTERIOR (ex: rodando em 01/09, retorna 31/08 e a
    contagem de dias úteis de agosto) - isso é intencional: os números dessa
    rotina devem continuar se referindo ao fechamento do mês anterior.
    """
    referencia = referencia or datetime.date.today()
    feriados = obter_feriados(referencia.year)
    ultimo_dia_util = calcular_ultimo_dia_util(referencia, feriados)
    numero_dia_util = calcular_numero_dia_util_no_mes(ultimo_dia_util, feriados)
    return ultimo_dia_util, numero_dia_util


# Nome EXATO da rotina (chave em QUERIES, queries.py) que fecha o mês anterior
# completo. Usado para saber, na validação da coluna MES, qual mês os dados
# retornados pela consulta devem representar - sem isso, a validação assumia
# sempre "mês atual" e acabava sobrescrevendo os dados corretos de um mês
# fechado (ex: julho) para o mês corrente (ex: agosto).
NOME_ROTINA_PRIMEIRO_DIA = "Rotina do 1º Dia do Mês"


def determinar_mes_referencia(nome_rotina, hoje=None):
    """
    Retorna o primeiro dia do mês que os dados da rotina selecionada devem
    representar - usado para validar/corrigir a coluna MES corretamente:
    - Rotina Diária: os dados são do mês corrente (month-to-date) -> mês de hoje.
    - Rotina do 1º Dia do Mês: os dados fecham o mês anterior completo -> mês passado.
    Qualquer outra rotina cadastrada no futuro cai no comportamento padrão
    (mês corrente), a menos que seja explicitamente adicionada aqui.
    """
    hoje = hoje or datetime.date.today()
    if nome_rotina == NOME_ROTINA_PRIMEIRO_DIA:
        if hoje.month == 1:
            return datetime.date(hoje.year - 1, 12, 1)
        return datetime.date(hoje.year, hoje.month - 1, 1)
    return datetime.date(hoje.year, hoje.month, 1)


# --- Produção Diária: leitura e apuração das colunas de propostas ---

# Pasta onde a cópia temporária da Produção Diária é criada antes da leitura
# (mesma pasta da planilha do banco - evita mexer no arquivo original, que
# pode estar sendo usado por outra pessoa no momento).
PASTA_COPIA_TEMP_PRODUCAO_DIARIA = PASTA_PLANILHA_BANCO

# Cabeçalhos EXATOS (linha 1) da planilha de Produção Diária usados na
# apuração das colunas de propostas da planilha do banco.
PD_COL_MACRO_REGIAO = "MACRO REGIÃO"
PD_COL_SEGMENTO = "SEGMENTO"
PD_COL_DU_ENVIO_PROPOSTA = "D.U DO ENVIO DA PROPOSTA"
PD_COL_SDO_CONTABIL = "SDO. CONTABIL / F6"
PD_COL_STATUS_PROPOSTA = "STATUS DAS PROPOSTAS"
PD_COL_CASH = "CASH"

VALOR_BALDE = "balde"
VALOR_ACORDO_IMPLANTADO = "acordo implantado"

# Colunas da planilha do banco (aba "Funil") que recebem os totais apurados
# a partir da Produção Diária, por MACRO + SEGMENTO.
COLUNA_QTD_PROPOSTAS_LETRA = "S"
COLUNA_PROPOSTA_MOVIMENTADA_LETRA = "T"
COLUNA_QTD_APROVACAO_LETRA = "U"
COLUNA_APROVACAO_VALOR_LETRA = "V"
COLUNA_PAGOS_LETRA = "W"
COLUNA_CASH_NOVO_LETRA = "X"
COLUNA_CONTABIL_LETRA = "Y"

COLUNA_MACRO_BANCO = 2      # coluna B (já existente na planilha do banco)
COLUNA_SEGMENTO_BANCO = 3   # coluna C (já existente na planilha do banco)


# Nome da aba, dentro do arquivo de Produção Diária, onde os dados ficam.
PD_NOME_ABA = "PRODUÇÃO DIÁRIA"


def _normalizar_texto(valor):
    """Normaliza texto para comparação: remove espaços nas pontas e caixa alta/baixa."""
    if valor is None:
        return ""
    return str(valor).strip().lower()


def _para_numero(valor):
    """Converte valor para float, tratando None/vazio como 0 (evita quebrar em SUM)."""
    if valor is None or valor == "":
        return 0.0
    try:
        return float(valor)
    except (TypeError, ValueError):
        return 0.0


def criar_copia_temporaria_producao_diaria(caminho_original, pasta_destino, log_callback=None):
    """
    Copia o arquivo de Produção Diária para uma cópia temporária dentro de
    pasta_destino, para não mexer no arquivo original (que pode estar aberto
    ou sendo editado por outra pessoa no momento). Retorna o caminho da
    cópia, ou None se a cópia falhar.
    """
    if not caminho_original or not os.path.isfile(caminho_original):
        if log_callback:
            log_callback(
                "[Produção Diária] ERRO: não há um arquivo de Produção Diária válido para copiar."
            )
        return None

    extensao = os.path.splitext(caminho_original)[1]
    nome_temp = f"_tmp_producao_diaria_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}{extensao}"
    caminho_copia = os.path.join(pasta_destino, nome_temp)

    if log_callback:
        log_callback(f"[Produção Diária] Criando cópia temporária em: {caminho_copia}")

    try:
        shutil.copy2(caminho_original, caminho_copia)
    except Exception as e:
        if log_callback:
            log_callback(f"[Produção Diária] ERRO ao criar cópia temporária: {e}")
        return None

    return caminho_copia


def carregar_registros_producao_diaria(caminho_copia, log_callback=None):
    """
    Abre a cópia temporária da Produção Diária, localiza as colunas necessárias
    PELO NOME do cabeçalho (linha 1) - não pela posição, para não quebrar se a
    ordem das colunas mudar - e retorna uma lista de dicts (um por linha de
    dados), já EXCLUINDO as linhas em que 'D.U DO ENVIO DA PROPOSTA' seja
    'Balde'. Retorna None em caso de erro (arquivo corrompido, cabeçalho
    esperado não encontrado, etc.).

    Filtros do Excel (AutoFiltro) e linhas ocultas NÃO afetam esta leitura:
    o openpyxl lê todas as linhas do arquivo, visíveis ou não.
    """
    colunas_necessarias = {
        PD_COL_MACRO_REGIAO: "macro_regiao",
        PD_COL_SEGMENTO: "segmento",
        PD_COL_DU_ENVIO_PROPOSTA: "du_envio_proposta",
        PD_COL_SDO_CONTABIL: "sdo_contabil",
        PD_COL_STATUS_PROPOSTA: "status_proposta",
        PD_COL_CASH: "cash",
    }

    try:
        wb = openpyxl.load_workbook(caminho_copia, data_only=True, read_only=True)
    except Exception as e:
        if log_callback:
            log_callback(f"[Produção Diária] ERRO ao abrir a cópia temporária: {e}")
        return None

    ws = None
    if PD_NOME_ABA in wb.sheetnames:
        ws = wb[PD_NOME_ABA]
    else:
        # Arquivos com outro nome (ex.: 'Modelo Produção - ...') podem ter a aba
        # com outro nome também: procura a primeira aba cujo cabeçalho (linha 1)
        # tenha todas as colunas necessárias.
        for nome_aba in wb.sheetnames:
            try:
                primeira_linha = next(wb[nome_aba].iter_rows(min_row=1, max_row=1, values_only=True), ())
            except Exception:
                continue
            textos = {str(v).strip() for v in primeira_linha if v is not None}
            if all(col in textos for col in colunas_necessarias):
                ws = wb[nome_aba]
                if log_callback:
                    log_callback(
                        f"[Produção Diária] Aba '{PD_NOME_ABA}' não existe neste arquivo - "
                        f"usando a aba '{nome_aba}', que tem todas as colunas necessárias."
                    )
                break

    if ws is None:
        if log_callback:
            log_callback(
                f"[Produção Diária] ERRO: a aba '{PD_NOME_ABA}' não foi encontrada e nenhuma outra "
                f"aba tem as colunas necessárias. Abas disponíveis: {', '.join(wb.sheetnames)}."
            )
        wb.close()
        return None

    if log_callback:
        log_callback(f"[Produção Diária] Lendo aba: '{ws.title}'.")

    linhas_iter = ws.iter_rows(values_only=True)
    try:
        cabecalho = next(linhas_iter)
    except StopIteration:
        if log_callback:
            log_callback("[Produção Diária] ERRO: a planilha está vazia (sem linha de cabeçalho).")
        wb.close()
        return None

    indice_por_chave = {}
    for idx, valor_cabecalho in enumerate(cabecalho):
        texto = str(valor_cabecalho).strip() if valor_cabecalho is not None else ""
        if texto in colunas_necessarias:
            indice_por_chave[colunas_necessarias[texto]] = idx

    faltando = [nome for nome in colunas_necessarias.values() if nome not in indice_por_chave]
    if faltando:
        if log_callback:
            log_callback(
                f"[Produção Diária] ERRO: não encontrei no cabeçalho as colunas necessárias: "
                f"{', '.join(faltando)}. Verifique se os nomes batem exatamente com a planilha "
                f"(acentos, pontos, espaços)."
            )
        wb.close()
        return None

    registros = []
    total_linhas = 0
    total_excluidas_balde = 0
    for linha in linhas_iter:
        # Ignora linhas totalmente vazias (comuns no final de planilhas exportadas)
        if all(v is None for v in linha):
            continue
        total_linhas += 1
        du_envio = linha[indice_por_chave["du_envio_proposta"]]
        if _normalizar_texto(du_envio) == VALOR_BALDE:
            total_excluidas_balde += 1
            continue

        registros.append({
            "macro_regiao": linha[indice_por_chave["macro_regiao"]],
            "segmento": linha[indice_por_chave["segmento"]],
            "sdo_contabil": linha[indice_por_chave["sdo_contabil"]],
            "status_proposta": linha[indice_por_chave["status_proposta"]],
            "cash": linha[indice_por_chave["cash"]],
        })

    wb.close()

    if log_callback:
        log_callback(
            f"[Produção Diária] {total_linhas} linha(s) lida(s); "
            f"{total_excluidas_balde} excluída(s) por 'Balde'; "
            f"{len(registros)} linha(s) válida(s) para apuração."
        )

    return registros


def apurar_metricas_macro_segmento(registros, macro, segmento):
    """
    Filtra os registros da Produção Diária pelo MACRO REGIÃO + SEGMENTO
    informados (comparação sem diferenciar maiúsc./minúsc. e ignorando
    espaços nas pontas) e retorna um dict com as 7 métricas a gravar na
    planilha do banco.
    """
    macro_norm = _normalizar_texto(macro)
    segmento_norm = _normalizar_texto(segmento)

    filtrados = [
        r for r in registros
        if _normalizar_texto(r["macro_regiao"]) == macro_norm
        and _normalizar_texto(r["segmento"]) == segmento_norm
    ]

    qtd_propostas = len(filtrados)
    soma_proposta_movimentada = sum(_para_numero(r["sdo_contabil"]) for r in filtrados)

    aprovados = [
        r for r in filtrados
        if _normalizar_texto(r["status_proposta"]) == VALOR_ACORDO_IMPLANTADO
    ]
    qtd_aprovacao = len(aprovados)
    soma_aprovacao = sum(_para_numero(r["sdo_contabil"]) for r in aprovados)
    cash_novo = sum(_para_numero(r["cash"]) for r in aprovados)

    return {
        "qtd_propostas": qtd_propostas,
        "proposta_movimentada": soma_proposta_movimentada,
        "qtd_aprovacao": qtd_aprovacao,
        "aprovacao_valor": soma_aprovacao,
        "pagos": qtd_aprovacao,
        "cash_novo": cash_novo,
        "contabil": soma_aprovacao,
    }


class RelatorioWorker(threading.Thread):
    """
    Thread responsável por conectar no banco, rodar a query selecionada
    e exportar o resultado. Toda comunicação com a interface é feita
    através de uma queue (thread-safe), nunca mexendo direto nos widgets.
    """

    def __init__(self, sql, caminho_saida, log_queue, stop_event, cancel_event, nome_rotina=None):
        super().__init__(daemon=True)
        self.sql = sql
        self.caminho_saida = caminho_saida
        self.log_queue = log_queue
        self.stop_event = stop_event
        self.cancel_event = cancel_event
        self.nome_rotina = nome_rotina
        self.conexao = None
        self.caminho_producao_diaria = None

    def log(self, mensagem):
        hora = datetime.datetime.now().strftime("%H:%M:%S")
        self.log_queue.put(f"[{hora}] {mensagem}")

    def run(self):
        try:
            if self.cancel_event.is_set():
                self.log("Cancelado antes de iniciar.")
                self.log_queue.put("__FIM__")
                return

            if self.nome_rotina == NOME_ROTINA_PRIMEIRO_DIA:
                # Rotina do 1º Dia fecha o mês anterior - as colunas de Produção
                # Diária devem refletir o ÚLTIMO arquivo DESSE mês (o que está
                # sendo fechado), não o mês corrente (que pode nem ter começado).
                referencia_producao_diaria = determinar_mes_referencia(self.nome_rotina)
                self.log(
                    f"[Produção Diária] Rotina do 1º Dia: buscando no mês que está sendo "
                    f"fechado ({referencia_producao_diaria.strftime('%m/%Y')}), não no mês corrente."
                )
            else:
                # Rotina Diária: só o mês corrente. Nunca cai para o mês anterior -
                # se ainda não houver dado, as colunas ficam zeradas (ver
                # _zerar_colunas_producao_diaria), em vez de usar um mês inteiro
                # de trás como se fosse o incremento de hoje.
                referencia_producao_diaria = None

            self.caminho_producao_diaria, pasta_producao_diaria = localizar_producao_diaria_mais_recente(
                PASTA_BASE_PRODUCAO_DIARIA,
                NOMES_BASE_PRODUCAO_DIARIA,
                log_callback=self.log,
                referencia=referencia_producao_diaria,
            )
            if self.caminho_producao_diaria:
                self.log_queue.put(f"__PRODUCAO_DIARIA_OK__:{self.caminho_producao_diaria}")
            else:
                self.log_queue.put(f"__PRODUCAO_DIARIA_ERRO__:{pasta_producao_diaria}")

            if mysql is None:
                self.log("ERRO: o pacote 'mysql-connector-python' não está instalado.")
                self.log_queue.put("__ERRO__")
                return

            self.log("Lendo credenciais do arquivo .env...")
            host = os.getenv("DB_HOST")
            port = os.getenv("DB_PORT")
            user = os.getenv("DB_USER")
            password = os.getenv("DB_PASSWORD")
            database = os.getenv("DB_NAME")

            if not all([host, port, user, password, database]):
                self.log("ERRO: uma ou mais variáveis do .env não foram encontradas.")
                self.log_queue.put("__ERRO__")
                return

            self.log(f"Conectando ao banco '{database}' em {host}:{port}...")
            self.conexao = mysql.connector.connect(
                host=host,
                port=int(port),
                user=user,
                password=password,
                database=database,
            )
            self.log("Conexão estabelecida com sucesso.")

            if self.stop_event.is_set() or self.cancel_event.is_set():
                self.log("Execução interrompida antes da consulta.")
                self.log_queue.put("__FIM__")
                return

            self.log("Executando consulta SQL (pode levar alguns instantes)...")
            df = pd.read_sql(self.sql, self.conexao)
            self.log(f"Consulta concluída. {len(df)} linha(s) retornada(s).")

            if self.stop_event.is_set() or self.cancel_event.is_set():
                self.log("Execução interrompida antes da exportação. Nada foi salvo.")
                self.log_queue.put("__FIM__")
                return

            self.log(f"Exportando resultado para: {self.caminho_saida}")
            if self.caminho_saida.lower().endswith(".csv"):
                df.to_csv(self.caminho_saida, index=False, sep=";", encoding="utf-8-sig")
            else:
                df.to_excel(self.caminho_saida, index=False)

            self.log("Relatório exportado com sucesso!")

            if self.stop_event.is_set() or self.cancel_event.is_set():
                self.log("Execução interrompida antes de atualizar a planilha do banco.")
                self.log_queue.put("__FIM__")
                return

            sucesso_planilha_banco = self._atualizar_planilha_banco(df)

            if sucesso_planilha_banco:
                self.log_queue.put("__SUCESSO__")
            else:
                self.log_queue.put("__ERRO__")

        except Error as e:
            self.log(f"ERRO de banco de dados: {e}")
            self.log_queue.put("__ERRO__")
        except Exception as e:
            self.log(f"ERRO inesperado: {e}")
            self.log_queue.put("__ERRO__")
        finally:
            if self.conexao is not None and self.conexao.is_connected():
                self.conexao.close()
                self.log("Conexão com o banco encerrada.")
            self.log_queue.put("__FIM__")

    def _conferir_ordem_linhas(self, ws_banco, df, linha_inicial):
        """
        Trava de segurança ANTES da colagem: a colagem de D em diante é por
        posição, mas as colunas A:C (GESTOR/MACRO/SEGMENTO) ficam fixas na aba
        Funil. Se a ordem das linhas do df (ORDER BY da query) não bater com a
        ordem da planilha - ex.: alguém reordenou o Funil - os dados cairiam
        na linha errada sem nenhum erro. Aqui conferimos linha a linha
        (usando o de-para SQL -> Funil) e abortamos se divergir.
        Retorna True se a ordem bate, False caso contrário.
        """
        self.log("Conferindo se a ordem das linhas da consulta bate com MACRO/SEGMENTO do Funil...")
        for offset_linha, linha_df in enumerate(df.itertuples(index=False)):
            i = linha_inicial + offset_linha
            macro_planilha = _normalizar_texto(ws_banco.cell(row=i, column=COLUNA_MACRO_BANCO).value)
            segmento_planilha = _normalizar_texto(ws_banco.cell(row=i, column=COLUNA_SEGMENTO_BANCO).value)

            macro_sql = _normalizar_texto(linha_df[1])
            segmento_sql = _normalizar_texto(linha_df[2])
            macro_df = DE_PARA_MACRO_SQL_PARA_FUNIL.get(macro_sql, macro_sql)
            segmento_df = DE_PARA_SEGMENTO_SQL_PARA_FUNIL.get(segmento_sql, segmento_sql)

            if (macro_planilha, segmento_planilha) != (macro_df, segmento_df):
                self.log(
                    f"ERRO: ordem divergente na linha {i} - planilha tem "
                    f"'{macro_planilha}/{segmento_planilha}', consulta trouxe "
                    f"'{macro_sql}/{segmento_sql}' (equivale a '{macro_df}/{segmento_df}'). "
                    f"Nada foi colado. Confira a ordem das linhas da aba Funil ou o "
                    f"de-para DE_PARA_MACRO_SQL_PARA_FUNIL / DE_PARA_SEGMENTO_SQL_PARA_FUNIL."
                )
                return False

        self.log("Ordem das linhas OK.")
        return True

    def _atualizar_planilha_banco(self, df):
        """
        Etapa 2: abre a planilha do banco, cola os dados do relatório a partir
        da coluna D (MES) até a última coluna, verifica a coluna MES, alimenta
        as colunas da Produção Diária, aplica as regras de validação do banco
        e salva o arquivo. As colunas A (GESTOR), B (MACRO) e C (SEGMENTO) não
        são alteradas - permanecem com o que já estava na planilha do banco.
        Qualquer falha aqui é reportada no log, sem interromper o que já
        foi feito na etapa 1 (o relatório já foi exportado com sucesso).
        """
        self.log(f"Procurando a planilha do banco em: {PASTA_PLANILHA_BANCO}")
        caminho_atual = localizar_planilha_banco_atual(PASTA_PLANILHA_BANCO)
        if caminho_atual is None:
            nomes_procurados = " / ".join(f"'{n} -NN DU.xlsm'" for n in _todos_nomes_base_planilha_banco())
            self.log(f"ERRO: nenhum arquivo {nomes_procurados} foi encontrado nessa pasta.")
            encontrados_em_subpastas = buscar_planilha_banco_em_subpastas(PASTA_PLANILHA_BANCO)
            if encontrados_em_subpastas:
                self.log(
                    f"Dica: encontrei {len(encontrados_em_subpastas)} arquivo(s) parecido(s) em "
                    f"subpasta(s) - pode ser que tenham sido movidos por engano. Copie (não mova) "
                    f"o mais recente de volta para a pasta principal e rode de novo:"
                )
                for caminho_encontrado in encontrados_em_subpastas:
                    self.log(f"    {caminho_encontrado}")
            return False

        self.log(f"Abrindo planilha do banco: {caminho_atual}")
        try:
            wb_banco = openpyxl.load_workbook(caminho_atual, keep_vba=True)
        except Exception as e:
            self.log(f"ERRO ao abrir a planilha do banco: {e}")
            return False

        try:
            ws_banco = wb_banco["Funil"]
        except KeyError:
            self.log(
                f"ERRO: a aba 'Funil' não foi encontrada na planilha. "
                f"Abas disponíveis: {', '.join(wb_banco.sheetnames)}."
            )
            return False
        self.log("Planilha do banco aberta (aba: 'Funil').")

        linha_inicial, coluna_inicial = CELULA_INICIAL_COLAGEM
        linha_final = linha_inicial + len(df) - 1

        colunas_totais = len(df.columns)
        if colunas_totais <= QTD_COLUNAS_IGNORADAS_INICIO:
            self.log(
                f"ERRO: o resultado da consulta tem apenas {colunas_totais} coluna(s), mas "
                f"eram esperadas pelo menos {QTD_COLUNAS_IGNORADAS_INICIO + 1} "
                f"(GESTOR, MACRO, SEGMENTO + dados a partir de MES)."
            )
            return False

        if not self._conferir_ordem_linhas(ws_banco, df, linha_inicial):
            return False

        df_para_colar = df.iloc[:, QTD_COLUNAS_IGNORADAS_INICIO:]
        coluna_letra_final = openpyxl.utils.get_column_letter(
            coluna_inicial + len(df_para_colar.columns) - 1
        )
        self.log(
            f"Colando {len(df_para_colar)} linha(s) de dados a partir da coluna MES "
            f"(D{linha_inicial}:{coluna_letra_final}{linha_final}). "
            f"Colunas GESTOR, MACRO e SEGMENTO (A:C) permanecem intactas."
        )
        for offset_linha, linha in enumerate(df_para_colar.itertuples(index=False)):
            for offset_coluna, valor in enumerate(linha):
                ws_banco.cell(
                    row=linha_inicial + offset_linha,
                    column=coluna_inicial + offset_coluna,
                    value=valor,
                )

        self.log("Verificando a coluna D (MES)...")
        hoje = datetime.date.today()
        mes_referencia = determinar_mes_referencia(self.nome_rotina, hoje)
        if mes_referencia != datetime.date(hoje.year, hoje.month, 1):
            self.log(
                f"  Mês esperado para esta rotina: {mes_referencia.strftime('%B/%Y')} "
                f"(rotina de fechamento do mês anterior - não é o mês corrente)."
            )
        houve_correcao = False
        for i in range(linha_inicial, linha_final + 1):
            celula_mes = ws_banco.cell(row=i, column=COLUNA_MES_COLAGEM)
            valor_d = celula_mes.value
            data_convertida = interpretar_valor_como_data(valor_d)

            bate_com_esperado = (
                data_convertida is not None
                and data_convertida.month == mes_referencia.month
                and data_convertida.year == mes_referencia.year
            )

            celula_mes.number_format = "mmm/yy"

            if bate_com_esperado:
                celula_mes.value = data_convertida
                self.log(f"  Linha {i}: mês OK ({valor_d} -> {data_convertida.strftime('%d/%m/%Y')}).")
            else:
                celula_mes.value = mes_referencia
                houve_correcao = True
                if data_convertida is None:
                    self.log(f"  Linha {i}: valor '{valor_d}' não pôde ser interpretado. Corrigido para {mes_referencia.strftime('%d/%m/%Y')}.")
                else:
                    self.log(
                        f"  Linha {i}: mês divergente ('{valor_d}' -> {data_convertida.strftime('%d/%m/%Y')}, "
                        f"esperado {mes_referencia.strftime('%m/%Y')}). "
                        f"Corrigido para {mes_referencia.strftime('%d/%m/%Y')}."
                    )

        if houve_correcao:
            self.log("Uma ou mais linhas da coluna MES foram corrigidas para o mês esperado desta rotina.")

        self.log("Calculando o último dia útil (considerando fins de semana e feriados)...")
        dia_util_referencia, numero_dia_util = obter_ultimo_dia_util_e_numero()

        self.log(
            f"Último dia útil: {dia_util_referencia.strftime('%d/%m/%Y')} "
            f"({dia_util_referencia.strftime('%A')}) -> {numero_dia_util}º dia útil do mês."
        )
        for i in range(linha_inicial, linha_final + 1):
            ws_banco.cell(row=i, column=COLUNA_DIA_UTIL_COLAGEM, value=numero_dia_util)
        self.log(f"Coluna E (DIA ÚTIL) preenchida com {numero_dia_util} em todas as linhas.")

        aplicar_formato_moeda(ws_banco, linha_inicial, linha_final, COLUNAS_MOEDA_LETRAS)
        self.log(
            f"Formato de moeda (R$) aplicado nas colunas: {', '.join(COLUNAS_MOEDA_LETRAS)} "
            f"(CARTEIRA/BASE, $ DISCAGENS, $ ALÔ, $ CPC, $ CPC NOVO)."
        )

        linha_final_validacao = linha_inicial + QTD_LINHAS_FUNIL - 1

        # 1) Produção Diária primeiro: as regras abaixo dependem de S (QTD
        #    PROPOSTAS) e T ($ PROPOSTA MOVIMENTADAS).
        self._alimentar_colunas_producao_diaria(ws_banco, linha_inicial, linha_final_validacao)

        # 2) Cascata do funil, de baixo para cima: propostas -> CPC -> ALO -> discados.
        #    Cada regra só AUMENTA a etapa de cima do funil, então rodando nesta
        #    ordem uma correção nunca desfaz a anterior.
        self._corrigir_regra_propostas_cpc(ws_banco, linha_inicial, linha_final_validacao)       # QTD PROPOSTAS <= QTD CPC + QTD CPC NOVO
        self._corrigir_regra_proposta_valor_cpc(ws_banco, linha_inicial, linha_final_validacao)  # $ PROPOSTA MOV <= $ CPC + $ CPC NOVO
        self._corrigir_regra_qtd_cpc_alo(ws_banco, linha_inicial, linha_final_validacao)         # QTD CPC + QTD CPC NOVO <= QTD CLIENTES ALO
        self._corrigir_regra_cpc_alo(ws_banco, linha_inicial, linha_final_validacao)             # $ CPC + $ CPC NOVO <= $ ALÔ
        self._corrigir_regra_qtd_alo_discados(ws_banco, linha_inicial, linha_final_validacao)    # QTD CLIENTES ALO <= QTD CLIENTES DISCADOS

        nome_novo = montar_nome_planilha_banco(numero_dia_util)
        caminho_novo = os.path.join(PASTA_PLANILHA_BANCO, nome_novo)

        self.log(f"Salvando a planilha do banco como: {caminho_novo}")
        try:
            wb_banco.save(caminho_novo)
        except PermissionError:
            self.log(
                "ERRO ao salvar a planilha do banco: sem permissão de escrita ou o arquivo está "
                "aberto no Excel. Feche o arquivo e tente novamente."
            )
            return False
        except Exception as e:
            self.log(f"ERRO ao salvar a planilha do banco: {e}")
            return False

        self.log("Planilha do banco atualizada e salva com sucesso!")

        # Remove o relatório intermediário (Funil_AAAA-MM-DD.xlsx) - ele
        # só serviu para colar os dados na planilha do banco; não precisa ficar
        # na pasta depois que o processo todo termina com sucesso.
        try:
            if self.caminho_saida and os.path.isfile(self.caminho_saida):
                os.remove(self.caminho_saida)
                self.log(f"Relatório intermediário removido: {self.caminho_saida}")
        except Exception as e:
            self.log(f"Aviso: não foi possível remover o relatório intermediário: {e}")

        if os.path.normcase(caminho_novo) != os.path.normcase(caminho_atual):
            self.log(
                f"Observação: o arquivo original '{os.path.basename(caminho_atual)}' ainda existe "
                f"na pasta com os dados antigos. Apague-o manualmente se não precisar mais dele."
            )

        return True

    def _localizar_coluna_por_cabecalho(self, ws_banco, nome_cabecalho, linha_cabecalho=1):
        """Retorna o índice da coluna cujo cabeçalho (linha 1) bate com o nome informado, ou None."""
        alvo = _normalizar_texto(nome_cabecalho)
        for celula in ws_banco[linha_cabecalho]:
            if _normalizar_texto(celula.value) == alvo:
                return celula.column
        return None

    def _corrigir_regra_cpc_alo(self, ws_banco, linha_inicial, linha_final):
        """
        Reproduz a validação da planilha do banco: '$ CPC' (coluna P) +
        '$ CPC NOVO' (coluna R) não pode ser maior que '$ ALÓ' (coluna N).
        Essa validação normalmente só é checada pelo Excel/VBA ao salvar
        manualmente - como salvamos via openpyxl, ela não dispara sozinha,
        então a checamos aqui e corrigimos automaticamente '$ ALÓ' para a
        soma das duas colunas quando a regra é violada.
        """
        coluna_alo = openpyxl.utils.column_index_from_string(COLUNA_ALO_LETRA)
        coluna_cpc = openpyxl.utils.column_index_from_string(COLUNA_CPC_LETRA)
        coluna_cpc_novo = openpyxl.utils.column_index_from_string(COLUNA_CPC_NOVO_LETRA)

        self.log(
            f"Verificando regra: '$ CPC' ({COLUNA_CPC_LETRA}) + '$ CPC NOVO' ({COLUNA_CPC_NOVO_LETRA}) "
            f"não pode ser maior que '$ ALÓ' ({COLUNA_ALO_LETRA})..."
        )

        total_corrigidas = 0
        for i in range(linha_inicial, linha_final + 1):
            celula_cpc = ws_banco.cell(row=i, column=coluna_cpc)
            celula_cpc_novo = ws_banco.cell(row=i, column=coluna_cpc_novo)
            celula_alo = ws_banco.cell(row=i, column=coluna_alo)

            try:
                valor_cpc = float(celula_cpc.value or 0)
                valor_cpc_novo = float(celula_cpc_novo.value or 0)
                valor_alo = float(celula_alo.value or 0)
            except (TypeError, ValueError):
                self.log(
                    f"  Linha {i}: não foi possível validar a regra (valores não numéricos "
                    f"em {COLUNA_CPC_LETRA}/{COLUNA_CPC_NOVO_LETRA}/{COLUNA_ALO_LETRA})."
                )
                continue

            soma = valor_cpc + valor_cpc_novo
            if soma > valor_alo:
                self.log(
                    f"  Linha {i}: fora da regra ('$ CPC' {valor_cpc:g} + '$ CPC NOVO' {valor_cpc_novo:g} "
                    f"= {soma:g} > '$ ALÓ' {valor_alo:g}). Corrigindo '$ ALÓ' para {soma:g}."
                )
                celula_alo.value = soma
                total_corrigidas += 1

        if total_corrigidas:
            self.log(
                f"{total_corrigidas} linha(s) tiveram a coluna '$ ALÓ' corrigida para respeitar a regra "
                f"de validação (evita o erro de salvamento no Excel)."
            )
        else:
            self.log("Nenhuma linha violou a regra '$ CPC' + '$ CPC NOVO' <= '$ ALÓ'.")

    def _corrigir_regra_qtd_cpc_alo(self, ws_banco, linha_inicial, linha_final):
        """
        Regra equivalente a '_corrigir_regra_cpc_alo', mas para as colunas de
        QUANTIDADE (contagem de clientes), não de valor monetário: 'QTD CPC'
        (coluna O) + 'QTD CPC NOVO' (coluna Q) não pode ser maior que
        'QTD CLIENTES ALO' (coluna M). Se violar, corrigimos automaticamente
        'QTD CLIENTES ALO' para a soma das duas colunas - mesma lógica de
        segurança usada na regra de valores, aplicada às quantidades.
        """
        coluna_qtd_alo = openpyxl.utils.column_index_from_string(COLUNA_QTD_CLIENTES_ALO_LETRA)
        coluna_qtd_cpc = openpyxl.utils.column_index_from_string(COLUNA_QTD_CPC_LETRA)
        coluna_qtd_cpc_novo = openpyxl.utils.column_index_from_string(COLUNA_QTD_CPC_NOVO_LETRA)

        self.log(
            f"Verificando regra: 'QTD CPC' ({COLUNA_QTD_CPC_LETRA}) + 'QTD CPC NOVO' "
            f"({COLUNA_QTD_CPC_NOVO_LETRA}) não pode ser maior que 'QTD CLIENTES ALO' "
            f"({COLUNA_QTD_CLIENTES_ALO_LETRA})..."
        )

        total_corrigidas = 0
        for i in range(linha_inicial, linha_final + 1):
            celula_qtd_cpc = ws_banco.cell(row=i, column=coluna_qtd_cpc)
            celula_qtd_cpc_novo = ws_banco.cell(row=i, column=coluna_qtd_cpc_novo)
            celula_qtd_alo = ws_banco.cell(row=i, column=coluna_qtd_alo)

            try:
                valor_qtd_cpc = float(celula_qtd_cpc.value or 0)
                valor_qtd_cpc_novo = float(celula_qtd_cpc_novo.value or 0)
                valor_qtd_alo = float(celula_qtd_alo.value or 0)
            except (TypeError, ValueError):
                self.log(
                    f"  Linha {i}: não foi possível validar a regra (valores não numéricos "
                    f"em {COLUNA_QTD_CPC_LETRA}/{COLUNA_QTD_CPC_NOVO_LETRA}/{COLUNA_QTD_CLIENTES_ALO_LETRA})."
                )
                continue

            soma = valor_qtd_cpc + valor_qtd_cpc_novo
            if soma > valor_qtd_alo:
                # Quantidades são sempre inteiras (vêm de COUNT/COUNT DISTINCT no
                # SQL) - grava como int para não deixar "3.0" na célula.
                soma_gravada = int(soma) if soma.is_integer() else soma
                self.log(
                    f"  Linha {i}: fora da regra ('QTD CPC' {valor_qtd_cpc:g} + 'QTD CPC NOVO' "
                    f"{valor_qtd_cpc_novo:g} = {soma:g} > 'QTD CLIENTES ALO' {valor_qtd_alo:g}). "
                    f"Corrigindo 'QTD CLIENTES ALO' para {soma:g}."
                )
                celula_qtd_alo.value = soma_gravada
                total_corrigidas += 1

        if total_corrigidas:
            self.log(
                f"{total_corrigidas} linha(s) tiveram a coluna 'QTD CLIENTES ALO' corrigida para "
                f"respeitar a regra de validação (quantidades)."
            )
        else:
            self.log("Nenhuma linha violou a regra 'QTD CPC' + 'QTD CPC NOVO' <= 'QTD CLIENTES ALO'.")

    def _corrigir_regra_qtd_alo_discados(self, ws_banco, linha_inicial, linha_final):
        """
        Regra do banco: 'QTD CLIENTES ALO' (M) não pode ser maior que
        'QTD CLIENTES DISCADOS' (localizada pelo cabeçalho da linha 1). Se
        violar, 'QTD CLIENTES DISCADOS' = 'QTD CLIENTES ALO'.
        Deve ser a ÚLTIMA regra de quantidade da cascata, pois o ALO pode ter
        sido aumentado pelas regras anteriores.
        """
        coluna_alo = openpyxl.utils.column_index_from_string(COLUNA_QTD_CLIENTES_ALO_LETRA)
        coluna_discados = self._localizar_coluna_por_cabecalho(ws_banco, CABECALHO_QTD_CLIENTES_DISCADOS)
        if coluna_discados is None:
            self.log(
                f"ERRO: cabeçalho '{CABECALHO_QTD_CLIENTES_DISCADOS}' não encontrado na linha 1 da "
                f"aba Funil - regra ALO x DISCADOS não verificada."
            )
            return
        letra_discados = openpyxl.utils.get_column_letter(coluna_discados)

        self.log(
            f"Verificando regra: 'QTD CLIENTES ALO' ({COLUNA_QTD_CLIENTES_ALO_LETRA}) não pode ser "
            f"maior que 'QTD CLIENTES DISCADOS' ({letra_discados})..."
        )

        total_corrigidas = 0
        for i in range(linha_inicial, linha_final + 1):
            celula_alo = ws_banco.cell(row=i, column=coluna_alo)
            celula_discados = ws_banco.cell(row=i, column=coluna_discados)

            try:
                valor_alo = float(celula_alo.value or 0)
                valor_discados = float(celula_discados.value or 0)
            except (TypeError, ValueError):
                self.log(
                    f"  Linha {i}: não foi possível validar a regra (valores não numéricos "
                    f"em {COLUNA_QTD_CLIENTES_ALO_LETRA}/{letra_discados})."
                )
                continue

            if valor_alo > valor_discados:
                novo = int(valor_alo) if valor_alo.is_integer() else valor_alo
                self.log(
                    f"  Linha {i}: fora da regra ('QTD CLIENTES ALO' {valor_alo:g} > "
                    f"'QTD CLIENTES DISCADOS' {valor_discados:g}). Corrigindo DISCADOS para {novo}."
                )
                celula_discados.value = novo
                total_corrigidas += 1

        if total_corrigidas:
            self.log(f"{total_corrigidas} linha(s) tiveram 'QTD CLIENTES DISCADOS' corrigida.")
        else:
            self.log("Nenhuma linha violou a regra 'QTD CLIENTES ALO' <= 'QTD CLIENTES DISCADOS'.")

    def _zerar_colunas_producao_diaria(self, ws_banco, linha_inicial, linha_final, motivo):
        """
        Zera as colunas S a Y (QTD PROPOSTAS, $ PROPOSTA MOVIMENTADAS, QTD
        APROVAÇÃO, $ APROVAÇÃO, PAGOS, CASH NOVO, CONTÁBIL) nas linhas do
        Funil. Chamada sempre que a apuração da Produção Diária é pulada
        (arquivo não encontrado, cópia ou leitura com falha) - sem isso, as
        células ficariam com o que já estava salvo ali (podendo ser dado de
        um dia/mês anterior, dando a falsa impressão de ser atual).
        """
        colunas = [
            COLUNA_QTD_PROPOSTAS_LETRA, COLUNA_PROPOSTA_MOVIMENTADA_LETRA,
            COLUNA_QTD_APROVACAO_LETRA, COLUNA_APROVACAO_VALOR_LETRA,
            COLUNA_PAGOS_LETRA, COLUNA_CASH_NOVO_LETRA, COLUNA_CONTABIL_LETRA,
        ]
        for letra in colunas:
            coluna = openpyxl.utils.column_index_from_string(letra)
            for i in range(linha_inicial, linha_final + 1):
                ws_banco.cell(row=i, column=coluna, value=0)
        self.log(
            f"[Produção Diária] Colunas S a Y zeradas nas linhas {linha_inicial}-{linha_final} "
            f"({motivo})."
        )

    def _alimentar_colunas_producao_diaria(self, ws_banco, linha_inicial, linha_final):
        """
        Cria uma cópia temporária do arquivo de Produção Diária mais recente
        (já localizado no início da execução), apura QTD PROPOSTAS, $ PROPOSTA
        MOVIMENTADAS, QTD APROVAÇÃO, $ APROVAÇÃO, PAGOS, CASH NOVO e CONTÁBIL
        por MACRO + SEGMENTO, e grava nas colunas S a Y da planilha do banco.

        Qualquer falha nesta etapa (arquivo não localizado, cópia ou leitura
        com erro) é registrada no log; as colunas S a Y são ZERADAS (nunca
        deixadas com um valor antigo/de outro mês) e o restante da planilha
        do banco continua sendo salvo normalmente.
        """
        try:
            self.log("Iniciando apuração das colunas de propostas (Produção Diária)...")

            if not self.caminho_producao_diaria:
                self.log(
                    "[Produção Diária] Nenhum arquivo de Produção Diária disponível para esta "
                    "execução (ex: mês corrente ainda sem nenhum arquivo gerado)."
                )
                self._zerar_colunas_producao_diaria(
                    ws_banco, linha_inicial, linha_final, motivo="nenhum arquivo localizado"
                )
                return

            caminho_copia = criar_copia_temporaria_producao_diaria(
                self.caminho_producao_diaria, PASTA_COPIA_TEMP_PRODUCAO_DIARIA, log_callback=self.log
            )
            if caminho_copia is None:
                self.log("[Produção Diária] Não foi possível criar a cópia temporária.")
                self._zerar_colunas_producao_diaria(
                    ws_banco, linha_inicial, linha_final, motivo="falha ao copiar o arquivo"
                )
                return

            try:
                registros = carregar_registros_producao_diaria(caminho_copia, log_callback=self.log)
                if registros is None:
                    self.log("[Produção Diária] Falha ao ler a cópia temporária.")
                    self._zerar_colunas_producao_diaria(
                        ws_banco, linha_inicial, linha_final, motivo="falha ao ler o arquivo"
                    )
                    return

                col_qtd_propostas = openpyxl.utils.column_index_from_string(COLUNA_QTD_PROPOSTAS_LETRA)
                col_proposta_mov = openpyxl.utils.column_index_from_string(COLUNA_PROPOSTA_MOVIMENTADA_LETRA)
                col_qtd_aprovacao = openpyxl.utils.column_index_from_string(COLUNA_QTD_APROVACAO_LETRA)
                col_aprovacao_valor = openpyxl.utils.column_index_from_string(COLUNA_APROVACAO_VALOR_LETRA)
                col_pagos = openpyxl.utils.column_index_from_string(COLUNA_PAGOS_LETRA)
                col_cash_novo = openpyxl.utils.column_index_from_string(COLUNA_CASH_NOVO_LETRA)
                col_contabil = openpyxl.utils.column_index_from_string(COLUNA_CONTABIL_LETRA)

                for i in range(linha_inicial, linha_final + 1):
                    macro = ws_banco.cell(row=i, column=COLUNA_MACRO_BANCO).value
                    segmento = ws_banco.cell(row=i, column=COLUNA_SEGMENTO_BANCO).value

                    metricas = apurar_metricas_macro_segmento(registros, macro, segmento)

                    if metricas["qtd_propostas"] == 0:
                        self.log(
                            f"  Linha {i} (MACRO='{macro}', SEGMENTO='{segmento}'): nenhuma proposta "
                            f"encontrada na Produção Diária para essa combinação. Colunas preenchidas com 0."
                        )

                    ws_banco.cell(row=i, column=col_qtd_propostas, value=metricas["qtd_propostas"])
                    ws_banco.cell(row=i, column=col_proposta_mov, value=metricas["proposta_movimentada"])
                    ws_banco.cell(row=i, column=col_qtd_aprovacao, value=metricas["qtd_aprovacao"])
                    ws_banco.cell(row=i, column=col_aprovacao_valor, value=metricas["aprovacao_valor"])
                    ws_banco.cell(row=i, column=col_pagos, value=metricas["pagos"])
                    ws_banco.cell(row=i, column=col_cash_novo, value=metricas["cash_novo"])
                    ws_banco.cell(row=i, column=col_contabil, value=metricas["contabil"])

                    self.log(
                        f"  Linha {i}: QTD PROPOSTAS={metricas['qtd_propostas']}, "
                        f"$ PROPOSTA MOVIMENTADAS={metricas['proposta_movimentada']:.2f}, "
                        f"QTD APROVAÇÃO={metricas['qtd_aprovacao']}, "
                        f"$ APROVAÇÃO={metricas['aprovacao_valor']:.2f}, "
                        f"PAGOS={metricas['pagos']}, "
                        f"CASH NOVO={metricas['cash_novo']:.2f}, "
                        f"CONTÁBIL={metricas['contabil']:.2f}."
                    )

                self.log("Colunas de propostas (S a Y) preenchidas com sucesso.")

                colunas_moeda_producao = [
                    COLUNA_PROPOSTA_MOVIMENTADA_LETRA,  # $ PROPOSTA MOVIMENTADAS
                    COLUNA_APROVACAO_VALOR_LETRA,       # $ APROVAÇÃO
                    COLUNA_CASH_NOVO_LETRA,             # CASH NOVO
                    COLUNA_CONTABIL_LETRA,              # CONTÁBIL
                ]
                aplicar_formato_moeda(ws_banco, linha_inicial, linha_final, colunas_moeda_producao)
                self.log(
                    f"Formato de moeda (R$) aplicado nas colunas: {', '.join(colunas_moeda_producao)} "
                    f"($ PROPOSTA MOVIMENTADAS, $ APROVAÇÃO, CASH NOVO, CONTÁBIL)."
                )

            finally:
                try:
                    os.remove(caminho_copia)
                    self.log(f"[Produção Diária] Cópia temporária removida: {caminho_copia}")
                except Exception as e:
                    self.log(f"[Produção Diária] Aviso: não foi possível remover a cópia temporária: {e}")

        except Exception as e:
            self.log(
                f"[Produção Diária] ERRO inesperado ao apurar colunas de propostas: {e}. "
                f"Etapa pulada - o restante do relatório segue normalmente."
            )
            try:
                self._zerar_colunas_producao_diaria(
                    ws_banco, linha_inicial, linha_final, motivo="erro inesperado"
                )
            except Exception:
                pass

    def _corrigir_regra_propostas_cpc(self, ws_banco, linha_inicial, linha_final):
        """
        Regra de validação da planilha do banco: 'QTD PROPOSTAS' (coluna S,
        vinda da Produção Diária) não pode ser maior que a soma de 'QTD CPC'
        (coluna O) com 'QTD CPC NOVO' (coluna Q) - não é possível ter mais
        propostas enviadas do que clientes com quem houve CPC.

        Precisa rodar DEPOIS de _alimentar_colunas_producao_diaria, já que
        depende do valor de QTD PROPOSTAS recém-calculado ali - antes disso a
        célula pode estar vazia ou com um valor de outra execução.

        Se violar, corrigimos automaticamente 'QTD CPC' (não 'QTD CPC NOVO')
        para que a soma bata com 'QTD PROPOSTAS':
            QTD CPC = QTD PROPOSTAS - QTD CPC NOVO
        """
        coluna_propostas = openpyxl.utils.column_index_from_string(COLUNA_QTD_PROPOSTAS_LETRA)
        coluna_cpc = openpyxl.utils.column_index_from_string(COLUNA_QTD_CPC_LETRA)
        coluna_cpc_novo = openpyxl.utils.column_index_from_string(COLUNA_QTD_CPC_NOVO_LETRA)

        self.log(
            f"Verificando regra: 'QTD PROPOSTAS' ({COLUNA_QTD_PROPOSTAS_LETRA}) não pode ser maior "
            f"que 'QTD CPC' ({COLUNA_QTD_CPC_LETRA}) + 'QTD CPC NOVO' ({COLUNA_QTD_CPC_NOVO_LETRA})..."
        )

        total_corrigidas = 0
        for i in range(linha_inicial, linha_final + 1):
            celula_propostas = ws_banco.cell(row=i, column=coluna_propostas)
            celula_cpc = ws_banco.cell(row=i, column=coluna_cpc)
            celula_cpc_novo = ws_banco.cell(row=i, column=coluna_cpc_novo)

            try:
                valor_propostas = float(celula_propostas.value or 0)
                valor_cpc = float(celula_cpc.value or 0)
                valor_cpc_novo = float(celula_cpc_novo.value or 0)
            except (TypeError, ValueError):
                self.log(
                    f"  Linha {i}: não foi possível validar a regra (valores não numéricos "
                    f"em {COLUNA_QTD_PROPOSTAS_LETRA}/{COLUNA_QTD_CPC_LETRA}/{COLUNA_QTD_CPC_NOVO_LETRA})."
                )
                continue

            soma_cpc = valor_cpc + valor_cpc_novo
            if valor_propostas > soma_cpc:
                novo_cpc = valor_propostas - valor_cpc_novo
                if novo_cpc < 0:
                    # Caso raríssimo: 'QTD CPC NOVO' sozinho já é maior que
                    # 'QTD PROPOSTAS'. Não faz sentido gravar CPC negativo -
                    # zera e avisa, em vez de gravar um valor sem sentido.
                    self.log(
                        f"  Linha {i}: AVISO - 'QTD CPC NOVO' ({valor_cpc_novo:g}) sozinho já "
                        f"excede 'QTD PROPOSTAS' ({valor_propostas:g}); não é possível corrigir "
                        f"'QTD CPC' para um valor negativo. Gravando 'QTD CPC' = 0 e mantendo o "
                        f"alerta - verifique manualmente esta linha."
                    )
                    novo_cpc = 0
                novo_cpc_gravado = int(novo_cpc) if float(novo_cpc).is_integer() else novo_cpc
                self.log(
                    f"  Linha {i}: fora da regra ('QTD PROPOSTAS' {valor_propostas:g} > 'QTD CPC' "
                    f"{valor_cpc:g} + 'QTD CPC NOVO' {valor_cpc_novo:g} = {soma_cpc:g}). "
                    f"Corrigindo 'QTD CPC' para {novo_cpc_gravado} (mantendo 'QTD CPC NOVO' como está)."
                )
                celula_cpc.value = novo_cpc_gravado
                total_corrigidas += 1

        if total_corrigidas:
            self.log(
                f"{total_corrigidas} linha(s) tiveram a coluna 'QTD CPC' corrigida para respeitar "
                f"a regra de validação (propostas x CPC)."
            )
        else:
            self.log("Nenhuma linha violou a regra 'QTD PROPOSTAS' <= 'QTD CPC' + 'QTD CPC NOVO'.")

    def _corrigir_regra_proposta_valor_cpc(self, ws_banco, linha_inicial, linha_final):
        """
        Regra do banco: '$ PROPOSTA MOVIMENTADAS' (T) não pode ser maior que
        '$ CPC' (P) + '$ CPC NOVO' (R). Mesma lógica de _corrigir_regra_propostas_cpc,
        mas em valor: se violar, '$ CPC' = '$ PROPOSTA MOVIMENTADAS' - '$ CPC NOVO'.
        Precisa rodar DEPOIS de _alimentar_colunas_producao_diaria.
        """
        coluna_prop = openpyxl.utils.column_index_from_string(COLUNA_PROPOSTA_MOVIMENTADA_LETRA)
        coluna_cpc = openpyxl.utils.column_index_from_string(COLUNA_CPC_LETRA)
        coluna_cpc_novo = openpyxl.utils.column_index_from_string(COLUNA_CPC_NOVO_LETRA)

        self.log(
            f"Verificando regra: '$ PROPOSTA MOVIMENTADAS' ({COLUNA_PROPOSTA_MOVIMENTADA_LETRA}) não pode "
            f"ser maior que '$ CPC' ({COLUNA_CPC_LETRA}) + '$ CPC NOVO' ({COLUNA_CPC_NOVO_LETRA})..."
        )

        total_corrigidas = 0
        for i in range(linha_inicial, linha_final + 1):
            celula_prop = ws_banco.cell(row=i, column=coluna_prop)
            celula_cpc = ws_banco.cell(row=i, column=coluna_cpc)
            celula_cpc_novo = ws_banco.cell(row=i, column=coluna_cpc_novo)

            try:
                valor_prop = float(celula_prop.value or 0)
                valor_cpc = float(celula_cpc.value or 0)
                valor_cpc_novo = float(celula_cpc_novo.value or 0)
            except (TypeError, ValueError):
                self.log(
                    f"  Linha {i}: não foi possível validar a regra (valores não numéricos "
                    f"em {COLUNA_PROPOSTA_MOVIMENTADA_LETRA}/{COLUNA_CPC_LETRA}/{COLUNA_CPC_NOVO_LETRA})."
                )
                continue

            soma_cpc = valor_cpc + valor_cpc_novo
            if round(valor_prop, 2) > round(soma_cpc, 2):
                novo_cpc = round(max(valor_prop - valor_cpc_novo, 0), 2)
                self.log(
                    f"  Linha {i}: fora da regra ('$ PROPOSTA MOVIMENTADAS' {valor_prop:.2f} > "
                    f"'$ CPC' {valor_cpc:.2f} + '$ CPC NOVO' {valor_cpc_novo:.2f} = {soma_cpc:.2f}). "
                    f"Corrigindo '$ CPC' para {novo_cpc:.2f}."
                )
                celula_cpc.value = novo_cpc
                total_corrigidas += 1

        if total_corrigidas:
            self.log(f"{total_corrigidas} linha(s) tiveram '$ CPC' corrigido (propostas x CPC, valor).")
        else:
            self.log("Nenhuma linha violou a regra '$ PROPOSTA MOVIMENTADAS' <= '$ CPC' + '$ CPC NOVO'.")

    def forcar_cancelamento(self):
        """Tenta interromper a execução fechando a conexão na marra."""
        self.cancel_event.set()
        if self.conexao is not None:
            try:
                self.conexao.close()
            except Exception:
                pass


# ─────────────────────────────────────────────────── modo demonstração
def executar_demo(nome_rotina=None, imprimir=print):
    """
    Roda a etapa da planilha (colagem, Produção Diária e regras) sobre a pasta
    de exemplo, com o resultado fictício de demo.py no lugar da consulta ao
    banco. Devolve True se a planilha foi salva.
    """
    import queue
    import demo
    from queries import QUERIES

    nome_rotina = nome_rotina or next(iter(QUERIES))
    fila = queue.Queue()
    worker = RelatorioWorker(
        sql=QUERIES[nome_rotina],
        caminho_saida=None,
        log_queue=fila,
        stop_event=threading.Event(),
        cancel_event=threading.Event(),
        nome_rotina=nome_rotina,
    )
    referencia = determinar_mes_referencia(nome_rotina) if nome_rotina == NOME_ROTINA_PRIMEIRO_DIA else None
    worker.caminho_producao_diaria, _ = localizar_producao_diaria_mais_recente(
        PASTA_BASE_PRODUCAO_DIARIA, NOMES_BASE_PRODUCAO_DIARIA, log_callback=worker.log, referencia=referencia,
    )
    ok = worker._atualizar_planilha_banco(demo.resultado_consulta(nome_rotina))
    while not fila.empty():
        imprimir(fila.get())
    return ok


if __name__ == "__main__":
    import argparse
    from queries import QUERIES

    parser = argparse.ArgumentParser(description="Relatório Funil - núcleo da automação")
    parser.add_argument("--demo", action="store_true",
                        help="roda a etapa da planilha com dados fictícios, sem banco e sem janela")
    parser.add_argument("--rotina", choices=["diaria", "primeiro-dia"], default="diaria")
    args = parser.parse_args()
    if not args.demo:
        parser.error("use --demo, ou abra a janela com: python app_relatorios.py")
    rotina = NOME_ROTINA_PRIMEIRO_DIA if args.rotina == "primeiro-dia" else next(iter(QUERIES))
    raise SystemExit(0 if executar_demo(rotina) else 1)
