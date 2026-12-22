# -*- coding: utf-8 -*-
"""
Consultas das rotinas do Relatório Funil (banco de cobrança, MySQL).

As duas rotinas devolvem as MESMAS colunas, na MESMA ordem (a automação cola
a partir da coluna D por posição). A diferença entre elas é só o período:
- Rotina Diária: mês corrente (month-to-date).
- Rotina do 1º Dia: mês anterior completo (fechamento).

Os acionamentos são agregados por cadastro ANTES do join com a carteira, para
que o saldo de cada contrato seja somado uma única vez (sem multiplicar pelo
número de ligações).

O mapeamento de MACRO/SEGMENTO aceita as duas codificações do cadastro:
- antiga: INTERIOR_SP / GRANDE_SP, EMPRESAS_1 / EMPRESAS_2
- nova:   SP Interior / SP Capital / SP Metropolitana, B1 / B2
(Grande SP = SP Capital + SP Metropolitana.)

{COD_CLIENTE} (carteira no sistema de cobrança) e {ESCRITORIO} (coluna F da
planilha) são preenchidos com os valores de config.py. Os nomes dos gestores
são fictícios.
"""

SQL_ROTINA_DIARIA = """
WITH
base_cad AS (
    SELECT
        cad.cod_cli,
        cad.cod_cad,
        TRIM(cad.nmcont) AS nmcont,
        CASE
            WHEN UPPER(REPLACE(TRIM(cad.infoad2), '_', ' ')) IN ('SP INTERIOR', 'INTERIOR SP')
                THEN 'INTERIOR_SP'
            WHEN UPPER(REPLACE(TRIM(cad.infoad2), '_', ' ')) IN ('SP CAPITAL', 'SP METROPOLITANA', 'GRANDE SP')
                THEN 'GRANDE_SP'
            ELSE cad.infoad2
        END AS MACRO_LABEL,
        CASE
            WHEN UPPER(TRIM(cad.infoad4)) IN ('B1', 'EMPRESAS_1') THEN 'B1'
            WHEN UPPER(TRIM(cad.infoad4)) IN ('B2', 'EMPRESAS_2') THEN 'B2'
            ELSE cad.infoad4
        END AS SEGMENTO,
        CASE
            WHEN UPPER(TRIM(cad.infoad4)) IN ('B1', 'EMPRESAS_1') THEN 'Gestor Exemplo 1'
            WHEN UPPER(TRIM(cad.infoad4)) IN ('B2', 'EMPRESAS_2') THEN 'Gestor Exemplo 2'
            ELSE 'Outros'
        END AS GESTOR
    FROM cadastros_tb cad
    WHERE cad.cod_cli = {COD_CLIENTE}
      AND cad.stcli IN ('ATI','JUR')
),

-- Acionamentos do mês corrente, JÁ AGREGADOS por cadastro (1 linha por cod_cad -> sem fan-out)
hist_mes AS (
    SELECT
        ht.cod_cli AS cod_cad,
        COUNT(*) AS qtd_discagens,
        SUM(pes.descr IN ('Atendimento Alo','ATENDIMENTO CPC','PROPOSTA','ACORDO')) AS qtd_alo,
        MAX(pes.descr IN ('Atendimento Alo','ATENDIMENTO CPC','PROPOSTA','ACORDO')) AS teve_alo,
        MAX(pes.descr IN ('ATENDIMENTO CPC','PROPOSTA','ACORDO')) AS teve_cpc
    FROM hist_tb ht
    INNER JOIN pesquisa_tb pes ON pes.cod = ht.numproc
    WHERE ht.data_at >= DATE_FORMAT(CURDATE(), '%Y-%m-01')
      AND ht.data_at <= CURDATE()
      AND ht.ocorr IN (1261,1262,1263,1264)
    GROUP BY ht.cod_cli
),

-- Contratos com CPC nos 3 meses anteriores ao mês corrente
cpc_3_meses_anteriores AS (
    SELECT DISTINCT c.nmcont
    FROM base_cad c
    INNER JOIN hist_tb ht ON ht.cod_cli = c.cod_cad
    INNER JOIN pesquisa_tb pes ON pes.cod = ht.numproc
    WHERE ht.data_at >= DATE_FORMAT(CURDATE() - INTERVAL 3 MONTH, '%Y-%m-01')
      AND ht.data_at <  DATE_FORMAT(CURDATE(), '%Y-%m-01')
      AND pes.descr IN ('ATENDIMENTO CPC','PROPOSTA','ACORDO')
      AND ht.ocorr IN (1261,1262,1263,1264)
),

recebiveis AS (
    SELECT
        r.cod_cli,
        TRIM(r.nmcont) AS nmcont,
        SUM(r.vlrparc) AS vlrparc_total
    FROM receber_tb r
    WHERE r.stparc = 0
    GROUP BY r.cod_cli, TRIM(r.nmcont)
),

-- 1 linha por contrato: saldo contado UMA vez + flags de discagem/alô/CPC
contrato AS (
    SELECT
        c.GESTOR,
        c.MACRO_LABEL,
        c.SEGMENTO,
        c.nmcont,
        MAX(COALESCE(rec.vlrparc_total, 0)) AS valor,
        SUM(COALESCE(h.qtd_discagens, 0))   AS qtd_discagens,
        MAX(h.cod_cad IS NOT NULL)          AS discado,
        SUM(COALESCE(h.qtd_alo, 0))         AS qtd_alo,
        MAX(COALESCE(h.teve_alo, 0))        AS teve_alo,
        MAX(COALESCE(h.teve_cpc, 0))        AS teve_cpc
    FROM base_cad c
    LEFT JOIN hist_mes h     ON h.cod_cad = c.cod_cad
    LEFT JOIN recebiveis rec ON rec.cod_cli = c.cod_cli AND rec.nmcont = c.nmcont
    WHERE c.GESTOR IN ('Gestor Exemplo 1', 'Gestor Exemplo 2')
      AND c.MACRO_LABEL IN ('INTERIOR_SP', 'GRANDE_SP')
    GROUP BY c.GESTOR, c.MACRO_LABEL, c.SEGMENTO, c.nmcont
),

dia_util AS (
    SELECT
        CASE DAYOFWEEK(CURDATE() - INTERVAL 1 DAY)
            WHEN 1 THEN CURDATE() - INTERVAL 2 DAY
            ELSE CURDATE() - INTERVAL 1 DAY
        END AS ultimo_dia_util
)

SELECT
    ct.GESTOR,
    ct.MACRO_LABEL                                   AS MACRO,
    ct.SEGMENTO,
    MONTHNAME(CURDATE())                             AS MES,
    DAY((SELECT ultimo_dia_util FROM dia_util))      AS DIA_UTIL,
    '{ESCRITORIO}'                                  AS ESCRITORIO,

    COUNT(*)                                         AS CLIENTE,
    SUM(ct.valor)                                    AS CARTEIRA_BASE,

    SUM(ct.qtd_discagens)                            AS QTD_DISCAGENS,
    SUM(ct.discado)                                  AS QTD_CLIENTES_DISCADOS,
    SUM(CASE WHEN ct.discado = 1 THEN ct.valor ELSE 0 END)   AS DISCAGENS_VALOR,

    SUM(ct.qtd_alo)                                  AS QTD_ALO,
    SUM(ct.teve_alo)                                 AS QTD_CLIENTES_ALO,
    SUM(CASE WHEN ct.teve_alo = 1 THEN ct.valor ELSE 0 END)  AS ALO_VALOR,

    SUM(ct.teve_cpc)                                 AS QTD_CPC,
    SUM(CASE WHEN ct.teve_cpc = 1 THEN ct.valor ELSE 0 END)  AS CPC_VALOR,

    SUM(CASE WHEN ct.teve_cpc = 1 AND n3.nmcont IS NULL THEN 1 ELSE 0 END)        AS QTD_CPC_NOVO,
    SUM(CASE WHEN ct.teve_cpc = 1 AND n3.nmcont IS NULL THEN ct.valor ELSE 0 END) AS CPC_NOVO_VALOR

FROM contrato ct
LEFT JOIN cpc_3_meses_anteriores n3 ON n3.nmcont = ct.nmcont

GROUP BY
    ct.GESTOR,
    ct.MACRO_LABEL,
    ct.SEGMENTO

ORDER BY
    ct.GESTOR,
    ct.MACRO_LABEL;
"""


# Rotina do primeiro dia do mês - fecha os números do mês anterior completo
SQL_ROTINA_PRIMEIRO_DIA = """
WITH
base_cad AS (
    SELECT
        cad.cod_cli,
        cad.cod_cad,
        TRIM(cad.nmcont) AS nmcont,
        CASE
            WHEN UPPER(REPLACE(TRIM(cad.infoad2), '_', ' ')) IN ('SP INTERIOR', 'INTERIOR SP')
                THEN 'INTERIOR_SP'
            WHEN UPPER(REPLACE(TRIM(cad.infoad2), '_', ' ')) IN ('SP CAPITAL', 'SP METROPOLITANA', 'GRANDE SP')
                THEN 'GRANDE_SP'
            ELSE cad.infoad2
        END AS MACRO_LABEL,
        CASE
            WHEN UPPER(TRIM(cad.infoad4)) IN ('B1', 'EMPRESAS_1') THEN 'B1'
            WHEN UPPER(TRIM(cad.infoad4)) IN ('B2', 'EMPRESAS_2') THEN 'B2'
            ELSE cad.infoad4
        END AS SEGMENTO,
        CASE
            WHEN UPPER(TRIM(cad.infoad4)) IN ('B1', 'EMPRESAS_1') THEN 'Gestor Exemplo 1'
            WHEN UPPER(TRIM(cad.infoad4)) IN ('B2', 'EMPRESAS_2') THEN 'Gestor Exemplo 2'
            ELSE 'Outros'
        END AS GESTOR
    FROM cadastros_tb cad
    WHERE cad.cod_cli = {COD_CLIENTE}
      AND cad.stcli IN ('ATI','JUR')
),

-- MÊS ANTERIOR: acionamentos do mês anterior completo, JÁ AGREGADOS por cadastro
hist_mes AS (
    SELECT
        ht.cod_cli AS cod_cad,
        COUNT(*) AS qtd_discagens,
        SUM(pes.descr IN ('Atendimento Alo','ATENDIMENTO CPC','PROPOSTA','ACORDO')) AS qtd_alo,
        MAX(pes.descr IN ('Atendimento Alo','ATENDIMENTO CPC','PROPOSTA','ACORDO')) AS teve_alo,
        MAX(pes.descr IN ('ATENDIMENTO CPC','PROPOSTA','ACORDO')) AS teve_cpc
    FROM hist_tb ht
    INNER JOIN pesquisa_tb pes ON pes.cod = ht.numproc
    WHERE ht.data_at >= DATE_FORMAT(CURDATE() - INTERVAL 1 MONTH, '%Y-%m-01')
      AND ht.data_at <  DATE_FORMAT(CURDATE(), '%Y-%m-01')
      AND ht.ocorr IN (1261,1262,1263,1264)
    GROUP BY ht.cod_cli
),

-- MÊS ANTERIOR: CPC nos 3 meses anteriores ao mês que está sendo fechado
cpc_3_meses_anteriores AS (
    SELECT DISTINCT c.nmcont
    FROM base_cad c
    INNER JOIN hist_tb ht ON ht.cod_cli = c.cod_cad
    INNER JOIN pesquisa_tb pes ON pes.cod = ht.numproc
    WHERE ht.data_at >= DATE_FORMAT(CURDATE() - INTERVAL 4 MONTH, '%Y-%m-01')
      AND ht.data_at <  DATE_FORMAT(CURDATE() - INTERVAL 1 MONTH, '%Y-%m-01')
      AND pes.descr IN ('ATENDIMENTO CPC','PROPOSTA','ACORDO')
      AND ht.ocorr IN (1261,1262,1263,1264)
),

recebiveis AS (
    SELECT
        r.cod_cli,
        TRIM(r.nmcont) AS nmcont,
        SUM(r.vlrparc) AS vlrparc_total
    FROM receber_tb r
    WHERE r.stparc = 0
    GROUP BY r.cod_cli, TRIM(r.nmcont)
),

contrato AS (
    SELECT
        c.GESTOR,
        c.MACRO_LABEL,
        c.SEGMENTO,
        c.nmcont,
        MAX(COALESCE(rec.vlrparc_total, 0)) AS valor,
        SUM(COALESCE(h.qtd_discagens, 0))   AS qtd_discagens,
        MAX(h.cod_cad IS NOT NULL)          AS discado,
        SUM(COALESCE(h.qtd_alo, 0))         AS qtd_alo,
        MAX(COALESCE(h.teve_alo, 0))        AS teve_alo,
        MAX(COALESCE(h.teve_cpc, 0))        AS teve_cpc
    FROM base_cad c
    LEFT JOIN hist_mes h     ON h.cod_cad = c.cod_cad
    LEFT JOIN recebiveis rec ON rec.cod_cli = c.cod_cli AND rec.nmcont = c.nmcont
    WHERE c.GESTOR IN ('Gestor Exemplo 1', 'Gestor Exemplo 2')
      AND c.MACRO_LABEL IN ('INTERIOR_SP', 'GRANDE_SP')
    GROUP BY c.GESTOR, c.MACRO_LABEL, c.SEGMENTO, c.nmcont
),

dia_util AS (
    SELECT
        CASE DAYOFWEEK(CURDATE() - INTERVAL 1 DAY)
            WHEN 1 THEN CURDATE() - INTERVAL 2 DAY
            ELSE CURDATE() - INTERVAL 1 DAY
        END AS ultimo_dia_util
)

SELECT
    ct.GESTOR,
    ct.MACRO_LABEL                                   AS MACRO,
    ct.SEGMENTO,
    MONTHNAME(CURDATE() - INTERVAL 1 MONTH)          AS MES,   -- MÊS ANTERIOR
    DAY((SELECT ultimo_dia_util FROM dia_util))      AS DIA_UTIL,
    '{ESCRITORIO}'                                  AS ESCRITORIO,

    COUNT(*)                                         AS CLIENTE,
    SUM(ct.valor)                                    AS CARTEIRA_BASE,

    SUM(ct.qtd_discagens)                            AS QTD_DISCAGENS,
    SUM(ct.discado)                                  AS QTD_CLIENTES_DISCADOS,
    SUM(CASE WHEN ct.discado = 1 THEN ct.valor ELSE 0 END)   AS DISCAGENS_VALOR,

    SUM(ct.qtd_alo)                                  AS QTD_ALO,
    SUM(ct.teve_alo)                                 AS QTD_CLIENTES_ALO,
    SUM(CASE WHEN ct.teve_alo = 1 THEN ct.valor ELSE 0 END)  AS ALO_VALOR,

    SUM(ct.teve_cpc)                                 AS QTD_CPC,
    SUM(CASE WHEN ct.teve_cpc = 1 THEN ct.valor ELSE 0 END)  AS CPC_VALOR,

    SUM(CASE WHEN ct.teve_cpc = 1 AND n3.nmcont IS NULL THEN 1 ELSE 0 END)        AS QTD_CPC_NOVO,
    SUM(CASE WHEN ct.teve_cpc = 1 AND n3.nmcont IS NULL THEN ct.valor ELSE 0 END) AS CPC_NOVO_VALOR

FROM contrato ct
LEFT JOIN cpc_3_meses_anteriores n3 ON n3.nmcont = ct.nmcont

GROUP BY
    ct.GESTOR,
    ct.MACRO_LABEL,
    ct.SEGMENTO

ORDER BY
    ct.GESTOR,
    ct.MACRO_LABEL;
"""


def _preencher(sql):
    import config
    escritorio = config.ESCRITORIO.replace("'", "''")
    cod_cliente = str(int(config.COD_CLIENTE))      # só número: vai direto no SQL
    return sql.replace("{COD_CLIENTE}", cod_cliente).replace("{ESCRITORIO}", escritorio)


SQL_ROTINA_DIARIA = _preencher(SQL_ROTINA_DIARIA)
SQL_ROTINA_PRIMEIRO_DIA = _preencher(SQL_ROTINA_PRIMEIRO_DIA)


# Dicionário usado pela interface para popular a lista de rotinas disponíveis.
# A chave é o texto exibido no combobox; o valor é a string do SQL.
# ATENÇÃO: a chave "Rotina do 1º Dia do Mês" precisa bater com
# NOME_ROTINA_PRIMEIRO_DIA em funil.py.
QUERIES = {
    "Rotina Diária (dias 2 em diante)": SQL_ROTINA_DIARIA,
    "Rotina do 1º Dia do Mês": SQL_ROTINA_PRIMEIRO_DIA,
}