"""
Configuração do Relatório Funil: pastas, nomes de arquivo e logo.

Tudo vem de variáveis de ambiente (ou do .env ao lado do app/executável).
Os padrões apontam para a pasta exemplos/, criada pelo gerar_exemplos.py,
para o modo demonstração rodar sem configurar nada.
"""

import os
import sys

from dotenv import load_dotenv


def _pasta_base_app():
    """
    Pasta onde o app procura arquivos externos (.env, logo):
    - rodando como .exe (PyInstaller, --onefile): a pasta onde o .exe está,
      não a pasta temporária de extração (sys._MEIPASS), para o .env e o logo
      continuarem editáveis ao lado do executável sem recompilar;
    - rodando como script: a pasta do próprio .py.
    """
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


PASTA_BASE_APP = _pasta_base_app()
load_dotenv(os.path.join(PASTA_BASE_APP, ".env"))


def _texto(nome, padrao):
    return os.getenv(nome, "").strip() or padrao


def _lista(nome, padrao):
    """Lista separada por ';' (ex.: vários nomes-base aceitos para o mesmo arquivo)."""
    valor = os.getenv(nome, "").strip()
    return [v.strip() for v in valor.split(";") if v.strip()] if valor else list(padrao)


EXEMPLOS = os.path.join(PASTA_BASE_APP, "exemplos")

# Onde o relatório intermediário (resultado da consulta) é gravado.
PASTA_PADRAO_SAIDA = _texto("FUNIL_PASTA_SAIDA", os.path.join(EXEMPLOS, "saida"))

# Planilha do destinatário onde os dados são colados. O nome muda todo dia
# (o número antes de "DU" é o dia útil), então guardamos a pasta e o
# nome-base e localizamos o arquivo atual por padrão.
PASTA_PLANILHA_BANCO = _texto("FUNIL_PASTA_PLANILHA", os.path.join(EXEMPLOS, "planilha"))
NOME_BASE_PLANILHA_BANCO = _texto("FUNIL_NOME_PLANILHA", "Funil - Escritorio Exemplo")

# Nomes-base antigos (ex.: antes de uma mudança de marca). Servem APENAS para
# localizar a planilha atual durante a transição: o arquivo novo é sempre
# salvo com NOME_BASE_PLANILHA_BANCO.
NOMES_BASE_PLANILHA_BANCO_ANTIGOS = _lista("FUNIL_NOMES_PLANILHA_ANTIGOS", ["Funil - Escritorio Antigo"])

# Produção Diária: gerada por outro processo, em subpastas por mês (MES_ANO).
# O arquivo pode vir com mais de um nome-base no mesmo mês; todos entram na
# busca e vence o maior número de DU.
PASTA_BASE_PRODUCAO_DIARIA = _texto("FUNIL_PASTA_PRODUCAO_DIARIA", os.path.join(EXEMPLOS, "producao_diaria"))
NOMES_BASE_PRODUCAO_DIARIA = _lista("FUNIL_NOMES_PRODUCAO_DIARIA", [
    "Produção diária - Escritorio Exemplo",
    "Modelo Produção - Escritorio Exemplo",
])

# Valores que entram nas consultas (queries.py).
COD_CLIENTE = _texto("FUNIL_COD_CLIENTE", "1")
ESCRITORIO = _texto("FUNIL_ESCRITORIO", "Escritorio Exemplo")

# Logo opcional no cabeçalho da janela (GIF animado ou imagem estática).
CAMINHO_LOGO = _texto("FUNIL_LOGO", os.path.join(PASTA_BASE_APP, "assets", "logo.gif"))
