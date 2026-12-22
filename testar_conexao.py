"""
Teste rápido da conexão com o banco de cobrança, usando as credenciais do .env.

    python testar_conexao.py
"""

import os

import mysql.connector
from mysql.connector import Error

import config  # carrega o .env ao lado do app


def conectar():
    """Abre a conexão com o banco configurado no .env."""
    try:
        conexao = mysql.connector.connect(
            host=os.getenv("DB_HOST"),
            port=int(os.getenv("DB_PORT") or 3306),
            user=os.getenv("DB_USER"),
            password=os.getenv("DB_PASSWORD"),
            database=os.getenv("DB_NAME"),
        )
        if conexao.is_connected():
            print(f"Conectado ao MySQL. Versão do servidor: {conexao.get_server_info()}")
        return conexao
    except Error as e:
        print(f"Erro ao conectar ao banco de dados: {e}")
        return None


def testar_consulta(conexao):
    """Lista as tabelas do banco, só para provar que a conexão responde."""
    try:
        cursor = conexao.cursor()
        cursor.execute("SHOW TABLES;")
        tabelas = cursor.fetchall()
        print(f"\nTabelas encontradas no banco '{os.getenv('DB_NAME')}': {len(tabelas)}")
        for tabela in tabelas[:20]:
            print(f" - {tabela[0]}")
        cursor.close()
    except Error as e:
        print(f"Erro ao executar consulta: {e}")


if __name__ == "__main__":
    print(f"Credenciais lidas de {config.PASTA_BASE_APP}\\.env")
    conexao = conectar()
    if conexao:
        testar_consulta(conexao)
        conexao.close()
        print("\nConexão encerrada.")
