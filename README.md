# Coletor-Web-Inteligente
Extrai dados públicos da internet, organiza tabelas HTML e gera arquivos Excel para análise de dados e acompanhamento de commodities agrícolas no Brasil.
import sys
import subprocess
subprocess.check_call([sys.executable, "-m", "pip", "install", "lxml", "openpyxl", "requests"])

import pandas as pd
import requests
from io import StringIO


def preparar_colunas(tabela):
    """Transforma cabeçalhos MultiIndex em nomes simples para o Excel."""
    tabela = tabela.copy()

    if isinstance(tabela.columns, pd.MultiIndex):
        tabela.columns = [
            " ".join(str(parte).strip() for parte in coluna if str(parte).strip() and "unnamed" not in str(parte).lower())
            for coluna in tabela.columns
        ]
    else:
        tabela.columns = [str(coluna) for coluna in tabela.columns]

    # Remove nomes vazios ou duplicados de modo seguro
    tabela = tabela.loc[:, ~tabela.columns.duplicated()]
    return tabela


def extrair_tabelas(url, nome_arquivo="tabelas_extraidas.xlsx"):
    try:
        print(f"Acessando o site: {url}...")

        cabecalho = {
            "User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AmbientePython/1.0"
        }
        resposta = requests.get(url, headers=cabecalho, timeout=30)
        resposta.raise_for_status()

        tabelas = pd.read_html(StringIO(resposta.text))
        if not tabelas:
            raise ValueError("Nenhuma tabela HTML foi encontrada.")

        print(f"Encontrada(s) {len(tabelas)} tabela(s). Gerando o arquivo Excel...")

        with pd.ExcelWriter(nome_arquivo, engine="openpyxl") as writer:
            for indice, tabela in enumerate(tabelas, start=1):
                tabela = preparar_colunas(tabela)
                tabela.to_excel(
                    writer,
                    sheet_name=f"Tabela_{indice}",
                    index=False,
                )

        print(f"Finalizado! Arquivo salvo em '{nome_arquivo}'.")

    except requests.RequestException as erro:
        print(f"Erro ao acessar o site: {erro}")
    except ValueError:
        print("Nenhuma tabela HTML padrão foi encontrada nesta página.")
    except Exception as erro:
        print(f"Ocorreu um erro durante a extração: {erro}")


url_alvo = "https://pt.wikipedia.org/wiki/Lista_de_unidades_federativas_do_Brasil_por_popula%C3%A7%C3%A3o"
extrair_tabelas(url_alvo, "dados_ibge.xlsx")
