import os
import queue
import sys
import threading

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import funil  # noqa: E402
import gerar_exemplos  # noqa: E402


@pytest.fixture
def pastas(tmp_path, monkeypatch):
    """Pasta de exemplo isolada, com o núcleo apontando para ela."""
    import datetime
    planilha = tmp_path / "planilha"
    producao = tmp_path / "producao_diaria"
    gerar_exemplos.gerar_planilha(str(planilha))
    hoje = datetime.date.today()
    for ref in (hoje, hoje.replace(day=1) - datetime.timedelta(days=1)):
        gerar_exemplos.gerar_producao_diaria(str(producao), ref)
    monkeypatch.setattr(funil, "PASTA_PLANILHA_BANCO", str(planilha))
    monkeypatch.setattr(funil, "PASTA_COPIA_TEMP_PRODUCAO_DIARIA", str(planilha))
    monkeypatch.setattr(funil, "PASTA_BASE_PRODUCAO_DIARIA", str(producao))
    return planilha, producao


def novo_worker(nome_rotina=None, caminho_saida=None):
    return funil.RelatorioWorker(sql="", caminho_saida=caminho_saida, log_queue=queue.Queue(),
                                 stop_event=threading.Event(), cancel_event=threading.Event(),
                                 nome_rotina=nome_rotina)


def logs(worker):
    itens = []
    while not worker.log_queue.empty():
        itens.append(worker.log_queue.get())
    return "\n".join(itens)
