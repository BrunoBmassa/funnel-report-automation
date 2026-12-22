import datetime as dt
import os
import time

import funil


def test_numero_du_no_nome():
    assert funil.extrair_numero_du("Produção diária - X - 18 DU.xlsx") == 18
    assert funil.extrair_numero_du("Modelo Produção - X 5du.xlsx") == 5
    assert funil.extrair_numero_du("sem numero.xlsx") is None


def test_nome_da_planilha_nova():
    assert funil.montar_nome_planilha_banco(3) == f"{funil.NOME_BASE_PLANILHA_BANCO} -03 DU.xlsm"


def test_planilha_atual_aceita_nome_antigo_e_pega_a_mais_recente(tmp_path, monkeypatch):
    monkeypatch.setattr(funil, "NOME_BASE_PLANILHA_BANCO", "Funil - Novo")
    monkeypatch.setattr(funil, "NOMES_BASE_PLANILHA_BANCO_ANTIGOS", ["Funil - Velho"])
    velho = tmp_path / "Funil - Velho -07 DU.xlsm"; velho.write_bytes(b"x")
    assert funil.localizar_planilha_banco_atual(str(tmp_path)) == str(velho)
    time.sleep(0.02)
    novo = tmp_path / "Funil - Novo -08 DU.xlsm"; novo.write_bytes(b"x")
    assert funil.localizar_planilha_banco_atual(str(tmp_path)) == str(novo)
    (tmp_path / "outra coisa.xlsm").write_bytes(b"x")
    assert funil.localizar_planilha_banco_atual(str(tmp_path / "vazia")) is None


def test_diagnostico_em_subpastas(tmp_path, monkeypatch):
    monkeypatch.setattr(funil, "NOME_BASE_PLANILHA_BANCO", "Funil - Novo")
    (tmp_path / "Agosto").mkdir()
    movido = tmp_path / "Agosto" / "Funil - Novo -21 DU.xlsm"; movido.write_bytes(b"x")
    assert funil.localizar_planilha_banco_atual(str(tmp_path)) is None
    assert funil.buscar_planilha_banco_em_subpastas(str(tmp_path)) == [str(movido)]


def criar(pasta, nome):
    caminho = pasta / nome
    caminho.write_bytes(b"x")
    return caminho


def test_producao_diaria_maior_du_entre_os_nomes(tmp_path):
    hoje = dt.date(2026, 9, 25)
    mes = tmp_path / "SETEMBRO_2026"; mes.mkdir()
    criar(mes, "Produção diária - A - 18 DU.xlsx")
    vencedor = criar(mes, "Modelo Produção - B 21 DU.xlsx")
    criar(mes, "Modelo Produção - B sem numero DU.xlsx")
    criar(mes, "Outro arquivo 30 DU.xlsx")
    achado, pasta = funil.localizar_producao_diaria_mais_recente(
        str(tmp_path), ["Produção diária - A", "Modelo Produção - B"], referencia=hoje)
    assert achado == str(vencedor) and pasta == str(mes)


def test_producao_diaria_empate_vai_para_o_mais_recente(tmp_path):
    mes = tmp_path / "SETEMBRO_2026"; mes.mkdir()
    primeiro = criar(mes, "A - 10 DU.xlsx")
    segundo = criar(mes, "B - 10 DU.xlsx")
    os.utime(primeiro, (time.time() - 100, time.time() - 100))
    achado, _ = funil.localizar_producao_diaria_mais_recente(str(tmp_path), ["A", "B"], referencia=dt.date(2026, 9, 1))
    assert achado == str(segundo)


def test_producao_diaria_sem_pasta_ou_sem_arquivo(tmp_path):
    mensagens = []
    achado, pasta = funil.localizar_producao_diaria_mais_recente(
        str(tmp_path), "A", log_callback=mensagens.append, referencia=dt.date(2026, 1, 5))
    assert achado is None and pasta.endswith("JANEIRO_2026")
    (tmp_path / "JANEIRO_2026").mkdir()
    criar(tmp_path / "JANEIRO_2026", "nada a ver.xlsx")
    achado, _ = funil.localizar_producao_diaria_mais_recente(
        str(tmp_path), "A", log_callback=mensagens.append, referencia=dt.date(2026, 1, 5))
    assert achado is None
    assert any("nada a ver.xlsx" in m for m in mensagens)        # lista o que existe, para comparar


def test_copia_temporaria(tmp_path):
    origem = criar(tmp_path, "pd.xlsx")
    copia = funil.criar_copia_temporaria_producao_diaria(str(origem), str(tmp_path))
    assert os.path.exists(copia) and os.path.basename(copia).startswith("_tmp_producao_diaria_")
    assert funil.criar_copia_temporaria_producao_diaria(str(tmp_path / "nao.xlsx"), str(tmp_path)) is None
