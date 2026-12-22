import datetime as dt
import os

import openpyxl

import demo
import funil
from conftest import logs, novo_worker


def abrir_resultado(planilha):
    caminho = funil.localizar_planilha_banco_atual(str(planilha))
    return caminho, openpyxl.load_workbook(caminho)["Funil"]


def test_rotina_diaria_completa(pastas, tmp_path):
    planilha, _ = pastas
    intermediario = tmp_path / "Funil_intermediario.xlsx"; intermediario.write_bytes(b"x")
    w = novo_worker(caminho_saida=str(intermediario))
    w.caminho_producao_diaria, _ = funil.localizar_producao_diaria_mais_recente(
        funil.PASTA_BASE_PRODUCAO_DIARIA, funil.NOMES_BASE_PRODUCAO_DIARIA)
    assert w._atualizar_planilha_banco(demo.resultado_consulta())

    _, numero_du = funil.obter_ultimo_dia_util_e_numero()
    caminho, ws = abrir_resultado(planilha)
    assert os.path.basename(caminho) == funil.montar_nome_planilha_banco(numero_du)
    assert not intermediario.exists()                                   # intermediário apagado
    hoje = dt.date.today()
    for linha in range(2, 6):
        assert ws.cell(linha, 1).value.startswith("Gestor Exemplo")      # A:C intactas
        assert ws.cell(linha, 4).value.date() == dt.date(hoje.year, hoje.month, 1)
        assert ws.cell(linha, 5).value == numero_du
        assert ws.cell(linha, 8).number_format == funil.FORMATO_MOEDA_BRL

    # Produção Diária (S a Y)
    assert [ws.cell(4, c).value for c in range(19, 26)] == [6, 87000, 3, 42000, 3, 3600, 42000]
    # Cascata de regras
    assert ws["O4"].value == 5                     # QTD PROPOSTAS 6 > CPC 2 + NOVO 1 -> CPC = 5
    assert ws["P4"].value == 72000.0               # $ PROPOSTA 87.000 > $ CPC 40.000 + 15.000
    assert ws["M3"].value == 160                   # CPC 120 + NOVO 40 > ALO 140
    assert ws["N3"].value == 2_910_000.0           # $ CPC + $ NOVO > $ ALÔ
    assert ws["J3"].value == 160                   # ALO corrigido > DISCADOS 150
    assert ws["M2"].value == 205 and ws["J2"].value == 380      # linha dentro das regras não muda
    assert "Ordem das linhas OK" in logs(w)


def test_rotina_do_primeiro_dia_usa_o_mes_anterior(pastas):
    planilha, _ = pastas
    rotina = funil.NOME_ROTINA_PRIMEIRO_DIA
    w = novo_worker(nome_rotina=rotina)
    assert w._atualizar_planilha_banco(demo.resultado_consulta(rotina))
    _, ws = abrir_resultado(planilha)
    esperado = funil.determinar_mes_referencia(rotina)
    assert ws["D2"].value.date() == esperado


def test_mes_errado_e_corrigido(pastas):
    planilha, _ = pastas
    df = demo.resultado_consulta()
    df["MES"] = "Banana"
    w = novo_worker()
    assert w._atualizar_planilha_banco(df)
    _, ws = abrir_resultado(planilha)
    hoje = dt.date.today()
    assert ws["D5"].value.date() == dt.date(hoje.year, hoje.month, 1)
    assert "não pôde ser interpretado" in logs(w)


def test_ordem_divergente_nao_cola_nada(pastas):
    planilha, _ = pastas
    df = demo.resultado_consulta().iloc[[1, 0, 2, 3]].reset_index(drop=True)
    antes = sorted(os.listdir(planilha))
    w = novo_worker()
    assert not w._atualizar_planilha_banco(df)
    assert sorted(os.listdir(planilha)) == antes
    assert "ordem divergente" in logs(w)


def test_sem_producao_diaria_zera_s_a_y(pastas):
    planilha, _ = pastas
    w = novo_worker()
    w.caminho_producao_diaria = None
    assert w._atualizar_planilha_banco(demo.resultado_consulta())
    _, ws = abrir_resultado(planilha)
    assert all(ws.cell(l, c).value == 0 for l in range(2, 6) for c in range(19, 26))


def test_sem_planilha_aponta_subpasta(pastas):
    planilha, _ = pastas
    (planilha / "Arquivo").mkdir()
    for f in planilha.glob("*.xlsm"):
        f.rename(planilha / "Arquivo" / f.name)
    w = novo_worker()
    assert not w._atualizar_planilha_banco(demo.resultado_consulta())
    assert "subpasta" in logs(w)


def test_modo_demo(pastas):
    linhas = []
    assert funil.executar_demo(imprimir=linhas.append)
    assert any("salva com sucesso" in l for l in linhas)
