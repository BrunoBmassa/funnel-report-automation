import openpyxl

import funil
import gerar_exemplos


def test_le_pelo_nome_do_cabecalho_e_tira_balde(tmp_path):
    import datetime as dt
    pasta = gerar_exemplos.gerar_producao_diaria(str(tmp_path), dt.date(2026, 12, 1))
    arquivo = [f for f in (tmp_path / "DEZEMBRO_2026").iterdir() if "05 DU" in f.name][0]
    mensagens = []
    registros = funil.carregar_registros_producao_diaria(str(arquivo), log_callback=mensagens.append)
    assert len(registros) == len(gerar_exemplos._propostas()) - 1
    assert any("Planilha1" in m for m in mensagens)              # aba com outro nome foi aceita
    assert pasta.endswith("DEZEMBRO_2026")


def test_cabecalho_faltando_devolve_none(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = funil.PD_NOME_ABA
    wb.active.append(["MACRO REGIÃO", "SEGMENTO"])
    caminho = tmp_path / "pd.xlsx"; wb.save(caminho)
    mensagens = []
    assert funil.carregar_registros_producao_diaria(str(caminho), log_callback=mensagens.append) is None
    assert any("du_envio_proposta" in m for m in mensagens)


def test_metricas_por_macro_e_segmento():
    registros = [
        {"macro_regiao": "SP Interior ", "segmento": "business banking 1", "sdo_contabil": 100.0,
         "status_proposta": "Acordo Implantado", "cash": 10},
        {"macro_regiao": "SP Interior", "segmento": "Business Banking 1", "sdo_contabil": "50",
         "status_proposta": "EM ANÁLISE", "cash": None},
        {"macro_regiao": "Grande São Paulo", "segmento": "Business Banking 1", "sdo_contabil": 999,
         "status_proposta": "ACORDO IMPLANTADO", "cash": 99},
        {"macro_regiao": "SP Interior", "segmento": "Business Banking 1", "sdo_contabil": "abc",
         "status_proposta": "ACORDO IMPLANTADO", "cash": ""},
    ]
    m = funil.apurar_metricas_macro_segmento(registros, "SP Interior", "Business Banking 1")
    assert m == {"qtd_propostas": 3, "proposta_movimentada": 150.0, "qtd_aprovacao": 2,
                 "aprovacao_valor": 100.0, "pagos": 2, "cash_novo": 10.0, "contabil": 100.0}
