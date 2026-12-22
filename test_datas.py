import datetime as dt

import funil


FERIADOS = funil.obter_feriados(2026)


def test_ultimo_dia_util_pula_fim_de_semana_e_feriado():
    assert funil.calcular_ultimo_dia_util(dt.date(2026, 12, 14), FERIADOS) == dt.date(2026, 12, 11)  # seg -> sex
    assert funil.calcular_ultimo_dia_util(dt.date(2026, 11, 3), FERIADOS) == dt.date(2026, 10, 30)   # depois de Finados


def test_numero_do_dia_util_no_mes():
    assert funil.calcular_numero_dia_util_no_mes(dt.date(2026, 12, 17), FERIADOS) == 13
    assert funil.calcular_numero_dia_util_no_mes(dt.date(2026, 12, 1), FERIADOS) == 1


def test_no_dia_1_a_referencia_e_o_fechamento_do_mes_anterior():
    dia, numero = funil.obter_ultimo_dia_util_e_numero(dt.date(2026, 9, 1))
    assert dia == dt.date(2026, 8, 31) and numero == 21


def test_virada_de_ano():
    dia, numero = funil.obter_ultimo_dia_util_e_numero(dt.date(2027, 1, 4))
    assert dia == dt.date(2026, 12, 31) and numero == 22


def test_feriado_extra(monkeypatch):
    monkeypatch.setattr(funil, "FERIADOS_EXTRAS", {dt.date(2026, 12, 17)})
    dia, _ = funil.obter_ultimo_dia_util_e_numero(dt.date(2026, 12, 18))
    assert dia == dt.date(2026, 12, 16)


def test_mes_de_referencia_da_rotina():
    assert funil.determinar_mes_referencia("Rotina Diária", dt.date(2026, 12, 18)) == dt.date(2026, 12, 1)
    assert funil.determinar_mes_referencia(funil.NOME_ROTINA_PRIMEIRO_DIA, dt.date(2026, 12, 1)) == dt.date(2026, 11, 1)
    assert funil.determinar_mes_referencia(funil.NOME_ROTINA_PRIMEIRO_DIA, dt.date(2027, 1, 1)) == dt.date(2026, 12, 1)


def test_interpretar_valor_como_data():
    hoje = dt.date.today()
    assert funil.interpretar_valor_como_data(dt.datetime(2026, 5, 3, 10)) == dt.date(2026, 5, 3)
    assert funil.interpretar_valor_como_data(46023) == dt.date(2026, 1, 1)
    assert funil.interpretar_valor_como_data("December") == dt.date(hoje.year, 12, 1)
    assert funil.interpretar_valor_como_data(" março ") == dt.date(hoje.year, 3, 1)
    assert funil.interpretar_valor_como_data("xyz") is None
    assert funil.interpretar_valor_como_data(None) is None
