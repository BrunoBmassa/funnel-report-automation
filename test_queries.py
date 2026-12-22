import config
import queries


def test_valores_preenchidos():
    for sql in queries.QUERIES.values():
        assert "{" not in sql and "}" not in sql
        assert f"cad.cod_cli = {int(config.COD_CLIENTE)}" in sql
        assert f"'{config.ESCRITORIO}'" in sql


def test_rotinas_batem_com_o_nucleo():
    import funil
    assert funil.NOME_ROTINA_PRIMEIRO_DIA in queries.QUERIES
    assert len(queries.QUERIES) == 2


def test_aspas_no_nome_do_escritorio(monkeypatch):
    monkeypatch.setattr(config, "ESCRITORIO", "D'Ávila Advogados")
    assert "'D''Ávila Advogados'" in queries._preencher("'{ESCRITORIO}'")
