import logging

import openpyxl
import pytest

import agente_nomes_campanhas.sincronizar_campanhas as sincronizar_campanhas
from agente_nomes_campanhas.sincronizar_campanhas import atualizar_base, coletar_nomes_distintos


@pytest.fixture
def logger():
    log = logging.getLogger("test_sincronizar_campanhas")
    log.addHandler(logging.NullHandler())
    return log


def test_coletar_nomes_distintos_le_por_nome_da_coluna(tmp_path, logger):
    arquivo = tmp_path / "agenda.csv"
    arquivo.write_text(
        "ID;NOME;DATA\n1;Campanha A;2026-01-01\n2; campanha a ;2026-01-02\n3;Campanha B;2026-01-03\n",
        encoding="utf-8",
    )

    nomes = coletar_nomes_distintos(tmp_path, "NOME", indice_fallback=None, logger=logger)

    assert nomes == {"Campanha A", "campanha a", "Campanha B"}


def test_coletar_nomes_distintos_usa_fallback_por_posicao(tmp_path, logger):
    arquivo = tmp_path / "agenda.csv"
    # 15 colunas ao todo; a 15a coluna traz o nome, mas o cabecalho nao se chama "NOME"
    cabecalho = ";".join("COL%d" % i for i in range(1, 15)) + ";TITULO\n"
    linha = ";".join(str(i) for i in range(1, 15)) + ";Campanha Fallback\n"
    arquivo.write_text(cabecalho + linha, encoding="utf-8")

    nomes = coletar_nomes_distintos(tmp_path, "NOME", indice_fallback=15, logger=logger)

    assert nomes == {"Campanha Fallback"}


def test_atualizar_base_adiciona_novos_e_ignora_existentes(tmp_path, logger, monkeypatch):
    monkeypatch.setattr(sincronizar_campanhas, "MODO_SIMULACAO", False)

    caminho_base = tmp_path / "base.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["campanha_map", "campanha", "id_campanha"])
    ws.append(["Campanha Existente", "Campanha Existente", 1])
    wb.save(caminho_base)

    total_novos, novos = atualizar_base({"Campanha Existente", "Campanha Nova"}, caminho_base, logger)

    assert total_novos == 1
    assert novos == ["Campanha Nova"]

    wb_resultado = openpyxl.load_workbook(caminho_base)
    ws_resultado = wb_resultado.active
    linhas = [tuple(linha) for linha in ws_resultado.iter_rows(min_row=2, values_only=True)]
    assert ("Campanha Nova", "Campanha Nova", 2) in linhas


def test_executar_sincronizacao_fim_a_fim(tmp_path, monkeypatch):
    pasta_varrer = tmp_path / "agenda"
    pasta_varrer.mkdir()
    (pasta_varrer / "agenda.csv").write_text("NOME\nCampanha Nova\n", encoding="utf-8")

    caminho_base = tmp_path / "base.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["campanha_map", "campanha", "id_campanha"])
    wb.save(caminho_base)

    monkeypatch.setattr(sincronizar_campanhas, "PASTA_VARRER", str(pasta_varrer))
    monkeypatch.setattr(sincronizar_campanhas, "CAMINHO_EDITAR_ARQUIVO", str(caminho_base))
    monkeypatch.setattr(sincronizar_campanhas, "PASTA_LOGS", tmp_path / "logs")
    monkeypatch.setattr(sincronizar_campanhas, "MODO_SIMULACAO", False)

    resultado = sincronizar_campanhas.executar_sincronizacao()

    assert resultado == {
        "sucesso": True,
        "total_nomes_distintos": 1,
        "total_novos": 1,
        "novos": ["Campanha Nova"],
    }
