import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "sistema_fsc"))
import regras  # noqa: E402

LEGADO_ABAS = {
    "Recebimento Insumos": {"X11", "X12", "101", "102"},
    "Consumo na Produção": {"261", "262"},
    "Transferências (saídas)": {"303", "304"},
    "Transferências (entradas)": {"305", "306"},
}


def test_tabela_carrega_25_tmvs_em_uso_mais_306():
    tab = regras.tabela_tmvs()
    assert len(tab) == 26
    assert all(r["status"] == "Aprovado" for r in tab)


def test_abas_do_resumo_iguais_as_regras_antigas():
    assert regras.tipos_por_aba() == LEGADO_ABAS


def test_grupos_do_relatorio_comecam_pelos_antigos():
    grupos = regras.grupos_relatorio()
    assert grupos[:4] == [("Recebimento", {"101", "102", "X11", "X12"}), ("Consumo", {"261", "262"}),
                          ("Transf. realizadas", {"303", "304"}), ("Transf. recebidas", {"305", "306"})]


@pytest.mark.parametrize("sap,unidade", [("IT01", "ITA1"), ("fs01", "FST1"), ("RV01", "RD01"), ("BE01", "BE01")])
def test_apelidos_de_centro(sap, unidade):
    assert regras.unidade_do_centro(sap) == unidade


def test_tmv_sem_regra_vira_excecao():
    assert regras.tmvs_sem_regra(["261", 261.0, "x11", "Z98", "Z98", "999"]) == ["Z98", "999"]


def test_sem_csv_usa_regras_antigas(tmp_path):
    falta = tmp_path / "nao_existe.csv"
    assert regras.tipos_por_aba(falta) == LEGADO_ABAS
    assert regras.tem_regra("261", falta) and not regras.tem_regra("301", falta)


def test_status_diferente_de_aprovado_nao_conta(tmp_path):
    csv = tmp_path / "t.csv"
    csv.write_text("tmv;aba_resumo;grupo_relatorio;status\n261;Consumo na Produção;Consumo;Aprovado\n"
                   "Z98;;Baixa;Proposto\n", encoding="utf-8")
    assert regras.tmvs_sem_regra(["261", "Z98"], csv) == ["Z98"]
    assert regras.tipos_por_aba(csv) == {"Consumo na Produção": {"261"}}


def test_modulos_do_sistema_usam_a_tabela():
    import gerar_resumo as gr
    import gerar_relatorio as grel
    assert gr.TIPOS_MOV == LEGADO_ABAS
    assert gr.CENTRO_PARA_UNIDADE["FS01"] == "FST1"
    assert grel.grupo_tmv("301") == "Transf. entre centros"
    assert grel.grupo_tmv("Z98") == "Outras TMv"
