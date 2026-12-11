"""Botão "Atualizar mês": situação do mês por unidade, Total Waste digitado no sistema e o fluxo
robô SAP -> importação -> Resumo HTML (com um robô falso, sem SAP)."""
import csv

import pytest

import fechamento
from fsc import importar, situacao
from test_fechamento import ANO, cenario, zs69_txt  # noqa: F401  (fixture)


def _cfg(ent, tmp):
    return {"pastas_entrada": [str(ent)], "banco": str(tmp / "fsc_mes.db"), "saida": str(tmp / "rel")}


def test_situacao_mostra_o_que_falta(cenario):
    con, p, ent, _ = cenario
    importar.importar(con, [ent], p, avisar=lambda *_: None)
    s = situacao.situacao_mes(con, p, ANO, 1)
    be = next(u for u in s["unidades"] if u["codigo"] == "BE01")["fontes"]
    assert be["MB51"]["ok"] and be["MB51"]["texto"] == "8 linhas"
    assert be["ZPP12 ini"]["ok"] and be["ZPP12 ini"]["valor"] == 60.0      # 31/12/2025: 50 + 10
    assert be["ZPP12 fim"]["ok"] and be["ZPP12 fim"]["valor"] == 92.0      # 31/01/2026: 88 + 4
    assert be["ZS69"]["ok"] and be["BI"]["ok"] and be["TW"]["ok"]
    go = next(u for u in s["unidades"] if u["codigo"] == "GO01")["fontes"]
    assert not go["MB51"]["ok"] and not go["ZPP12 fim"]["ok"]
    assert go["ZS69"]["ok"] and go["ZS69"]["texto"] == "sem embarque"     # ZS69 do mês chegou: GO01 teve zero
    assert s["faltam"]["MB51"] == len(s["unidades"]) - 1 and not s["completo"]
    assert "PL01" not in [u["codigo"] for u in s["unidades"]]              # Paulínia só até 2025
    s2 = situacao.situacao_mes(con, p, ANO, 2)
    assert next(u for u in s2["unidades"] if u["codigo"] == "BE01")["fontes"]["ZPP12 ini"]["ok"]   # fim de jan


def test_gravar_tw_substitui_inclui_e_apaga(cenario):
    _, p, _, _ = cenario
    assert situacao.gravar_tw(p, ANO, 1, {"BE01": "12,5", "GO01": 9}) == 2
    assert situacao.gravar_tw(p, ANO, 1, {"BE01": "12.5"}) == 0                 # mesmo valor: nada muda
    linhas = list(csv.DictReader(open(p.pasta / "total_waste.csv", encoding="utf-8-sig"), delimiter=";"))
    be = [r for r in linhas if r["unidade"] == "BE01" and r["ano"] == "2026" and r["mes"] == "1"]
    assert len(be) == 1 and be[0]["refugo_pct"] == "12.5"
    assert any(r["unidade"] == "GO01" and r["mes"] == "1" and r["refugo_pct"] == "9" for r in linhas)
    assert situacao.gravar_tw(p, ANO, 1, {"GO01": ""}) == 1                     # vazio apaga
    with pytest.raises(ValueError):
        situacao.gravar_tw(p, ANO, 1, {"BE01": "150"})
    with pytest.raises(ValueError):
        situacao.gravar_tw(p, ANO, 1, {"XX99": "10"})


class RoboFalso:
    """Faz o papel do extrair_sap: baixa de novo a ZS69 de jan (grava por cima, como o 'Baixar de novo')
    ou para no meio, como quando a sessão do SAP cai."""
    def __init__(self, pasta, parar_no_meio=False):
        self.pasta, self.parar_no_meio, self.chamadas = pasta, parar_no_meio, []

    def carregar_config(self):
        return {"KE": {"centros": ["BE01", "GO01"]}}

    def extrair(self, cfg, trilha, ano, de, ate, transacoes, centros, simular, refazer, avisar, meses, parar):
        self.chamadas.append((trilha, ano, meses, tuple(transacoes), tuple(centros)))
        avisar("[1/2] ZS69 BE01 01/2026 → 01 - Faturamento SAP BE01 Jan26.txt")
        zs69_txt(self.pasta / "01 - Faturamento SAP BE01 Jan26.txt", [("20.01.2026", "APA", "2,000", "TO")])
        avisar("[1/2] ZS69 BE01 01/2026: OK")
        if self.parar_no_meio:
            avisar("PARADO: a sessão do SAP não responde")
            return [{"status": "OK"}]
        avisar("[2/2] ZS69 GO01 01/2026: SEM DADOS")
        return [{"status": "OK"}, {"status": "SEM DADOS"}]


def test_atualizar_mes_roda_robo_importa_e_gera_html(cenario):
    _, p, ent, tmp = cenario
    robo, log = RoboFalso(ent), []
    out = fechamento.atualizar_mes(ANO, 1, cfg=_cfg(ent, tmp), extrator=robo, p=p, avisar=log.append)
    assert robo.chamadas == [("KE", ANO, [1], ("MB51", "ZPP12", "ZS69"), ("BE01", "GO01"))]
    assert out["extracao"] == {"OK": 1, "SEM DADOS": 1} and not out["interrompido"]
    assert out["importacao"]["IMPORTADO"] == 5                                  # MB51, 2 ZPP12, ZS69 nova, BI
    assert (tmp / "rel" / f"Resumo FSC KE {ANO}.html").exists()
    be = next(u for u in out["situacao"]["unidades"] if u["codigo"] == "BE01")["fontes"]
    assert be["ZS69"]["valor"] == pytest.approx(2.0)          # vale a ZS69 que o robô acabou de baixar
    assert any(l.startswith("=== 3/3") for l in log)


def test_atualizar_mes_com_robo_interrompido_ainda_gera_o_resumo(cenario):
    _, p, ent, tmp = cenario
    out = fechamento.atualizar_mes(ANO, 1, cfg=_cfg(ent, tmp), extrator=RoboFalso(ent, parar_no_meio=True), p=p,
                                   avisar=lambda *_: None)
    assert out["interrompido"] == "a sessão do SAP não responde"
    assert out["relatorio"]


def test_so_recalcular_nao_chama_o_robo(cenario):
    _, p, ent, tmp = cenario
    robo = RoboFalso(ent)
    out = fechamento.atualizar_mes(ANO, 1, sap=False, cfg=_cfg(ent, tmp), extrator=robo, p=p, avisar=lambda *_: None)
    assert robo.chamadas == [] and out["relatorio"] and out["extracao"] == {}


def test_parar_pelo_usuario_nao_importa(cenario):
    _, p, ent, tmp = cenario
    out = fechamento.atualizar_mes(ANO, 1, cfg=_cfg(ent, tmp), extrator=RoboFalso(ent), p=p,
                                   avisar=lambda *_: None, parar=lambda: True)
    assert out["relatorio"] == "" and out["interrompido"] == "parado pelo usuário"


def test_resumo_em_excel_e_publicacao(cenario):
    import openpyxl
    _, p, ent, tmp = cenario
    sp = tmp / "SharePoint FSC"
    sp.mkdir()
    cfg = dict(_cfg(ent, tmp), publicar_em=[str(sp), str(tmp / "nao existe")])
    log = []
    out = fechamento.atualizar_mes(ANO, 1, sap=False, cfg=cfg, p=p, avisar=log.append)
    xlsx = tmp / "rel" / f"Resumo FSC KE {ANO}.xlsx"
    wb = openpyxl.load_workbook(xlsx)
    assert wb.sheetnames == ["Resumo", "Movs", "Consolidação MP", "Conferências", "Arquivos"]
    linhas = {(r[0], r[1]): r for r in wb["Resumo"].iter_rows(min_row=5, values_only=True) if r[0]}
    fat = linhas[("Betim (BE01)", "Faturamento certificado (outros)")]
    assert fat[3] == pytest.approx(17.5) and fat[4] is None             # jan = 17,5; fev sem dado fica vazio
    assert sorted(out["publicado"]) == sorted([str(sp / f"Resumo FSC KE {ANO}.html"), str(sp / f"Resumo FSC KE {ANO}.xlsx")])
    assert (sp / f"Resumo FSC KE {ANO}.xlsx").read_bytes() == xlsx.read_bytes()
    assert any("pasta de publicação não encontrada" in l for l in log)
    assert not list(sp.glob("~*"))                                        # nenhum temporário largado


def test_gravar_pasta_de_publicacao(tmp_path, monkeypatch):
    import json
    cfg = tmp_path / "config_fechamento.json"
    cfg.write_text(json.dumps({"banco": "x.db", "_leia": "mantém"}), encoding="utf-8")
    monkeypatch.setattr(fechamento, "CONFIG", cfg)
    (tmp_path / "sp").mkdir()
    assert fechamento.gravar_publicar_em([f' "{tmp_path / "sp"}" ', ""]) == [str(tmp_path / "sp")]
    salvo = json.loads(cfg.read_text(encoding="utf-8"))
    assert salvo["publicar_em"] == [str(tmp_path / "sp")] and salvo["_leia"] == "mantém"
    with pytest.raises(ValueError):
        fechamento.gravar_publicar_em([str(tmp_path / "nao existe")])
    assert fechamento.gravar_publicar_em([]) == []


def test_rodar_varias_vezes_regrava_o_mesmo_html(cenario):
    _, p, ent, tmp = cenario
    for mes in (1, 1, 2):
        fechamento.atualizar_mes(ANO, mes, sap=False, cfg=_cfg(ent, tmp), p=p, avisar=lambda *_: None)
    assert sorted(x.name for x in (tmp / "rel").iterdir()) == [f"Resumo FSC KE {ANO}.html", f"Resumo FSC KE {ANO}.xlsx"]
    import sqlite3
    con = sqlite3.connect(tmp / "fsc_mes.db")
    assert con.execute("SELECT COUNT(*) FROM movimentos").fetchone()[0] == 8     # importar de novo não duplica
