"""Fechamento ponta a ponta com arquivos pequenos montados no teste (MB51, ZPP12, ZS69, BI):
importa no SQLite, calcula Resumo/Consolidação e gera o HTML."""
import shutil
from datetime import datetime
from pathlib import Path

import openpyxl
import pytest

import gerar_movs as gm
from fsc import banco, calculo, importar, parametros, relatorio_html

PARAM_REAIS = Path(__file__).resolve().parents[1] / "sistema_fsc" / "parametros"
ANO = 2026

# ---------------------------------------------------------------------------------------------
# Arquivos de exemplo
# ---------------------------------------------------------------------------------------------
LOTE_70 = "276L191481"        # máquina 27 = Ortigueira, FSC Misto 70%
LOTE_NC = "026L000001"        # máquina 02 = Monte Alegre, NA (não certificado)


def mb51_xlsx(caminho: Path, linhas):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(gm.TOTAIS_RAW)
    for tmv, material, lote, qtd, doc, data in linhas:
        r = dict.fromkeys(gm.TOTAIS_RAW, "")
        r.update({"Centro": "BE01", "Tipo de movimento": tmv, "Material": material, "Lote": lote,
                  "Quantidade": qtd, "Qtd.  UM registro": qtd, "UM registro": "TO", "UMB": "TO",
                  "Depósito": "DP01" if doc else "", "Doc.material": doc, "Data de entrada": data})
        ws.append([r[c] for c in gm.TOTAIS_RAW])
    wb.save(caminho)


def zppr_txt(caminho: Path, linhas):
    txt = ["ZPPR0012        KLABIN S.A.            Pág: 1", "Centro: BE01   Período: 31.01.2026",
           "Material            Lote          Peso   Qualid  Dep   Diam  Larg", "-" * 70]
    for material, lote, peso in linhas:
        txt.append(f"{material:<20}{lote:<14}{peso:>8}  A   DP01  1200  1400")
    caminho.write_text("\n".join(txt), encoding="cp1252")


def zs69_txt(caminho: Path, itens):
    linhas = ["Relatório de Embarques Realizados", "Centro: BE01"]
    for data, grupo, qtd, un in itens:
        if qtd is None:                         # quebra de página: o cabeçalho se repete
            linhas.append(grupo)
            continue
        lin = [" "] * 230
        def pos(a, texto):
            for i, ch in enumerate(texto):
                lin[a + i] = ch
        pos(0, f"{data} 10:00:00" if data else "           11:00:00")
        pos(113, grupo)
        pos(158, f"{qtd:>13}")          # Peso Líquido (o que vale)
        pos(186, un)
        pos(197, f"{'1.800,000':>14}")  # Qtd Ordem: quantidade da ordem inteira, não pode somar
        pos(212, "TO")
        linhas.append("".join(lin).rstrip())
    linhas.append("Total geral")
    caminho.write_text("\n".join(linhas), encoding="latin-1")


def bi_xlsx(caminho: Path, itens):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Table"
    dims = ["Ano Faturamento", "Mes Faturamento", "Local", "Cliente", "Grupo de Produtos", "Composicao do Papel"]
    ws.append(dims + ["N", "", "", "S", "", "", "#", "", ""])
    ws.append([""] * len(dims) + ["Peso", "Qtd", "R$"] * 3)
    for local, mes, grupo, n, s in itens:
        ws.append([ANO, mes, local, "Cliente X", grupo, "x", n, 1, 1, s, 1, 1, 0, 0, 0])
    wb.save(caminho)


@pytest.fixture
def cenario(tmp_path):
    pasta_par = tmp_path / "parametros"
    shutil.copytree(PARAM_REAIS, pasta_par)
    (pasta_par / "zs69_grupos.csv").write_text(
        "grupo;linha_faturamento;certificado;status;observacao\n"
        "APA;Aparas Próprias KE (Refile KE);S;Aprovado;teste\n", encoding="utf-8-sig")
    ent = tmp_path / "entrada"
    ent.mkdir()
    mb51_xlsx(ent / "01 - Mov Pap BE01 Jan26.xlsx", [
        ("X11", "B-EKL100220", LOTE_70, 100.0, "4900000001", datetime(2026, 1, 10)),
        ("261", "B-EKL100220", LOTE_70, -60.0, "4900000002", datetime(2026, 1, 20)),
        ("701", "B-EKL100220", LOTE_70, 1.0, "4900000003", datetime(2026, 1, 25)),
        ("Z99", "B-EKL100220", LOTE_70, 3.0, "4900000004", datetime(2026, 1, 31)),     # TMv sem regra
        ("261", "B-LLO100220", LOTE_NC, -5.0, "4900000005", datetime(2026, 1, 15)),
        ("303", "B-EKL100220", LOTE_70, -4.0, "4900000007", datetime(2026, 1, 22)),    # papel cert. transferido
        ("303", "B-LLO100220", LOTE_NC, -1.0, "4900000008", datetime(2026, 1, 22)),    # papel NC: não entra
        ("261", "B-EKL100220", LOTE_70, -2.0, "4900000006", datetime(2026, 2, 1)),     # digitada em 01/02, lançada em janeiro
        ("X11", "B-EKL100220", "", 100.0, "", None),                    # subtotal do export: não pode somar
    ])
    zppr_txt(ent / "12 - Est Pap Klabin BE01 31Dez25.txt", [("B-EKL100220", LOTE_70, "50,000"),
                                                            ("B-LLO100220", LOTE_NC, "10,000")])
    zppr_txt(ent / "01 - Est Pap Klabin BE01 31Jan26.txt", [("B-EKL100220", LOTE_70, "88,000"),
                                                            ("B-LLO100220", LOTE_NC, "4,000")])
    zs69_txt(ent / "01 - Faturamento SAP BE01 Jan26.txt", [("15.01.2026", "APA", "12,500", "TO"),
                                                           ("16.01.2026", "BET", "2,000", "TO"),
                                                           ("16.01.2026", "Centro: BE01", None, None),
                                                           ("", "APA", "1,000", "TO"),       # continua o dia 16
                                                           ("17.01.2026", "APA", "300", "UN")])
    bi_xlsx(ent / "Volume Faturado jan26.xlsx", [("KE Betim", 1, "Caixas", 30.0, 20.0),
                                                 ("KE Betim", 1, "Chapas", 4.0, 1.0),
                                                 ("KE Betim", 1, "Refile", 9.0, 0.0)])
    p = parametros.carregar(pasta_par)
    con = banco.abrir(tmp_path / "fsc.db")
    yield con, p, ent, tmp_path
    con.close()


def unidade(res, cod="BE01"):
    return next(u for u in res.unidades if u.codigo == cod)


def linha(u, nome):
    return next(vs for ind, _, vs, _ in u.resumo if ind == nome)


# ---------------------------------------------------------------------------------------------
def test_importa_cada_fonte_e_ignora_subtotal(cenario):
    con, p, ent, _ = cenario
    rel = importar.importar(con, [ent], p, avisar=lambda *_: None)
    fontes = {r["arquivo"]: (r["fonte"], r["status"]) for r in rel}
    assert fontes["01 - Mov Pap BE01 Jan26.xlsx"] == ("MB51", "IMPORTADO")
    assert fontes["01 - Est Pap Klabin BE01 31Jan26.txt"] == ("ZPP12", "IMPORTADO")
    assert fontes["01 - Faturamento SAP BE01 Jan26.txt"] == ("ZS69", "IMPORTADO")
    assert fontes["Volume Faturado jan26.xlsx"] == ("BI", "IMPORTADO")
    n, soma_x11 = con.execute("SELECT COUNT(*), SUM(CASE WHEN tmv='X11' THEN quantidade END) FROM movimentos").fetchone()
    assert n == 8 and soma_x11 == 100.0                     # a linha de subtotal ficou fora
    # a linha digitada em fevereiro fica em janeiro (mês da extração)
    assert [tuple(r) for r in con.execute("SELECT DISTINCT mes FROM movimentos")] == [(1,)]
    zs = [r for r in rel if r["fonte"] == "ZS69"][0]
    assert any("unidade UN" in a for a in zs["avisos"])      # linha em UN não vira tonelada em silêncio


def test_importar_de_novo_nao_duplica(cenario):
    con, p, ent, _ = cenario
    importar.importar(con, [ent], p, avisar=lambda *_: None)
    rel = importar.importar(con, [ent], p, avisar=lambda *_: None)
    assert {r["status"] for r in rel} == {"JÁ IMPORTADO"}
    assert con.execute("SELECT COUNT(*) FROM movimentos").fetchone()[0] == 8


def test_mesmo_movimento_em_outro_arquivo_nao_soma_duas_vezes(cenario, tmp_path):
    con, p, ent, _ = cenario
    importar.importar(con, [ent], p, avisar=lambda *_: None)
    outra = tmp_path / "outra"
    outra.mkdir()
    mb51_xlsx(outra / "01 - Mov Pap BE01 Jan26 (1).xlsx", [("X11", "B-EKL100220", LOTE_70, 100.0, "4900000001", datetime(2026, 1, 10)),
                                                         ("X11", "B-EKL100220", LOTE_70, 7.0, "4900000099", 11)])
    rel = importar.importar(con, [outra], p, avisar=lambda *_: None)
    assert rel[0]["linhas"] == 1 and rel[0]["repetidas"] == 1


def test_zpp12_refeita_substitui_a_anterior(cenario, tmp_path):
    con, p, ent, _ = cenario
    importar.importar(con, [ent], p, avisar=lambda *_: None)
    nova = tmp_path / "nova"
    nova.mkdir()
    zppr_txt(nova / "01 - Est Pap Klabin BE01 31Jan26.txt", [("B-EKL100220", LOTE_70, "93,000"),
                                                             ("B-LLO100220", LOTE_NC, "5,000")])
    importar.importar(con, [nova], p, avisar=lambda *_: None)
    assert con.execute("SELECT SUM(peso) FROM estoques WHERE ano=2026 AND mes=1").fetchone()[0] == 98.0


def test_resumo_consolidacao_e_conferencias(cenario):
    con, p, ent, tmp = cenario
    importar.importar(con, [ent], p, avisar=lambda *_: None)
    res = calculo.calcular(con, p, ANO)
    u = unidade(res)
    jan = 0
    assert linha(u, "Estoque inicial de matéria-prima certificada")[jan] == 50.0
    assert linha(u, "Estoque inicial de matéria-prima não certificada")[jan] == 10.0
    assert linha(u, "Recebimento de matéria-prima certificada")[jan] == 100.0
    assert linha(u, "Consumo de MP certificada")[jan] == -62.0
    assert linha(u, "Consumo de MP não certificada")[jan] == -5.0
    assert linha(u, "Faturamento certificado (chapas e embalagens)")[jan] == 21.0   # S: 20 caixas + 1 chapas
    assert linha(u, "Faturamento não certificado (opcional)")[jan] == 34.0          # N, sem o refile
    # ZS69 APA (12,5 + 1,0 depois da quebra de página) + Papel Certificado (303 cert = 4); o 303 NC não entra
    assert linha(u, "Faturamento certificado (outros)")[jan] == 17.5
    assert linha(u, "Faturamento total")[jan] == 72.5
    assert linha(u, "Refugo total (%)")[jan] == pytest.approx(13.14)
    assert linha(u, "Fator de conversão global")[jan] == pytest.approx(0.8686)
    assert linha(u, "Recebimento de matéria-prima certificada")[1] is None          # fevereiro: sem dado ≠ zero
    # Consolidação: 50 + 100 - 62 + 1 + 3 (sem regra) - 4 (303) - 88 = 0 ; NC: 10 - 5 - 1 - 4 = 0
    dif70 = u.consolidacao["FSC Misto 70%"][-1][2][jan]
    difnc = u.consolidacao["Não certificado"][-1][2][jan]
    assert dif70 == pytest.approx(0.0) and difnc == pytest.approx(0.0)
    nomes70 = [n for n, _, _ in u.consolidacao["FSC Misto 70%"]]
    assert "TMv Z99 — SEM REGRA (exceção)" in nomes70 and "Inventário (701/702)" in nomes70
    tipos = {(e["gravidade"], e["tipo"]) for e in res.excecoes if e["unidade"] == "BE01"}
    assert ("EXCEÇÃO", "TMv sem regra") in tipos
    assert ("EXCEÇÃO", "ZS69 sem regra") in tipos             # BET ainda não classificado
    assert ("EXCEÇÃO", "Consolidação MP") not in tipos
    # Movs: TMv x mês por grupo
    assert u.movs["FSC Misto 70%"]["261"][jan] == -62.0
    assert u.movs_mat[("FSC Misto 70%", "X11")]["B-EKL"][jan] == 100.0


def test_consolidacao_que_nao_fecha_vira_excecao(cenario, tmp_path):
    con, p, ent, _ = cenario
    importar.importar(con, [ent], p, avisar=lambda *_: None)
    nova = tmp_path / "nova"
    nova.mkdir()
    zppr_txt(nova / "01 - Est Pap Klabin BE01 31Jan26.txt", [("B-EKL100220", LOTE_70, "86,000"),
                                                             ("B-LLO100220", LOTE_NC, "4,000")])
    importar.importar(con, [nova], p, avisar=lambda *_: None)
    res = calculo.calcular(con, p, ANO)
    exc = [e for e in res.excecoes if e["tipo"] == "Consolidação MP"]
    assert len(exc) == 1 and exc[0]["toneladas"] == pytest.approx(2.0) and exc[0]["mes"] == 1


def test_paulinia_fora_em_2026(cenario):
    _, p, _, _ = cenario
    assert "PL01" not in [u.codigo for u in p.unidades_do_ano(2026)]
    assert "PL01" in [u.codigo for u in p.unidades_do_ano(2025)]


def test_html_tem_as_abas_e_os_numeros(cenario):
    con, p, ent, tmp = cenario
    importar.importar(con, [ent], p, avisar=lambda *_: None)
    res = calculo.calcular(con, p, ANO)
    ex = banco.iniciar_execucao(con, "teste", ANO, p.hash)
    banco.gravar_excecoes(con, ex, res.excecoes)
    destino = relatorio_html.gerar(res, p, [dict(a) for a in banco.arquivos_ativos(con)], tmp / "r.html", {"id": ex})
    html = destino.read_text(encoding="utf-8")
    for aba in ('id="movs"', 'id="resumo"', 'id="consolidacao"', 'id="conferencias"', 'id="arquivos"'):
        assert aba in html
    assert "Betim (BE01)" in html and "FSC Misto 70%" in html
    assert "-62,0" in html and "SEM REGRA" in html
    assert con.execute("SELECT COUNT(*) FROM excecoes WHERE execucao_id = ?", (ex,)).fetchone()[0] == len(res.excecoes)
