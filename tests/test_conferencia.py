"""Conferência dos arquivos do mês: cada centro x transação x grupo, sem deixar centro sumir em silêncio.
Arquivos pequenos no mesmo layout dos TXT do SAP (MB51 'Lista de documentos de material', ZPP12 'ZPPR0010',
ZS69 'Embarques Realizados'), com o rodapé de totais."""
from pathlib import Path

import pytest

import gerar_movs as gm
from fsc import conferencia as cf, importar, parametros

PARAM_REAIS = Path(__file__).resolve().parents[1] / "sistema_fsc" / "parametros"
CFG = {"KE": {"centros": ["BE01", "GO01"], "transacoes": {
    "MB51": {"grupos": {"B": ["B-*"], "IT": ["I-*", "T-*"]}},
    "ZPP12": {"grupos": {"B": ["B-*"], "IT": ["I-*", "T-*"]}, "incluir_mes_anterior": True},
    "ZS69": {}}}}


def mb51_txt(caminho: Path, centro, linhas, rodape=None):
    cab = ["", "", "Cen.", "OrdCliente", "NºItOCl", "TMv", "E", "Material", "Referência", "Entrado", "Hora",
           "Ordem", "Lote", " Quantidade", "UMR", "UMB", " Qtd UMReg.", "Usuário", "Dep.", "Doc.mat.", "Moeda",
           " Montante em MI"]
    out = ["23.12.2026\t\t\tLista de documentos de material\t\t1", "", "\t".join(cab), ""]
    soma = 0.0
    for i, (tmv, material, lote, q) in enumerate(linhas):
        soma += q
        qt = f"{q:.3f}".replace(".", ",")
        out.append("\t".join(["", "", centro, "", "", tmv, "", material, "", "30.11.2026", "07:00:00", "ORD",
                              lote, qt, "TO", "TO", qt, "USR", "DP01", f"49{i:08d}", "BRL", "1,00"]))
    tot = f"{(soma if rodape is None else rodape):.3f}".replace(".", ",")
    out.append("\t".join(["", "****", "", "", "", "", "", "", "", "", "", "", "", tot, "TO", "TO", tot]))
    caminho.write_text("\r\n".join(out), encoding="latin-1")


def zpp12_txt(caminho: Path, centro, linhas, rodape=None, lotes_rodape=None):
    out = ["Relatório de Estoques - Analítico   Pág:     1", "KLABIN  -  ZPPR0010", "-" * 60, "",
           f"Centro:            {centro}  -  Klabin - {centro}", "Período:           00.00.0000  ~  00.00.0000",
           "-" * 60, "Material           Lote       Peso  ( Ton. )    Dt Produç  Qualidade Dep.", "-" * 60]
    soma = 0.0
    for material, lote, peso in linhas:
        soma += peso
        out.append(f"{material:<19}{lote} {peso:.3f}".replace(".", ",") + "        E     DP01    1270    2200")
    t = soma if rodape is None else rodape
    n = len(linhas) if lotes_rodape is None else lotes_rodape
    out.append(f"Total Geral:                  {t:,.3f}         {n}  Lotes".replace(",", "X").replace(".", ",")
               .replace("X", "."))
    caminho.write_text("\r\n".join(out), encoding="latin-1")


def zs69_txt(caminho: Path, centro, itens, rodape=None, orgs=("0020",)):
    out = ["Relatório de Embarques Realizados", "KLABIN  -  Z8SDR004"]
    soma = 0.0
    for org in orgs:
        out += [f"Organização de Vendas: {org} - Pap Ondulado", f"Centro:                {centro}",
                "Período:               01.11.2026 à 30.11.2026"]
        for grupo, q in itens:
            soma += q
            lin = [" "] * 230
            for a, texto in ((0, "15.11.2026 10:00:00"), (113, grupo), (158, f"{q:>13.3f}".replace(".", ",")),
                             (186, "TO")):
                lin[a:a + len(texto)] = list(texto)
            out.append("".join(lin).rstrip())
    t = soma if rodape is None else rodape
    out.append(f"     Total do centro:          {t:.3f}".replace(".", ",") + "     1,000  TO")
    caminho.write_text("\r\n".join(out), encoding="latin-1")


@pytest.fixture
def p():
    return parametros.carregar(PARAM_REAIS)


def mes_completo(pasta: Path, centro="BE01"):
    d = pasta / centro
    d.mkdir(parents=True, exist_ok=True)
    mb51_txt(d / f"11 - Mov Pap {centro} Nov26.txt", centro, [("261", "B-EKL1", "276L191481", -1.5),
                                                             ("X11", "B-EKL1", "276L191481", 2.25)])
    mb51_txt(d / f"11 - Mov Terc {centro} Nov26.txt", centro, [("101", "T-ABC1", "MN6L000001", 3.0)])
    for mes, dia in (("Out", "31"), ("Nov", "30")):
        zpp12_txt(d / f"xx - Est Pap Klabin {centro} {dia}{mes}26.txt", centro, [("B-EKL1", "276G140523", 2.261),
                                                                                ("B-EKL1", "276G140622", 0.818)])
        zpp12_txt(d / f"xx - Est Pap Terc {centro} {dia}{mes}26.txt", centro, [("I-XYZ1", "MN6L000002", 1.0)])
    zs69_txt(d / f"11 - Faturamento SAP {centro} Nov26.txt", centro, [("ARA", 10.5), ("BET", 2.0)])
    return d


def status(res, centro, tc, grupo="", periodo="11/2026"):
    return next(it for it in res["itens"] if it["centro"] == centro and it["transacao"] == tc
                and it["grupo"] == grupo and it["periodo"] == periodo)


def test_mes_completo_fica_ok(tmp_path, p):
    mes_completo(tmp_path, "BE01")
    mes_completo(tmp_path, "GO01")
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    assert res["contagem"] == {"OK": 14}, cf.texto(res)
    assert res["ok"]
    it = status(res, "BE01", "MB51", "B-*")
    assert it["linhas"] == 2 and it["total"] == pytest.approx(0.75)
    assert status(res, "BE01", "ZPP12", "B-*", "10/2026")["status"] == "OK"


def test_centro_sem_nenhum_arquivo_aparece(tmp_path, p):
    mes_completo(tmp_path, "BE01")
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    assert not res["ok"]
    assert res["contagem"]["FALTA"] == 7
    assert any("GO01: NENHUM arquivo" in l for l in cf.texto(res))


def test_falta_um_grupo_de_um_centro(tmp_path, p):
    d = mes_completo(tmp_path, "BE01")
    mes_completo(tmp_path, "GO01")
    (d / "11 - Mov Terc BE01 Nov26.txt").unlink()
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    assert status(res, "BE01", "MB51", "I-*/T-*")["status"] == "FALTA"
    assert res["contagem"]["OK"] == 13


def test_total_do_rodape_diferente(tmp_path, p):
    d = mes_completo(tmp_path, "BE01")
    mb51_txt(d / "11 - Mov Pap BE01 Nov26.txt", "BE01", [("261", "B-EKL1", "276L191481", -1.5)], rodape=10.0)
    zpp12_txt(d / "xx - Est Pap Klabin BE01 30Nov26.txt", "BE01", [("B-EKL1", "276G140523", 2.261)],
              lotes_rodape=5)
    zs69_txt(d / "11 - Faturamento SAP BE01 Nov26.txt", "BE01", [("ARA", 10.5)], rodape=99.0)
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    assert status(res, "BE01", "MB51", "B-*")["status"] == "TOTAL DIFERE"
    assert status(res, "BE01", "ZPP12", "B-*")["status"] == "TOTAL DIFERE"
    assert status(res, "BE01", "ZS69")["status"] == "TOTAL DIFERE"


def test_centro_errado_dentro_do_arquivo(tmp_path, p):
    d = mes_completo(tmp_path, "BE01")
    mb51_txt(d / "11 - Mov Pap BE01 Nov26.txt", "GO01", [("261", "B-EKL1", "276L191481", -1.5)])
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    it = status(res, "BE01", "MB51", "B-*")
    assert it["status"] == "CENTRO ERRADO" and "GO01" in it["detalhe"][0]


def test_arquivo_vazio_e_sem_dados_nao_falta(tmp_path, p):
    d = mes_completo(tmp_path, "BE01")
    mb51_txt(d / "11 - Mov Terc BE01 Nov26.txt", "BE01", [])
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    assert status(res, "BE01", "MB51", "I-*/T-*")["status"] == "SEM DADOS"


def test_zs69_avisa_org_de_vendas_ausente(tmp_path, p):
    mes_completo(tmp_path, "BE01")
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    it = status(res, "BE01", "ZS69")
    assert it["status"] == "OK" and any("1220" in d for d in it["detalhe"])


def test_mb51_txt_com_titulos_curtos_e_importado(tmp_path, p):
    """O TXT da MB51 vem com 'Cen.', 'TMv', 'Doc.mat.': antes o importador não reconhecia o arquivo."""
    d = mes_completo(tmp_path, "BE01")
    tipo, regs = gm.ler_txt(d / "11 - Mov Pap BE01 Nov26.txt")
    assert tipo == "totais"
    fonte, dados, _ = importar.ler_arquivo(d / "11 - Mov Pap BE01 Nov26.txt", p)
    assert fonte == "MB51"
    lista, subtotais = gm.tratar_registros("totais", dados, d / "11 - Mov Pap BE01 Nov26.txt", [])
    assert len(lista) == 2 and subtotais == 1


def test_mb51_so_com_subtotais(tmp_path, p):
    d = mes_completo(tmp_path, "BE01")
    mb51_txt(d / "11 - Mov Pap BE01 Nov26.txt", "BE01", [], rodape=56.35)
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    assert status(res, "BE01", "MB51", "B-*")["status"] == "SÓ SUBTOTAIS"
    assert not res["ok"]


def log_robo(caminho: Path, linhas, ts="1798036000000"):
    """Mesmo formato do log que o robô de console baixa no fim da rodada."""
    corpo = ["11:21:36  Início", "", "", "transacao;item;status;arquivo;obs"] + [";".join(l) for l in linhas]
    (caminho / f"log_extracao_console X 2026-11 {ts}.txt").write_text("\r\n".join(corpo), encoding="utf-8")


def test_sem_arquivo_mas_robo_registrou_sem_dados(tmp_path, p):
    d = mes_completo(tmp_path, "BE01")
    mes_completo(tmp_path, "GO01")
    (d / "11 - Mov Terc BE01 Nov26.txt").unlink()
    (d / "xx - Est Pap Terc BE01 30Nov26.txt").unlink()
    (d / "11 - Faturamento SAP BE01 Nov26.txt").unlink()
    log_robo(tmp_path, [
        ("MB51", "BE01 Terc", "SEM DADOS", "11 - Mov Terc BE01 Nov26.txt", "lista só com cabeçalho"),
        ("ZPP12", "BE01 Terc 30.11.2026", "SEM DADOS", "11 - Est Pap Terc BE01 30Nov26.txt",
         "Dados não encontrados para a seleção!"),
        ("ZS69", "BE01", "ERRO", "11 - Faturamento SAP BE01 Nov26.txt", "esperei 30 s"),
    ])
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    mb = status(res, "BE01", "MB51", "I-*/T-*")
    assert mb["status"] == "SEM DADOS" and "robô registrou SEM DADOS" in mb["detalhe"][0]
    assert status(res, "BE01", "ZPP12", "I-*/T-*")["status"] == "SEM DADOS"
    assert status(res, "BE01", "ZPP12", "B-*")["status"] == "OK"            # Terc não vira Pap pelo nome
    zs = status(res, "BE01", "ZS69")
    assert zs["status"] == "FALTA" and "ERRO" in zs["detalhe"][0]           # só SEM DADOS dispensa o arquivo
    assert not res["ok"]


def test_log_sem_dados_nao_vale_para_outro_mes_teste_ou_se_rodada_seguinte_falhou(tmp_path, p):
    d = mes_completo(tmp_path, "BE01")
    mes_completo(tmp_path, "GO01")
    for n in ("11 - Mov Terc BE01 Nov26.txt", "xx - Est Pap Terc BE01 31Out26.txt", "11 - Mov Terc GO01 Nov26.txt"):
        (d.parent / n.split()[-2] / n).unlink()
    log_robo(tmp_path, [
        ("MB51", "BE01 Terc", "SEM DADOS", "11 - Mov Terc BE01 Nov26.txt", ""),
        ("ZPP12", "BE01 Terc", "SEM DADOS", "11 - Est Pap Terc BE01 30Nov26.txt", ""),   # Nov, não Out
        ("MB51", "GO01 Terc", "SEM DADOS", "11 - Mov Terc GO01 Nov26 TESTE 01-03.txt", ""),
    ], ts="1798036000000")
    log_robo(tmp_path, [("MB51", "BE01 Terc", "ERRO", "11 - Mov Terc BE01 Nov26.txt", "caiu")], ts="1798039999999")
    res = cf.conferir([tmp_path], 2026, 11, CFG, p)
    assert status(res, "BE01", "MB51", "I-*/T-*")["status"] == "FALTA"            # a rodada mais nova deu ERRO
    assert status(res, "BE01", "ZPP12", "I-*/T-*", "10/2026")["status"] == "FALTA"
    assert status(res, "GO01", "MB51", "I-*/T-*")["status"] == "FALTA"            # rodada de TESTE não conta
