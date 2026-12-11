"""Situação de um mês do fechamento: o que já chegou no banco, por unidade e por fonte.

Usado pela tela "Fechamento do mês" do app (botão Atualizar mês) para mostrar o que falta:
    MB51        movimentos do mês (mês da extração)
    ZPP12 ini   estoque no fim do mês anterior (estoque inicial do mês)
    ZPP12 fim   estoque no fim do mês
    ZS69        faturamento "Outros" (aparas, tubetes...)
    BI          faturamento de chapas e embalagens (export manual do BI)
    TW          Total Waste da Controladoria (parametros/total_waste.csv)
"""
from __future__ import annotations

import csv
from pathlib import Path

from .parametros import Parametros

FONTES = ("MB51", "ZPP12 ini", "ZPP12 fim", "ZS69", "BI", "TW")


def _mes_anterior(ano: int, mes: int) -> tuple[int, int]:
    return (ano - 1, 12) if mes == 1 else (ano, mes - 1)


def situacao_mes(con, p: Parametros, ano: int, mes: int) -> dict:
    """{'unidades': [{codigo, nome, fontes: {fonte: {ok, valor, texto}}}], 'faltam': {fonte: n}, 'completo': bool}"""
    def por_unidade(sql, args):
        return {r[0]: (r[1], r[2]) for r in con.execute(sql, args)}

    mb51 = por_unidade("SELECT unidade, COUNT(*), SUM(quantidade) FROM movimentos WHERE ano=? AND mes=? "
                       "GROUP BY unidade", (ano, mes))
    ai, mi = _mes_anterior(ano, mes)
    est_ini = por_unidade("SELECT unidade, COUNT(*), SUM(peso) FROM estoques WHERE ano=? AND mes=? "
                          "GROUP BY unidade", (ai, mi))
    est_fim = por_unidade("SELECT unidade, COUNT(*), SUM(peso) FROM estoques WHERE ano=? AND mes=? "
                          "GROUP BY unidade", (ano, mes))
    zs69 = por_unidade("SELECT unidade, COUNT(*), SUM(toneladas) FROM faturamento WHERE fonte='ZS69' "
                       "AND ano=? AND mes=? GROUP BY unidade", (ano, mes))
    bi = por_unidade("SELECT unidade, COUNT(*), SUM(toneladas) FROM faturamento WHERE fonte='BI' "
                     "AND ano=? AND mes=? GROUP BY unidade", (ano, mes))
    # a ZS69 e o BI vêm num arquivo só para várias unidades: se o mês chegou para alguma, a unidade sem
    # linha teve zero no mês (não é arquivo faltando)
    zs69_mes, bi_mes = bool(zs69), bool(bi)

    unidades, faltam = [], {f: 0 for f in FONTES}
    for u in p.unidades_do_ano(ano):
        c = u.codigo
        fontes = {}

        def pos(fonte, d, unid="t", geral=False):
            if c in d:
                n, t = d[c]
                fontes[fonte] = {"ok": True, "valor": round(t or 0.0, 3), "texto": f"{(t or 0.0):,.1f} {unid}"
                                 .replace(",", "X").replace(".", ",").replace("X", ".")}
            elif geral:
                fontes[fonte] = {"ok": True, "valor": 0.0, "texto": "sem embarque"}
            else:
                fontes[fonte] = {"ok": False, "valor": None, "texto": "falta"}
                faltam[fonte] += 1

        pos("MB51", {k: (n, n) for k, (n, _) in mb51.items()}, "linhas")
        if "MB51" in fontes and fontes["MB51"]["ok"]:
            fontes["MB51"]["texto"] = f"{mb51[c][0]:,} linhas".replace(",", ".")
        pos("ZPP12 ini", est_ini)
        pos("ZPP12 fim", est_fim)
        pos("ZS69", zs69, geral=zs69_mes)
        pos("BI", bi, geral=bi_mes)
        tw = p.tw.get((c, ano, mes))
        if tw:
            fontes["TW"] = {"ok": True, "valor": tw[0], "texto": f"{tw[0]:.2f} %".replace(".", ",")}
        else:
            fontes["TW"] = {"ok": False, "valor": None, "texto": "falta"}
            faltam["TW"] += 1
        unidades.append({"codigo": c, "nome": u.nome, "fontes": fontes})
    return {"ano": ano, "mes": mes, "fontes": list(FONTES), "unidades": unidades, "faltam": faltam,
            "completo": not any(faltam.values())}


def gravar_tw(p: Parametros, ano: int, mes: int, valores: dict, fonte: str = "Controladoria") -> int:
    """Grava o Total Waste (%) do mês em parametros/total_waste.csv. valores = {unidade: pct ou None}.
    Substitui a linha do mesmo (unidade, ano, mês); None/vazio apaga. Devolve quantas linhas mudaram."""
    caminho = Path(p.pasta) / "total_waste.csv"
    campos = ["unidade", "ano", "mes", "refugo_pct", "fonte"]
    linhas = []
    if caminho.exists():
        with open(caminho, encoding="utf-8-sig", newline="") as f:
            linhas = [r for r in csv.DictReader(f, delimiter=";")]
    validas = {u.codigo for u in p.unidades}
    alvo = {}
    for u, v in valores.items():
        u = str(u).upper().strip()
        if u not in validas:
            raise ValueError(f"unidade desconhecida: {u}")
        if v in (None, ""):
            alvo[u] = None
            continue
        pct = float(str(v).replace(",", "."))
        if not 0 <= pct < 100:
            raise ValueError(f"{u}: Total Waste fora de 0 a 100 ({v})")
        alvo[u] = pct
    mudou, saida, feitos = 0, [], set()
    for r in linhas:
        u = (r.get("unidade") or "").upper()
        try:
            mesma = u in alvo and int(float(r.get("ano") or 0)) == ano and int(float(r.get("mes") or 0)) == mes
        except ValueError:
            mesma = False
        if mesma:
            feitos.add(u)
            novo = alvo[u]
            if novo is None:
                mudou += 1
                continue
            try:
                antigo = float(str(r.get("refugo_pct")).replace(",", "."))
            except ValueError:
                antigo = None
            if antigo is None or abs(antigo - novo) > 1e-9:
                mudou += 1
            r = {"unidade": u, "ano": str(ano), "mes": str(mes), "refugo_pct": f"{novo:g}", "fonte": fonte}
        saida.append({k: r.get(k, "") for k in campos})
    for u, v in alvo.items():
        if u not in feitos and v is not None:
            saida.append({"unidade": u, "ano": str(ano), "mes": str(mes), "refugo_pct": f"{v:g}", "fonte": fonte})
            mudou += 1
    ordem = {u.codigo: i for i, u in enumerate(p.unidades)}
    saida.sort(key=lambda r: (ordem.get(r["unidade"], 999), int(r["ano"] or 0), int(r["mes"] or 0)))
    tmp = caminho.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=campos, delimiter=";", lineterminator="\r\n")
        w.writeheader()
        w.writerows(saida)
    tmp.replace(caminho)
    return mudou
