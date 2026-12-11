"""Resumo FSC KE em Excel, com as mesmas abas do HTML (Resumo, Movs, Consolidação MP, Conferências, Arquivos).

Serve para publicar no SharePoint: o Excel Online abre o .xlsx no navegador (o .html o SharePoint só baixa).
Cada linha leva a unidade na coluna A, então o filtro do Excel funciona como o seletor "Unidade" do HTML.
Mês sem dado importado fica vazio (diferente de zero), como no HTML.
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

import xlsxwriter

from .calculo import MESES, Resultado
from .parametros import GRUPO_SEM_CERT, GRUPO_SEM_LOTE, Parametros

VERDE, VERDE_CLARO, CINZA = "#0F6B3B", "#E1F1E8", "#F3F6F4"


class _Estilos:
    def __init__(self, wb):
        f = wb.add_format
        self.titulo = f({"bold": True, "font_size": 15, "font_color": VERDE})
        self.sub = f({"italic": True, "font_color": "#5B7566"})
        self.cab = f({"bold": True, "font_color": "#FFFFFF", "bg_color": VERDE, "border": 1, "border_color": "#CFE3D6",
                      "align": "center", "valign": "vcenter"})
        self.cab_t = f({"bold": True, "font_color": "#FFFFFF", "bg_color": VERDE, "border": 1, "border_color": "#CFE3D6"})
        self.t = f({"border": 1, "border_color": "#E1E8E4"})
        self.n1 = f({"num_format": "#,##0.0", "border": 1, "border_color": "#E1E8E4"})
        self.n2 = f({"num_format": "#,##0.00", "border": 1, "border_color": "#E1E8E4"})
        self.n3 = f({"num_format": "#,##0.000", "border": 1, "border_color": "#E1E8E4"})
        self.g_t = f({"bold": True, "bg_color": VERDE_CLARO, "border": 1, "border_color": "#CFE3D6"})
        self.g_n = f({"bold": True, "bg_color": VERDE_CLARO, "num_format": "#,##0.0", "border": 1, "border_color": "#CFE3D6"})
        self.tot_t = f({"bold": True, "border": 1, "border_color": "#E1E8E4"})
        self.tot_n1 = f({"bold": True, "num_format": "#,##0.0", "border": 1, "border_color": "#E1E8E4"})
        self.tot_n2 = f({"bold": True, "num_format": "#,##0.00", "border": 1, "border_color": "#E1E8E4"})
        self.tot_n3 = f({"bold": True, "num_format": "#,##0.000", "border": 1, "border_color": "#E1E8E4"})
        self.det_t = f({"font_color": "#5B7566", "indent": 2, "border": 1, "border_color": "#EEF2EF"})
        self.det_n = f({"font_color": "#5B7566", "num_format": "#,##0.0", "border": 1, "border_color": "#EEF2EF"})
        self.est_t = f({"italic": True, "bg_color": CINZA, "border": 1, "border_color": "#E1E8E4"})
        self.est_n = f({"italic": True, "bg_color": CINZA, "num_format": "#,##0.0", "border": 1, "border_color": "#E1E8E4"})
        self.bom = f({"num_format": "#,##0.00", "font_color": VERDE, "bold": True, "border": 1, "border_color": "#E1E8E4"})
        self.ruim = f({"num_format": "#,##0.00", "font_color": "#FFFFFF", "bg_color": "#A33A2B", "bold": True,
                       "border": 1, "border_color": "#E1E8E4"})
        self.exc = f({"bold": True, "font_color": "#A33A2B", "border": 1, "border_color": "#E1E8E4"})
        self.ate = f({"bold": True, "font_color": "#8A5A12", "border": 1, "border_color": "#E1E8E4"})
        self.quebra = f({"text_wrap": True, "valign": "top", "border": 1, "border_color": "#E1E8E4"})


def _linha(ws, r, c0, valores, fmt, tem=None):
    """Escreve os 12 meses a partir da coluna c0; mês sem dado (None ou tem[m] falso) fica vazio."""
    for m, v in enumerate(valores):
        if v is None or (tem is not None and not tem[m]):
            ws.write_blank(r, c0 + m, None, fmt)
        else:
            ws.write_number(r, c0 + m, v, fmt)


def _total(vs):
    vs = [v for v in vs if v is not None]
    return sum(vs) if vs else None


def _cabecalho(ws, e, r, primeiras, total="Total"):
    for c, nome in enumerate(primeiras):
        ws.write(r, c, nome, e.cab_t)
    for m, nome in enumerate(MESES):
        ws.write(r, len(primeiras) + m, nome, e.cab)
    ws.write(r, len(primeiras) + 12, total, e.cab)
    return len(primeiras)


def _topo(ws, e, titulo, sub):
    ws.write(0, 0, titulo, e.titulo)
    ws.write(1, 0, sub, e.sub)
    return 3


def aba_resumo(wb, e, res: Resultado):
    ws = wb.add_worksheet("Resumo")
    r = _topo(ws, e, f"Resumo FSC KE {res.ano}", "Mesmas linhas da aba Resumo da planilha. Célula vazia = dado ainda "
              "não importado (diferente de zero).")
    c0 = _cabecalho(ws, e, r, ["Unidade", "Item", "Fonte"])
    ws.freeze_panes(r + 1, c0)
    ini = r
    for u in res.unidades:
        for i, (ind, fonte, vs, tot) in enumerate(u.resumo):
            r += 1
            forte = i in (2, 5, 8, 12)
            if i == 13:
                fn = e.tot_n2 if forte else e.n2
            elif i == 14:
                fn = e.tot_n3 if forte else e.n3
            else:
                fn = e.tot_n1 if forte else e.n1
            ft = e.tot_t if forte else e.t
            ws.write(r, 0, u.nome, ft)
            ws.write(r, 1, ind, ft)
            ws.write(r, 2, fonte, ft)
            _linha(ws, r, c0, vs, fn)
            if tot is None:
                ws.write_blank(r, c0 + 12, None, fn)
            else:
                ws.write_number(r, c0 + 12, tot, e.tot_n2 if i == 13 else e.tot_n3 if i == 14 else e.tot_n1)
        d = u.disponibilidade
        if d and d.get("resultado"):
            r += 1
            ws.write(r, 0, u.nome, e.sub)
            ws.write(r, 1, f"Disponibilidade ({d['meses']}): faturamento de produtos {d['faturamento_produtos']:,.1f} t "
                           f"÷ MP disponível {d['mp_disponivel']:,.1f} t = {d['razao']:.2f}; fator médio "
                           f"{d['fator_medio']:.2f} → {d['resultado']}", e.sub)
    ws.autofilter(ini, 0, r, c0 + 12)
    ws.set_column(0, 0, 24)
    ws.set_column(1, 1, 46)
    ws.set_column(2, 2, 34)
    ws.set_column(c0, c0 + 12, 11)


def aba_movs(wb, e, res: Resultado, p: Parametros):
    ws = wb.add_worksheet("Movs")
    r = _topo(ws, e, f"Movs por unidade {res.ano}", "Soma da quantidade (t) da MB51 por TMv e mês, agrupada pelo Tipo "
              "Cert do lote. Use o + à esquerda para abrir os grupos de material de cada TMv.")
    c0 = _cabecalho(ws, e, r, ["Unidade", "Grupo / TMv", "Descrição"], "Total Geral")
    ws.freeze_panes(r + 1, c0)
    ini = r
    for u in res.unidades:
        if not u.movs:
            r += 1
            ws.write(r, 0, u.nome, e.t)
            ws.write(r, 1, "Nenhum movimento importado", e.sub)
            continue
        tem = [m + 1 in u.meses_mb51 for m in range(12)]
        geral = [0.0] * 12
        for g, tmvs in u.movs.items():
            sub = [sum(vs[m] for vs in tmvs.values()) for m in range(12)]
            rot = g + (" (fora do Resumo)" if g == GRUPO_SEM_LOTE else
                       " (tratado como não certificado)" if g == GRUPO_SEM_CERT else "")
            r += 1
            ws.write(r, 0, u.nome, e.g_t)
            ws.write(r, 1, rot, e.g_t)
            ws.write_blank(r, 2, None, e.g_t)
            _linha(ws, r, c0, sub, e.g_n, tem)
            ws.write_number(r, c0 + 12, sum(sub), e.g_n)
            for t, vs in tmvs.items():
                r += 1
                regra = p.regra_tmv(t)
                ws.write(r, 0, u.nome, e.t)
                ws.write(r, 1, f"TMv {t}", e.t)
                ws.write(r, 2, regra.get("descricao", "") if regra else "SEM REGRA", e.t if regra else e.exc)
                _linha(ws, r, c0, vs, e.n1, tem)
                ws.write_number(r, c0 + 12, sum(vs), e.tot_n1)
                for gm_, vm in u.movs_mat.get((g, t), {}).items():
                    r += 1
                    ws.set_row(r, None, None, {"level": 1, "hidden": True})
                    ws.write(r, 0, u.nome, e.det_t)
                    ws.write(r, 1, f"TMv {t}", e.det_t)
                    ws.write(r, 2, gm_, e.det_t)
                    _linha(ws, r, c0, vm, e.det_n, tem)
                    ws.write_number(r, c0 + 12, sum(vm), e.det_n)
            if g != GRUPO_SEM_LOTE:
                geral = [a + b for a, b in zip(geral, sub)]
        r += 1
        ws.write(r, 0, u.nome, e.tot_t)
        ws.write(r, 1, "Total geral (sem as linhas sem lote)", e.tot_t)
        ws.write_blank(r, 2, None, e.tot_t)
        _linha(ws, r, c0, geral, e.tot_n1, tem)
        ws.write_number(r, c0 + 12, sum(geral), e.tot_n1)
    ws.autofilter(ini, 0, r, c0 + 12)
    ws.outline_settings(True, False, True, False)        # o + fica em cima da TMv
    ws.set_column(0, 0, 24)
    ws.set_column(1, 1, 30)
    ws.set_column(2, 2, 26)
    ws.set_column(c0, c0 + 12, 11)


def aba_consolidacao(wb, e, res: Resultado):
    ws = wb.add_worksheet("Consolidação MP")
    r = _topo(ws, e, f"Consolidação MP {res.ano}", "Estoque inicial (ZPP12) + todas as TMvs do mês (MB51) − estoque "
              "final (ZPP12), por grupo de certificação. Deve dar zero; acima de 0,01 t fica em vermelho.")
    c0 = _cabecalho(ws, e, r, ["Unidade", "Grupo", "Item"])
    ws.freeze_panes(r + 1, c0)
    ini = r
    for u in res.unidades:
        for g, linhas in u.consolidacao.items():
            for nome, tipo, vs in linhas:
                r += 1
                if tipo == "dif":
                    ft = e.tot_t
                    for m, v in enumerate(vs):
                        if v is None:
                            ws.write_blank(r, c0 + m, None, e.t)
                        else:
                            ws.write_number(r, c0 + m, v, e.ruim if abs(v) > 0.01 else e.bom)
                    ws.write_blank(r, c0 + 12, None, e.t)
                else:
                    ft, fn = (e.est_t, e.est_n) if tipo == "est" else (e.exc, e.n1) if tipo == "sem_regra" else (e.t, e.n1)
                    _linha(ws, r, c0, vs, fn)
                    tot = None if tipo == "est" else _total(vs)
                    if tot is None:
                        ws.write_blank(r, c0 + 12, None, fn)
                    else:
                        ws.write_number(r, c0 + 12, tot, e.tot_n1)
                ws.write(r, 0, u.nome, ft)
                ws.write(r, 1, g, ft)
                ws.write(r, 2, nome, ft)
    ws.autofilter(ini, 0, r, c0 + 12)
    ws.set_column(0, 0, 24)
    ws.set_column(1, 1, 22)
    ws.set_column(2, 2, 36)
    ws.set_column(c0, c0 + 12, 11)


def aba_conferencias(wb, e, res: Resultado, p: Parametros):
    ws = wb.add_worksheet("Conferências")
    cont = {g: sum(1 for x in res.excecoes if x["gravidade"] == g) for g in ("EXCEÇÃO", "ATENÇÃO", "INFO")}
    r = _topo(ws, e, "Conferências", f"{cont['EXCEÇÃO']} exceção(ões), {cont['ATENÇÃO']} atenção, {cont['INFO']} info. "
              "EXCEÇÃO precisa ser resolvida ou justificada antes de publicar o Resumo.")
    for c, nome in enumerate(["Gravidade", "Tipo", "Unidade", "Mês", "t", "O que fazer / detalhe"]):
        ws.write(r, c, nome, e.cab_t)
    ws.freeze_panes(r + 1, 0)
    ini = r
    for x in res.excecoes:
        r += 1
        ws.write(r, 0, x["gravidade"], e.exc if x["gravidade"] == "EXCEÇÃO" else e.ate if x["gravidade"] == "ATENÇÃO" else e.t)
        ws.write(r, 1, x["tipo"], e.t)
        ws.write(r, 2, p.nome_unidade(x["unidade"]) if x["unidade"] else "", e.t)
        ws.write(r, 3, MESES[x["mes"] - 1] if x.get("mes") else "", e.t)
        if x.get("toneladas") is None:
            ws.write_blank(r, 4, None, e.n1)
        else:
            ws.write_number(r, 4, x["toneladas"], e.n1)
        ws.write(r, 5, x["mensagem"], e.quebra)
    ws.autofilter(ini, 0, max(r, ini), 5)
    ws.set_column(0, 0, 12)
    ws.set_column(1, 1, 26)
    ws.set_column(2, 2, 24)
    ws.set_column(3, 3, 7)
    ws.set_column(4, 4, 11)
    ws.set_column(5, 5, 90)


def aba_arquivos(wb, e, arquivos, p: Parametros, execucao: dict):
    ws = wb.add_worksheet("Arquivos")
    r = _topo(ws, e, "Arquivos de origem", f"Execução nº {execucao.get('id', '')} em {execucao.get('quando', '')} por "
              f"{execucao.get('usuario', '')}. Parâmetros versão {p.hash}. O SHA-256 identifica cada arquivo.")
    for c, nome in enumerate(["Fonte", "Arquivo", "Linhas", "Repetidas", "Importado em", "SHA-256", "Avisos"]):
        ws.write(r, c, nome, e.cab_t)
    ws.freeze_panes(r + 1, 0)
    ini = r
    fi = wb.add_format({"num_format": "#,##0", "border": 1, "border_color": "#E1E8E4"})
    for a in arquivos:
        r += 1
        ws.write(r, 0, a["fonte"], e.t)
        ws.write(r, 1, a["nome"], e.t)
        ws.write_number(r, 2, a["linhas"] or 0, fi)
        ws.write_number(r, 3, a["linhas_repetidas"] or 0, fi)
        ws.write(r, 4, (a["importado_em"] or "").replace("T", " "), e.t)
        ws.write(r, 5, a["sha256"], e.t)
        ws.write(r, 6, a["obs"] or "", e.quebra)
    ws.autofilter(ini, 0, max(r, ini), 6)
    ws.set_column(0, 0, 8)
    ws.set_column(1, 1, 48)
    ws.set_column(2, 3, 10)
    ws.set_column(4, 4, 19)
    ws.set_column(5, 5, 20)
    ws.set_column(6, 6, 70)


def gerar(res: Resultado, p: Parametros, arquivos, destino: Path, execucao: dict | None = None) -> Path:
    """Grava o .xlsx (primeiro num arquivo temporário, para não deixar um Excel pela metade na pasta do SharePoint)."""
    execucao = execucao or {}
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    tmp = destino.with_name("~" + destino.name)
    wb = xlsxwriter.Workbook(str(tmp))
    wb.set_properties({"title": f"Resumo FSC KE {res.ano}", "subject": "Resumo FSC KE",
                       "comments": f"Gerado em {dt.datetime.now():%d/%m/%Y %H:%M} · parâmetros {p.hash}"})
    e = _Estilos(wb)
    aba_resumo(wb, e, res)
    aba_movs(wb, e, res, p)
    aba_consolidacao(wb, e, res)
    aba_conferencias(wb, e, res, p)
    aba_arquivos(wb, e, arquivos, p, execucao)
    wb.close()
    tmp.replace(destino)
    return destino
