#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
contar_tmvs.py - Conta quais TMvs aparecem nas MB51 (planilhas Movs, aba "Dados Totais",
ou exports diretos da MB51 como "11 - Mov Ke Be01 Nov26.xlsx").

Serve para a homologacao das TMvs (Fase 0): mostra so as TMvs que existem de fato
nos dados, com quantidade de linhas, peso liquido, centros e meses, e cruza com a
planilha de homologacao (TMVs_KE_homologacao.xlsx) para dizer a categoria proposta
e se a TMv ja foi aprovada.

USO
    python contar_tmvs.py "C:\\pasta\\com\\as\\Movs" [--ano 2026] [--homologacao arquivo.xlsx]
    (ou arraste a pasta sobre "Contar TMvs.bat")

SAIDA
    "Contagem TMvs <ano>.xlsx" dentro da pasta informada, com as abas:
      Por TMv          - uma linha por TMv: linhas, peso (t), centros, meses, categoria, status
      Centro x TMv     - peso (t) por centro e TMv
      Sem regra        - TMvs que aparecem nos dados e nao estao aprovadas
"""
import sys
import argparse
import datetime as dt
from pathlib import Path
from collections import defaultdict

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ABA = "Dados Totais"
MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]


def numero(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(".", "").replace(",", ".")
    neg = s.endswith("-")
    try:
        x = float(s.rstrip("-"))
    except ValueError:
        return 0.0
    return -x if neg else x


def tmv_txt(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip().upper()


def mes_num(v):
    if isinstance(v, (int, float)):
        return int(v)
    if isinstance(v, str) and v.strip() in MESES:
        return MESES.index(v.strip()) + 1
    return None


def achar_aba(wb):
    """Aba 'Dados Totais' (planilha Movs) ou a primeira aba com cabecalho de MB51."""
    nomes = [ABA] + [n for n in wb.sheetnames if n != ABA]
    for n in nomes:
        if n not in wb.sheetnames:
            continue
        ws = wb[n]
        cab = next(ws.iter_rows(max_row=1, values_only=True), None) or ()
        cab = [str(c).strip() if c is not None else "" for c in cab]
        if "Tipo de movimento" in cab and "Quantidade" in cab:
            return ws
    return None


def ler_movs(caminho, ano, acc, avisos, vistos):
    try:
        wb = load_workbook(caminho, read_only=True, data_only=True)
    except Exception as e:  # arquivo aberto, corrompido...
        avisos.append(f"{caminho.name}: nao abriu ({e})")
        return 0
    ws = achar_aba(wb)
    if ws is None:
        avisos.append(f"{caminho.name}: nenhuma aba com colunas da MB51, ignorado")
        wb.close()
        return 0
    linhas = ws.iter_rows(values_only=True)
    cab = [str(c).strip() if c is not None else "" for c in next(linhas, [])]
    def idx(nome):
        return cab.index(nome) if nome in cab else None
    i_ano, i_mes, i_cen = idx("Ano"), idx("Mês"), idx("Centro")
    i_tmv, i_mat, i_qtd, i_dep = idx("Tipo de movimento"), idx("Material"), idx("Quantidade"), idx("Depósito")
    i_dt, i_doc, i_lote = idx("Data de entrada"), idx("Doc.material"), idx("Lote")
    if i_tmv is None or i_qtd is None:
        avisos.append(f"{caminho.name}: sem colunas 'Tipo de movimento'/'Quantidade', ignorado")
        wb.close()
        return 0
    n = 0
    subtotais = [0]
    for r in linhas:
        if r is None or all(c is None for c in r):
            continue
        a = r[i_ano] if i_ano is not None else None
        data = r[i_dt] if i_dt is not None else None
        if a in (None, "") and isinstance(data, (dt.date, dt.datetime)):
            a = data.year
        if ano and a not in (None, "") and int(numero(a)) != ano:
            continue
        t = tmv_txt(r[i_tmv])
        if not t:
            continue
        cen = str(r[i_cen]).strip() if i_cen is not None and r[i_cen] else "?"
        mat = str(r[i_mat]).strip() if i_mat is not None and r[i_mat] else ""
        origem = {"B": "Klabin (B-*)", "I": "Terceiros (I-*)", "T": "Terceiros (T-*)"}.get(mat[:1].upper(), "Outros")
        m = mes_num(r[i_mes]) if i_mes is not None else None
        if not m and isinstance(data, (dt.date, dt.datetime)):
            m = data.month
        q = numero(r[i_qtd])
        # O export da MB51 traz linhas de SUBTOTAL (por material e por TMv): sem documento e sem lote.
        # Elas repetem a soma das linhas de cima e, se entrarem, a tonelagem sai 3x maior.
        sem_doc = i_doc is None or r[i_doc] in (None, "")
        sem_lote = i_lote is None or r[i_lote] in (None, "")
        if sem_doc and sem_lote:
            subtotais[0] += 1
            continue
        # a mesma linha pode estar no export da MB51 e na planilha Movs: conta uma vez so
        if i_doc is not None and r[i_doc]:
            chave = (cen, t, str(r[i_doc]), mat, str(r[i_lote]) if i_lote is not None else "", round(q, 6))
            if chave in vistos:
                continue
            vistos.add(chave)
        d = acc[t]
        d["linhas"] += 1
        d["peso"] += q
        d["entrada"] += q if q > 0 else 0
        d["saida"] += q if q < 0 else 0
        d["centros"].add(cen)
        d["origens"].add(origem)
        if m:
            d["meses"].add(m)
        if i_dep is not None and r[i_dep]:
            d["depositos"].add(str(r[i_dep]).strip())
        d["por_centro"][cen] += q
        n += 1
    wb.close()
    if subtotais[0]:
        avisos.append(f"{caminho.name}: {subtotais[0]} linha(s) de subtotal do export ignoradas")
    return n


def ler_homologacao(caminho):
    if not caminho or not Path(caminho).exists():
        return {}
    wb = load_workbook(caminho, read_only=True, data_only=True)
    ws = wb["TMvs"]
    it = ws.iter_rows(values_only=True)
    cab = [str(c) for c in next(it)]
    out = {}
    for r in it:
        if not r or r[0] is None:
            continue
        reg = dict(zip(cab, r))
        out[tmv_txt(r[0])] = reg
    wb.close()
    return out


def main():
    ap = argparse.ArgumentParser(description="Conta as TMvs que aparecem nas planilhas Movs.")
    ap.add_argument("pasta", nargs="?", default=".", help="pasta com as MB51 (.xlsx) ou as planilhas Movs; subpastas tambem sao lidas")
    ap.add_argument("--ano", type=int, default=dt.date.today().year if dt.date.today().month > 1 else dt.date.today().year - 1)
    ap.add_argument("--homologacao", default=None, help="TMVs_KE_homologacao.xlsx (padrao: procura ao lado do script e na pasta)")
    a = ap.parse_args()

    pasta = Path(a.pasta)
    arquivos = sorted(p for p in pasta.rglob("*.xlsx")
                      if not p.name.startswith("~$")
                      and not p.name.lower().startswith(("contagem tmvs", "tmvs_ke_homologacao")))
    if not arquivos:
        print(f"Nenhuma planilha .xlsx encontrada em {pasta.resolve()}")
        return 1
    hom_path = a.homologacao
    if not hom_path:
        for cand in (pasta / "TMVs_KE_homologacao.xlsx",
                     Path(__file__).resolve().parent.parent / "docs" / "fase0" / "TMVs_KE_homologacao.xlsx",
                     Path(__file__).resolve().parent / "TMVs_KE_homologacao.xlsx"):
            if cand.exists():
                hom_path = cand
                break
    hom = ler_homologacao(hom_path)

    acc = defaultdict(lambda: {"linhas": 0, "peso": 0.0, "entrada": 0.0, "saida": 0.0, "centros": set(),
                               "origens": set(), "meses": set(), "depositos": set(),
                               "por_centro": defaultdict(float)})
    avisos, total, vistos = [], 0, set()
    for p in arquivos:
        print(f"Lendo {p.name} ...", flush=True)
        total += ler_movs(p, a.ano, acc, avisos, vistos)

    wb = Workbook()
    ws = wb.active
    ws.title = "Por TMv"
    cab = ["TMv", "Descrição SAP", "Categoria proposta", "Componente do Resumo KE", "Status homologação",
           "Linhas", "Peso líquido (t)", "Entradas (t)", "Saídas (t)", "Nº centros", "Centros",
           "Meses", "Origens", "Depósitos"]
    ws.append(cab)
    ordem = sorted(acc, key=lambda t: -abs(acc[t]["peso"]) - acc[t]["linhas"] * 1e-9)
    sem_regra = []
    for t in ordem:
        d, h = acc[t], hom.get(t, {})
        status = h.get("Status") or ("Não está no catálogo" if hom else "")
        if status != "Aprovado":
            sem_regra.append(t)
        ws.append([t, h.get("Descrição SAP", ""), h.get("Categoria proposta", ""), h.get("Componente do Resumo KE", ""),
                   status, d["linhas"], round(d["peso"], 3), round(d["entrada"], 3), round(d["saida"], 3),
                   len(d["centros"]), ", ".join(sorted(d["centros"])),
                   ", ".join(str(m) for m in sorted(d["meses"])), ", ".join(sorted(d["origens"])),
                   ", ".join(sorted(d["depositos"]))])

    centros = sorted({c for d in acc.values() for c in d["centros"]})
    wc = wb.create_sheet("Centro x TMv")
    wc.append(["TMv", "Categoria proposta"] + centros + ["Total"])
    for t in ordem:
        d = acc[t]
        wc.append([t, hom.get(t, {}).get("Categoria proposta", "")] +
                  [round(d["por_centro"].get(c, 0.0), 3) for c in centros] + [round(d["peso"], 3)])

    wsr = wb.create_sheet("Sem regra")
    wsr.append(["TMv", "Descrição SAP", "Categoria proposta", "Status", "Linhas", "Peso líquido (t)"])
    for t in sem_regra:
        h = hom.get(t, {})
        wsr.append([t, h.get("Descrição SAP", ""), h.get("Categoria proposta", ""),
                    h.get("Status") or "Não está no catálogo", acc[t]["linhas"], round(acc[t]["peso"], 3)])

    wi = wb.create_sheet("Info")
    wi.append(["Gerado em", dt.datetime.now().strftime("%d/%m/%Y %H:%M")])
    wi.append(["Ano", a.ano])
    wi.append(["Pasta", str(pasta.resolve())])
    wi.append(["Planilhas lidas", len(arquivos)])
    wi.append(["Linhas de movimento", total])
    wi.append(["TMvs encontradas", len(acc)])
    wi.append(["TMvs sem aprovação", len(sem_regra)])
    wi.append(["Homologação usada", str(hom_path) if hom else "nenhuma"])
    for av in avisos:
        wi.append(["Aviso", av])

    azul = PatternFill("solid", fgColor="1F4E78")
    for sh in (ws, wc, wsr):
        for c in sh[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = azul
            c.alignment = Alignment(wrap_text=True, vertical="center")
        sh.freeze_panes = "B2"
        for j in range(1, sh.max_column + 1):
            sh.column_dimensions[get_column_letter(j)].width = 14
    for col, w in (("B", 24), ("C", 30), ("D", 34), ("E", 18), ("K", 40), ("M", 30)):
        ws.column_dimensions[col].width = w
    for r in range(2, ws.max_row + 1):
        for j in (7, 8, 9):
            ws.cell(r, j).number_format = "#,##0.000"
    wi.column_dimensions["A"].width = 22
    wi.column_dimensions["B"].width = 80

    saida = pasta / f"Contagem TMvs {a.ano}.xlsx"
    try:
        wb.save(saida)
    except PermissionError:
        saida = pasta / f"Contagem TMvs {a.ano} {dt.datetime.now():%H%M%S}.xlsx"
        wb.save(saida)
    print()
    print(f"{total} linhas de movimento, {len(acc)} TMvs diferentes, {len(sem_regra)} sem aprovação.")
    for av in avisos:
        print("Aviso:", av)
    print(f"Resultado: {saida.resolve()}")
    print("Planilhas ignoradas: veja a aba Info." if avisos else "")
    return 0


if __name__ == "__main__":
    sys.exit(main())
