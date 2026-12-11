#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
gerar_relatorio.py - Relatorio HTML das movimentacoes FSC, uma tabela por unidade.

Le as planilhas "Movs - <centro> Atualizado.xlsx" da pasta de saida e grava um unico .html
(abre em qualquer navegador, sem internet e sem instalar nada) com, para cada unidade:
    - conciliacao mensal: estoque inicial (ZPP12 do mes anterior) + movimentos = saldo calculado,
      comparado com o estoque final (ZPP12 do mes);
    - quebra por origem (Klabin B-* x Terceiros I-*/T-*) e certificacao do lote;
    - TODAS as linhas da MB51, com busca, filtros, ordenacao e exportacao em CSV.

Regra (dez/2026): todo movimento que vem do SAP entra; o tipo de movimento so decide o grupo.

USO
    python gerar_relatorio.py                       (pasta "saida" ao lado do script, todos os anos)
    python gerar_relatorio.py "C:\\pasta\\saida" --ano 2026 --centros BE01 PI01
No sistema: pagina "Relatorio".
"""
import argparse
import base64
import datetime as dt
import gzip
import json
import re
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook

import gerar_movs as gm
import gerar_resumo as gr
import regras

AQUI = Path(__file__).resolve().parent
PASTA_RELATORIOS = "relatorios"                 # dentro da pasta "saida"
TOLERANCIA_T = 0.5                              # |diferenca| ate 0,5 t = conciliado (igual ao App FSC)

# grupo (linha do extrato) de cada tipo de movimento, vindo de parametros/tmvs_ke.csv
# (coluna "grupo_relatorio"); TMv fora da tabela vai para "Outras TMv"
GRUPOS_TMV = [(g, ts) for g, ts in regras.grupos_relatorio() if g != "Outras TMv"]
GRUPO_DE = {t: g for g, ts in GRUPOS_TMV for t in ts}


def grupo_tmv(tipo):
    return GRUPO_DE.get(tipo, "Outras TMv")


def origem_do_material(material):
    """Manual FSC KE: papeis Klabin = B-*; papeis de fornecedores = I-* e T-*."""
    p = (material or "")[:1].upper()
    return "Klabin" if p == "B" else "Terceiros" if p in ("I", "T") else "Outros"


def rotulo_cert(cert):
    if cert in (gm.ERRO_VALOR, gm.ERRO_NA) or cert in (0, "", None):
        return "Sem certificação no lote"
    t = str(cert).strip()
    return "Não certificado" if gr.classificar(t) == "NC" else t.upper()


def fator_t(um):
    um = (um or "").strip().upper()
    return 0.001 if um in ("KG", "KGM") else 1.0


def nomes_centros():
    """Nomes das unidades a partir do config do extrator (se existir)."""
    nomes = {}
    cfg = AQUI / "config_extracao.json"
    if cfg.exists():
        try:
            c = json.loads(cfg.read_text(encoding="utf-8"))
            for t in ("KE", "KR"):
                nomes.update(c.get(t, {}).get("nomes_centros", {}))
        except Exception:
            pass
    for centro, unid in gr.CENTRO_PARA_UNIDADE.items():   # IT01 (planilha) = ITA1 (SAP)
        if unid in nomes:
            nomes.setdefault(centro, nomes[unid])
    return nomes


def para_data(v):
    """Data de entrada: datetime, texto do SAP ou número de série do Excel (célula sem formato de data)."""
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < v < 80000:
        return dt.datetime(1899, 12, 30) + dt.timedelta(days=int(v))
    return gm.para_data(v)


class Dic:
    """Dicionario de textos repetidos (o HTML guarda o indice, nao o texto)."""
    def __init__(self):
        self.lista, self.pos = [], {}

    def __call__(self, s):
        s = s or ""
        if s not in self.pos:
            self.pos[s] = len(self.lista)
            self.lista.append(s)
        return self.pos[s]


# ----------------------------------------------------------------------------
# LEITURA
# ----------------------------------------------------------------------------
def ler_centro(centro, caminho, ano=None):
    num_mes = {gm.norm(m): i for i, m in enumerate(gm.MESES, 1)}
    dic = {k: Dic() for k in ("tmv", "mat", "dep", "usr", "cert", "fab", "um")}
    linhas, est = [], defaultdict(float)
    avisos = defaultdict(int)
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        unidades = []
        if gm.ABA_UNIDADES in wb.sheetnames:
            for r in wb[gm.ABA_UNIDADES].iter_rows(min_row=2, values_only=True):
                if r and isinstance(r[0], (int, float)):
                    g = lambda k: (gr.txt(r[k]) or None) if len(r) > k else None
                    unidades.append((int(r[0]), g(1), g(2), g(3)))
        lookup = {u[0]: u for u in (unidades or gm.UNIDADES_PADRAO)}

        def periodo(r, idx):
            a, m = r[idx["Ano"]], num_mes.get(gm.norm(r[idx["Mês"]] or ""))
            if not m or not isinstance(a, (int, float)):
                return None
            return int(a), m

        if "Dados Totais" in wb.sheetnames:
            it = wb["Dados Totais"].iter_rows(values_only=True)
            idx = gr._indices(next(it, []))
            if all(k in idx for k in ("Ano", "Mês", "Tipo de movimento", "Material", "Lote", "Quantidade")):
                g = lambda r, k: r[idx[k]] if k in idx and idx[k] < len(r) else None
                for r in it:
                    p = periodo(r, idx)
                    if p is None or (ano and p[0] not in (ano, ano - 1)):
                        continue
                    if ano and p[0] == ano - 1:          # do ano anterior so interessa o estoque de dezembro
                        continue
                    qtd = gm.para_numero(g(r, "Quantidade"))
                    if qtd is None:
                        avisos["movimento sem quantidade"] += 1
                        continue
                    material, lote = gm.para_texto(g(r, "Material")), gm.para_texto(g(r, "Lote"))
                    um = gm.para_texto(g(r, "UMB")) or gm.para_texto(g(r, "UM registro"))
                    deriv = gm.calcular_derivados(material, lote, "totais", lookup)
                    fabrica = lookup.get(deriv[1], (None, None))[1] if isinstance(deriv[1], int) else None
                    data = para_data(g(r, "Data de entrada"))
                    tipo = gm.para_texto(g(r, "Tipo de movimento"))
                    linhas.append([
                        p[0] * 12 + p[1] - 1,                                   # periodo
                        int(data.strftime("%Y%m%d")) if data else 0,            # data de entrada
                        dic["tmv"](tipo),
                        dic["mat"](material),
                        lote,
                        round(qtd * fator_t(um), 3),                            # toneladas
                        dic["dep"](gm.para_texto(g(r, "Depósito")).upper()),
                        gm.para_texto(g(r, "Doc.material")),
                        dic["usr"](gm.para_texto(g(r, "Nome do usuário"))),
                        dic["cert"](rotulo_cert(deriv[6])),
                        dic["fab"](fabrica or ""),
                        dic["um"](um),
                    ])
            else:
                avisos["aba Dados Totais sem as colunas esperadas"] += 1

        if "Dados Estoques" in wb.sheetnames:
            it = wb["Dados Estoques"].iter_rows(values_only=True)
            idx = gr._indices(next(it, []))
            if all(k in idx for k in ("Ano", "Mês", "Material", "Lote", "Peso (t)")):
                for r in it:
                    p = periodo(r, idx)
                    if p is None:
                        continue
                    if ano and not (p[0] == ano or (p[0] == ano - 1 and p[1] == 12)):
                        continue
                    peso = gm.para_numero(r[idx["Peso (t)"]])
                    if peso is None:
                        continue
                    material, lote = gm.para_texto(r[idx["Material"]]), gm.para_texto(r[idx["Lote"]])
                    cert = rotulo_cert(gm.calcular_derivados(material, lote, "estoques", lookup)[6])
                    est[(p[0] * 12 + p[1] - 1, origem_do_material(material), cert)] += peso
    finally:
        wb.close()

    linhas.sort(key=lambda x: (x[0], x[1]))
    return {
        "dic": {k: d.lista for k, d in dic.items()},
        "linhas": linhas,
        "est": [[per, o, c, round(t, 3)] for (per, o, c), t in sorted(est.items())],
        "avisos": dict(avisos),
    }


# ----------------------------------------------------------------------------
# GRAVACAO
# ----------------------------------------------------------------------------
def montar_html(dados):
    bruto = json.dumps(dados, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    pacote = base64.b64encode(gzip.compress(bruto, 6)).decode("ascii")
    return (PAGINA.replace("__DADOS__", pacote)
                  .replace("__TITULO__", dados["titulo"])
                  .replace("__GRUPOS__", json.dumps([g for g, _ in GRUPOS_TMV] + ["Outras TMv"], ensure_ascii=False))
                  .replace("__GRUPO_DE__", json.dumps(GRUPO_DE))
                  .replace("__TOL__", str(TOLERANCIA_T)))


def executar(saida_dir, ano=None, centros=None, destino=None):
    saida_dir = Path(saida_dir)
    existentes = gm.centros_existentes(saida_dir)
    if centros:
        pedidos = {c.upper() for c in centros}
        existentes = {c: p for c, p in existentes.items() if c.upper() in pedidos}
    if not existentes:
        print(f"[ERRO ] Nenhuma planilha Movs encontrada em {saida_dir}"
              + (f" para {', '.join(centros)}" if centros else ""))
        return None
    nomes = nomes_centros()
    unidades, total = [], 0
    for centro, caminho in sorted(existentes.items()):
        print(f"Lendo {caminho.name} ...")
        try:
            d = ler_centro(centro, caminho, ano)
        except Exception as e:                                       # planilha aberta/corrompida: segue com as outras
            print(f"  [ERRO ] {caminho.name}: {e}")
            continue
        for motivo, n in d["avisos"].items():
            print(f"  [AVISO] {centro}: {n} {motivo}")
        n = len(d["linhas"])
        total += n
        print(f"  {centro}: {n:,} movimentos".replace(",", ".") + f", {len(d['est'])} grupos de estoque")
        unidades.append(dict(cod=centro, nome=nomes.get(centro, ""), arquivo=caminho.name,
                             atualizada=dt.datetime.fromtimestamp(caminho.stat().st_mtime).strftime("%d/%m/%Y %H:%M"), **d))
    if not unidades:
        print("[ERRO ] Nenhuma planilha pôde ser lida.")
        return None
    agora = dt.datetime.now()
    dados = {"titulo": f"Movimentações FSC KE{(' · ' + str(ano)) if ano else ''}",
             "gerado": agora.strftime("%d/%m/%Y %H:%M"), "ano": ano, "unidades": unidades}
    if destino is None:
        pasta = saida_dir / PASTA_RELATORIOS
        pasta.mkdir(parents=True, exist_ok=True)
        sufixo = f" {ano}" if ano else ""
        destino = pasta / f"Movimentacoes FSC{sufixo}.html"      # sempre o mesmo arquivo, regravado
    destino = Path(destino)
    destino.write_text(montar_html(dados), encoding="utf-8")
    mb = destino.stat().st_size / 1048576
    print(f"\n{len(unidades)} unidade(s), " + f"{total:,}".replace(",", ".") + f" movimentos ({mb:.1f} MB)".replace(".", ","))
    print(f"Relatório gerado: {destino}")
    return destino


# ----------------------------------------------------------------------------
# PAGINA (tudo num arquivo; os dados vao compactados no fim)
# ----------------------------------------------------------------------------
PAGINA = r'''<!doctype html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITULO__</title>
<style>
  :root{
    --v900:#073d23; --v800:#0a5230; --v700:#0f6b3b; --v600:#14804a; --v500:#1c9a5b;
    --v200:#bfe0cc; --v100:#e1f1e8; --v50:#f1f8f4;
    --texto:#14301f; --suave:#5b7566; --borda:#cfe3d6; --erro:#a33a2b; --alerta:#8a5a12;
  }
  *{box-sizing:border-box}
  body{margin:0;font-family:"Segoe UI",system-ui,-apple-system,Roboto,Arial,sans-serif;color:var(--texto);background:var(--v50);font-size:14px}
  button,select,input{font:inherit;color:inherit}
  button{cursor:pointer}
  .topo{background:linear-gradient(90deg,var(--v900),var(--v700));color:#fff;padding:14px 24px;display:flex;align-items:baseline;gap:16px;flex-wrap:wrap}
  .topo h1{margin:0;font-size:19px;font-weight:700}
  .topo span{opacity:.8;font-size:13px}
  .corpo{display:flex;min-height:calc(100vh - 52px)}
  nav{width:220px;flex:none;background:#fff;border-right:1px solid var(--borda);padding:14px 10px;display:flex;flex-direction:column;gap:4px;position:sticky;top:0;align-self:flex-start;max-height:100vh;overflow:auto}
  nav .tit{font-size:12px;text-transform:uppercase;letter-spacing:.06em;color:var(--suave);padding:4px 10px 8px}
  nav button{display:flex;justify-content:space-between;align-items:center;gap:8px;border:0;background:none;text-align:left;padding:9px 10px;border-radius:10px}
  nav button:hover{background:var(--v50)}
  nav button.on{background:var(--v600);color:#fff}
  nav button b{display:block;font-size:14px}
  nav button small{display:block;font-size:12px;opacity:.75}
  nav button .n{font-size:11.5px;opacity:.75;font-variant-numeric:tabular-nums}
  main{flex:1;min-width:0;padding:22px 28px 40px}
  .cab{display:flex;align-items:baseline;gap:12px;flex-wrap:wrap;margin-bottom:4px}
  .cab h2{margin:0;font-size:24px;color:var(--v800)}
  .cab .meta{color:var(--suave);font-size:12.5px}
  #uniSel{display:none;width:100%;padding:9px;border-radius:10px;border:1px solid var(--borda);margin-bottom:12px;background:#fff}
  .filtros{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin:14px 0 16px}
  .seg{display:inline-flex;background:#fff;border:1px solid var(--borda);border-radius:10px;padding:3px;gap:2px;flex-wrap:wrap}
  .seg button{border:0;background:none;padding:6px 11px;border-radius:8px;font-size:13px}
  .seg button:hover{background:var(--v50)}
  .seg button.on{background:var(--v600);color:#fff}
  .seg button:disabled{opacity:.35;cursor:default;background:none}
  .rot{font-size:12.5px;color:var(--suave)}
  select.campo,input.campo{padding:7px 10px;border-radius:9px;border:1px solid var(--borda);background:#fff}
  input.campo{min-width:240px}
  .kpis{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:10px;margin-bottom:16px}
  .kpi{background:#fff;border:1px solid var(--borda);border-radius:14px;padding:12px 14px}
  .kpi small{display:block;color:var(--suave);font-size:12px;margin-bottom:4px}
  .kpi b{font-size:20px;font-variant-numeric:tabular-nums;color:var(--v800)}
  .st{display:inline-block;font-size:11.5px;font-weight:700;padding:1px 8px;border-radius:99px;white-space:nowrap}
  .kpi .st{margin-top:4px}
  .ok{background:var(--v100);color:var(--v800)} .dif{background:#fbeae7;color:var(--erro)} .aberto{background:#eef1ef;color:var(--suave)}
  .cartao{background:#fff;border:1px solid var(--borda);border-radius:16px;padding:16px 18px;margin-bottom:16px}
  .cartao h3{margin:0 0 10px;font-size:16px;color:var(--v800);display:flex;align-items:center;gap:10px;flex-wrap:wrap}
  .cartao h3 .dir{margin-left:auto;display:flex;gap:8px;align-items:center;font-weight:400;font-size:13px}
  .rolar{overflow:auto}
  table{width:100%;border-collapse:collapse;font-size:13px}
  th{background:var(--v600);color:#fff;text-align:left;padding:8px 10px;font-weight:600;white-space:nowrap;position:sticky;top:0}
  th.ord{cursor:pointer;user-select:none}
  th.ord:hover{background:var(--v700)}
  th:first-child{border-radius:9px 0 0 0} th:last-child{border-radius:0 9px 0 0}
  td{padding:7px 10px;border-bottom:1px solid var(--v100);white-space:nowrap}
  tr:nth-child(even) td{background:var(--v50)}
  td.n,th.n{text-align:right;font-variant-numeric:tabular-nums}
  td.neg{color:var(--erro)}
  tr.clic{cursor:pointer} tr.clic:hover td{background:var(--v100)}
  tr.sel td{background:var(--v200)!important}
  tfoot td{font-weight:700;border-top:2px solid var(--v600);background:#fff!important}
  .tag{font-size:11.5px;font-weight:700;padding:1px 7px;border-radius:6px;background:var(--v100);color:var(--v800)}
  .tag.t{background:#e8eef9;color:#244a8f}
  .pag{display:flex;align-items:center;gap:10px;justify-content:flex-end;margin-top:10px;font-size:13px;color:var(--suave);flex-wrap:wrap}
  .pag button,.mini{border:1px solid var(--v600);background:#fff;color:var(--v700);border-radius:9px;padding:5px 11px;font-weight:600;font-size:12.5px}
  .pag button:hover:not(:disabled),.mini:hover{background:var(--v600);color:#fff}
  .pag button:disabled{opacity:.4;cursor:default}
  .vazio{color:var(--suave);text-align:center;padding:30px 0}
  .aviso{background:#fff6e6;border:1px solid #f3dcb0;color:#7a4b0c;border-radius:10px;padding:8px 12px;font-size:12.5px;margin-bottom:12px}
  #carregando{padding:60px;text-align:center;color:var(--suave);font-size:15px}
  @media (max-width:900px){
    nav{display:none} #uniSel{display:block} main{padding:16px 12px 30px}
    .kpis{grid-template-columns:repeat(2,minmax(0,1fr))} input.campo{min-width:0;flex:1}
  }
  @media print{ nav,.filtros,.pag,.dir{display:none!important} body{background:#fff} .cartao{break-inside:avoid} }
</style>
</head>
<body>
<header class="topo"><h1>__TITULO__</h1><span id="gerado"></span></header>
<div id="carregando">Abrindo os dados…</div>
<div class="corpo" id="app" hidden>
  <nav id="nav"><div class="tit">Unidades</div></nav>
  <main>
    <select id="uniSel" aria-label="Unidade"></select>
    <div class="cab"><h2 id="uTitulo"></h2><span class="meta" id="uMeta"></span></div>
    <div id="uAvisos"></div>
    <div class="filtros">
      <span class="rot">Ano</span><select class="campo" id="fAno" aria-label="Ano"></select>
      <span class="rot">Mês</span><div class="seg" id="fMes"></div>
      <span class="rot">Origem</span><div class="seg" id="fOrigem"></div>
    </div>
    <div class="kpis" id="kpis"></div>
    <section class="cartao">
      <h3>Conciliação mensal <span class="dir rot">estoque inicial + movimentos = saldo calculado × estoque final (ZPP12) · clique no mês para filtrar</span></h3>
      <div class="rolar"><table id="tConc"></table></div>
    </section>
    <section class="cartao">
      <h3>Por origem e certificação <span class="dir rot" id="periodoOrig"></span></h3>
      <div class="rolar"><table id="tOrig"></table></div>
    </section>
    <section class="cartao">
      <h3>Por grupo de movimento <span class="dir rot">todo movimento do SAP entra; a TMv só define o grupo</span></h3>
      <div class="rolar"><table id="tGrupo"></table></div>
    </section>
    <section class="cartao">
      <h3>Movimentos <span class="dir">
        <input class="campo" id="busca" placeholder="Buscar material, lote, documento, usuário…" aria-label="Buscar">
        <select class="campo" id="fTmv" aria-label="Tipo de movimento"></select>
        <button class="mini" id="csv">Exportar CSV</button></span></h3>
      <div class="rolar"><table id="tLin"></table></div>
      <div class="pag" id="pag"></div>
    </section>
  </main>
</div>
<script>
const DADOS_B64 = "__DADOS__";
const GRUPOS = __GRUPOS__, GRUPO_DE = __GRUPO_DE__, TOL = __TOL__;
const MESES = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"];
const POR_PAG = 100;
const $ = s => document.querySelector(s);
const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const fmt = (v, d = 3) => (Math.abs(v) < 0.0005 ? 0 : v).toLocaleString("pt-BR", {minimumFractionDigits: d, maximumFractionDigits: d});
const fmtInt = v => v.toLocaleString("pt-BR");
const nomePer = p => MESES[p % 12] + "/" + Math.floor(p / 12);
const data8 = d => d ? String(d).slice(6, 8) + "/" + String(d).slice(4, 6) + "/" + String(d).slice(0, 4) : "";
const origemMat = m => { const c = (m || "")[0]; return c === "B" ? "Klabin" : (c === "I" || c === "T") ? "Terceiros" : "Outros"; };
// colunas de cada linha: 0 per · 1 data · 2 tmv · 3 mat · 4 lote · 5 qtd(t) · 6 dep · 7 doc · 8 usr · 9 cert · 10 fab · 11 um

let D, U, F = {ano: null, mes: null, origem: "Todas", busca: "", tmv: ""}, ORD = {col: 0, dir: 1}, PAG = 0, FILTRADAS = [];

async function abrir() {
  const bin = Uint8Array.from(atob(DADOS_B64), c => c.charCodeAt(0));
  let txt;
  try {
    const s = new Blob([bin]).stream().pipeThrough(new DecompressionStream("gzip"));
    txt = await new Response(s).text();
  } catch (e) {
    $("#carregando").textContent = "Este navegador não abre o relatório. Use o Edge ou o Chrome atualizados.";
    return;
  }
  D = JSON.parse(txt);
  for (const u of D.unidades) {
    u.origens = u.dic.mat.map(origemMat);
    u.anos = [...new Set(u.linhas.map(l => Math.floor(l[0] / 12)).concat(u.est.map(e => Math.floor(e[0] / 12))))].sort();
    if (D.ano) u.anos = u.anos.filter(a => a === D.ano);
  }
  $("#gerado").textContent = "Gerado em " + D.gerado + " · " + D.unidades.length + " unidade(s) · fonte: planilhas Movs";
  const nav = $("#nav"), sel = $("#uniSel");
  D.unidades.forEach((u, i) => {
    const b = document.createElement("button");
    b.innerHTML = `<span><b>${esc(u.cod)}</b><small>${esc(u.nome)}</small></span><span class="n">${fmtInt(u.linhas.length)}</span>`;
    b.onclick = () => escolher(i); nav.appendChild(b);
    const o = document.createElement("option"); o.value = i; o.textContent = u.cod + (u.nome ? " · " + u.nome : ""); sel.appendChild(o);
  });
  sel.onchange = () => escolher(+sel.value);
  $("#fAno").onchange = () => { F.ano = +$("#fAno").value; F.mes = null; tudo(); };
  let t; $("#busca").oninput = () => { clearTimeout(t); t = setTimeout(() => { F.busca = $("#busca").value.trim().toUpperCase(); PAG = 0; linhas(); }, 200); };
  $("#fTmv").onchange = () => { F.tmv = $("#fTmv").value; PAG = 0; linhas(); };
  $("#csv").onclick = csv;
  $("#carregando").hidden = true; $("#app").hidden = false;
  escolher(0);
}

function escolher(i) {
  U = D.unidades[i];
  document.querySelectorAll("#nav button").forEach((b, j) => b.classList.toggle("on", j === i));
  $("#uniSel").value = i;
  $("#uTitulo").textContent = U.cod + (U.nome ? " · " + U.nome : "");
  $("#uMeta").textContent = U.arquivo + " · atualizada em " + U.atualizada;
  const av = Object.entries(U.avisos || {});
  $("#uAvisos").innerHTML = av.length ? '<div class="aviso">⚠ ' + av.map(([m, n]) => `${fmtInt(n)} ${esc(m)}`).join(" · ") + "</div>" : "";
  $("#fAno").innerHTML = U.anos.map(a => `<option>${a}</option>`).join("");
  F.ano = U.anos.length ? U.anos[U.anos.length - 1] : null; F.mes = null; F.tmv = ""; F.busca = ""; $("#busca").value = "";
  if (F.ano) $("#fAno").value = F.ano;
  tudo();
}

function per(m) { return F.ano * 12 + m - 1; }
const passaOrigem = o => F.origem === "Todas" || o === F.origem;

/* estoque e movimentos por mês (já filtrados pela origem) */
function porMes() {
  const est = {}, mov = {}, ent = {}, sai = {};
  for (const [p, o, c, t] of U.est) if (passaOrigem(o)) est[p] = (est[p] || 0) + t;
  for (const l of U.linhas) {
    if (!passaOrigem(U.origens[l[3]])) continue;
    mov[l[0]] = (mov[l[0]] || 0) + l[5];
    if (l[5] >= 0) ent[l[0]] = (ent[l[0]] || 0) + l[5]; else sai[l[0]] = (sai[l[0]] || 0) + l[5];
  }
  const temEst = new Set(U.est.filter(e => passaOrigem(e[1])).map(e => e[0]));
  const temEstAll = new Set(U.est.map(e => e[0]));
  const meses = [];
  for (let m = 1; m <= 12; m++) {
    const p = per(m);
    if (!(p in mov) && !temEstAll.has(p)) continue;
    const fechado = temEstAll.has(p), comEI = temEstAll.has(p - 1);
    const ei = est[p - 1] || 0, ef = est[p] || 0, mv = mov[p] || 0, saldo = ei + mv;
    const status = !fechado ? "aberto" : !comEI ? "semEI" : Math.abs(saldo - ef) <= TOL ? "ok" : "dif";
    meses.push({m, p, ei, ent: ent[p] || 0, sai: sai[p] || 0, mv, saldo, ef, dif: saldo - ef, fechado, comEI, status});
  }
  return meses;
}

const STATUS = {ok: ["Conciliado", "ok"], dif: ["Com diferença", "dif"], aberto: ["Mês aberto", "aberto"], semEI: ["Sem estoque inicial", "aberto"]};

function tudo() {
  const meses = porMes();
  // filtros de mês e origem
  const temMes = new Set(meses.map(x => x.m));
  $("#fMes").innerHTML = `<button data-m="" class="${F.mes == null ? "on" : ""}">Ano todo</button>` +
    MESES.map((n, i) => `<button data-m="${i + 1}" ${temMes.has(i + 1) ? "" : "disabled"} class="${F.mes === i + 1 ? "on" : ""}">${n}</button>`).join("");
  $("#fMes").onclick = e => { const b = e.target.closest("button"); if (!b || b.disabled) return; F.mes = b.dataset.m ? +b.dataset.m : null; PAG = 0; tudo(); };
  $("#fOrigem").innerHTML = ["Todas", "Klabin", "Terceiros"].map(o => `<button data-o="${o}" class="${F.origem === o ? "on" : ""}">${o}</button>`).join("");
  $("#fOrigem").onclick = e => { const b = e.target.closest("button"); if (!b) return; F.origem = b.dataset.o; PAG = 0; tudo(); };

  // KPIs do período escolhido
  const sel = F.mes ? meses.filter(x => x.m === F.mes) : meses;
  const fech = sel.filter(x => x.fechado && x.comEI);
  let k;
  if (!sel.length) k = null;
  else {
    const prim = sel[0], ult = (fech.length ? fech[fech.length - 1] : sel[sel.length - 1]);
    const mv = (fech.length ? fech : sel).reduce((s, x) => s + x.mv, 0);
    const ei = (fech.length ? fech[0] : prim).ei, saldo = ei + mv, ef = ult.ef;
    const st = !fech.length ? "aberto" : fech.every(x => x.status === "ok") ? "ok" : "dif";
    k = {ei, mv, saldo, ef, dif: saldo - ef, st, nDif: fech.filter(x => x.status === "dif").length};
  }
  $("#kpis").innerHTML = !k ? '<div class="vazio" style="grid-column:1/-1">Sem dados neste ano.</div>' : [
    ["Estoque inicial (t)", fmt(k.ei)], ["Movimentos (t)", fmt(k.mv)], ["Saldo calculado (t)", fmt(k.saldo)],
    ["Estoque final ZPP12 (t)", fmt(k.ef)],
    ["Diferença (t)", fmt(k.dif) + `<br><span class="st ${STATUS[k.st][1]}">${k.st === "dif" && !F.mes ? k.nDif + " mês(es) com diferença" : STATUS[k.st][0]}</span>`]
  ].map(([a, b]) => `<div class="kpi"><small>${a}</small><b>${b}</b></div>`).join("");

  // conciliação mensal
  $("#tConc").innerHTML = '<thead><tr><th>Mês</th><th class="n">Estoque inicial</th><th class="n">Entradas</th><th class="n">Saídas</th><th class="n">Saldo calculado</th><th class="n">Estoque final</th><th class="n">Diferença</th><th>Situação</th></tr></thead><tbody>' +
    (meses.length ? meses.map(x => `<tr class="clic${F.mes === x.m ? " sel" : ""}" data-m="${x.m}"><td>${MESES[x.m - 1]}/${F.ano}</td>` +
      `<td class="n">${x.comEI ? fmt(x.ei) : "—"}</td><td class="n">${fmt(x.ent)}</td><td class="n neg">${fmt(x.sai)}</td><td class="n">${x.comEI ? fmt(x.saldo) : "—"}</td>` +
      `<td class="n">${x.fechado ? fmt(x.ef) : "—"}</td><td class="n ${x.status === "dif" ? "neg" : ""}">${x.fechado && x.comEI ? fmt(x.dif) : "—"}</td>` +
      `<td><span class="st ${STATUS[x.status][1]}">${STATUS[x.status][0]}</span></td></tr>`).join("")
      : '<tr><td colspan="8" class="vazio">Sem movimentos nem estoque neste ano.</td></tr>') + "</tbody>";
  $("#tConc").onclick = e => { const r = e.target.closest("tr[data-m]"); if (!r) return; F.mes = F.mes === +r.dataset.m ? null : +r.dataset.m; PAG = 0; tudo(); };

  origemCert(meses);
  grupos();
  opcoesTmv();
  linhas();
}

function noPeriodo(p) { return Math.floor(p / 12) === F.ano && (F.mes == null || p % 12 === F.mes - 1); }

function origemCert(meses) {
  const sel = (F.mes ? meses.filter(x => x.m === F.mes) : meses);
  const pIni = sel.length ? sel[0].p - 1 : null, pFim = sel.length ? [...sel].reverse().find(x => x.fechado)?.p : null;
  $("#periodoOrig").textContent = sel.length ? `estoque inicial de ${pIni != null ? nomePer(pIni) : "—"} · estoque final de ${pFim != null ? nomePer(pFim) : "—"}` : "";
  const g = {};
  const chave = (o, c) => o + "\u0001" + c;
  const pega = (o, c) => g[chave(o, c)] ||= {o, c, ei: 0, mv: 0, ef: 0, n: 0};
  for (const [p, o, c, t] of U.est) {
    if (!passaOrigem(o)) continue;
    if (p === pIni) pega(o, c).ei += t;
    if (p === pFim) pega(o, c).ef += t;
  }
  for (const l of U.linhas) {
    const o = U.origens[l[3]];
    if (!passaOrigem(o) || !noPeriodo(l[0])) continue;
    const x = pega(o, U.dic.cert[l[9]]); x.mv += l[5]; x.n++;
  }
  const rows = Object.values(g).sort((a, b) => a.o.localeCompare(b.o) || b.n - a.n);
  const tot = rows.reduce((s, x) => ({ei: s.ei + x.ei, mv: s.mv + x.mv, ef: s.ef + x.ef, n: s.n + x.n}), {ei: 0, mv: 0, ef: 0, n: 0});
  $("#tOrig").innerHTML = '<thead><tr><th>Origem</th><th>Certificação do lote</th><th class="n">Estoque inicial</th><th class="n">Movimentos</th><th class="n">Estoque final</th><th class="n">Linhas</th></tr></thead><tbody>' +
    (rows.length ? rows.map(x => `<tr><td><span class="tag ${x.o === "Terceiros" ? "t" : ""}">${esc(x.o)}</span></td><td>${esc(x.c)}</td><td class="n">${fmt(x.ei)}</td><td class="n ${x.mv < 0 ? "neg" : ""}">${fmt(x.mv)}</td><td class="n">${fmt(x.ef)}</td><td class="n">${fmtInt(x.n)}</td></tr>`).join("")
      : '<tr><td colspan="6" class="vazio">Nada neste período.</td></tr>') +
    `</tbody><tfoot><tr><td colspan="2">Total</td><td class="n">${fmt(tot.ei)}</td><td class="n">${fmt(tot.mv)}</td><td class="n">${fmt(tot.ef)}</td><td class="n">${fmtInt(tot.n)}</td></tr></tfoot>`;
}

function grupos() {
  const g = {}, tm = {};
  for (const l of U.linhas) {
    const o = U.origens[l[3]];
    if (!passaOrigem(o) || !noPeriodo(l[0])) continue;
    const tipo = U.dic.tmv[l[2]], gr = GRUPO_DE[tipo] || "Outras TMv";
    const x = g[gr] ||= {kl: 0, te: 0, ou: 0, qt: 0, tmvs: new Set()};
    if (o === "Klabin") x.kl += l[5]; else if (o === "Terceiros") x.te += l[5]; else x.ou += l[5];
    x.qt++; x.tmvs.add(tipo);
  }
  const rows = GRUPOS.filter(nome => g[nome]).map(nome => ({nome, ...g[nome]}));
  const tot = rows.reduce((s, x) => ({kl: s.kl + x.kl, te: s.te + x.te, ou: s.ou + x.ou, qt: s.qt + x.qt}), {kl: 0, te: 0, ou: 0, qt: 0});
  $("#tGrupo").innerHTML = '<thead><tr><th>Grupo</th><th>TMvs</th><th class="n">Klabin (t)</th><th class="n">Terceiros (t)</th><th class="n">Outros (t)</th><th class="n">Total (t)</th><th class="n">Linhas</th></tr></thead><tbody>' +
    (rows.length ? rows.map(x => `<tr><td>${esc(x.nome)}</td><td>${esc([...x.tmvs].sort((a, b) => a.localeCompare(b, "pt", {numeric: true})).join(", "))}</td><td class="n">${fmt(x.kl)}</td><td class="n">${fmt(x.te)}</td><td class="n">${fmt(x.ou)}</td><td class="n ${x.kl + x.te + x.ou < 0 ? "neg" : ""}">${fmt(x.kl + x.te + x.ou)}</td><td class="n">${fmtInt(x.qt)}</td></tr>`).join("")
      : '<tr><td colspan="7" class="vazio">Nenhum movimento neste período.</td></tr>') +
    `</tbody><tfoot><tr><td colspan="2">Total</td><td class="n">${fmt(tot.kl)}</td><td class="n">${fmt(tot.te)}</td><td class="n">${fmt(tot.ou)}</td><td class="n">${fmt(tot.kl + tot.te + tot.ou)}</td><td class="n">${fmtInt(tot.qt)}</td></tr></tfoot>`;
}

function opcoesTmv() {
  const c = {};
  for (const l of U.linhas) if (passaOrigem(U.origens[l[3]]) && noPeriodo(l[0])) c[l[2]] = (c[l[2]] || 0) + 1;
  const ids = Object.keys(c).map(Number).sort((a, b) => U.dic.tmv[a].localeCompare(U.dic.tmv[b], "pt", {numeric: true}));
  if (F.tmv !== "" && !(F.tmv in c)) F.tmv = "";
  $("#fTmv").innerHTML = '<option value="">Todas as TMvs</option>' +
    ids.map(i => `<option value="${i}">${esc(U.dic.tmv[i])} · ${esc(GRUPO_DE[U.dic.tmv[i]] || "Outras TMv")} (${fmtInt(c[i])})</option>`).join("");
  $("#fTmv").value = F.tmv;
}

const COLS = [
  ["Data", 1, l => data8(l[1])], ["Período", 0, l => nomePer(l[0])], ["TMv", 2, l => U.dic.tmv[l[2]]],
  ["Grupo", -1, l => GRUPO_DE[U.dic.tmv[l[2]]] || "Outras TMv"], ["Material", 3, l => U.dic.mat[l[3]]], ["Origem", -2, l => U.origens[l[3]]],
  ["Lote", 4, l => l[4]], ["Certificação", 9, l => U.dic.cert[l[9]]], ["Fábrica do papel", 10, l => U.dic.fab[l[10]]],
  ["Qtd (t)", 5, l => l[5]], ["Depósito", 6, l => U.dic.dep[l[6]]], ["Doc. material", 7, l => l[7]], ["Usuário", 8, l => U.dic.usr[l[8]]]
];

function linhas() {
  const b = F.busca, tmv = F.tmv === "" ? -1 : +F.tmv;
  FILTRADAS = U.linhas.filter(l => {
    if (!noPeriodo(l[0]) || !passaOrigem(U.origens[l[3]])) return false;
    if (tmv >= 0 && l[2] !== tmv) return false;
    if (b && !(U.dic.mat[l[3]].toUpperCase().includes(b) || l[4].toUpperCase().includes(b) || l[7].includes(b) ||
               U.dic.usr[l[8]].toUpperCase().includes(b) || U.dic.dep[l[6]].includes(b) || U.dic.tmv[l[2]] === b)) return false;
    return true;
  });
  const c = COLS[ORD.col], val = [0, 1, 5].includes(c[1]) ? (l => l[c[1]]) : c[2];   // período, data e qtd: número
  FILTRADAS.sort((x, y) => { const a = val(x), z = val(y); return (a < z ? -1 : a > z ? 1 : 0) * ORD.dir || x[0] - y[0] || x[1] - y[1]; });
  const tot = FILTRADAS.reduce((s, l) => s + l[5], 0);
  const paginas = Math.max(1, Math.ceil(FILTRADAS.length / POR_PAG)); PAG = Math.min(PAG, paginas - 1);
  const pedaco = FILTRADAS.slice(PAG * POR_PAG, (PAG + 1) * POR_PAG);
  $("#tLin").innerHTML = "<thead><tr>" + COLS.map((c, i) => `<th class="ord${c[0] === "Qtd (t)" ? " n" : ""}" data-c="${i}">${c[0]}${ORD.col === i ? (ORD.dir > 0 ? " ▲" : " ▼") : ""}</th>`).join("") + "</tr></thead><tbody>" +
    (pedaco.length ? pedaco.map(l => "<tr>" + COLS.map(c => {
      const v = c[2](l);
      if (c[0] === "Qtd (t)") return `<td class="n ${v < 0 ? "neg" : ""}">${fmt(v)}</td>`;
      if (c[0] === "Origem") return `<td><span class="tag ${v === "Terceiros" ? "t" : ""}">${esc(v)}</span></td>`;
      return `<td>${esc(v)}</td>`;
    }).join("") + "</tr>").join("") : `<tr><td colspan="${COLS.length}" class="vazio">Nenhum movimento com esses filtros.</td></tr>`) +
    `</tbody><tfoot><tr><td colspan="9">${fmtInt(FILTRADAS.length)} movimento(s) no filtro</td><td class="n">${fmt(tot)}</td><td colspan="3"></td></tr></tfoot>`;
  $("#tLin thead").onclick = e => { const th = e.target.closest("th[data-c]"); if (!th) return; const i = +th.dataset.c; ORD = {col: i, dir: ORD.col === i ? -ORD.dir : 1}; PAG = 0; linhas(); };
  $("#pag").innerHTML = `<span>Página ${PAG + 1} de ${paginas}</span><button data-p="0" ${PAG ? "" : "disabled"}>« Primeira</button>` +
    `<button data-p="${PAG - 1}" ${PAG ? "" : "disabled"}>‹ Anterior</button><button data-p="${PAG + 1}" ${PAG < paginas - 1 ? "" : "disabled"}>Próxima ›</button>` +
    `<button data-p="${paginas - 1}" ${PAG < paginas - 1 ? "" : "disabled"}>Última »</button>`;
  $("#pag").onclick = e => { const bt = e.target.closest("button[data-p]"); if (!bt || bt.disabled) return; PAG = +bt.dataset.p; linhas(); $("#tLin").scrollIntoView({block: "nearest"}); };
}

function csv() {
  const q = v => { const s = String(v ?? ""); return /[;"\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
  const linhasCsv = [["Unidade", ...COLS.map(c => c[0])].join(";")].concat(FILTRADAS.map(l =>
    [U.cod, ...COLS.map(c => c[0] === "Qtd (t)" ? String(l[5]).replace(".", ",") : c[2](l))].map(q).join(";")));
  const blob = new Blob(["\ufeff" + linhasCsv.join("\r\n")], {type: "text/csv;charset=utf-8"});
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `Movimentos ${U.cod} ${F.mes ? MESES[F.mes - 1] : "ano"} ${F.ano}.csv`;
  a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

abrir();
</script>
</body>
</html>
'''


def main():
    ap = argparse.ArgumentParser(description="Relatório HTML das movimentações FSC por unidade.")
    ap.add_argument("saida", nargs="?", default=str(AQUI / gm.PASTA_SAIDA), help="pasta das planilhas Movs")
    ap.add_argument("--ano", type=int, help="só este ano (padrão: todos)")
    ap.add_argument("--centros", nargs="*", help="só estes centros")
    ap.add_argument("--destino", help="arquivo .html de saída")
    a = ap.parse_args()
    return 0 if executar(a.saida, a.ano, a.centros, a.destino) else 1


if __name__ == "__main__":
    sys.exit(main())
