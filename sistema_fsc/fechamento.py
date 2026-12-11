#!/usr/bin/env python3
"""
fechamento.py - Monta o Resumo FSC KE a partir dos arquivos do SAP e do BI, usando um banco SQLite.

    1. IMPORTAR   lê as pastas (MB51, ZPP12, ZS69, export do BI) e grava no banco fsc.db, com o
                  SHA-256 de cada arquivo. Importar de novo a mesma pasta não duplica nada.
    2. RELATÓRIO  calcula Movs por unidade, Resumo, Consolidação MP e as conferências, grava as
                  exceções no banco e gera o HTML "Resumo FSC KE <ano>.html".

USO
    python fechamento.py tudo --ano 2026 PASTA [PASTA ...]      importa e gera o relatório
    python fechamento.py importar PASTA [PASTA ...]
    python fechamento.py relatorio --ano 2026
    opções: --banco C:\\FSC\\fsc.db   --saida C:\\FSC\\relatorios   --abrir (abre o HTML no navegador)

Sem PASTA, usa as pastas de config_fechamento.json ("pastas_entrada").
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
import webbrowser
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))

from fsc import VERSAO, banco, calculo, importar, parametros, relatorio_html  # noqa: E402

CONFIG = AQUI / "config_fechamento.json"
PADRAO = {"banco": str(AQUI / "dados" / "fsc.db"), "saida": str(AQUI / "relatorios"),
          "pastas_entrada": [r"C:\FSC\extracoes\KE", str(AQUI / "entrada")]}


def _caminho(x: str) -> str:
    """Caminho relativo no config vale a partir da pasta do sistema (ex.: ..\\..\\Mov)."""
    c = Path(x)
    return str(c if c.is_absolute() else (AQUI / c).resolve())


def config() -> dict:
    cfg = dict(PADRAO)
    if CONFIG.exists():
        cfg.update({k: v for k, v in json.loads(CONFIG.read_text(encoding="utf-8")).items() if not k.startswith("_")})
    cfg["banco"], cfg["saida"] = _caminho(cfg["banco"]), _caminho(cfg["saida"])
    cfg["pastas_entrada"] = [_caminho(x) for x in cfg["pastas_entrada"]]
    return cfg


def cmd_importar(con, p, pastas, avisar=print):
    existentes = [Path(x) for x in pastas if Path(x).exists()]
    for x in pastas:
        if not Path(x).exists():
            avisar(f"AVISO pasta não encontrada: {x}")
    if not existentes:
        avisar("Nenhuma pasta de entrada encontrada.")
        return []
    ex = banco.iniciar_execucao(con, "importar " + " ".join(map(str, existentes)), None, p.hash, VERSAO)
    rel = importar.importar(con, existentes, p, avisar)
    cont = {}
    for r in rel:
        cont[r["status"]] = cont.get(r["status"], 0) + 1
    resumo = ", ".join(f"{v} {k.lower()}" for k, v in sorted(cont.items()))
    banco.fechar_execucao(con, ex, resumo)
    avisar(f"Importação: {resumo or 'nada'}")
    return rel


def cmd_relatorio(con, p, ano, saida, avisar=print) -> Path:
    ex = banco.iniciar_execucao(con, f"relatorio {ano}", ano, p.hash, VERSAO)
    res = calculo.calcular(con, p, ano)
    banco.gravar_excecoes(con, ex, res.excecoes)
    arquivos = [dict(a) for a in banco.arquivos_ativos(con)]
    destino = Path(saida) / f"Resumo FSC KE {ano}.html"
    relatorio_html.gerar(res, p, arquivos, destino,
                         {"id": ex, "quando": dt.datetime.now().strftime("%d/%m/%Y %H:%M"), "usuario": banco.usuario()})
    n = {g: sum(1 for e in res.excecoes if e["gravidade"] == g) for g in ("EXCEÇÃO", "ATENÇÃO", "INFO")}
    banco.fechar_execucao(con, ex, f"{n['EXCEÇÃO']} exceção(ões), {n['ATENÇÃO']} atenção, {n['INFO']} info")
    avisar(f"Relatório: {destino}")
    avisar(f"Conferências: {n['EXCEÇÃO']} exceção(ões), {n['ATENÇÃO']} atenção, {n['INFO']} info")
    for e in [e for e in res.excecoes if e["gravidade"] == "EXCEÇÃO"][:15]:
        mes = f" {calculo.MESES[e['mes'] - 1]}" if e.get("mes") else ""
        avisar(f"  EXCEÇÃO {e['unidade'] or ''}{mes}: {e['mensagem']}")
    return destino


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Resumo FSC KE: importa os arquivos e gera o relatório HTML.")
    ap.add_argument("comando", choices=["tudo", "importar", "relatorio"])
    ap.add_argument("pastas", nargs="*", help="pastas (ou arquivos) com MB51, ZPP12, ZS69 e export do BI")
    ap.add_argument("--ano", type=int, default=dt.date.today().year)
    ap.add_argument("--banco")
    ap.add_argument("--saida")
    ap.add_argument("--abrir", action="store_true", help="abre o HTML no navegador no fim")
    a = ap.parse_args(argv)
    cfg = config()
    p = parametros.carregar()
    con = banco.abrir(a.banco or cfg["banco"])
    try:
        if a.comando in ("tudo", "importar"):
            cmd_importar(con, p, a.pastas or cfg["pastas_entrada"])
        if a.comando in ("tudo", "relatorio"):
            destino = cmd_relatorio(con, p, a.ano, a.saida or cfg["saida"])
            if a.abrir:
                webbrowser.open(destino.resolve().as_uri())
    finally:
        con.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
