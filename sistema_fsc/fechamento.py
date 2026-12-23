#!/usr/bin/env python3
"""
fechamento.py - Monta o Resumo FSC KE a partir dos arquivos do SAP e do BI, usando um banco SQLite.

    1. IMPORTAR   lê as pastas (MB51, ZPP12, ZS69, export do BI) e grava no banco fsc.db, com o
                  SHA-256 de cada arquivo. Importar de novo a mesma pasta não duplica nada.
    2. RELATÓRIO  calcula Movs por unidade, Resumo, Consolidação MP e as conferências, grava as
                  exceções no banco e gera o HTML "Resumo FSC KE <ano>.html".

USO
    python fechamento.py mes --ano 2026 --mes 11                o mês inteiro: robô SAP (MB51, ZPP12, ZS69),
                                                                importação e relatório (= botão "Atualizar mês")
    python fechamento.py mes --ano 2026 --mes 11 --sem-sap      só importa o que já está nas pastas e recalcula
    python fechamento.py tudo --ano 2026 PASTA [PASTA ...]      importa e gera o relatório
    python fechamento.py importar PASTA [PASTA ...]
    python fechamento.py relatorio --ano 2026
    python fechamento.py conferir --ano 2026 --mes 11 [PASTA]   confere os arquivos do mês (centro x transação x grupo):
                                                                o que faltou, veio vazio, centro errado, total != rodapé
    opções: --banco C:\\FSC\\fsc.db   --saida C:\\FSC\\relatorios   --abrir (abre o HTML no navegador)

Sem PASTA, usa as pastas de config_fechamento.json ("pastas_entrada").
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
import sys
import webbrowser
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))

from fsc import VERSAO, banco, calculo, conferencia, importar, parametros, relatorio_html, relatorio_xlsx, situacao  # noqa: E402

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
    cfg["publicar_em"] = [_caminho(x) for x in cfg.get("publicar_em") or [] if str(x).strip()]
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


def gravar_publicar_em(pastas) -> list[str]:
    """Troca as pastas de publicação em config_fechamento.json (mantém o resto do arquivo)."""
    cfg = json.loads(CONFIG.read_text(encoding="utf-8")) if CONFIG.exists() else {}
    limpas = []
    for x in pastas or []:
        x = str(x).strip().strip('"')
        if not x:
            continue
        if not Path(_caminho(x)).is_dir():
            raise ValueError(f"pasta não encontrada: {x}")
        limpas.append(x)
    cfg["publicar_em"] = limpas
    tmp = CONFIG.with_suffix(".tmp")
    tmp.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(CONFIG)
    return limpas


def publicar(destino: Path, pastas, avisar=print) -> list[str]:
    """Copia o Resumo (HTML e Excel) para as pastas de config "publicar_em", por exemplo uma biblioteca do
    SharePoint sincronizada no OneDrive. Grava numa cópia temporária e troca no fim, para quem abrir pelo
    SharePoint nunca pegar um arquivo pela metade."""
    feitos = []
    for pasta in pastas or []:
        pasta = Path(pasta)
        if not pasta.exists():
            avisar(f"AVISO pasta de publicação não encontrada: {pasta} (o OneDrive está sincronizando essa pasta?)")
            continue
        for arq in (destino, destino.with_suffix(".xlsx")):
            if not arq.exists():
                continue
            alvo = pasta / arq.name
            tmp = pasta / ("~" + arq.name)
            try:
                shutil.copy2(arq, tmp)
                tmp.replace(alvo)
                feitos.append(str(alvo))
            except PermissionError:
                tmp.unlink(missing_ok=True)
                avisar(f"AVISO não consegui substituir {alvo}: alguém está com ele aberto? Rode de novo depois.")
    for f in feitos:
        avisar(f"Publicado: {f}")
    return feitos


def cmd_relatorio(con, p, ano, saida, avisar=print) -> Path:
    ex = banco.iniciar_execucao(con, f"relatorio {ano}", ano, p.hash, VERSAO)
    res = calculo.calcular(con, p, ano)
    banco.gravar_excecoes(con, ex, res.excecoes)
    arquivos = [dict(a) for a in banco.arquivos_ativos(con)]
    destino = Path(saida) / f"Resumo FSC KE {ano}.html"
    execucao = {"id": ex, "quando": dt.datetime.now().strftime("%d/%m/%Y %H:%M"), "usuario": banco.usuario()}
    relatorio_html.gerar(res, p, arquivos, destino, execucao)
    try:
        xlsx = relatorio_xlsx.gerar(res, p, arquivos, destino.with_suffix(".xlsx"), execucao)
        avisar(f"Excel: {xlsx}")
    except PermissionError:
        avisar(f"AVISO não consegui gravar {destino.with_suffix('.xlsx').name}: está aberto no Excel? Feche e rode de novo.")
    n = {g: sum(1 for e in res.excecoes if e["gravidade"] == g) for g in ("EXCEÇÃO", "ATENÇÃO", "INFO")}
    banco.fechar_execucao(con, ex, f"{n['EXCEÇÃO']} exceção(ões), {n['ATENÇÃO']} atenção, {n['INFO']} info")
    avisar(f"Relatório: {destino}")
    avisar(f"Conferências: {n['EXCEÇÃO']} exceção(ões), {n['ATENÇÃO']} atenção, {n['INFO']} info")
    for e in [e for e in res.excecoes if e["gravidade"] == "EXCEÇÃO"][:15]:
        mes = f" {calculo.MESES[e['mes'] - 1]}" if e.get("mes") else ""
        avisar(f"  EXCEÇÃO {e['unidade'] or ''}{mes}: {e['mensagem']}")
    return destino


TRANSACOES_MES = ("MB51", "ZPP12", "ZS69")
CONFIG_EXTRACAO = AQUI / "config_extracao.json"


def cmd_conferir(p, pastas, ano: int, mes: int, avisar=print) -> dict:
    """Confere os arquivos do mês nas pastas: cada centro x transação x grupo do config_extracao.json."""
    existentes = [Path(x) for x in pastas if Path(x).exists()]
    res = conferencia.conferir(existentes, ano, mes, conferencia.carregar_cfg(CONFIG_EXTRACAO), p)
    for linha in conferencia.texto(res):
        avisar(linha)
    return res


def atualizar_mes(ano: int, mes: int, sap: bool = True, refazer: bool = False, simular: bool = False,
                  centros=None, avisar=print, parar=None, cfg: dict | None = None, extrator=None, p=None) -> dict:
    """O fechamento de um mês num passo só (botão "Atualizar mês"):
        1. robô SAP baixa MB51, ZPP12 e ZS69 do mês para todos os centros KE (pula o que já foi baixado,
           a não ser com refazer=True). O export do BI continua manual: basta pôr o arquivo na pasta de entrada.
        2. importa no banco tudo o que está nas pastas de entrada (o que já foi importado é ignorado).
        3. recalcula o ano, gera o Resumo (HTML e Excel) e copia para as pastas de "publicar_em" (SharePoint).
    Se o robô parar (sessão do SAP caiu, erros seguidos), a importação e o relatório rodam com o que já chegou,
    e o motivo volta em 'interrompido'."""
    cfg = cfg or config()
    out = {"ano": ano, "mes": mes, "extracao": {}, "interrompido": "", "relatorio": "", "conferencias": {},
           "importacao": {}, "simulado": bool(sap and simular)}
    if sap:
        if extrator is None:
            import extrair_sap as extrator                    # só carrega o pywin32 quando vai usar o SAP
        cfg_sap = extrator.carregar_config()
        cs = list(centros or cfg_sap["KE"]["centros"])
        avisar(f"=== 1/3 Extração SAP {mes:02d}/{ano}: {', '.join(TRANSACOES_MES)} · {len(cs)} centro(s) ===")

        def avisar_sap(linha):
            for l in str(linha).splitlines():
                if l.startswith("PARADO:"):
                    out["interrompido"] = l[len("PARADO:"):].strip()
                avisar(l)
        try:
            res = extrator.extrair(cfg_sap, "KE", ano, mes, mes, list(TRANSACOES_MES), cs, simular=simular,
                                   refazer=refazer, avisar=avisar_sap, meses=[mes], parar=parar)
        except SystemExit as e:                               # SAP fechado, scripting desligado...
            out["interrompido"] = str(e)
            avisar(f"PARADO: {e}")
            res = []
        for r in res or []:
            out["extracao"][r["status"]] = out["extracao"].get(r["status"], 0) + 1
        if parar and parar():
            avisar("Parado pelo usuário: importação e relatório não rodaram.")
            out["interrompido"] = out["interrompido"] or "parado pelo usuário"
            return out
        if simular:
            avisar("Simulação do SAP: nenhum arquivo foi gravado.")
    else:
        avisar("=== 1/3 Extração SAP: pulada (só recalcular) ===")
    p = p or parametros.carregar()
    out["conferencia_arquivos"] = cmd_conferir(p, cfg["pastas_entrada"], ano, mes, avisar)
    con = banco.abrir(cfg["banco"])
    try:
        avisar("=== 2/3 Importação ===")
        rel = cmd_importar(con, p, cfg["pastas_entrada"], avisar)
        for r in rel:
            out["importacao"][r["status"]] = out["importacao"].get(r["status"], 0) + 1
        avisar(f"=== 3/3 Resumo HTML {ano} ===")
        destino = cmd_relatorio(con, p, ano, cfg["saida"], avisar)
        out["relatorio"] = str(destino)
        out["publicado"] = publicar(destino, cfg.get("publicar_em"), avisar)
        r = con.execute("SELECT resultado FROM execucoes ORDER BY id DESC LIMIT 1").fetchone()
        out["conferencias"] = r[0] if r else ""
        out["situacao"] = situacao.situacao_mes(con, p, ano, mes)
    finally:
        con.close()
    return out


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Resumo FSC KE: importa os arquivos e gera o relatório HTML.")
    ap.add_argument("comando", choices=["mes", "tudo", "importar", "relatorio", "conferir"])
    ap.add_argument("pastas", nargs="*", help="pastas (ou arquivos) com MB51, ZPP12, ZS69 e export do BI")
    ap.add_argument("--ano", type=int, default=dt.date.today().year)
    ap.add_argument("--mes", type=int, help="mês do comando 'mes' (padrão: mês anterior)")
    ap.add_argument("--sem-sap", action="store_true", help="comando 'mes': não roda o robô, só importa e recalcula")
    ap.add_argument("--refazer", action="store_true", help="comando 'mes': baixa de novo o que já foi extraído")
    ap.add_argument("--simular", action="store_true", help="comando 'mes': robô em modo simulação (sem SAP)")
    ap.add_argument("--banco")
    ap.add_argument("--saida")
    ap.add_argument("--abrir", action="store_true", help="abre o HTML no navegador no fim")
    a = ap.parse_args(argv)
    cfg = config()
    if a.banco:
        cfg["banco"] = a.banco
    if a.saida:
        cfg["saida"] = a.saida
    if a.comando == "mes":
        hoje = dt.date.today()
        mes = a.mes or (hoje.month - 1 or 12)
        ano = a.ano if a.mes else (hoje.year if hoje.month > 1 else hoje.year - 1)
        if a.pastas:
            cfg["pastas_entrada"] = [str(Path(x).resolve()) for x in a.pastas]
        out = atualizar_mes(ano, mes, sap=not a.sem_sap, refazer=a.refazer, simular=a.simular, cfg=cfg)
        if a.abrir and out["relatorio"]:
            webbrowser.open(Path(out["relatorio"]).resolve().as_uri())
        return 0
    p = parametros.carregar()
    if a.comando == "conferir":
        hoje = dt.date.today()
        mes = a.mes or (hoje.month - 1 or 12)
        ano = a.ano if a.mes else (hoje.year if hoje.month > 1 else hoje.year - 1)
        res = cmd_conferir(p, a.pastas or cfg["pastas_entrada"], ano, mes)
        return 0 if res["ok"] else 1
    con = banco.abrir(cfg["banco"])
    try:
        if a.comando in ("tudo", "importar"):
            cmd_importar(con, p, a.pastas or cfg["pastas_entrada"])
        if a.comando in ("tudo", "relatorio"):
            destino = cmd_relatorio(con, p, a.ano, cfg["saida"])
            publicar(destino, cfg.get("publicar_em"))
            if a.abrir:
                webbrowser.open(destino.resolve().as_uri())
    finally:
        con.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
