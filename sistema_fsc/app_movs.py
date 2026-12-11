#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
app_movs.py - Sistema FSC / Movs (abre no navegador, roda so no seu computador).

COMO USAR
    1) Deixe este arquivo na mesma pasta do gerar_movs.py
    2) Duplo clique em "Abrir Sistema.bat"  (ou:  python app_movs.py)
    3) No navegador:
         FECHAMENTO DO MES -> escolha o mes e clique em "Atualizar mes": o robo baixa MB51/ZPP12/ZS69,
                     o sistema importa no banco (fsc.db) e gera o Resumo FSC KE em HTML
         EXTRAIR SAP -> o robo baixa MB51/ZPP12/ZS69 do SAP GUI (macros) e manda para as planilhas
         ATUALIZAR -> solte os arquivos novos do mes no quadrado e clique no botao
         CRIAR     -> monta a planilha do zero com o que voce soltar
         RESUMO    -> gera a planilha Resumo KE (movimentacoes, estoque e faturamento)
         RELATORIO -> gera um .html com uma tabela por unidade (todos os movimentos)

LOGO DA KLABIN
    Coloque o arquivo da logo nesta pasta com o nome "logo" (logo.png, logo.svg,
    logo.jpg...). Ela aparece sozinha no canto superior direito.

OPCOES
    python app_movs.py --porta=8800        troca a porta
    python app_movs.py --sem-navegador     nao abre o navegador sozinho
"""
import contextlib
import io
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
import threading
import traceback
import webbrowser
import datetime as dt
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs, unquote

import gerar_movs as gm
import gerar_resumo as gr
import gerar_relatorio as grel
import fechamento as fech
from fsc import banco as fbanco, parametros as fparam, situacao as fsit

try:                                   # macros do SAP (extrator) — a página "Extrair SAP" usa este módulo
    import extrair_sap as ex
    ERRO_EXTRATOR = ""
except Exception as _e:                # noqa: BLE001  (o resto do sistema continua funcionando sem ele)
    ex, ERRO_EXTRATOR = None, f"{type(_e).__name__}: {_e}"

AQUI = Path(__file__).resolve().parent
PORTA = 8765
TOKEN = secrets.token_urlsafe(16)
TMP = Path(tempfile.gettempdir()) / "movs_uploads"
RUNS = {}                       # run_id -> estado do processamento
OCUPADO = threading.Lock()      # um processamento por vez
CACHE_RESUMO = {}
EXT_OK = (".xlsx", ".xlsm", ".txt")
LOGO_EXT = {".png": "image/png", ".svg": "image/svg+xml", ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg", ".webp": "image/webp", ".gif": "image/gif"}


# ----------------------------------------------------------------------------
# UTILITARIOS
# ----------------------------------------------------------------------------
def achar_logo():
    for f in sorted(AQUI.iterdir()):
        if f.is_file() and f.suffix.lower() in LOGO_EXT and ("logo" in f.stem.lower() or "klabin" in f.stem.lower()):
            return f
    return None


def pasta_saida(texto=""):
    texto = (texto or "").strip().strip('"')
    return Path(texto).expanduser() if texto else AQUI / gm.PASTA_SAIDA


class Captura(io.TextIOBase):
    """Recebe os print() do gerar_movs e guarda linha a linha."""
    def __init__(self, destino):
        self.destino, self._buf = destino, ""

    def write(self, s):
        self._buf += s
        while "\n" in self._buf:
            linha, self._buf = self._buf.split("\n", 1)
            self._guardar(linha)
        return len(s)

    def _guardar(self, linha):
        if re.fullmatch(r"=== [0-9A-Fa-f\-]{36} ===", linha):      # nome interno da pasta temporaria
            return
        self.destino.append(re.sub(r"^(Lendo \d+ arquivo\(s\)) de .*", r"\1 ...", linha))

    def fechar(self):
        if self._buf:
            self._guardar(self._buf)
            self._buf = ""


def ano_padrao():
    hoje = dt.date.today()
    return hoje.year if hoje.month > 1 else hoje.year - 1      # ano do mes anterior


def trabalhar(run_id, modo, saida, centro, resumo_depois=False, relatorio_depois=False, opcoes=None):
    opcoes = opcoes or {}
    r = RUNS[run_id]
    pasta = TMP / run_id
    try:
        pasta.mkdir(parents=True, exist_ok=True)
        if centro and modo != "resumo":              # centro informado: vira subpasta (= um "job")
            sub = pasta / re.sub(r"[^A-Za-z0-9]+", "", centro).upper()
            sub.mkdir(exist_ok=True)
            for f in list(pasta.iterdir()):
                if f.is_file():
                    shutil.move(str(f), str(sub / f.name))
        cap = Captura(r["log"])
        with contextlib.redirect_stdout(cap):
            if modo == "resumo":
                gr.executar(pasta, pasta_saida(saida))
            elif modo == "relatorio":
                grel.executar(pasta_saida(saida), opcoes.get("ano"), opcoes.get("centros") or None)
            else:
                gm.executar(pasta, pasta_saida(saida), atualizar=(modo == "atualizar"))
                if resumo_depois:
                    gr.atualizar_ultimo(pasta_saida(saida))     # Resumo + Consolidacao, se ja existir um Resumo gerado
                if relatorio_depois:
                    print(f"\n=== Relatório HTML {ano_padrao()} ===")
                    grel.executar(pasta_saida(saida), ano_padrao())
        cap.fechar()
    except Exception:
        r["log"].append("[ERRO ] " + traceback.format_exc().splitlines()[-1])
        r["log"].extend(traceback.format_exc().splitlines())
    finally:
        shutil.rmtree(pasta, ignore_errors=True)
        log = r["log"]
        r["arquivos"] = [m.group(1).strip() for l in log
                         if (m := re.match(r"^(?:Planilha (?:atualizada|gerada)|Resumo gerado|Relatório gerado): (.+)$", l))]
        r["avisos"] = sum(1 for l in log if "[AVISO" in l)
        r["erros"] = sum(1 for l in log if "[ERRO" in l)
        r["ok"] = bool(r["arquivos"]) and not r["erros"]
        r["done"] = True
        OCUPADO.release()


def resumo_planilha(caminho):
    from openpyxl import load_workbook
    chave = (str(caminho), caminho.stat().st_mtime_ns)
    if chave in CACHE_RESUMO:
        return CACHE_RESUMO[chave]
    meses = {}
    num = {m: i for i, m in enumerate(gm.MESES, 1)}
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        if "Dados Totais" in wb.sheetnames:
            for a, m in wb["Dados Totais"].iter_rows(min_row=2, max_col=2, values_only=True):
                if m in num:
                    meses.setdefault((a, num[m]), {"mov": 0, "est": 0, "peso": 0.0})["mov"] += 1
        if "Dados Estoques" in wb.sheetnames:
            for a, m, _, _, peso in wb["Dados Estoques"].iter_rows(min_row=2, max_col=5, values_only=True):
                if m in num:
                    d = meses.setdefault((a, num[m]), {"mov": 0, "est": 0, "peso": 0.0})
                    d["est"] += 1
                    d["peso"] += peso if isinstance(peso, (int, float)) else 0.0
    finally:
        wb.close()
    linhas = [{"ano": a, "mes": gm.MESES[m - 1], **d, "peso": round(d["peso"], 3)}
              for (a, m), d in sorted(meses.items(), key=lambda kv: (kv[0][0] or 0, kv[0][1]))]
    CACHE_RESUMO[chave] = linhas
    return linhas


def abrir_no_sistema(caminho):
    if sys.platform.startswith("win"):
        os.startfile(str(caminho))                   # noqa: S606 (so Windows)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(caminho)])
    else:
        subprocess.Popen(["xdg-open", str(caminho)])


# ----------------------------------------------------------------------------
# EXTRAIR SAP (macros do SAP GUI dentro do sistema)
# ----------------------------------------------------------------------------
SAP = {"rodando": False, "total": 0, "feito": 0, "atual": "", "cont": {}, "log": [], "erros": [],
       "inicio": None, "fim": None, "parar": False, "simulacao": False, "trilha": "", "resultados": [],
       "run_movs": None, "interrompido": "", "consolidacao": None}
SAP_TRAVA = threading.Lock()
RE_ITEM = re.compile(r"^\[(\d+)/(\d+)\]\s+(.*?)(?::\s+(OK|SEM DADOS|ERRO|JÁ EXISTIA)(?:\s+—\s+(.*))?)?(?:\s+→.*)?$")
DESCRICOES_SAP = {
    ("KE", "MB51"): "Movimentações dos papéis (B-* e I-*/T-*)",
    ("KE", "ZPP12"): "Estoque no último dia do mês",
    ("KE", "ZS69"): "Faturamento de outros (aparas, tubetes, PSA…)",
    ("KR", "MB51"): "Movimentações dos insumos",
    ("KR", "ZSDR2"): "Faturamento (setores 11 e 14)",
    ("KR", "MB5B"): "Estoque (só totais)",
    ("KR", "ZPP50"): "Produção",
}
TRANSACOES_MOVS = ("MB51", "ZPP12")       # o que alimenta as planilhas Movs (KE)


def sap_config():
    if ex is None:
        raise RuntimeError("extrair_sap.py não carregou: " + ERRO_EXTRATOR)
    return ex.carregar_config()


def sap_info():
    c = sap_config()
    hoje = dt.date.today()
    out = {"trilhas": {}, "ano_padrao": hoje.year if hoje.month > 1 else hoje.year - 1,
           "mes_padrao": hoje.month - 1 or 12, "anos": list(range(hoje.year - 3, hoje.year + 2)),
           "pasta": c.get("pasta_saida", "")}
    for t in c.get("trilhas_ativas", ["KE", "KR"]):
        ct = c[t]
        pend = {p.split(":")[0] for p in ex.pendencias_config(c, t)}
        out["trilhas"][t] = {
            "centros": [{"cod": cc, "nome": ct.get("nomes_centros", {}).get(cc, "")} for cc in ct["centros"]],
            "transacoes": [{"nome": n, "formato": Path(tr["arquivo"]).suffix.upper().strip("."),
                            "descricao": DESCRICOES_SAP.get((t, n), ""), "pendente": n in pend}
                           for n, tr in ct["transacoes"].items() if tr.get("ativa", True)],
            "pasta": str(Path(c.get("pasta_saida", "")) / t),
        }
    return out


def sap_validar(p):
    trilha = p.get("trilha")
    if trilha not in ("KE", "KR"):
        raise ValueError("trilha inválida")
    meses = sorted({int(m) for m in p.get("meses") or [] if 1 <= int(m) <= 12})
    if not meses:
        raise ValueError("marque pelo menos um mês")
    return dict(trilha=trilha, ano=int(p.get("ano")), meses=meses, centros=list(p.get("centros") or []),
                transacoes=list(p.get("transacoes") or []), simular=bool(p.get("simular")),
                refazer=bool(p.get("refazer")), encadear=bool(p.get("encadear")),
                depois={"saida": str(p.get("saida") or ""), "resumo_depois": bool(p.get("resumo_depois")),
                        "relatorio_depois": bool(p.get("relatorio_depois"))})


def sap_resumo(p):
    p = sap_validar(p)
    plano = ex.montar_plano(sap_config(), p["trilha"], p["ano"], 1, 1, p["transacoes"], p["centros"], p["meses"])
    por = {}
    for it in plano:
        por[it["transacao"]] = por.get(it["transacao"], 0) + 1
    return {"arquivos": len(plano), "por_transacao": por}


def sap_iniciar(p):
    p = sap_validar(p)
    if not p["centros"] or not p["transacoes"]:
        raise ValueError("marque pelo menos um centro e uma transação")
    if FECH["rodando"]:
        return {"ok": False, "erro": "O fechamento do mês está rodando. Espere terminar."}
    with SAP_TRAVA:
        if SAP["rodando"]:
            return {"ok": False, "erro": "Já tem uma extração rodando."}
        SAP.update(rodando=True, total=0, feito=0, atual="Conectando ao SAP…", cont={}, log=[], erros=[],
                   inicio=dt.datetime.now().strftime("%H:%M:%S"), fim=None, parar=False,
                   simulacao=p["simular"], trilha=p["trilha"], resultados=[], run_movs=None, interrompido="",
                   consolidacao=None)

    def avisar(linha):
        with SAP_TRAVA:
            for l in str(linha).splitlines():
                if not l.strip():
                    continue
                SAP["log"].append(l)
                m = RE_ITEM.match(l.strip())
                if m:
                    n, tot, rot, st, msg = m.groups()
                    SAP["total"] = int(tot)
                    SAP["atual"] = rot
                    if st:
                        SAP["feito"] = int(n)
                        SAP["cont"][st] = SAP["cont"].get(st, 0) + 1
                        if st == "ERRO":
                            SAP["erros"].append({"item": rot, "msg": msg or ""})
                elif l.startswith("AVISO") and "parado há" in l:   # vigia de travamento: mostra onde parou
                    SAP["atual"] = l[len("AVISO"):].strip()
                elif l.startswith("PARADO:"):          # o robô parou sozinho (sessão do SAP caiu, erros seguidos)
                    SAP["interrompido"] = l[len("PARADO:"):].strip()
                    SAP["erros"].append({"item": "Extração interrompida", "msg": SAP["interrompido"]})
            SAP["log"] = SAP["log"][-600:]

    def tarefa():
        res = []
        try:
            res = ex.extrair(sap_config(), p["trilha"], p["ano"], p["meses"][0], p["meses"][-1], p["transacoes"],
                             p["centros"], simular=p["simular"], refazer=p["refazer"], avisar=avisar,
                             meses=p["meses"], parar=lambda: SAP["parar"])
        except SystemExit as e:                       # SAP fechado, scripting desligado...
            avisar(f"PARADO: {e}")
            with SAP_TRAVA:
                SAP["erros"].append({"item": "SAP", "msg": str(e)})
        except Exception as e:                        # noqa: BLE001
            avisar(f"ERRO: {type(e).__name__}: {e}")
            with SAP_TRAVA:
                SAP["erros"].append({"item": "Geral", "msg": f"{type(e).__name__}: {e}"})
        finally:
            with SAP_TRAVA:
                SAP["resultados"] = [{"trilha": r["trilha"], "transacao": r["transacao"], "centro": r["centro"],
                                      "status": r["status"], "caminho": r["caminho"]} for r in res or []]
                SAP["rodando"] = False
                SAP["atual"] = ("Parado" if SAP["parar"] else
                                "Interrompido (veja o motivo nos erros)" if SAP["interrompido"] else "Concluído")
                SAP["fim"] = dt.datetime.now().strftime("%H:%M:%S")
                gravou = any(r["status"] == "OK" for r in SAP["resultados"])
                encadear = (p["encadear"] and p["trilha"] == "KE" and not p["simular"] and not SAP["parar"]
                            and gravou)
                if encadear:
                    SAP["consolidacao"] = {"rodando": True, "relatorio": "", "conferencias": "", "erro": ""}
            if encadear:
                # fluxo único: tudo o que foi baixado entra no MESMO banco (fsc.db) e regrava o MESMO
                # Resumo FSC KE <ano>.html (+ Excel e cópia no SharePoint). Nada de um HTML novo por execução.
                with SAP_TRAVA:
                    SAP["log"].append("→ Consolidando no banco e atualizando o Resumo HTML…")

                def log_cons(linha):
                    with SAP_TRAVA:
                        SAP["log"].extend(l for l in str(linha).splitlines() if l.strip())
                        SAP["log"] = SAP["log"][-600:]
                try:
                    with FECH_TRAVA:
                        if FECH["rodando"]:
                            raise RuntimeError("o Fechamento do mês está rodando")
                        FECH["rodando"] = True
                    try:
                        out = fech.atualizar_mes(p["ano"], p["meses"][-1], sap=False, avisar=log_cons, cfg=fech_cfg())
                    finally:
                        with FECH_TRAVA:
                            FECH["rodando"] = False
                    with SAP_TRAVA:
                        SAP["consolidacao"] = {"rodando": False, "relatorio": out.get("relatorio", ""),
                                               "conferencias": out.get("conferencias", ""), "erro": "",
                                               "publicado": bool(out.get("publicado"))}
                except Exception as e:                 # noqa: BLE001
                    with SAP_TRAVA:
                        SAP["consolidacao"] = {"rodando": False, "relatorio": "", "conferencias": "",
                                               "erro": f"{type(e).__name__}: {e}"}
                        SAP["erros"].append({"item": "Banco / Resumo HTML", "msg": str(e)})
    threading.Thread(target=tarefa, daemon=True).start()
    return {"ok": True}


def sap_status():
    with SAP_TRAVA:
        d = {k: v for k, v in SAP.items() if k != "resultados"}
        d["para_movs"] = len(arquivos_para_movs()) if not SAP["rodando"] else 0
    return d


def arquivos_para_movs():
    """Arquivos da última extração que alimentam as planilhas Movs: MB51 e ZPP12 do KE, gravados de verdade."""
    if SAP["simulacao"] or SAP["trilha"] != "KE":
        return []
    out = []
    for r in SAP["resultados"]:
        if r["transacao"] in TRANSACOES_MOVS and r["status"] in ("OK", "JÁ EXISTIA"):
            c = Path(r["caminho"])
            if c.is_file() and c.stat().st_size > 0:
                out.append((r["centro"], c))
    return out


def sap_para_movs(d):
    """Copia o que foi extraído (uma subpasta por centro) e roda o 'Atualizar' das planilhas Movs."""
    with SAP_TRAVA:
        if SAP["rodando"]:
            raise ValueError("espere a extração terminar")
        arqs = arquivos_para_movs()
    if not arqs:
        raise ValueError("a última extração não tem arquivos MB51/ZPP12 do KE gravados")
    if not OCUPADO.acquire(blocking=False):
        raise RuntimeError("já existe um processamento em andamento")
    run = secrets.token_hex(8)
    pasta = TMP / run
    try:
        for centro, arq in arqs:
            sub = pasta / re.sub(r"[^A-Za-z0-9]+", "", centro).upper()
            sub.mkdir(parents=True, exist_ok=True)
            shutil.copy2(arq, sub / arq.name)
    except Exception:
        OCUPADO.release()
        shutil.rmtree(pasta, ignore_errors=True)
        raise
    RUNS[run] = {"done": False, "ok": False, "log": [], "arquivos": [], "avisos": 0, "erros": 0}
    threading.Thread(target=trabalhar, args=(run, "atualizar", d.get("saida", ""), "", bool(d.get("resumo_depois")),
                                             bool(d.get("relatorio_depois"))), daemon=True).start()
    return {"ok": True, "run": run, "arquivos": len(arqs)}


# ----------------------------------------------------------------------------
# FECHAMENTO DO MES (botao "Atualizar mes": robo SAP -> banco -> Resumo HTML)
# ----------------------------------------------------------------------------
FECH = {"rodando": False, "parar": False, "etapa": "", "log": [], "res": None, "erro": "",
        "inicio": None, "fim": None, "ano": None, "mes": None, "sap": True}
FECH_TRAVA = threading.Lock()
EXT_BI = (".xlsx", ".xls", ".txt")


def fech_cfg():
    cfg = fech.config()
    manual = cfg.get("pasta_manual") or (cfg["pastas_entrada"][1] if len(cfg["pastas_entrada"]) > 1
                                         else cfg["pastas_entrada"][0])
    cfg["pasta_manual"] = fech._caminho(manual)
    return cfg


def fech_ano_mes(d):
    hoje = dt.date.today()
    ano = int(d.get("ano") or (hoje.year if hoje.month > 1 else hoje.year - 1))
    mes = int(d.get("mes") or (hoje.month - 1 or 12))
    if not 1 <= mes <= 12 or not 2000 <= ano <= 2100:
        raise ValueError("mês ou ano inválido")
    return ano, mes


def fech_info(d):
    ano, mes = fech_ano_mes(d)
    cfg = fech_cfg()
    p = fparam.carregar()
    con = fbanco.abrir(cfg["banco"])
    try:
        sit = fsit.situacao_mes(con, p, ano, mes)
    finally:
        con.close()
    rel = Path(cfg["saida"]) / f"Resumo FSC KE {ano}.html"
    hoje = dt.date.today()
    return {"ano": ano, "mes": mes, "ano_padrao": hoje.year if hoje.month > 1 else hoje.year - 1,
            "mes_padrao": hoje.month - 1 or 12, "anos": list(range(hoje.year - 3, hoje.year + 2)),
            "pastas": cfg["pastas_entrada"], "pasta_manual": cfg["pasta_manual"], "banco": cfg["banco"],
            "publicar_em": cfg.get("publicar_em") or [],
            "saida": cfg["saida"], "sap_ok": ex is not None, "sap_erro": ERRO_EXTRATOR,
            "relatorio": str(rel) if rel.exists() else "",
            "relatorio_quando": dt.datetime.fromtimestamp(rel.stat().st_mtime).strftime("%d/%m/%Y %H:%M") if rel.exists() else "",
            "situacao": sit}


def fech_iniciar(d):
    ano, mes = fech_ano_mes(d)
    sap = bool(d.get("sap", True))
    if sap and ex is None:
        raise ValueError("o robô do SAP não carregou: " + ERRO_EXTRATOR)
    with FECH_TRAVA, SAP_TRAVA:
        if FECH["rodando"]:
            return {"ok": False, "erro": "O fechamento já está rodando."}
        if SAP["rodando"]:
            return {"ok": False, "erro": "Tem uma extração rodando na tela Extrair SAP. Espere terminar."}
        FECH.update(rodando=True, parar=False, etapa="Começando…", log=[], res=None, erro="", ano=ano, mes=mes,
                    sap=sap, inicio=dt.datetime.now().strftime("%H:%M:%S"), fim=None)
        if sap:
            SAP.update(rodando=True, atual="Em uso pelo Fechamento do mês", total=0, feito=0, log=[], erros=[],
                       cont={}, run_movs=None)        # a tela Extrair SAP não começa outra extração junto

    def avisar(linha):
        with FECH_TRAVA:
            for l in str(linha).splitlines():
                if not l.strip():
                    continue
                if l.startswith("==="):
                    FECH["etapa"] = l.strip("= ").strip()
                elif RE_ITEM.match(l.strip()):
                    FECH["etapa"] = "Extração SAP · " + l.strip()
                elif l.startswith("AVISO") and "parado há" in l:
                    FECH["etapa"] = "Extração SAP · " + l[len("AVISO"):].strip()
                FECH["log"].append(l)
            FECH["log"] = FECH["log"][-800:]

    def tarefa():
        try:
            res = fech.atualizar_mes(ano, mes, sap=sap, refazer=bool(d.get("refazer")), simular=bool(d.get("simular")),
                                     avisar=avisar, parar=lambda: FECH["parar"], cfg=fech_cfg(), extrator=ex)
            res.pop("situacao", None)
            with FECH_TRAVA:
                FECH["res"] = res
        except Exception as e:                        # noqa: BLE001
            avisar(f"ERRO: {type(e).__name__}: {e}")
            with FECH_TRAVA:
                FECH["erro"] = f"{type(e).__name__}: {e}"
        finally:
            with FECH_TRAVA, SAP_TRAVA:
                FECH["rodando"] = False
                FECH["fim"] = dt.datetime.now().strftime("%H:%M:%S")
                FECH["etapa"] = ("Parado" if FECH["parar"] else "Com erro" if FECH["erro"] else "Concluído")
                if sap:
                    SAP["rodando"] = False
    threading.Thread(target=tarefa, daemon=True).start()
    return {"ok": True}


def fech_status():
    with FECH_TRAVA:
        return {k: FECH[k] for k in ("rodando", "parar", "etapa", "log", "res", "erro", "inicio", "fim", "ano", "mes", "sap")}


def fech_gravar_tw(d):
    ano, mes = fech_ano_mes(d)
    valores = {str(k): v for k, v in (d.get("valores") or {}).items()}
    n = fsit.gravar_tw(fparam.carregar(), ano, mes, valores, "Controladoria (digitado no sistema)")
    return {"ok": True, "alteradas": n}


# ----------------------------------------------------------------------------
# SERVIDOR
# ----------------------------------------------------------------------------
class Handler(BaseHTTPRequestHandler):
    server_version = "MovsFSC"

    def log_message(self, *a):
        pass

    # --- seguranca: so aceita localhost e exige o token gerado a cada execucao
    def _host_ok(self):
        return self.headers.get("Host", "").split(":")[0] in ("localhost", "127.0.0.1")

    def _auth(self):
        return self._host_ok() and self.headers.get("X-Token") == TOKEN

    def _resp(self, corpo, tipo="application/json; charset=utf-8", codigo=200):
        if not isinstance(corpo, (bytes, bytearray)):
            corpo = json.dumps(corpo, ensure_ascii=False).encode("utf8")
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(corpo)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(corpo)

    def _erro(self, msg, codigo=400):
        self._resp({"erro": msg}, codigo=codigo)

    def _json_body(self):
        n = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(n) or b"{}")

    # --- GET
    def do_GET(self):
        u = urlparse(self.path)
        qs = {k: v[0] for k, v in parse_qs(u.query).items()}
        if not self._host_ok():
            return self._erro("host nao permitido", 403)
        if u.path == "/":
            logo = achar_logo()
            if logo:
                bloco = '<img src="/logo" alt="Klabin">'
            else:
                bloco = '<span class="logo-texto">KLABIN</span>'
            html = PAGINA.replace("__TOKEN__", TOKEN).replace("__LOGO__", bloco)
            return self._resp(html.encode("utf8"), "text/html; charset=utf-8")
        if u.path == "/logo":
            logo = achar_logo()
            if not logo:
                return self._erro("sem logo", 404)
            return self._resp(logo.read_bytes(), LOGO_EXT[logo.suffix.lower()])
        if not self._auth():
            return self._erro("nao autorizado", 403)
        if u.path == "/sap/config":
            try:
                return self._resp(sap_info())
            except Exception as e:                   # noqa: BLE001
                return self._erro(str(e), 500)
        if u.path == "/sap/status":
            return self._resp(sap_status())
        if u.path == "/fech/info":
            try:
                return self._resp(fech_info(qs))
            except ValueError as e:
                return self._erro(str(e))
            except Exception as e:                   # noqa: BLE001
                return self._erro(f"{type(e).__name__}: {e}", 500)
        if u.path == "/fech/status":
            return self._resp(fech_status())
        if u.path == "/info":
            pasta = pasta_saida(qs.get("saida"))
            return self._resp({"saida": str(pasta), "centros": sorted(gm.centros_existentes(pasta))})
        if u.path == "/status":
            r = RUNS.get(qs.get("run", ""))
            if not r:
                return self._erro("execucao desconhecida", 404)
            return self._resp({k: r[k] for k in ("done", "ok", "log", "arquivos", "avisos", "erros")})
        if u.path == "/resumo":
            pasta = pasta_saida(qs.get("saida"))
            saida = []
            for centro, arq in sorted(gm.centros_existentes(pasta).items()):
                try:
                    saida.append({"centro": centro, "arquivo": arq.name,
                                  "modificado": dt.datetime.fromtimestamp(arq.stat().st_mtime).strftime("%d/%m/%Y %H:%M"),
                                  "linhas": resumo_planilha(arq)})
                except Exception as e:
                    saida.append({"centro": centro, "arquivo": arq.name, "erro": f"nao consegui ler: {e}", "linhas": []})
            return self._resp({"saida": str(pasta), "centros": saida})
        self._erro("nao encontrado", 404)

    # --- POST
    def do_POST(self):
        u = urlparse(self.path)
        qs = {k: v[0] for k, v in parse_qs(u.query).items()}
        if not self._auth():
            return self._erro("nao autorizado", 403)
        try:
            if u.path == "/upload":
                run = qs.get("run", "")
                if not re.fullmatch(r"[A-Za-z0-9\-]{8,64}", run):
                    return self._erro("identificador invalido")
                nome = Path(unquote(qs.get("name", ""))).name
                if not nome or Path(nome).suffix.lower() not in EXT_OK:
                    return self._erro(f"tipo de arquivo nao aceito: {nome} (use .xlsx ou .txt)")
                pasta = TMP / run
                pasta.mkdir(parents=True, exist_ok=True)
                destino, n = pasta / nome, 1
                while destino.exists():
                    n += 1
                    destino = pasta / f"{Path(nome).stem} ({n}){Path(nome).suffix}"
                restante = int(self.headers.get("Content-Length") or 0)
                with open(destino, "wb") as f:
                    while restante > 0:
                        bloco = self.rfile.read(min(1 << 20, restante))
                        if not bloco:
                            break
                        f.write(bloco)
                        restante -= len(bloco)
                return self._resp({"ok": True})

            if u.path == "/start":
                d = self._json_body()
                run, modo = d.get("run", ""), d.get("modo")
                pasta = TMP / run
                if modo not in ("atualizar", "criar", "resumo", "relatorio"):
                    return self._erro("modo desconhecido")
                if not re.fullmatch(r"[A-Za-z0-9\-]{8,64}", run):
                    return self._erro("identificador invalido")
                opcoes = {}
                if modo == "relatorio":
                    ano = d.get("ano")
                    opcoes = {"ano": int(ano) if str(ano or "").isdigit() else None,
                              "centros": [str(c) for c in d.get("centros") or []]}
                if modo not in ("resumo", "relatorio") and (not pasta.is_dir() or not any(pasta.iterdir())):
                    return self._erro("nada para processar")
                if not OCUPADO.acquire(blocking=False):
                    return self._erro("ja existe um processamento em andamento", 409)
                RUNS[run] = {"done": False, "ok": False, "log": [], "arquivos": [], "avisos": 0, "erros": 0}
                threading.Thread(target=trabalhar, args=(run, modo, d.get("saida", ""), d.get("centro", ""), bool(d.get("resumo_depois")),
                                                         bool(d.get("relatorio_depois")), opcoes), daemon=True).start()
                return self._resp({"ok": True})

            if u.path == "/fech/upload":            # export do BI (manual) -> pasta de entrada
                nome = Path(unquote(qs.get("name", ""))).name
                if not nome or Path(nome).suffix.lower() not in EXT_BI:
                    return self._erro(f"tipo de arquivo não aceito: {nome} (use .xlsx ou .txt)")
                destino = Path(fech_cfg()["pasta_manual"])
                destino.mkdir(parents=True, exist_ok=True)
                alvo = destino / nome
                tmp = alvo.with_name(alvo.name + ".parcial")
                restante = int(self.headers.get("Content-Length") or 0)
                with open(tmp, "wb") as f:
                    while restante > 0:
                        bloco = self.rfile.read(min(1 << 20, restante))
                        if not bloco:
                            break
                        f.write(bloco)
                        restante -= len(bloco)
                tmp.replace(alvo)
                return self._resp({"ok": True, "caminho": str(alvo)})
            if u.path.startswith("/fech/"):
                d = self._json_body()
                if u.path == "/fech/atualizar":
                    return self._resp(fech_iniciar(d))
                if u.path == "/fech/parar":
                    FECH["parar"] = True
                    return self._resp({"ok": True})
                if u.path == "/fech/tw":
                    return self._resp(fech_gravar_tw(d))
                if u.path == "/fech/publicar":
                    with FECH_TRAVA:
                        if FECH["rodando"]:
                            return self._erro("espere o fechamento terminar", 409)
                    pastas = [x for x in re.split(r"[;\n]", str(d.get("pastas") or "")) if x.strip()]
                    return self._resp({"ok": True, "publicar_em": fech.gravar_publicar_em(pastas)})
                if u.path == "/fech/abrir":
                    cfg = fech_cfg()
                    rel = Path(cfg["saida"]) / f"Resumo FSC KE {fech_ano_mes(d)[0]}.html"
                    alvo = {"relatorio": rel, "excel": rel.with_suffix(".xlsx"), "saida": Path(cfg["saida"]),
                            "entrada": Path(cfg["pasta_manual"]),
                            "publicado": Path(cfg["publicar_em"][0]) if cfg.get("publicar_em") else None}.get(d.get("alvo"))
                    if alvo is None:
                        return self._erro("nenhuma pasta do SharePoint salva" if d.get("alvo") == "publicado"
                                          else "alvo desconhecido")
                    if alvo.suffix == "" and d.get("alvo") != "publicado":
                        alvo.mkdir(parents=True, exist_ok=True)
                    if not alvo.exists():
                        return self._erro("ainda não existe: " + str(alvo), 404)
                    abrir_no_sistema(alvo)
                    return self._resp({"ok": True})
                return self._erro("nao encontrado", 404)

            if u.path.startswith("/sap/"):
                if ex is None:
                    return self._erro("extrair_sap.py não carregou: " + ERRO_EXTRATOR, 500)
                d = self._json_body()
                if u.path == "/sap/resumo":
                    return self._resp(sap_resumo(d))
                if u.path == "/sap/extrair":
                    return self._resp(sap_iniciar(d))
                if u.path == "/sap/parar":
                    SAP["parar"] = True
                    return self._resp({"ok": True})
                if u.path == "/sap/testar":
                    if SAP["rodando"]:
                        return self._resp({"linhas": ["Espere a extração terminar."]})
                    try:
                        linhas = ex.testar_sap(sap_config(), d.get("tcode") or "MB51")
                    except SystemExit as e:
                        linhas = [f"ERRO  {e}"]
                    except Exception as e:           # noqa: BLE001
                        linhas = [f"ERRO  {type(e).__name__}: {e}"]
                    return self._resp({"linhas": linhas})
                if u.path == "/sap/pasta":
                    trilha = d.get("trilha") if d.get("trilha") in ("KE", "KR") else "KE"
                    alvo = Path(sap_config().get("pasta_saida", "extracoes")) / trilha
                    alvo.mkdir(parents=True, exist_ok=True)
                    abrir_no_sistema(alvo)
                    return self._resp({"ok": True})
                if u.path == "/sap/movs":
                    try:
                        return self._resp(sap_para_movs(d))
                    except RuntimeError as e:
                        return self._erro(str(e), 409)
                return self._erro("nao encontrado", 404)

            if u.path == "/abrir":
                d = self._json_body()
                pasta = pasta_saida(d.get("saida")).resolve()
                alvo = Path(d["caminho"]).resolve() if d.get("caminho") else pasta
                if alvo != pasta and pasta not in alvo.parents:
                    return self._erro("caminho fora da pasta das planilhas", 403)
                if not alvo.exists():
                    return self._erro("nao encontrado", 404)
                abrir_no_sistema(alvo)
                return self._resp({"ok": True})
        except ValueError as e:                      # escolha inválida na tela
            return self._erro(str(e), 400)
        except Exception as e:                       # nunca derruba o servidor
            return self._erro(f"{type(e).__name__}: {e}", 500)
        self._erro("nao encontrado", 404)


# ----------------------------------------------------------------------------
# TELA
# ----------------------------------------------------------------------------
PAGINA = r'''<!doctype html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>FSC · Movs</title>
<style>
  :root{
    --v900:#073d23; --v800:#0a5230; --v700:#0f6b3b; --v600:#14804a; --v500:#1c9a5b;
    --v200:#bfe0cc; --v100:#e1f1e8; --v50:#f1f8f4;
    --texto:#14301f; --suave:#5b7566; --borda:#cfe3d6; --branco:#fff; --erro:#a33a2b;
  }
  *{box-sizing:border-box}
  html,body{height:100%}
  body{margin:0;font-family:"Segoe UI",system-ui,-apple-system,Roboto,Arial,sans-serif;color:var(--texto);background:var(--v50);display:flex;flex-direction:column}
  button{font:inherit;cursor:pointer}

  /* barra superior: menu | FSC | logo */
  .topo{display:grid;grid-template-columns:1fr auto 1fr;align-items:center;gap:12px;padding:0 18px;height:64px;color:#fff;
        background:linear-gradient(90deg,var(--v900),var(--v700));box-shadow:0 2px 8px rgba(7,61,35,.25);flex:none}
  .topo h1{margin:0;font-size:26px;letter-spacing:.32em;font-weight:700;padding-left:.32em}
  #menu{justify-self:start;background:transparent;border:0;color:#fff;width:42px;height:42px;border-radius:10px;display:grid;place-items:center}
  #menu:hover{background:rgba(255,255,255,.14)}
  .logo{justify-self:end;background:#fff;border-radius:10px;height:54px;padding:0 14px;display:flex;align-items:center}
  .logo img{height:46px;max-width:150px;object-fit:contain;display:block}
  .logo-texto{color:var(--v700);font-weight:800;letter-spacing:.14em;font-size:17px}

  .corpo{display:flex;flex:1;min-height:0}
  /* menu lateral */
  #lateral{width:210px;flex:none;background:#fff;border-right:1px solid var(--borda);padding:18px 12px;display:flex;flex-direction:column;gap:6px;transition:margin .2s}
  #lateral.fechado{margin-left:-210px}
  #lateral button{display:flex;align-items:center;gap:12px;border:0;background:transparent;color:var(--texto);padding:13px 14px;border-radius:12px;text-align:left;font-weight:600;font-size:15px}
  #lateral button svg{flex:none;color:var(--v600)}
  #lateral button:hover{background:var(--v50)}
  #lateral button.ativo{background:var(--v600);color:#fff}
  #lateral button.ativo svg{color:#fff}

  main{flex:1;min-width:0;overflow:auto;padding:30px 36px 40px}
  .pagina{max-width:1000px;margin:0 auto}
  h2{margin:0 0 6px;font-size:24px;color:var(--v800)}
  .sub{margin:0 0 6px;color:var(--suave);line-height:1.5;max-width:720px}
  .centros{margin:0 0 22px;font-size:13.5px;color:var(--suave);display:flex;flex-wrap:wrap;gap:6px;align-items:center}
  .chip{background:var(--v100);color:var(--v800);padding:3px 10px;border-radius:99px;font-weight:700;font-size:12.5px}

  /* quadrado -> seta -> quadrado */
  .fluxo{display:flex;align-items:center;justify-content:center;gap:26px;flex-wrap:wrap;margin:10px 0 22px}
  .quadro{width:310px;height:310px;border-radius:20px;background:#fff;border:2px dashed var(--v500);display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;padding:18px;position:relative;transition:.15s}
  .quadro.saida{border-style:solid;border-color:var(--borda)}
  #drop{cursor:pointer}
  #drop:hover,#drop:focus-visible,#drop.sobre{background:var(--v100);border-color:var(--v700);outline:none}
  #drop.sobre{transform:scale(1.02)}
  .quadro .icone{color:var(--v500);margin-bottom:10px}
  .quadro b{display:block;font-size:17px;color:var(--v800);margin-bottom:6px}
  .quadro small{color:var(--suave);line-height:1.45}
  .seta{color:var(--v500);flex:none}
  .seta.rodando svg{animation:pulsa 1s ease-in-out infinite}
  @keyframes pulsa{0%,100%{transform:translateX(-4px);opacity:.5}50%{transform:translateX(6px);opacity:1}}

  .lista{width:100%;flex:1;overflow:auto;margin:0;padding:0;list-style:none;text-align:left}
  .lista li{display:flex;align-items:center;gap:8px;padding:7px 8px;border-radius:9px;font-size:13.5px}
  .lista li:hover{background:var(--v50)}
  .lista .nome{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  .lista .tam{color:var(--suave);font-size:12px;flex:none}
  .lista .x{border:0;background:transparent;color:var(--suave);width:24px;height:24px;border-radius:6px;flex:none}
  .lista .x:hover{background:var(--v100);color:var(--erro)}
  .rodape-q{display:flex;gap:14px;font-size:13px;margin-top:8px;flex:none}
  .link{background:none;border:0;color:var(--v700);font-weight:700;padding:2px 0}
  .link:hover{text-decoration:underline}

  .arq{width:100%;background:var(--v50);border:1px solid var(--borda);border-radius:14px;padding:12px;text-align:left;margin-bottom:10px}
  .arq .tit{display:flex;gap:10px;align-items:center;font-weight:700;font-size:13.5px;word-break:break-all;color:var(--v800)}
  .arq .tit svg{flex:none;color:var(--v600)}
  .arq .bts{display:flex;gap:8px;margin-top:10px}
  .mini{border:1px solid var(--v600);background:#fff;color:var(--v700);border-radius:9px;padding:6px 11px;font-weight:700;font-size:12.5px}
  .mini:hover{background:var(--v600);color:#fff}
  .mini.cheio{background:var(--v600);color:#fff}
  .saida-lista{width:100%;overflow:auto;max-height:100%}
  .ok-titulo{color:var(--v700);font-weight:800;margin-bottom:10px;display:flex;align-items:center;gap:8px;justify-content:center}
  .aviso{color:#8a6a12;font-size:12.5px;margin-top:2px}
  .falha{color:var(--erro)}
  .spin{width:34px;height:34px;border:4px solid var(--v100);border-top-color:var(--v600);border-radius:50%;animation:gira .8s linear infinite;margin-bottom:12px}
  @keyframes gira{to{transform:rotate(360deg)}}

  .acao{display:flex;justify-content:center;margin-bottom:18px}
  .btn{background:var(--v600);color:#fff;border:0;border-radius:14px;padding:15px 46px;font-size:17px;font-weight:700;box-shadow:0 4px 12px rgba(20,128,74,.3);transition:.15s}
  .btn:hover:not(:disabled){background:var(--v700);transform:translateY(-1px)}
  .btn:disabled{background:#b9cfc2;box-shadow:none;cursor:not-allowed}

  details{max-width:640px;margin:0 auto 12px;background:#fff;border:1px solid var(--borda);border-radius:12px;padding:10px 16px}
  summary{cursor:pointer;font-weight:600;color:var(--v800)}
  details label{display:block;margin-top:12px;font-size:13px;color:var(--suave)}
  details input{width:100%;margin-top:4px;padding:9px 11px;border:1px solid var(--borda);border-radius:9px;font:inherit;color:var(--texto)}
  details input:focus{outline:2px solid var(--v200);border-color:var(--v500)}
  pre{margin:10px 0 2px;max-height:260px;overflow:auto;background:var(--v900);color:#d9f2e4;padding:12px;border-radius:10px;font-size:12px;line-height:1.5;white-space:pre-wrap}

  /* resumo */
  .cartao{background:#fff;border:1px solid var(--borda);border-radius:16px;padding:18px 20px;margin-bottom:18px}
  .cartao h3{margin:0 0 2px;color:var(--v800);display:flex;align-items:center;gap:10px}
  .cartao .meta{color:var(--suave);font-size:12.5px;margin-bottom:10px}
  table{width:100%;border-collapse:collapse;font-size:14px}
  th{background:var(--v600);color:#fff;text-align:left;padding:9px 12px;font-weight:600}
  th:first-child{border-radius:10px 0 0 0} th:last-child{border-radius:0 10px 0 0}
  td{padding:9px 12px;border-bottom:1px solid var(--v100)}
  td.n,th.n{text-align:right;font-variant-numeric:tabular-nums}
  tr:nth-child(even) td{background:var(--v50)}
  .vazio-p{color:var(--suave);text-align:center;padding:40px 0}

  /* extrair SAP */
  .cartao h3.tit-sel{display:flex;align-items:center;gap:10px;margin:0 0 12px;font-size:16px;color:var(--v800)}
  .cartao h3.tit-sel .n{background:var(--v600);color:#fff;width:24px;height:24px;border-radius:50%;display:inline-grid;place-items:center;font-size:12.5px;flex:none}
  .cartao h3.tit-sel .acoes{margin-left:auto;display:flex;gap:14px;font-size:13.5px}
  .ano{display:flex;align-items:center;gap:10px;margin-bottom:12px}
  .ano button{width:32px;height:32px;border-radius:9px;border:1px solid var(--borda);background:#fff;color:var(--v700);font-size:17px;line-height:1}
  .ano button:hover{border-color:var(--v600)}
  .ano strong{font-size:21px;min-width:62px;text-align:center;color:var(--v800);font-variant-numeric:tabular-nums}
  .sel{display:grid;gap:8px}
  .sel.meses{grid-template-columns:repeat(12,1fr)}
  .sel.cents{grid-template-columns:repeat(auto-fill,minmax(150px,1fr))}
  .sel.trans{grid-template-columns:repeat(auto-fill,minmax(220px,1fr))}
  .op{border:1px solid var(--borda);background:#fff;border-radius:10px;padding:9px 6px;color:var(--texto);text-align:center;transition:background .12s,border-color .12s}
  .op:hover{border-color:var(--v600)}
  .op:focus-visible{outline:2px solid var(--v500);outline-offset:1px}
  .op.on{background:var(--v600);border-color:var(--v600);color:#fff}
  .cents .op,.trans .op{text-align:left;display:flex;flex-direction:column;gap:2px;padding:9px 12px}
  .cents .op b{font-size:14px}
  .cents .op span{font-size:12px;opacity:.8}
  .trans .op{padding:12px 14px;gap:5px}
  .trans .op b{font-size:15px}
  .trans .op small{font-size:12.5px;opacity:.88;line-height:1.35}
  .fmt{font-size:11px;font-weight:700;border-radius:5px;padding:1px 7px;align-self:flex-start;background:var(--v100);color:var(--v800)}
  .op.on .fmt{background:rgba(255,255,255,.22);color:#fff}
  .op.off{opacity:.5;cursor:not-allowed}
  .rodape-sap{display:flex;align-items:center;gap:18px;flex-wrap:wrap}
  .rodape-sap .qtd{font-size:14px;color:var(--suave)}
  .rodape-sap .qtd b{font-size:21px;color:var(--v700);font-variant-numeric:tabular-nums}
  .rodape-sap .opts{display:flex;gap:16px;margin-left:auto;font-size:13.5px;color:var(--suave);flex-wrap:wrap}
  .rodape-sap label{display:flex;align-items:center;gap:6px;cursor:pointer}
  .rodape-sap .btn{padding:13px 38px}
  .btn.parar{background:var(--erro);box-shadow:none}
  .btn.parar:hover:not(:disabled){background:#86281c}
  .trilho{height:12px;background:var(--v100);border-radius:6px;overflow:hidden;margin:10px 0}
  .trilho div{height:100%;width:0;background:var(--v600);transition:width .4s}
  .contagem{display:flex;gap:8px;flex-wrap:wrap;margin:8px 0}
  .contagem span{padding:4px 11px;border-radius:99px;font-size:13px;background:var(--v50);border:1px solid var(--borda)}
  .contagem .c-ok{background:var(--v100);color:var(--v800);border-color:var(--v200)}
  .contagem .c-sd{background:#fff6e6;color:#8a5a12;border-color:#f3dcb0}
  .contagem .c-er{background:#fbeae7;color:var(--erro);border-color:#efc6be}
  .erros-sap div{background:#fbeae7;border-left:3px solid var(--erro);padding:7px 11px;margin:5px 0;border-radius:6px;font-size:13px;word-break:break-word}
  .linha-bts{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-top:12px}
  .linha-bts .dica{font-size:12.5px;color:var(--suave)}
  .nota{background:#fff6e6;border:1px solid #f3dcb0;color:#7a4b0c;border-radius:10px;padding:9px 13px;font-size:13px;line-height:1.5}
  .cartao pre.log-sap{max-height:240px}
  /* fechamento do mês */
  .sit{overflow-x:auto}
  .sit table{font-size:13px;min-width:720px}
  .sit th,.sit td{padding:7px 8px;border-bottom:1px solid var(--v100);text-align:center;white-space:nowrap}
  .sit th{color:#fff;font-weight:600;font-size:12px;text-transform:uppercase;letter-spacing:.03em}
  .sit td.u{text-align:left}
  .sit td.u b{display:block;font-size:13.5px}
  .sit td.u span{color:var(--suave);font-size:12px}
  .sit .ok{color:var(--v700)}
  .sit .ok::before{content:"✓ ";font-weight:800}
  .sit .falta{color:var(--erro);font-weight:600}
  .sit input.tw{width:74px;padding:4px 6px;border:1px solid var(--borda);border-radius:7px;font:inherit;text-align:right}
  .sit input.tw.vazio{border-color:#efc6be;background:#fdf5f3}
  .faltam{display:flex;flex-wrap:wrap;gap:6px;margin:4px 0 12px;font-size:12.5px}
  .faltam span{border:1px solid var(--borda);border-radius:99px;padding:3px 10px;background:#fff}
  .faltam span.f{background:#fbeae7;color:var(--erro);border-color:#efc6be}
  .faltam span.k{background:var(--v100);color:var(--v800);border-color:var(--v200)}
  .bi-drop{border:2px dashed var(--v200);border-radius:12px;padding:14px;text-align:center;color:var(--suave);cursor:pointer;font-size:13.5px}
  .bi-drop.sobre,.bi-drop:hover{border-color:var(--v600);background:var(--v50)}
  select.campo{font:inherit;padding:6px 10px;border-radius:9px;border:1px solid var(--borda);background:#fff;color:var(--texto)}

  @media (max-width:760px){
    #lateral{position:fixed;z-index:5;top:64px;bottom:0;box-shadow:4px 0 16px rgba(0,0,0,.12)}
    main{padding:20px 14px 30px}
    .seta svg{transform:rotate(90deg)}
    .seta.rodando svg{animation:none}
    .sel.meses{grid-template-columns:repeat(6,1fr)}
    .rodape-sap .opts{margin-left:0}
  }
</style>
</head>
<body>

<header class="topo">
  <button id="menu" title="Menu" aria-label="Menu">
    <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="M4 7h16M4 12h16M4 17h16"/></svg>
  </button>
  <h1>FSC</h1>
  <div class="logo">__LOGO__</div>
</header>

<div class="corpo">
  <nav id="lateral">
    <button data-pagina="fechamento">
      <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="17" rx="2"/><path d="M3 9h18M8 2v4M16 2v4M8 14l2.5 2.5L16 12"/></svg>Fechamento do mês
    </button>
    <button data-pagina="extrair">
      <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><ellipse cx="12" cy="5" rx="8" ry="3"/><path d="M4 5v6c0 1.7 3.6 3 8 3s8-1.3 8-3V5"/><path d="M12 17v5M9 19l3 3 3-3"/></svg>Extrair SAP
    </button>
    <button data-pagina="atualizar">
      <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12a9 9 0 1 1-3-6.7"/><path d="M21 4v5h-5"/></svg>Atualizar
    </button>
    <button data-pagina="criar">
      <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="4"/><path d="M12 8v8M8 12h8"/></svg>Criar
    </button>
    <button data-pagina="resumo">
      <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/></svg>Resumo
    </button>
    <button data-pagina="relatorio">
      <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 9h18M9 9v11M15 9v11"/></svg>Relatório
    </button>
  </nav>

  <main>
    <!-- ATUALIZAR / CRIAR -->
    <section id="p-trabalho" class="pagina">
      <h2 id="titulo"></h2>
      <p class="sub" id="sub"></p>
      <div class="centros" id="centros"></div>

      <div class="fluxo">
        <div class="quadro" id="drop" tabindex="0" role="button" aria-label="Solte os arquivos aqui ou clique para escolher"></div>
        <div class="seta" id="seta">
          <svg width="64" height="64" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 12h15M13 6l6 6-6 6"/></svg>
        </div>
        <div class="quadro saida" id="saida"></div>
      </div>

      <div class="acao"><button class="btn" id="go" disabled></button></div>

      <details id="opcoes">
        <summary>Opções</summary>
        <label>Pasta das planilhas (onde ficam os arquivos &quot;Movs - centro Atualizado.xlsx&quot;)
          <input id="pastaSaida" placeholder="padrão: pasta &quot;saida&quot; ao lado do sistema" spellcheck="false">
        </label>
        <label id="lblResumo" style="display:flex;align-items:center;gap:8px;cursor:pointer">
          <input type="checkbox" id="chkResumo" checked style="width:auto;margin:0">
          Ao terminar, atualizar também o Resumo e a Consolidação (se já existir um Resumo gerado)
        </label>
        <label id="lblRelatorio" style="display:flex;align-items:center;gap:8px;cursor:pointer">
          <input type="checkbox" id="chkRelatorio" checked style="width:auto;margin:0">
          Ao terminar, gerar também o relatório HTML do ano (uma tabela por unidade)
        </label>
        <label id="lblCentro">Centro dos arquivos (só preencha se o estoque não tiver o código do centro no nome)
          <input id="centro" placeholder="ex.: IT01" spellcheck="false">
        </label>
      </details>
      <details id="det" hidden>
        <summary>Detalhes do processamento</summary>
        <pre id="log"></pre>
      </details>
      <input type="file" id="arquivo" multiple accept=".xlsx,.xlsm,.txt" hidden>
    </section>

    <!-- FECHAMENTO DO MES -->
    <section id="p-fech" class="pagina" hidden>
      <h2>Fechamento do mês</h2>
      <p class="sub">Escolha o mês e clique em <b>Atualizar mês</b>. O robô baixa MB51, ZPP12 e ZS69 de todos os centros (pula o que já foi baixado), o sistema importa tudo no banco e gera o Resumo FSC KE em HTML com as abas Movs, Resumo, Consolidação MP e Conferências.</p>
      <div class="centros" id="fTopo"></div>
      <div class="cartao">
        <h3 class="tit-sel"><span class="n">1</span>Mês</h3>
        <div class="ano"><button id="fAnoMenos" aria-label="Ano anterior">‹</button><strong id="fAno"></strong><button id="fAnoMais" aria-label="Próximo ano">›</button></div>
        <div class="sel meses" id="fMeses"></div>
      </div>
      <div class="cartao">
        <h3 class="tit-sel"><span class="n">2</span><span id="fTitSit">O que já chegou</span>
          <span class="acoes"><button class="link" id="fRecarregar">↻ Recarregar</button></span></h3>
        <div class="faltam" id="fFaltam"></div>
        <div class="sit" id="fSit"><div class="vazio-p">Lendo o banco…</div></div>
        <div class="linha-bts">
          <button class="mini" id="fSalvarTw">Salvar Total Waste</button>
          <span class="dica">O Total Waste (%) vem da Controladoria: digite na coluna TW e salve. Ele entra no próximo Resumo.</span>
        </div>
      </div>
      <div class="cartao">
        <h3 class="tit-sel"><span class="n">3</span>Export do BI (manual)</h3>
        <div class="bi-drop" id="fBiDrop" tabindex="0" role="button">Solte aqui o export do BI do mês (xlsx) ou clique para escolher.<br><small id="fBiPasta"></small></div>
        <input type="file" id="fBiArq" accept=".xlsx,.xls,.txt" multiple hidden>
        <div class="meta" id="fBiMsg" style="margin:8px 0 0"></div>
      </div>
      <div class="cartao">
        <h3 class="tit-sel"><span class="n">4</span>Publicar no SharePoint</h3>
        <div class="meta" style="margin-bottom:8px">No fim de cada atualização, o Resumo (HTML e Excel) é copiado para esta pasta. Use a pasta do SharePoint sincronizada no seu PC (no SharePoint, botão <b>Sincronizar</b>; ela aparece no Explorador de Arquivos). O Excel abre direto no navegador; o HTML o SharePoint baixa.</div>
        <div class="linha-bts" style="margin-top:0">
          <input id="fPublicar" class="campo" style="flex:1;min-width:280px;padding:8px 10px;border:1px solid var(--borda);border-radius:9px;font:inherit" placeholder="ex.: C:\Users\voce\Empresa\FSC - Documentos\Resumo (vazio = não publicar)" spellcheck="false">
          <button class="mini" id="fSalvarPub">Salvar pasta</button>
          <button class="mini" id="fAbrirPub">Abrir pasta</button>
        </div>
        <div class="meta" id="fPubMsg" style="margin:8px 0 0"></div>
      </div>
      <div class="cartao rodape-sap">
        <div class="qtd" id="fQtd"></div>
        <div class="opts">
          <label><input type="checkbox" id="fRefazer"> Baixar de novo o que já existe</label>
          <label><input type="checkbox" id="fSimular"> Só simular o SAP</label>
        </div>
        <button class="mini" id="fRecalcular" title="Não usa o SAP: importa o que já está nas pastas e gera o Resumo">Só recalcular</button>
        <button class="btn" id="fAtualizar">Atualizar mês</button>
      </div>
      <div class="cartao" id="fAndamento" hidden>
        <h3 class="tit-sel">Andamento</h3>
        <div class="meta" id="fEtapa"></div>
        <div id="fResultado"></div>
        <div class="linha-bts">
          <button class="mini cheio" id="fAbrirRel" hidden>Abrir Resumo HTML</button>
          <button class="mini" id="fAbrirXlsx" hidden>Abrir Excel</button>
          <button class="mini" id="fAbrirSaida">Abrir pasta dos relatórios</button>
          <button class="mini" id="fAbrirEntrada">Abrir pasta de entrada</button>
        </div>
        <details style="max-width:none;margin:12px 0 0" open><summary>Registro</summary><pre class="log-sap" id="fLog"></pre></details>
      </div>
      <p class="nota">Antes de atualizar: SAP Logon aberto e logado no PROD, uma sessão só, e não use o SAP enquanto o robô trabalha. Se a sessão cair, o robô para sozinho e o Resumo é gerado com o que já chegou. É só clicar de novo depois: ele continua de onde parou.</p>
    </section>

    <!-- EXTRAIR SAP -->
    <section id="p-sap" class="pagina" hidden>
      <h2>Extrair do SAP</h2>
      <p class="sub">O robô abre o SAP GUI, preenche cada transação como no manual e grava os arquivos. No fim, tudo entra no banco (fsc.db) e o mesmo Resumo FSC KE do ano é regravado, em HTML e Excel (dá para desligar embaixo).</p>
      <div class="centros" id="sapTopo"></div>
      <div id="sapErroCfg"></div>
      <div id="sapTela">
        <div class="cartao">
          <h3 class="tit-sel"><span class="n">1</span>Período
            <span class="acoes"><button class="link" data-sap-todos="mes">Todos</button><button class="link" data-sap-limpar="mes">Limpar</button></span></h3>
          <div class="ano"><button id="sapAnoMenos" aria-label="Ano anterior">‹</button><strong id="sapAno"></strong><button id="sapAnoMais" aria-label="Próximo ano">›</button></div>
          <div class="sel meses" id="sapMeses"></div>
        </div>
        <div class="cartao">
          <h3 class="tit-sel"><span class="n">2</span>Centros
            <span class="acoes"><button class="link" data-sap-todos="centro">Todos</button><button class="link" data-sap-limpar="centro">Limpar</button></span></h3>
          <div class="sel cents" id="sapCentros"></div>
        </div>
        <div class="cartao">
          <h3 class="tit-sel"><span class="n">3</span>Transações</h3>
          <div class="sel trans" id="sapTrans"></div>
        </div>
        <div class="cartao rodape-sap">
          <div class="qtd" id="sapQtd">—</div>
          <div class="opts">
            <label><input type="checkbox" id="sapRefazer"> Baixar de novo o que já existe</label>
            <label><input type="checkbox" id="sapSimular"> Só simular (sem SAP)</label>
            <label title="Importa no banco fsc.db e regrava o mesmo Resumo FSC KE do ano (HTML e Excel)"><input type="checkbox" id="sapEncadear" checked> No fim, consolidar no banco e atualizar o Resumo HTML</label>
          </div>
          <button class="btn" id="sapExtrair" disabled>Extrair</button>
        </div>
        <div class="cartao" id="sapAndamento" hidden>
          <h3 class="tit-sel">Andamento</h3>
          <div class="meta" id="sapAtual"></div>
          <div class="trilho"><div id="sapTrilho"></div></div>
          <div class="contagem" id="sapContagem"></div>
          <div class="erros-sap" id="sapErros"></div>
          <div id="sapEtapa2"></div>
          <div class="linha-bts">
            <button class="mini" id="sapMovs" hidden>Atualizar também as planilhas Movs antigas</button>
            <button class="mini" id="sapPasta">Abrir pasta</button>
            <span class="dica" id="sapMovsDica"></span>
          </div>
          <details style="max-width:none;margin:12px 0 0"><summary>Ver registro completo</summary><pre class="log-sap" id="sapLog"></pre></details>
        </div>
        <div class="cartao">
          <h3 class="tit-sel">Testar o SAP
            <span class="acoes"><select class="campo" id="sapTcTeste" aria-label="Transação para testar"></select>
            <button class="mini" id="sapTestar">Testar conexão</button></span></h3>
          <div class="meta">Confere se o robô enxerga o SAP aberto e consegue abrir a transação, sem extrair nada.</div>
          <pre id="sapSaidaTeste" hidden></pre>
        </div>
        <p class="nota">Antes de extrair: SAP Logon aberto e logado no PROD, uma sessão só, e não use o SAP enquanto o robô trabalha. A primeira vez, veja o LEIA-ME (scripting ligado e regra "Permitir" da pasta).</p>
      </div>
    </section>

    <!-- RELATORIO HTML -->
    <section id="p-relatorio" class="pagina" hidden>
      <h2>Relatório por unidade</h2>
      <p class="sub">Gera um arquivo .html com uma tabela por unidade: conciliação mensal (estoque inicial + movimentos × estoque final), Klabin × Terceiros, certificação do lote e todas as linhas da MB51, com busca e exportação em CSV. Abre em qualquer navegador, sem internet.</p>
      <div class="cartao">
        <h3 class="tit-sel"><span class="n">1</span>Ano</h3>
        <select class="campo" id="relAno" aria-label="Ano do relatório"></select>
      </div>
      <div class="cartao">
        <h3 class="tit-sel"><span class="n">2</span>Unidades
          <span class="acoes"><button class="link" id="relTodos">Todos</button><button class="link" id="relLimpar">Limpar</button></span></h3>
        <div class="sel cents" id="relCentros"></div>
      </div>
      <div class="cartao rodape-sap">
        <div class="qtd" id="relQtd"></div>
        <button class="btn" id="relGerar" disabled>Gerar relatório</button>
      </div>
      <div class="cartao" id="relRes" hidden></div>
    </section>

    <!-- RESUMO -->
    <section id="p-resumo" class="pagina" hidden>
      <h2 style="font-size:19px">Planilhas Movs disponíveis</h2>
      <p class="sub">O que já existe em cada planilha, por centro e por mês. É daqui que o resumo é gerado.</p>
      <div class="centros"><button class="link" id="recarregar">↻ Recarregar</button></div>
      <div id="resumoConteudo"></div>
    </section>
  </main>
</div>

<script>
const TOKEN = "__TOKEN__";
const AUTH = {"X-Token": TOKEN};
const $ = s => document.querySelector(s);

const TEXTOS = {
  atualizar: {
    titulo: "Atualizar planilha",
    sub: "Solte os arquivos novos do mês: o estoque (.txt) e as movimentações (.xlsx ou .txt). Eles são somados à planilha que já existe. Um mês que chegar de novo substitui o antigo.",
    botao: "Atualizar planilha",
    vazio: "A planilha atualizada aparece aqui"
  },
  resumo: {
    titulo: "Gerar resumo",
    sub: "Gera a planilha Resumo KE e atualiza a Consolidação MP com as movimentações e o estoque de todas as planilhas Movs. Na primeira vez, solte a planilha de Resumo KE (modelo). Depois, ele continua do último resumo gerado. Para o faturamento, solte também o export do BI Analyzer (xlsx) e o txt da ZS69 (Refile/PSA/Aparas).",
    botao: "Gerar resumo",
    vazio: "O resumo preenchido aparece aqui",
    drop: "Solte a planilha de Resumo KE, o BI Analyzer (xlsx) e a ZS69 (txt)"
  },
  criar: {
    titulo: "Criar planilha do zero",
    sub: "Monta a planilha só com o que você soltar, podendo ser vários meses de uma vez. Se o centro já tiver planilha, a antiga vai para a pasta backup.",
    botao: "Criar planilha",
    vazio: "A planilha nova aparece aqui"
  }
};
const estado = {
  atualizar: {files: [], res: null, log: [], msg: "", busy: false},
  criar:     {files: [], res: null, log: [], msg: "", busy: false},
  resumo:    {files: [], res: null, log: [], msg: "", busy: false}
};
let pagina = "atualizar";

const ICONE_UPLOAD = '<svg class="icone" width="58" height="58" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 15v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3"/></svg>';
const ICONE_XLS = '<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5M9 13l4 5M13 13l-4 5"/></svg>';

const esc = s => String(s).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const tam = n => n > 1048576 ? (n/1048576).toFixed(1)+" MB" : Math.max(1, Math.round(n/1024))+" KB";
const nomeArq = c => c.split(/[\\/]/).pop();

async function api(url, opts = {}) {
  const r = await fetch(url, {...opts, headers: {...AUTH, ...(opts.headers || {})}});
  let corpo = {};
  try { corpo = await r.json(); } catch (e) {}
  if (!r.ok) throw new Error(corpo.erro || ("erro " + r.status));
  return corpo;
}
const salvarOpcoes = () => localStorage.setItem("movsOpcoes", JSON.stringify({saida: $("#pastaSaida").value, centro: $("#centro").value}));

/* ---------- tela de trabalho ---------- */
function desenhar() {
  const t = TEXTOS[pagina], st = estado[pagina];
  $("#titulo").textContent = t.titulo;
  $("#sub").textContent = t.sub;

  // quadrado de entrada
  const drop = $("#drop");
  if (!st.files.length) {
    drop.innerHTML = ICONE_UPLOAD + (pagina === "resumo"
      ? '<b>Solte os arquivos aqui</b><small>' + esc(t.drop) + '<br>(opcional: sem arquivos, continua do último resumo)<br>ou clique para escolher</small>'
      : '<b>Solte os arquivos aqui</b><small>estoque (.txt) e movimentação (.xlsx / .txt)<br>ou clique para escolher</small>');
  } else {
    drop.innerHTML = '<ul class="lista">' + st.files.map((f, i) =>
      `<li><span class="nome" title="${esc(f.name)}">${esc(f.name)}</span><span class="tam">${tam(f.size)}</span>` +
      `<button class="x" data-i="${i}" title="Remover" ${st.busy ? "disabled" : ""}>✕</button></li>`).join("") +
      '</ul><div class="rodape-q"><button class="link" data-acao="mais">+ Adicionar</button><button class="link" data-acao="limpar">Limpar</button></div>';
  }

  // quadrado de saída
  const s = $("#saida");
  if (st.busy) {
    s.innerHTML = '<div class="spin"></div><b>' + esc(st.msg || "Processando…") + '</b><small>Isso pode levar alguns segundos.</small>';
  } else if (st.res && st.res.ok) {
    const aviso = st.res.avisos ? `<div class="aviso">⚠ ${st.res.avisos} aviso(s). Veja os detalhes abaixo.</div>` : "";
    s.innerHTML = '<div class="saida-lista"><div class="ok-titulo">✓ Pronto!</div>' + st.res.arquivos.map((c, i) =>
      `<div class="arq"><div class="tit">${ICONE_XLS}<span>${esc(nomeArq(c))}</span></div>` +
      `<div class="bts"><button class="mini cheio" data-abrir="${i}">Abrir planilha</button><button class="mini" data-pasta="1">Abrir pasta</button></div></div>`).join("") + aviso + '</div>';
  } else if (st.res) {
    s.innerHTML = '<b class="falha">Não foi possível concluir</b><small>' + esc(st.res.erro || "Veja os detalhes do processamento abaixo.") + '</small>';
  } else {
    s.innerHTML = ICONE_XLS.replace('width="22" height="22"', 'width="58" height="58" class="icone"') + '<small>' + esc(t.vazio) + '</small>';
  }

  $("#seta").classList.toggle("rodando", st.busy);
  const go = $("#go");
  go.textContent = t.botao;
  go.disabled = st.busy || (!st.files.length && pagina !== "resumo");
  $("#lblCentro").style.display = pagina === "resumo" ? "none" : "block";
  $("#lblResumo").style.display = pagina === "resumo" ? "none" : "flex";
  $("#lblRelatorio").style.display = pagina === "resumo" ? "none" : "flex";
  $("#det").hidden = !st.log.length;
  $("#log").textContent = st.log.join("\n").replace(/^\n+/, "");
}

function adicionar(lista) {
  const st = estado[pagina];
  if (st.busy) return;
  const recusados = [];
  for (const f of lista) {
    const ok = /\.(xlsx|xlsm|txt)$/i;
    if (!ok.test(f.name)) { recusados.push(f.name); continue; }
    if (!st.files.some(x => x.name === f.name && x.size === f.size)) st.files.push(f);
  }
  st.res = null;
  if (recusados.length) alert("Estes arquivos não têm um formato aceito nesta página e foram ignorados:\n\n" + recusados.join("\n"));
  desenhar();
}

async function executar() {
  const modo = pagina, st = estado[modo];
  if (st.busy || (!st.files.length && modo !== "resumo")) return;
  st.busy = true; st.res = null; st.log = []; st.msg = "Enviando arquivos…";
  desenhar();
  const run = (window.crypto && crypto.randomUUID) ? crypto.randomUUID() : (Date.now() + "-" + Math.random().toString(16).slice(2));
  try {
    for (let i = 0; i < st.files.length; i++) {
      st.msg = `Enviando ${i + 1} de ${st.files.length}…`; if (modo === pagina) desenhar();
      await api(`/upload?run=${run}&name=${encodeURIComponent(st.files[i].name)}`, {method: "POST", body: st.files[i]});
    }
    st.msg = "Processando…"; if (modo === pagina) desenhar();
    await api("/start", {method: "POST", headers: {"Content-Type": "application/json"},
      body: JSON.stringify({run, modo, saida: $("#pastaSaida").value, centro: $("#centro").value, resumo_depois: $("#chkResumo").checked, relatorio_depois: $("#chkRelatorio").checked})});
    await acompanharRun(modo, run);
  } catch (e) {
    st.res = {ok: false, erro: e.message || String(e)};
  }
  st.busy = false;
  if (st.res && st.res.ok) st.files = [];
  if (modo === pagina) { desenhar(); carregarInfo(); }
}

async function acompanharRun(modo, run) {
  const st = estado[modo];
  for (;;) {
    await new Promise(r => setTimeout(r, 700));
    const s = await api("/status?run=" + run);
    st.log = s.log; if (modo === pagina) desenhar();
    if (s.done) { st.res = s; break; }
  }
}

async function carregarInfo() {
  try {
    const i = await api("/info?saida=" + encodeURIComponent($("#pastaSaida").value));
    $("#pastaSaida").placeholder = i.saida;
    $("#centros").innerHTML = i.centros.length
      ? 'Planilhas encontradas: ' + i.centros.map(c => `<span class="chip">${esc(c)}</span>`).join("")
      : 'Nenhuma planilha encontrada na pasta de saída ainda.';
  } catch (e) {}
}

/* ---------- resumo ---------- */
async function carregarResumo() {
  const box = $("#resumoConteudo");
  box.innerHTML = '<div class="vazio-p">Lendo as planilhas…</div>';
  try {
    const r = await api("/resumo?saida=" + encodeURIComponent($("#pastaSaida").value));
    if (!r.centros.length) { box.innerHTML = '<div class="vazio-p">Nenhuma planilha encontrada em<br><b>' + esc(r.saida) + '</b></div>'; return; }
    box.innerHTML = r.centros.map(c => {
      const corpo = c.erro ? `<div class="falha">${esc(c.erro)}</div>` :
        '<table><thead><tr><th>Mês</th><th class="n">Movimentações</th><th class="n">Linhas de estoque</th><th class="n">Estoque total (t)</th></tr></thead><tbody>' +
        c.linhas.map(l => `<tr><td>${esc(l.mes)}/${l.ano ?? "—"}</td><td class="n">${l.mov.toLocaleString("pt-BR")}</td><td class="n">${l.est.toLocaleString("pt-BR")}</td><td class="n">${l.est ? l.peso.toLocaleString("pt-BR", {minimumFractionDigits: 3, maximumFractionDigits: 3}) : "—"}</td></tr>`).join("") +
        '</tbody></table>';
      return `<div class="cartao"><h3><span class="chip">${esc(c.centro)}</span></h3><div class="meta">${esc(c.arquivo)} · atualizada em ${esc(c.modificado)}</div>${corpo}</div>`;
    }).join("");
  } catch (e) { box.innerHTML = '<div class="vazio-p falha">' + esc(e.message) + '</div>'; }
}

/* ---------- extrair SAP ---------- */
const MESES_C = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"];
const SAPX = {cfg: null, trilha: null, ano: null, meses: new Set(), centros: new Set(), trans: new Set(),
              timer: null, rodando: false, tResumo: null};
const post = (url, corpo) => api(url, {method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify(corpo || {})});

async function sapCarregar() {
  if (!SAPX.cfg) {
    try { SAPX.cfg = await api("/sap/config"); }
    catch (e) {
      $("#sapTela").hidden = true;
      $("#sapErroCfg").innerHTML = '<div class="cartao falha">Não consegui carregar as macros do SAP: ' + esc(e.message) +
        '<br><small>Confira se o extrair_sap.py e o config_extracao.json estão nesta pasta.</small></div>';
      return;
    }
    const ts = Object.keys(SAPX.cfg.trilhas);
    SAPX.trilha = ts[0]; SAPX.ano = SAPX.cfg.ano_padrao;
    sapPadrao();
  }
  sapDesenhar();
  sapAcompanhar();
}

function sapPadrao() {
  const T = SAPX.cfg.trilhas[SAPX.trilha];
  SAPX.meses = new Set([SAPX.cfg.mes_padrao]);
  SAPX.centros = new Set(T.centros.map(c => c.cod));
  SAPX.trans = new Set(T.transacoes.filter(t => !t.pendente).map(t => t.nome));
  const sel = $("#sapTcTeste"); sel.innerHTML = "";
  T.transacoes.forEach(t => { const o = document.createElement("option"); o.textContent = t.nome; sel.appendChild(o); });
}

function sapDesenhar() {
  const C = SAPX.cfg, T = C.trilhas[SAPX.trilha], ts = Object.keys(C.trilhas);
  $("#sapTopo").innerHTML = (ts.length > 1 ? 'Trilha: ' + ts.map(t =>
      `<button class="mini${t === SAPX.trilha ? " cheio" : ""}" data-sap-trilha="${esc(t)}">${esc(t)}</button>`).join("") + ' · ' : '') +
    'Os arquivos vão para <b>' + esc(T.pasta) + '</b> (uma pasta por centro e transação)';
  $("#sapAno").textContent = SAPX.ano;
  $("#sapMeses").innerHTML = MESES_C.map((m, i) =>
    `<button class="op${SAPX.meses.has(i + 1) ? " on" : ""}" data-sap-mes="${i + 1}" aria-pressed="${SAPX.meses.has(i + 1)}">${m}</button>`).join("");
  $("#sapCentros").innerHTML = T.centros.map(c =>
    `<button class="op${SAPX.centros.has(c.cod) ? " on" : ""}" data-sap-centro="${esc(c.cod)}" aria-pressed="${SAPX.centros.has(c.cod)}"><b>${esc(c.cod)}</b><span>${esc(c.nome)}</span></button>`).join("");
  $("#sapTrans").innerHTML = T.transacoes.map(t =>
    `<button class="op${t.pendente ? " off" : SAPX.trans.has(t.nome) ? " on" : ""}" data-sap-trans="${esc(t.nome)}" ${t.pendente ? "disabled" : ""} aria-pressed="${SAPX.trans.has(t.nome)}">` +
    `<b>${esc(t.nome)}</b><span class="fmt">${esc(t.formato)}</span><small>${t.pendente ? "Falta configurar (veja o LEIA-ME)" : esc(t.descricao)}</small></button>`).join("");
  clearTimeout(SAPX.tResumo); SAPX.tResumo = setTimeout(sapResumo, 150);
}

const sapEscolha = () => ({trilha: SAPX.trilha, ano: SAPX.ano, meses: [...SAPX.meses].sort((a, b) => a - b),
  centros: [...SAPX.centros], transacoes: [...SAPX.trans],
  refazer: $("#sapRefazer").checked, simular: $("#sapSimular").checked,
  encadear: $("#sapEncadear").checked, saida: $("#pastaSaida").value,
  resumo_depois: $("#chkResumo").checked, relatorio_depois: $("#chkRelatorio").checked});

async function sapResumo() {
  const q = $("#sapQtd"), bt = $("#sapExtrair");
  if (SAPX.rodando) return;
  if (!SAPX.meses.size || !SAPX.centros.size || !SAPX.trans.size) {
    const f = [!SAPX.meses.size && "um mês", !SAPX.centros.size && "um centro", !SAPX.trans.size && "uma transação"].filter(Boolean);
    q.textContent = "Marque pelo menos " + f.join(", "); bt.disabled = true; return;
  }
  try {
    const r = await post("/sap/resumo", sapEscolha());
    const ms = [...SAPX.meses].sort((a, b) => a - b).map(m => MESES_C[m - 1]).join(", ");
    q.innerHTML = `<b>${r.arquivos}</b> arquivo(s) · ${SAPX.centros.size} centro(s) · ${esc(ms)}/${SAPX.ano}`;
    bt.disabled = false;
  } catch (e) { q.textContent = e.message; bt.disabled = true; }
}

async function sapExtrair() {
  if (SAPX.rodando) { await post("/sap/parar"); $("#sapExtrair").disabled = true; $("#sapExtrair").textContent = "Parando…"; return; }
  const e = sapEscolha();
  const ms = e.meses.map(m => MESES_C[m - 1]).join(", ");
  const cs = e.centros.length === SAPX.cfg.trilhas[SAPX.trilha].centros.length ? "todos" : e.centros.join(", ");
  if (!e.simular && !confirm(`Extrair ${e.transacoes.join(", ")}\nMeses: ${ms}/${e.ano}\nCentros: ${cs}\n\nO SAP vai ser usado pelo robô até terminar. Confirma?`)) return;
  try {
    const r = await post("/sap/extrair", e);
    if (!r.ok) { alert(r.erro || "Não consegui iniciar."); return; }
  } catch (err) { alert(err.message); return; }
  $("#sapAndamento").hidden = false;
  $("#sapAndamento").scrollIntoView({behavior: "smooth", block: "nearest"});
  sapAcompanhar();
}

function sapAcompanhar() {
  clearInterval(SAPX.timer);
  const passo = async () => {
    let s;
    try { s = await api("/sap/status"); } catch (e) { return; }
    SAPX.rodando = s.rodando;
    if (s.rodando) SAPX.etapa2Fim = false;
    if (!s.rodando && !s.total && !s.log.length) { clearInterval(SAPX.timer); return; }
    $("#sapAndamento").hidden = false;
    const bt = $("#sapExtrair");
    bt.textContent = s.rodando ? (s.parar ? "Parando…" : "Parar") : "Extrair";
    bt.className = "btn" + (s.rodando ? " parar" : "");
    bt.disabled = s.rodando && s.parar;
    const pct = s.total ? Math.round(100 * s.feito / s.total) : 0;
    $("#sapTrilho").style.width = (s.rodando ? pct : (s.total ? 100 : 0)) + "%";
    const sim = s.simulacao ? " (simulação)" : "";
    $("#sapAtual").textContent = s.rodando ? `${s.feito} de ${s.total || "?"} · ${s.atual}${sim}`
                                           : `${s.atual} às ${s.fim || ""} · ${s.feito} de ${s.total} processados${sim}`;
    const c = s.cont || {};
    $("#sapContagem").innerHTML = `<span class="c-ok">✓ ${c["OK"] || 0} salvos</span><span class="c-sd">${c["SEM DADOS"] || 0} sem dados</span>` +
      `<span>${c["JÁ EXISTIA"] || 0} já existiam</span><span class="c-er">${c["ERRO"] || 0} erros</span>`;
    $("#sapErros").innerHTML = (s.erros || []).slice(-8).map(e => `<div><b>${esc(e.item)}</b> — ${esc(e.msg)}</div>`).join("");
    const lg = $("#sapLog"); lg.textContent = (s.log || []).join("\n"); lg.scrollTop = lg.scrollHeight;
    let etapa2Rodando = false;
    const K = s.consolidacao;
    if (K) {
      etapa2Rodando = K.rodando;
      $("#sapEtapa2").innerHTML = K.rodando
        ? '<div class="linha-bts"><div class="spin" style="width:22px;height:22px;border-width:3px;margin:0"></div><b>Consolidando no banco e atualizando o Resumo HTML…</b></div>'
        : K.erro ? `<div class="falha" style="margin-top:10px"><b>O Resumo não foi atualizado:</b> ${esc(K.erro)}</div>`
        : `<div class="ok-titulo" style="justify-content:flex-start;margin:12px 0 6px">✓ Banco e Resumo atualizados</div>` +
          `<div class="meta">${esc(nomeArq(K.relatorio))} (o mesmo arquivo, regravado) · ${esc(K.conferencias)}${K.publicado ? " · copiado para o SharePoint" : ""}</div>` +
          `<div class="linha-bts" style="margin-top:6px"><button class="mini cheio" data-f-abrir="relatorio">Abrir Resumo HTML</button><button class="mini" data-f-abrir="excel">Abrir Excel</button></div>`;
    } else if (s.run_movs) {
      try {
        const r = await api("/status?run=" + s.run_movs);
        etapa2Rodando = !r.done;
        $("#sapEtapa2").innerHTML = !r.done
          ? '<div class="linha-bts"><div class="spin" style="width:22px;height:22px;border-width:3px;margin:0"></div><b>Atualizando planilhas Movs, Resumo e relatório…</b></div>'
          : (r.ok ? '<div class="ok-titulo" style="justify-content:flex-start;margin:12px 0 6px">✓ Planilhas e relatório prontos</div>' : '<div class="falha" style="margin-top:10px"><b>As planilhas não foram atualizadas.</b> Veja os detalhes.</div>') +
            r.arquivos.map((c, i) => `<div class="arq"><div class="tit">${esc(nomeArq(c))}</div><div class="bts"><button class="mini cheio" data-sap-abrir="${esc(c)}">Abrir</button></div></div>`).join("") +
            (r.avisos ? `<div class="aviso">⚠ ${r.avisos} aviso(s)</div>` : "") +
            `<details style="max-width:none;margin:8px 0 0"><summary>Detalhes das planilhas</summary><pre>${esc(r.log.join("\n"))}</pre></details>`;
        if (r.done && !SAPX.etapa2Fim) { SAPX.etapa2Fim = true; carregarInfo(); }
      } catch (e) {}
    } else { $("#sapEtapa2").innerHTML = ""; SAPX.etapa2Fim = false; }
    $("#sapMovs").hidden = s.rodando || !s.para_movs || !!s.run_movs || !!K;
    $("#sapMovsDica").textContent = (!s.rodando && s.para_movs && !s.run_movs && !K) ? `${s.para_movs} arquivo(s) de MB51/ZPP12 prontos para as planilhas antigas (Movs)` : "";
    if (!s.rodando && !etapa2Rodando) { clearInterval(SAPX.timer); sapResumo(); }
  };
  passo(); SAPX.timer = setInterval(passo, 900);
}

async function sapParaMovs() {
  const st = estado.atualizar;
  if (st.busy) { alert("Já existe um processamento em andamento."); return; }
  let r;
  try { r = await post("/sap/movs", {saida: $("#pastaSaida").value, resumo_depois: $("#chkResumo").checked, relatorio_depois: $("#chkRelatorio").checked}); }
  catch (e) { alert("Não consegui mandar para as planilhas: " + e.message); return; }
  st.files = []; st.busy = true; st.res = null; st.log = []; st.msg = `Processando ${r.arquivos} arquivo(s) extraído(s)…`;
  irPara("atualizar");
  try { await acompanharRun("atualizar", r.run); } catch (e) { st.res = {ok: false, erro: e.message || String(e)}; }
  st.busy = false;
  if (pagina === "atualizar") { desenhar(); carregarInfo(); }
}

$("#p-sap").addEventListener("click", e => {
  const b = e.target.closest("button");
  if (!b || !SAPX.cfg) return;
  const d = b.dataset, T = SAPX.cfg.trilhas[SAPX.trilha];
  const alterna = (set, v) => set.has(v) ? set.delete(v) : set.add(v);
  if (d.sapMes) alterna(SAPX.meses, +d.sapMes);
  else if (d.sapCentro) alterna(SAPX.centros, d.sapCentro);
  else if (d.sapTrans) alterna(SAPX.trans, d.sapTrans);
  else if (d.sapTrilha) { SAPX.trilha = d.sapTrilha; sapPadrao(); }
  else if (d.sapTodos === "mes") for (let i = 1; i <= 12; i++) SAPX.meses.add(i);
  else if (d.sapTodos === "centro") T.centros.forEach(c => SAPX.centros.add(c.cod));
  else if (d.sapLimpar) (d.sapLimpar === "mes" ? SAPX.meses : SAPX.centros).clear();
  else if (b.id === "sapAnoMenos") { if (SAPX.ano > SAPX.cfg.anos[0]) SAPX.ano--; }
  else if (b.id === "sapAnoMais") { if (SAPX.ano < SAPX.cfg.anos[SAPX.cfg.anos.length - 1]) SAPX.ano++; }
  else return;
  sapDesenhar();
});
$("#sapExtrair").onclick = sapExtrair;
$("#sapEtapa2").addEventListener("click", async e => {
  const f = e.target.closest("[data-f-abrir]");
  if (f) { try { await post("/fech/abrir", {alvo: f.dataset.fAbrir, ano: SAPX.ano}); } catch (err) { alert("Não consegui abrir: " + err.message); } return; }
  const b = e.target.closest("[data-sap-abrir]"); if (!b) return;
  try { await post("/abrir", {saida: $("#pastaSaida").value, caminho: b.dataset.sapAbrir}); }
  catch (err) { alert("Não consegui abrir: " + err.message); }
});
$("#sapMovs").onclick = sapParaMovs;
$("#sapPasta").onclick = () => post("/sap/pasta", {trilha: SAPX.trilha}).catch(e => alert("Não consegui abrir: " + e.message));
$("#sapTestar").onclick = async () => {
  const out = $("#sapSaidaTeste"); out.hidden = false; out.textContent = "Testando…";
  try { const r = await post("/sap/testar", {tcode: $("#sapTcTeste").value}); out.textContent = (r.linhas || ["?"]).join("\n"); }
  catch (e) { out.textContent = "ERRO  " + e.message; }
};
["sapRefazer", "sapSimular"].forEach(id => $("#" + id).onchange = sapResumo);

/* ---------- relatório HTML ---------- */
const REL = {todos: [], centros: new Set(), init: false, busy: false, res: null, log: []};

async function relCarregar() {
  const sel = $("#relAno");
  if (!sel.options.length) {
    const hoje = new Date(), padrao = hoje.getMonth() ? hoje.getFullYear() : hoje.getFullYear() - 1;
    sel.innerHTML = [padrao - 2, padrao - 1, padrao, padrao + 1].map(a => `<option ${a === padrao ? "selected" : ""}>${a}</option>`).join("") +
      '<option value="">Todos os anos</option>';
  }
  try {
    const i = await api("/info?saida=" + encodeURIComponent($("#pastaSaida").value));
    REL.todos = i.centros;
    if (!REL.init) { REL.centros = new Set(i.centros); REL.init = true; }
    REL.centros = new Set([...REL.centros].filter(c => i.centros.includes(c)));
  } catch (e) { REL.todos = []; }
  relDesenhar();
}

function relDesenhar() {
  $("#relCentros").innerHTML = REL.todos.length ? REL.todos.map(c =>
    `<button class="op${REL.centros.has(c) ? " on" : ""}" data-rel="${esc(c)}" aria-pressed="${REL.centros.has(c)}"><b>${esc(c)}</b></button>`).join("")
    : '<div class="vazio-p" style="grid-column:1/-1;padding:16px 0">Nenhuma planilha Movs na pasta de saída ainda. Use Atualizar ou Criar primeiro.</div>';
  const n = REL.centros.size;
  $("#relQtd").innerHTML = n ? `<b>${n}</b> unidade(s) · ${esc($("#relAno").value || "todos os anos")}` : "Marque pelo menos uma unidade";
  $("#relGerar").disabled = REL.busy || !n;
  $("#relGerar").textContent = REL.busy ? "Gerando…" : "Gerar relatório";
  const box = $("#relRes");
  box.hidden = !(REL.busy || REL.res);
  const log = REL.log.length ? `<details style="max-width:none;margin:12px 0 0"><summary>Detalhes</summary><pre>${esc(REL.log.join("\n"))}</pre></details>` : "";
  if (REL.busy) box.innerHTML = '<div style="display:flex;align-items:center;gap:12px"><div class="spin" style="margin:0"></div><b>Lendo as planilhas e montando o relatório…</b></div>' + log;
  else if (REL.res && REL.res.ok) box.innerHTML = REL.res.arquivos.map((c, i) =>
      `<div class="arq"><div class="tit">${esc(nomeArq(c))}</div><div class="bts"><button class="mini cheio" data-rel-abrir="${i}">Abrir relatório</button><button class="mini" data-rel-pasta="1">Abrir pasta</button></div></div>`).join("") + log;
  else if (REL.res) box.innerHTML = `<b class="falha">Não foi possível gerar</b><div class="meta">${esc(REL.res.erro || "Veja os detalhes.")}</div>` + log;
}

async function relGerar() {
  if (REL.busy || !REL.centros.size) return;
  REL.busy = true; REL.res = null; REL.log = []; relDesenhar();
  const run = (window.crypto && crypto.randomUUID) ? crypto.randomUUID() : (Date.now() + "-" + Math.random().toString(16).slice(2));
  try {
    await post("/start", {run, modo: "relatorio", saida: $("#pastaSaida").value, ano: $("#relAno").value, centros: [...REL.centros]});
    for (;;) {
      await new Promise(r => setTimeout(r, 800));
      const s = await api("/status?run=" + run);
      REL.log = s.log; if (pagina === "relatorio") relDesenhar();
      if (s.done) { REL.res = s; break; }
    }
  } catch (e) { REL.res = {ok: false, erro: e.message || String(e)}; }
  REL.busy = false; relDesenhar();
}

$("#p-relatorio").addEventListener("click", async e => {
  const b = e.target.closest("button"); if (!b) return;
  if (b.dataset.rel) { REL.centros.has(b.dataset.rel) ? REL.centros.delete(b.dataset.rel) : REL.centros.add(b.dataset.rel); relDesenhar(); }
  else if (b.id === "relTodos") { REL.centros = new Set(REL.todos); relDesenhar(); }
  else if (b.id === "relLimpar") { REL.centros.clear(); relDesenhar(); }
  else if (b.id === "relGerar") relGerar();
  else if (b.dataset.relAbrir || b.dataset.relPasta) {
    try { await post("/abrir", {saida: $("#pastaSaida").value, caminho: b.dataset.relAbrir ? REL.res.arquivos[+b.dataset.relAbrir] : REL.res.arquivos[0].replace(/[\\/][^\\/]+$/, "")}); }
    catch (err) { alert("Não consegui abrir: " + err.message); }
  }
});
$("#relAno").onchange = relDesenhar;

/* ---------- fechamento do mês ---------- */
const FX = {info: null, ano: null, mes: null, timer: null, rodando: false, tw: {}};
const NOMES_FONTE = {"MB51": "MB51", "ZPP12 ini": "ZPP12 inicial", "ZPP12 fim": "ZPP12 final", "ZS69": "ZS69", "BI": "BI", "TW": "TW (%)"};

async function fCarregar() {
  try {
    const q = FX.ano ? `?ano=${FX.ano}&mes=${FX.mes}` : "";
    FX.info = await api("/fech/info" + q);
  } catch (e) {
    $("#fSit").innerHTML = '<div class="vazio-p falha">Não consegui ler o banco: ' + esc(e.message) + '</div>';
    return;
  }
  const I = FX.info;
  if (!FX.ano) { FX.ano = I.ano; FX.mes = I.mes; }
  $("#fTopo").innerHTML = 'Banco <b>' + esc(I.banco) + '</b> · Resumo em <b>' + esc(I.saida) + '</b>' +
    (I.relatorio ? ` · último gerado em ${esc(I.relatorio_quando)}` : "") +
    (I.sap_ok ? "" : ' · <span class="falha">robô do SAP indisponível: ' + esc(I.sap_erro) + '</span>');
  $("#fBiPasta").textContent = "Vai para " + I.pasta_manual;
  if (document.activeElement !== $("#fPublicar")) $("#fPublicar").value = (I.publicar_em || []).join("; ");
  $("#fPubMsg").textContent = (I.publicar_em || []).length ? "Publicando em: " + I.publicar_em.join(" · ") : "Sem pasta: o Resumo fica só em " + I.saida + ".";
  fDesenhar();
  fAcompanhar();
}

function fDesenhar() {
  const I = FX.info, S = I.situacao, mesTxt = MESES_C[FX.mes - 1] + "/" + FX.ano;
  $("#fAno").textContent = FX.ano;
  $("#fMeses").innerHTML = MESES_C.map((m, i) =>
    `<button class="op${FX.mes === i + 1 ? " on" : ""}" data-f-mes="${i + 1}" aria-pressed="${FX.mes === i + 1}">${m}</button>`).join("");
  $("#fTitSit").textContent = "O que já chegou de " + mesTxt;
  const nf = Object.values(S.faltam).reduce((a, b) => a + b, 0);
  $("#fFaltam").innerHTML = nf
    ? S.fontes.filter(f => S.faltam[f]).map(f => `<span class="f">${esc(NOMES_FONTE[f])}: falta em ${S.faltam[f]} unidade(s)</span>`).join("")
    : '<span class="k">✓ Tudo chegou para ' + esc(mesTxt) + '</span>';
  $("#fSit").innerHTML = '<table><thead><tr><th style="text-align:left">Unidade</th>' +
    S.fontes.map(f => `<th>${esc(NOMES_FONTE[f])}</th>`).join("") + '</tr></thead><tbody>' +
    S.unidades.map(u => '<tr><td class="u"><b>' + esc(u.codigo) + '</b><span>' + esc(u.nome) + '</span></td>' +
      S.fontes.map(f => {
        const c = u.fontes[f];
        if (f === "TW") {
          const v = FX.tw[u.codigo] ?? (c.valor ?? "");
          return `<td><input class="tw${v === "" ? " vazio" : ""}" data-tw="${esc(u.codigo)}" inputmode="decimal" value="${esc(String(v).replace(".", ","))}" aria-label="Total Waste ${esc(u.codigo)}"></td>`;
        }
        return `<td class="${c.ok ? "ok" : "falta"}">${esc(c.texto)}</td>`;
      }).join("") + '</tr>').join("") + '</tbody></table>';
  $("#fQtd").innerHTML = `<b>${esc(mesTxt)}</b> · ${S.unidades.length} unidade(s)`;
  fBotoes();
}

function fBotoes() {
  const b = $("#fAtualizar"), r = $("#fRecalcular");
  b.textContent = FX.rodando ? "Parar" : "Atualizar mês";
  b.className = "btn" + (FX.rodando ? " parar" : "");
  b.disabled = !FX.rodando && FX.info && !FX.info.sap_ok && !$("#fSimular").checked;
  r.disabled = FX.rodando;
}

async function fAtualizar(sap) {
  if (FX.rodando) { await post("/fech/parar"); $("#fAtualizar").disabled = true; $("#fAtualizar").textContent = "Parando…"; return; }
  const mesTxt = MESES_C[FX.mes - 1] + "/" + FX.ano, sim = $("#fSimular").checked;
  if (sap && !sim && !confirm(`Atualizar ${mesTxt}?\n\nO robô vai usar o SAP para baixar MB51, ZPP12 e ZS69 de todos os centros. Depois o sistema importa e gera o Resumo HTML.`)) return;
  try {
    const r = await post("/fech/atualizar", {ano: FX.ano, mes: FX.mes, sap, refazer: $("#fRefazer").checked, simular: sim});
    if (!r.ok) { alert(r.erro || "Não consegui iniciar."); return; }
  } catch (e) { alert(e.message); return; }
  $("#fAndamento").hidden = false;
  $("#fAndamento").scrollIntoView({behavior: "smooth", block: "nearest"});
  fAcompanhar();
}

function fAcompanhar() {
  clearInterval(FX.timer);
  const passo = async () => {
    let s;
    try { s = await api("/fech/status"); } catch (e) { return; }
    const estava = FX.rodando;
    FX.rodando = s.rodando;
    fBotoes();
    if (!s.rodando && !s.log.length) { clearInterval(FX.timer); return; }
    $("#fAndamento").hidden = false;
    const mesTxt = s.mes ? MESES_C[s.mes - 1] + "/" + s.ano : "";
    $("#fEtapa").innerHTML = s.rodando
      ? `<div class="linha-bts" style="margin:0"><div class="spin" style="width:22px;height:22px;border-width:3px;margin:0"></div><b>${esc(mesTxt)} · ${esc(s.etapa)}</b></div>`
      : `${esc(mesTxt)} · ${esc(s.etapa)} às ${esc(s.fim || "")}${s.sap ? "" : " (sem SAP)"}`;
    let h = "";
    if (!s.rodando && s.res) {
      const R = s.res, e = R.extracao || {};
      if (R.interrompido) h += `<div class="erros-sap"><div><b>O robô parou</b> — ${esc(R.interrompido)}. O Resumo foi gerado com o que já tinha chegado; clique em Atualizar mês de novo para continuar.</div></div>`;
      if (s.sap) h += `<div class="contagem"><span class="c-ok">✓ ${e["OK"] || 0} ${R.simulado ? "simulados (nada gravado)" : "baixados"}</span><span>${e["JÁ EXISTIA"] || 0} já existiam</span><span class="c-sd">${e["SEM DADOS"] || 0} sem dados</span><span class="c-er">${e["ERRO"] || 0} erros</span></div>`;
      if (R.relatorio) h += `<div class="ok-titulo" style="justify-content:flex-start;margin:12px 0 4px">✓ Resumo gerado (HTML e Excel)</div><div class="meta">${esc(R.conferencias || "")}. Veja a aba Conferências.` +
        ((R.publicado || []).length ? " Copiado para a pasta do SharePoint." : "") + `</div>`;
    }
    if (!s.rodando && s.erro) h += `<div class="erros-sap"><div><b>Erro</b> — ${esc(s.erro)}</div></div>`;
    $("#fResultado").innerHTML = h;
    $("#fAbrirRel").hidden = $("#fAbrirXlsx").hidden = !(s.res && s.res.relatorio);
    const lg = $("#fLog"); lg.textContent = s.log.join("\n"); lg.scrollTop = lg.scrollHeight;
    if (!s.rodando) { clearInterval(FX.timer); if (estava) fCarregar(); }
  };
  passo(); FX.timer = setInterval(passo, 1000);
}

async function fSalvarTw() {
  const valores = {};
  document.querySelectorAll("#fSit input[data-tw]").forEach(i => {
    const v = i.value.trim().replace(",", ".");
    const antes = FX.info.situacao.unidades.find(u => u.codigo === i.dataset.tw).fontes.TW.valor;
    if (v === "" && antes == null) return;
    if (v !== "" && antes != null && Math.abs(+v - antes) < 1e-9) return;
    valores[i.dataset.tw] = v;
  });
  if (!Object.keys(valores).length) { alert("Nada mudou no Total Waste."); return; }
  try {
    const r = await post("/fech/tw", {ano: FX.ano, mes: FX.mes, valores});
    FX.tw = {};
    await fCarregar();
    $("#fBiMsg").textContent = "";
    alert(`Total Waste salvo (${r.alteradas} unidade(s)). Clique em "Só recalcular" para refletir no Resumo.`);
  } catch (e) { alert("Não consegui salvar: " + e.message); }
}

async function fEnviarBi(files) {
  const msg = $("#fBiMsg");
  for (const f of files) {
    msg.textContent = "Enviando " + f.name + "…";
    try {
      await api("/fech/upload?name=" + encodeURIComponent(f.name), {method: "POST", body: f});
      msg.textContent = "✓ " + f.name + " salvo. Clique em \"Só recalcular\" (ou Atualizar mês) para entrar no Resumo.";
    } catch (e) { msg.textContent = "Não consegui salvar " + f.name + ": " + e.message; return; }
  }
}

$("#p-fech").addEventListener("click", async e => {
  const b = e.target.closest("button");
  if (!b) return;
  if (b.dataset.fMes) { FX.mes = +b.dataset.fMes; FX.tw = {}; fCarregar(); return; }
  if (b.id === "fAnoMenos" && FX.ano > FX.info.anos[0]) { FX.ano--; FX.tw = {}; fCarregar(); }
  else if (b.id === "fAnoMais" && FX.ano < FX.info.anos[FX.info.anos.length - 1]) { FX.ano++; FX.tw = {}; fCarregar(); }
  else if (b.id === "fRecarregar") fCarregar();
  else if (b.id === "fAtualizar") fAtualizar(true);
  else if (b.id === "fRecalcular") fAtualizar(false);
  else if (b.id === "fSalvarTw") fSalvarTw();
  else if (b.id === "fSalvarPub") {
    try { await post("/fech/publicar", {pastas: $("#fPublicar").value}); await fCarregar(); }
    catch (err) { $("#fPubMsg").innerHTML = '<span class="falha">' + esc(err.message) + '</span>'; }
  }
  else if (["fAbrirRel", "fAbrirXlsx", "fAbrirSaida", "fAbrirEntrada", "fAbrirPub"].includes(b.id)) {
    const alvo = {fAbrirRel: "relatorio", fAbrirXlsx: "excel", fAbrirSaida: "saida", fAbrirEntrada: "entrada", fAbrirPub: "publicado"}[b.id];
    try { await post("/fech/abrir", {alvo, ano: FX.ano, mes: FX.mes}); } catch (err) { alert("Não consegui abrir: " + err.message); }
  }
});
$("#fSit").addEventListener("input", e => {
  const i = e.target.closest("input[data-tw]");
  if (i) { FX.tw[i.dataset.tw] = i.value; i.classList.toggle("vazio", !i.value.trim()); }
});
$("#fSimular").addEventListener("change", fBotoes);
const biDrop = $("#fBiDrop"), biArq = $("#fBiArq");
biDrop.addEventListener("click", () => biArq.click());
biDrop.addEventListener("keydown", e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); biArq.click(); } });
biArq.addEventListener("change", () => { fEnviarBi([...biArq.files]); biArq.value = ""; });
["dragenter", "dragover"].forEach(ev => biDrop.addEventListener(ev, e => { e.preventDefault(); biDrop.classList.add("sobre"); }));
["dragleave", "drop"].forEach(ev => biDrop.addEventListener(ev, e => { e.preventDefault(); biDrop.classList.remove("sobre"); }));
biDrop.addEventListener("drop", e => fEnviarBi([...e.dataTransfer.files]));

/* ---------- navegação ---------- */
function irPara(p) {
  pagina = p;
  document.querySelectorAll("#lateral button").forEach(b => b.classList.toggle("ativo", b.dataset.pagina === p));
  const sap = p === "extrair", rel = p === "relatorio", fch = p === "fechamento";
  $("#p-fech").hidden = !fch;
  $("#p-sap").hidden = !sap;
  $("#p-relatorio").hidden = !rel;
  $("#p-trabalho").hidden = sap || rel || fch;
  $("#p-resumo").hidden = p !== "resumo";
  if (fch) fCarregar(); else if (sap) sapCarregar(); else if (rel) relCarregar(); else { desenhar(); carregarInfo(); }
  if (p === "resumo") carregarResumo();
  if (innerWidth < 760) $("#lateral").classList.add("fechado");
}
document.querySelectorAll("#lateral button").forEach(b => b.onclick = () => irPara(b.dataset.pagina));
$("#menu").onclick = () => $("#lateral").classList.toggle("fechado");
$("#recarregar").onclick = carregarResumo;
$("#go").onclick = executar;

/* ---------- soltar / escolher arquivos ---------- */
const drop = $("#drop"), input = $("#arquivo");
drop.addEventListener("click", e => {
  const x = e.target.closest("[data-i]"), a = e.target.closest("[data-acao]");
  if (x) { estado[pagina].files.splice(+x.dataset.i, 1); desenhar(); return; }
  if (a && a.dataset.acao === "limpar") { estado[pagina].files = []; desenhar(); return; }
  if (!estado[pagina].busy) input.click();
});
drop.addEventListener("keydown", e => { if ((e.key === "Enter" || e.key === " ") && !estado[pagina].busy) { e.preventDefault(); input.click(); } });
input.addEventListener("change", () => { adicionar([...input.files]); input.value = ""; });
["dragenter", "dragover"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add("sobre"); }));
["dragleave", "drop"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove("sobre"); }));
drop.addEventListener("drop", e => adicionar([...e.dataTransfer.files]));
["dragover", "drop"].forEach(ev => window.addEventListener(ev, e => e.preventDefault()));   // evita o navegador abrir o arquivo solto fora do quadrado

/* abrir planilha / pasta (quadrado de saída) */
$("#saida").addEventListener("click", async e => {
  const a = e.target.closest("[data-abrir]"), p = e.target.closest("[data-pasta]");
  const st = estado[pagina];
  try {
    if (a) await api("/abrir", {method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify({saida: $("#pastaSaida").value, caminho: st.res.arquivos[+a.dataset.abrir]})});
    if (p) await api("/abrir", {method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify({saida: $("#pastaSaida").value})});
  } catch (err) { alert("Não consegui abrir: " + err.message); }
});

/* ---------- início ---------- */
try {
  const o = JSON.parse(localStorage.getItem("movsOpcoes") || "{}");
  $("#pastaSaida").value = o.saida || ""; $("#centro").value = o.centro || "";
} catch (e) {}
$("#pastaSaida").addEventListener("change", () => { salvarOpcoes(); carregarInfo(); });
$("#centro").addEventListener("change", salvarOpcoes);
irPara("fechamento");
</script>
</body>
</html>
'''


# ----------------------------------------------------------------------------
def main():
    porta = PORTA
    for a in sys.argv[1:]:
        if a.startswith("--porta="):
            porta = int(a.split("=", 1)[1])
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True, exist_ok=True)
    srv = None
    for p in range(porta, porta + 20):
        try:
            srv = ThreadingHTTPServer(("127.0.0.1", p), Handler)
            break
        except OSError:
            continue
    if srv is None:
        print("Nao consegui abrir uma porta livre.")
        return
    url = f"http://localhost:{srv.server_address[1]}/"
    print("=" * 60)
    print("  Sistema FSC / Movs rodando em", url)
    print("  Deixe esta janela aberta enquanto usa. Ctrl+C para encerrar.")
    if not achar_logo():
        print("  (Dica: coloque o arquivo da logo da Klabin nesta pasta como 'logo.png')")
    print("=" * 60)
    if "--sem-navegador" not in sys.argv:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nEncerrado.")
    finally:
        srv.server_close()
        shutil.rmtree(TMP, ignore_errors=True)


if __name__ == "__main__":
    main()
