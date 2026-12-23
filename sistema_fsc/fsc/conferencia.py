"""Conferência dos arquivos extraídos do SAP ANTES de importar: nenhum centro pode sumir em silêncio.

Para o mês pedido, monta a grade esperada a partir do config_extracao.json (centros da trilha KE x
transações x grupos de material) e confere cada casa:

    FALTA         nenhum arquivo para aquele centro/transação/grupo/mês
    SEM DADOS     o arquivo veio, mas sem nenhuma linha de dado (pode ser normal: centro sem terceiros),
                  ou não há arquivo e o log do robô de console registrou SEM DADOS para aquela casa
    CENTRO ERRADO o centro dentro do arquivo não é o do nome do arquivo
    TOTAL DIFERE  a soma das linhas não bate com o total do rodapé do próprio SAP
    REPETIDO      dois arquivos diferentes para a mesma casa
    OK

Vale para qualquer jeito de extrair (robô do SAP GUI, console do Fiori, export manual), porque olha só
o conteúdo dos arquivos. Uso: python fechamento.py conferir --ano 2026 --mes 11 --pasta C:\\FSC\\extracoes
"""
from __future__ import annotations

import json
import re
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from . import importar as imp
from .parametros import Parametros

import gerar_movs as gm          # noqa: E402
import gerar_resumo as gr        # noqa: E402

TOLERANCIA_T = 0.0015            # 3 casas do SAP: diferença acima de 1,5 kg é erro
GRUPO_DO_ROTULO = {"PAP": "B", "KLABIN": "B", "TERC": "IT"}
ROTULO_DO_GRUPO = {"B": "B-*", "IT": "I-*/T-*"}
ORGS_ZS69 = ("0020", "1220")


@dataclass
class Lido:
    caminho: Path
    fonte: str = ""                       # MB51 | ZPP12 | ZS69 | "" (não reconhecido)
    centro_nome: str = ""                 # centro no nome do arquivo
    centros: set = field(default_factory=set)   # centros dentro do arquivo
    grupo: str = ""                       # B | IT | "" (ZS69 ou indefinido)
    ano: int | None = None
    mes: int | None = None
    linhas: int = 0
    soma: float = 0.0
    total_rodape: float | None = None
    lotes: int = 0
    lotes_rodape: int | None = None
    orgs: set = field(default_factory=set)
    subtotais: int = 0                    # MB51: linhas de subtotal (sem documento)
    erro: str = ""


def _num(t):
    v = gm.para_numero(t)
    return None if v is None else float(v)


def _grupo_dos_materiais(materiais) -> str:
    pref = {m[:2].upper() for m in materiais if m}
    if pref and pref <= {"B-"}:
        return "B"
    if pref and pref <= {"I-", "T-"}:
        return "IT"
    return "MISTO" if pref else ""


def _grupo_do_nome(nome: str) -> str:
    # "Est Pap Terc" é terceiros: TERC vence PAP/KLABIN
    palavras = {w.upper() for w in re.findall(r"[A-Za-z]+", nome)}
    if "TERC" in palavras:
        return "IT"
    return "B" if palavras & {"PAP", "KLABIN"} else ""


def _ler_mb51(lido: Lido, regs):
    dados = [r for r in regs if r.get("Doc.material")]
    lido.linhas = len(dados)
    lido.subtotais = sum(1 for r in regs if not r.get("Doc.material") and _num(r.get("Quantidade")) is not None)
    lido.soma = sum(_num(r.get("Quantidade")) or 0.0 for r in dados)
    lido.centros = {(r.get("Centro") or "").upper() for r in dados if r.get("Centro")}
    lido.grupo = _grupo_dos_materiais(r.get("Material") for r in dados)
    # rodapé: linha "****" (sem centro, sem TMv, sem material, com quantidade). Na falta dela, soma dos "***"
    gerais = [r for r in regs if not r.get("Doc.material") and not r.get("Centro") and not r.get("Material")
              and not r.get("Tipo de movimento") and _num(r.get("Quantidade")) is not None]
    if gerais:
        lido.total_rodape = _num(gerais[-1].get("Quantidade"))
    else:
        por_centro = [r for r in regs if not r.get("Doc.material") and r.get("Centro") and not r.get("Material")
                      and not r.get("Tipo de movimento") and _num(r.get("Quantidade")) is not None]
        if por_centro:
            lido.total_rodape = sum(_num(r.get("Quantidade")) for r in por_centro)


RE_ZPP_TOTAL = re.compile(r"Total\s+Geral:\s*(-?[\d.]+,\d+)\s+([\d.]+)\s+Lotes", re.I)
RE_ZS69_TOTAL = re.compile(r"Total\s+do\s+centro:\s*(-?[\d.]+,\d+)", re.I)
RE_ORG = re.compile(r"Organiza\S*\s+de\s+Vendas:\s*(\d{4})", re.I)
RE_PERIODO_ZS69 = re.compile(r"Per\S*odo:\s*\d{2}\.(\d{2})\.(\d{4})", re.I)


def _ler_zpp12(lido: Lido, regs, texto: str):
    lido.linhas = lido.lotes = len(regs)
    lido.soma = sum(_num(r.get("Peso (t)")) or 0.0 for r in regs)
    lido.centros = {r["Centro"].upper() for r in regs if r.get("Centro")}
    lido.centros |= {m.upper() for m in re.findall(r"Centro:\s*([A-Za-z0-9]{4})\b", texto)}
    lido.grupo = _grupo_dos_materiais(r.get("Material") for r in regs)
    m = RE_ZPP_TOTAL.findall(texto)
    if m:
        lido.total_rodape = sum(_num(a) for a, _ in m)
        lido.lotes_rodape = sum(int(b.replace(".", "")) for _, b in m)


def _ler_zs69(lido: Lido, texto: str):
    for lin in texto.splitlines():
        mc = gr.RE_CENTRO.match(lin.strip())
        if mc:
            lido.centros.add(mc.group(1).upper())
            continue
        if "total" in lin.lower() or not (gr.RE_DATA.match(lin) or gr.RE_CONT.match(lin)):
            continue
        q = gr._num_bi(gr._campo(lin, "Peso Líquido"))
        if q:
            lido.linhas += 1
            lido.soma += q
    lido.orgs = set(RE_ORG.findall(texto))
    tot = RE_ZS69_TOTAL.findall(texto)
    lido.total_rodape = sum(_num(t) for t in tot) if tot else (0.0 if lido.linhas == 0 else None)
    mp = RE_PERIODO_ZS69.search(texto)
    if mp and lido.mes is None:
        lido.mes, lido.ano = int(mp.group(1)), int(mp.group(2))


def ler(caminho: Path, p: Parametros) -> Lido:
    caminho = Path(caminho)
    lido = Lido(caminho=caminho, centro_nome=imp.centro_do_nome(caminho.name, p))
    lido.mes, lido.ano = gm.mes_ano_do_nome(caminho.stem)
    if lido.ano and lido.ano < 100:
        lido.ano += 2000
    try:
        suf = caminho.suffix.lower()
        texto = gm.ler_texto(caminho) if suf == ".txt" else ""
        if suf == ".txt" and ("Embarques Realizados" in texto or "Z8SDR004" in texto or "Faturamento" in caminho.name):
            lido.fonte = "ZS69"
            _ler_zs69(lido, texto)
        elif suf == ".txt":
            tipo, regs = gm.ler_txt(caminho)
            if tipo == "estoques" or "ZPPR" in texto:
                lido.fonte = "ZPP12"
                _ler_zpp12(lido, regs if tipo == "estoques" else [], texto)
            elif tipo == "totais" or "documentos de material" in texto:
                lido.fonte = "MB51"
                _ler_mb51(lido, regs if tipo == "totais" else [])
        else:
            achados, _ = gm.ler_xlsx(caminho)
            mov = [x for t, regs in achados if t == "totais" for x in regs]
            if mov or re.search(r"\bMov\b", caminho.name, re.I):
                lido.fonte = "MB51"
                _ler_mb51(lido, mov)
    except Exception as e:                                    # noqa: BLE001
        lido.erro = f"{type(e).__name__}: {e}"
    if not lido.grupo or lido.grupo == "MISTO" and lido.linhas == 0:
        lido.grupo = _grupo_do_nome(caminho.stem) or lido.grupo
    if lido.fonte == "ZS69":
        lido.grupo = ""
    return lido


def _mes_anterior(ano, mes):
    return (ano - 1, 12) if mes == 1 else (ano, mes - 1)


def esperado(cfg: dict, ano: int, mes: int, trilha: str = "KE") -> list[tuple]:
    """[(centro, transacao, grupo, ano, mes)] que deveriam existir para fechar o mês."""
    t = cfg.get(trilha, {})
    out = []
    for centro in t.get("centros", []):
        for tcode, tc in t.get("transacoes", {}).items():
            grupos = list(tc.get("grupos", {}) or [""])
            periodos = [(ano, mes)]
            if tc.get("incluir_mes_anterior"):
                periodos.insert(0, _mes_anterior(ano, mes))
            for (a, m) in periodos:
                for g in grupos:
                    out.append((centro, tcode, g, a, m))
    return out


def _fmt(v):
    return f"{v:,.3f}".replace(",", "X").replace(".", ",").replace("X", ".")


def ler_logs_robo(pastas, p: Parametros) -> dict:
    """Lê os 'log_extracao_console ... .txt' do robô de console (mesmas pastas dos arquivos).

    Quando o SAP responde "Dados não encontrados", o robô não grava TXT e só registra SEM DADOS no log.
    Devolve {(centro, transacao, grupo, ano, mes): (status, obs, nome_do_log)} com o ÚLTIMO status de
    cada casa (logs em ordem de horário). Rodadas de TESTE (só alguns dias) não contam.
    """
    logs = []
    for pasta in pastas:
        pasta = Path(pasta)
        if pasta.is_dir():
            logs += [x for x in pasta.rglob("*") if x.is_file() and x.suffix.lower() == ".txt"
                     and x.name.lower().startswith("log_extracao")]
    ordem = lambda x: (int(m.group(1)) if (m := re.search(r"(\d{12,})", x.stem)) else 0, x.stat().st_mtime)
    out = {}
    for log in sorted(logs, key=ordem):
        try:
            linhas = gm.ler_texto(log).splitlines()
        except Exception:                                      # noqa: BLE001
            continue
        try:
            ini = next(i for i, l in enumerate(linhas) if l.strip().lower().startswith("transacao;item;status"))
        except StopIteration:
            continue
        for l in linhas[ini + 1:]:
            partes = l.strip().split(";", 4)
            if len(partes) < 4:
                continue
            tc, _item, status, arquivo = (x.strip() for x in partes[:4])
            obs = partes[4].strip() if len(partes) > 4 else ""
            if tc not in ("MB51", "ZPP12", "ZS69") or not arquivo or re.search(r"\bTESTE\b", arquivo, re.I):
                continue
            stem = Path(arquivo).stem
            centro = imp.centro_do_nome(arquivo, p)
            m, a = gm.mes_ano_do_nome(stem)
            if a and a < 100:
                a += 2000
            grupo = "" if tc == "ZS69" else _grupo_do_nome(stem)
            if not centro or not a:
                continue
            out[(p.unidade_do_centro(centro), tc, grupo, a, m)] = (status.upper(), obs, log.name)
    return out


def conferir(pastas, ano: int, mes: int, cfg: dict, p: Parametros, trilha: str = "KE") -> dict:
    """Devolve {'itens': [...], 'nao_esperados': [...], 'contagem': {status: n}, 'ok': bool}."""
    unid = p.unidade_do_centro
    lidos = [ler(c, p) for c in imp.listar(pastas)]
    casas = defaultdict(list)
    nao_esperados = []
    grade = esperado(cfg, ano, mes, trilha)
    logs_robo = ler_logs_robo(pastas, p)
    chaves = {(unid(c), tc, g, a, m) for c, tc, g, a, m in grade}
    for l in lidos:
        if not l.fonte:
            continue
        centro = l.centro_nome or (next(iter(l.centros)) if len(l.centros) == 1 else "")
        k = (unid(centro) if centro else "", l.fonte, l.grupo, l.ano, l.mes)
        if k in chaves:
            casas[k].append(l)
        elif l.ano is not None and (l.ano, l.mes) in {(a, m) for *_, a, m in grade}:
            nao_esperados.append(l)

    itens = []
    for centro, tc, g, a, m in grade:
        k = (unid(centro), tc, g, a, m)
        achados = casas.get(k, [])
        item = {"centro": centro, "transacao": tc, "grupo": ROTULO_DO_GRUPO.get(g, g), "periodo": f"{m:02d}/{a}",
                "status": "OK", "arquivo": "", "linhas": 0, "total": None, "detalhe": []}
        if not achados:
            reg = logs_robo.get(k)
            if reg and reg[0] == "SEM DADOS":
                item["status"] = "SEM DADOS"
                item["detalhe"].append(f"sem arquivo, mas o robô registrou SEM DADOS ({reg[1] or 'sem detalhe'}) em {reg[2]}")
            else:
                item["status"] = "FALTA"
                item["detalhe"].append("nenhum arquivo encontrado"
                                       + (f" (último registro do robô: {reg[0]} em {reg[2]})" if reg else ""))
            itens.append(item)
            continue
        if len(achados) > 1:
            item["detalhe"].append("arquivos para a mesma casa: " + ", ".join(x.caminho.name for x in achados))
        l = achados[-1]
        item.update(arquivo=l.caminho.name, linhas=l.linhas, total=round(l.soma, 3))
        problemas = []
        if l.erro:
            problemas.append(("ERRO", f"não consegui ler: {l.erro}"))
        outros = {c for c in l.centros if unid(c) != unid(centro)}
        if outros:
            problemas.append(("CENTRO ERRADO", f"dentro do arquivo vem {', '.join(sorted(outros))}"))
        if l.grupo == "MISTO":
            problemas.append(("GRUPO ERRADO", "materiais B- misturados com I-/T- no mesmo arquivo"))
        so_subtotais = l.linhas == 0 and l.subtotais and abs(l.total_rodape or 0) > TOLERANCIA_T
        if so_subtotais:
            problemas.append(("SÓ SUBTOTAIS", "a lista foi gravada só com os subtotais, sem as linhas de detalhe: "
                                              "expanda a lista (ou confira o layout) e grave de novo"))
        elif l.total_rodape is not None and abs(l.soma - l.total_rodape) > TOLERANCIA_T:
            problemas.append(("TOTAL DIFERE", f"soma das linhas {_fmt(l.soma)} x rodapé do SAP {_fmt(l.total_rodape)}"))
        if l.lotes_rodape is not None and l.lotes != l.lotes_rodape:
            problemas.append(("TOTAL DIFERE", f"{l.lotes} lotes lidos x {l.lotes_rodape} no rodapé"))
        if l.linhas and l.total_rodape is None and l.caminho.suffix.lower() == ".txt":
            item["detalhe"].append("rodapé com o total não encontrado (arquivo pode ter sido cortado)")
        if tc == "ZS69" and l.linhas:
            faltam = [o for o in ORGS_ZS69 if o not in l.orgs]
            if faltam:
                item["detalhe"].append(f"org. de vendas {', '.join(faltam)} não aparece no arquivo "
                                       "(normal se não houve embarque; confira a seleção)")
        if problemas:
            item["status"] = problemas[0][0]
            item["detalhe"] = [d for _, d in problemas] + item["detalhe"]
        elif l.linhas == 0:
            item["status"] = "SEM DADOS"
            item["detalhe"].insert(0, "arquivo veio sem nenhuma linha")
        elif len(achados) > 1:
            item["status"] = "REPETIDO"
        itens.append(item)

    contagem = defaultdict(int)
    for it in itens:
        contagem[it["status"]] += 1
    return {"ano": ano, "mes": mes, "itens": itens, "contagem": dict(contagem),
            "nao_esperados": [{"arquivo": l.caminho.name, "fonte": l.fonte, "centro": l.centro_nome,
                               "grupo": l.grupo} for l in nao_esperados],
            "ok": all(it["status"] in ("OK", "SEM DADOS") for it in itens)}


def texto(res: dict) -> list[str]:
    """Relatório em linhas de texto (para o console e para o log). FALTA vem agrupada por centro."""
    c = res["contagem"]
    out = [f"Conferência dos arquivos {res['mes']:02d}/{res['ano']}: "
           + ", ".join(f"{n} {s}" for s, n in sorted(c.items()))]
    faltas = defaultdict(list)
    total_centro = defaultdict(int)
    for it in res["itens"]:
        total_centro[it["centro"]] += 1
        if it["status"] == "FALTA":
            faltas[it["centro"]].append(f"{it['transacao']} {it['grupo']} {it['periodo']}".replace("  ", " ").strip())
    for centro, lista in faltas.items():
        if len(lista) == total_centro[centro]:
            out.append(f"  [FALTA        ] {centro}: NENHUM arquivo deste centro ({len(lista)} esperados)")
        else:
            out.append(f"  [FALTA        ] {centro}: " + "; ".join(lista))
    for it in res["itens"]:
        if it["status"] in ("OK", "FALTA") and not (it["status"] == "OK" and it["detalhe"]):
            continue
        out.append(f"  [{it['status']:13}] {it['centro']} {it['transacao']} {it['grupo']} {it['periodo']}"
                   f"  {it['arquivo'] or '-'}")
        out += [f"      {d}" for d in it["detalhe"]]
    for x in res["nao_esperados"]:
        out.append(f"  [FORA DA LISTA] {x['arquivo']} ({x['fonte']} {x['centro'] or '?'} {x['grupo']}): "
                   "centro/grupo não está no config_extracao.json")
    out.append("Tudo conferido." if res["ok"] else "ATENÇÃO: há arquivos faltando ou com problema (acima).")
    return out


def carregar_cfg(caminho: Path) -> dict:
    return json.loads(Path(caminho).read_text(encoding="utf-8"))
