# -*- coding: utf-8 -*-
"""
regras.py - Regras de negocio parametrizadas (Fase 3 do plano FSC).

As regras ficam em arquivos CSV na pasta "parametros", para que mudar uma regra seja
editar uma linha de planilha, e nao o codigo:

  parametros/tmvs_ke.csv          uma linha por TMv: em que aba do Resumo entra, grupo do
                                  relatorio, linha da Consolidacao, regra, status e aprovacao
  parametros/centros_apelidos.csv codigo que aparece na MB51 -> codigo da unidade no Resumo

Os CSV usam ";" como separador e UTF-8 (abrem direto no Excel).
So as TMvs com status "Aprovado" contam como "com regra". Qualquer TMv que aparecer nos
dados sem regra aprovada vira EXCECAO no Resumo.
"""
import csv
from functools import lru_cache
from pathlib import Path

PASTA_PARAMETROS = Path(__file__).resolve().parent / "parametros"
ARQ_TMVS = PASTA_PARAMETROS / "tmvs_ke.csv"
ARQ_CENTROS = PASTA_PARAMETROS / "centros_apelidos.csv"

# Usado so se o CSV nao existir (mesmas regras que estavam fixas no codigo antes da Fase 3)
_PADRAO_ABAS = {
    "Recebimento Insumos": {"X11", "X12", "101", "102"},
    "Consumo na Produção": {"261", "262"},
    "Transferências (saídas)": {"303", "304"},
    "Transferências (entradas)": {"305", "306"},
}
_PADRAO_GRUPOS = [
    ("Recebimento", {"101", "102", "X11", "X12"}),
    ("Consumo", {"261", "262"}),
    ("Transf. realizadas", {"303", "304"}),
    ("Transf. recebidas", {"305", "306"}),
]
_PADRAO_CENTROS = {"IT01": "ITA1"}


def normalizar_tmv(v):
    """'261', 261, 261.0, ' x11 ' -> '261' / 'X11'."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip().upper()


def _ler_csv(caminho):
    with open(caminho, encoding="utf-8-sig", newline="") as f:
        return [{(k or "").strip(): (v or "").strip() for k, v in linha.items()}
                for linha in csv.DictReader(f, delimiter=";")]


@lru_cache(maxsize=None)
def tabela_tmvs(caminho=None):
    """Lista de dicts (uma por TMv) da tabela de parametros; [] se o arquivo nao existir."""
    caminho = Path(caminho) if caminho else ARQ_TMVS
    if not caminho.exists():
        return ()
    linhas = []
    for r in _ler_csv(caminho):
        r["tmv"] = normalizar_tmv(r.get("tmv"))
        if r["tmv"]:
            linhas.append(r)
    return tuple(linhas)


def aprovadas(caminho=None):
    return {r["tmv"]: r for r in tabela_tmvs(caminho) if r.get("status", "").lower() == "aprovado"}


def tipos_por_aba(caminho=None):
    """{aba do Resumo: {TMvs}} - so TMvs aprovadas com 'aba_resumo' preenchida."""
    tab = tabela_tmvs(caminho)
    if not tab:
        return {a: set(ts) for a, ts in _PADRAO_ABAS.items()}
    out = {}
    for t, r in aprovadas(caminho).items():
        if r.get("aba_resumo"):
            out.setdefault(r["aba_resumo"], set()).add(t)
    return out


def grupos_relatorio(caminho=None):
    """[(grupo, {TMvs})] na ordem em que aparecem na tabela (para o relatorio HTML)."""
    tab = tabela_tmvs(caminho)
    if not tab:
        return [(g, set(ts)) for g, ts in _PADRAO_GRUPOS]
    ordem, grupos = [], {}
    for t, r in aprovadas(caminho).items():
        g = r.get("grupo_relatorio") or "Outras TMv"
        if g not in grupos:
            ordem.append(g)
            grupos[g] = set()
        grupos[g].add(t)
    return [(g, grupos[g]) for g in ordem]


def tem_regra(tmv, caminho=None):
    tab = tabela_tmvs(caminho)
    t = normalizar_tmv(tmv)
    if not tab:
        return any(t in ts for ts in _PADRAO_ABAS.values())
    return t in aprovadas(caminho)


def tmvs_sem_regra(tmvs, caminho=None):
    """Das TMvs informadas, as que nao tem regra aprovada (ordem preservada, sem repetir)."""
    vistos, out = set(), []
    for t in tmvs:
        t = normalizar_tmv(t)
        if t and t not in vistos and not tem_regra(t, caminho):
            out.append(t)
        vistos.add(t)
    return out


@lru_cache(maxsize=None)
def apelidos_centros(caminho=None):
    """{codigo na MB51: codigo da unidade no Resumo}."""
    caminho = Path(caminho) if caminho else ARQ_CENTROS
    if not caminho.exists():
        return dict(_PADRAO_CENTROS)
    out = {}
    for r in _ler_csv(caminho):
        de, para = r.get("codigo_sap", "").upper(), r.get("unidade", "").upper()
        if de and para:
            out[de] = para
    return out


def unidade_do_centro(centro, caminho=None):
    c = (centro or "").strip().upper()
    return apelidos_centros(caminho).get(c, c)
