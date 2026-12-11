"""Parâmetros do Resumo KE, todos em planilhas CSV na pasta parametros/ (editáveis no Excel).

    tmvs_ke.csv          regra de cada TMv (aba do Resumo, linha da Consolidação MP, status)  -> regras.py
    centros_apelidos.csv código do centro no SAP -> código da unidade no Resumo (FS01 -> FST1)  -> regras.py
    unidades_ke.csv      unidades do Resumo KE, nome e vigência (PL01 só até 2025)
    maquinas_papel.csv   máquina de papel (2 primeiros dígitos do lote) -> unidade de origem e Tipo Cert
    tipos_cert.csv       Tipo Cert da tabela de máquinas -> grupo do Resumo (FSC Misto 70%...) e se é certificado
    zs69_grupos.csv      grupo de produto da ZS69 -> linha de "Outros" da aba Faturamento
    total_waste.csv      Refugo total (%) por unidade e mês (Controladoria)

Cada arquivo entra no hash dos parâmetros gravado em cada execução (trilha de auditoria).
"""
from __future__ import annotations

import csv
import hashlib
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

AQUI = Path(__file__).resolve().parent.parent          # sistema_fsc/
if str(AQUI) not in sys.path:
    sys.path.insert(0, str(AQUI))
import regras  # noqa: E402

PASTA = AQUI / "parametros"
ARQUIVOS = ("tmvs_ke.csv", "centros_apelidos.csv", "unidades_ke.csv", "maquinas_papel.csv",
            "tipos_cert.csv", "zs69_grupos.csv", "total_waste.csv")

GRUPO_NC = "Não certificado"
GRUPO_SEM_LOTE = "Sem lote"
GRUPO_SEM_CERT = "Lote sem certificação"


def norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return " ".join(re.sub(r"[^a-z0-9%]+", " ", s.lower()).split())


def ler_csv(nome: str, pasta: Path | None = None) -> list[dict]:
    caminho = (pasta or PASTA) / nome
    if not caminho.exists():
        return []
    with open(caminho, encoding="utf-8-sig", newline="") as f:
        # ';' a mais na observação não quebra a leitura: o excesso volta para a última coluna
        out = []
        for linha in csv.DictReader(f, delimiter=";", restkey="_resto"):
            resto = linha.pop("_resto", None)
            d = {(k or "").strip(): (v or "").strip() for k, v in linha.items()}
            if resto and d:
                ult = list(d)[-1]
                d[ult] = "; ".join([d[ult]] + [str(x).strip() for x in resto])
            out.append(d)
        return out


def _num(v):
    try:
        return float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return None


@dataclass
class Unidade:
    codigo: str
    nome: str
    ano_inicio: int | None = None
    ano_fim: int | None = None

    def ativa_em(self, ano: int) -> bool:
        return (self.ano_inicio is None or ano >= self.ano_inicio) and (self.ano_fim is None or ano <= self.ano_fim)

    @property
    def rotulo(self) -> str:
        return f"{self.nome} ({self.codigo})"


@dataclass
class Parametros:
    pasta: Path = PASTA
    unidades: list[Unidade] = field(default_factory=list)
    apelidos: dict = field(default_factory=dict)          # centro SAP -> unidade
    maquinas: dict = field(default_factory=dict)          # nº máquina -> (unidade, centro, tipo_cert)
    tipos_cert: dict = field(default_factory=dict)        # norm(tipo_cert) -> (grupo, certificado, ordem)
    tmvs: dict = field(default_factory=dict)              # tmv -> linha do tmvs_ke.csv (só aprovadas)
    zs69: dict = field(default_factory=dict)              # grupo -> (linha, certificado) (só as preenchidas)
    zs69_proposta: set = field(default_factory=set)       # grupos ainda em proposta (usados, mas com aviso)
    tw: dict = field(default_factory=dict)                # (unidade, ano, mes) -> (refugo %, fonte)
    hash: str = ""

    # --- unidades / centros ---------------------------------------------------------------
    def unidade_do_centro(self, centro: str) -> str:
        c = str(centro or "").strip().upper()
        return self.apelidos.get(c, c)

    def unidades_do_ano(self, ano: int) -> list[Unidade]:
        return [u for u in self.unidades if u.ativa_em(ano)]

    def nome_unidade(self, codigo: str) -> str:
        u = next((u for u in self.unidades if u.codigo == codigo), None)
        return u.rotulo if u else codigo

    def resolver_unidade(self, texto) -> str | None:
        """Código ou nome de local (BI, ZS69) -> código da unidade do Resumo."""
        t = str(texto or "").strip()
        if not t:
            return None
        cod = self.unidade_do_centro(t)
        if any(u.codigo == cod for u in self.unidades):
            return cod
        n = norm(t)
        for u in self.unidades:                                    # código dentro do texto ("KE ITA1")
            if re.search(rf"\b{re.escape(u.codigo.lower())}\b", n):
                return u.codigo
        for c_sap, u in self.apelidos.items():
            if re.search(rf"\b{re.escape(c_sap.lower())}\b", n):
                return u
        cand = []
        for i, u in enumerate(self.unidades):                      # nome da unidade dentro do texto
            base = norm(re.sub(r"\(.*?\)", "", u.nome))
            if base and re.search(rf"\b{re.escape(base)}\b", n):
                cand.append((len(base), -i, u.codigo))
        return max(cand)[2] if cand else None

    # --- certificação ---------------------------------------------------------------------
    def maquina_do_lote(self, lote: str):
        m = re.match(r"\s*(\d{2})", str(lote or ""))
        return int(m.group(1)) if m else None

    def grupo_cert(self, lote: str) -> tuple[str, bool | None, int | None, str]:
        """Lote -> (grupo do Resumo, certificado?, máquina, origem). Regra: Tipo Cert pela tabela de máquinas
        (2 primeiros dígitos do lote). Sem lote -> 'Sem lote'; máquina fora da tabela -> 'Lote sem certificação'
        (tratado como NÃO certificado e listado nas exceções)."""
        if not str(lote or "").strip():
            return GRUPO_SEM_LOTE, None, None, ""
        maq = self.maquina_do_lote(lote)
        info = self.maquinas.get(maq) if maq is not None else None
        if not info or not info[2]:
            return GRUPO_SEM_CERT, False, maq, (info[1] if info else "")
        grupo, cert, _ = self.tipos_cert.get(norm(info[2]), (info[2], None, 99))
        return grupo, cert, maq, info[1]

    def ordem_grupo(self, grupo: str) -> int:
        for g, _, o in self.tipos_cert.values():
            if g == grupo:
                return o
        return {GRUPO_SEM_CERT: 90, GRUPO_SEM_LOTE: 99}.get(grupo, 50)

    def grupo_certificado(self, grupo: str) -> bool | None:
        for g, c, _ in self.tipos_cert.values():
            if g == grupo:
                return c
        return False if grupo == GRUPO_SEM_CERT else None

    # --- TMvs -----------------------------------------------------------------------------
    def regra_tmv(self, tmv: str) -> dict | None:
        return self.tmvs.get(regras.normalizar_tmv(tmv))

    def descricao_tmv(self, tmv: str) -> str:
        r = self.regra_tmv(tmv)
        return r.get("descricao", "") if r else ""


def carregar(pasta: Path | None = None) -> Parametros:
    pasta = Path(pasta or PASTA)
    p = Parametros(pasta=pasta)
    for r in ler_csv("unidades_ke.csv", pasta):
        if r.get("codigo"):
            ai, af = _num(r.get("ano_inicio")), _num(r.get("ano_fim"))
            p.unidades.append(Unidade(r["codigo"].upper(), r.get("nome") or r["codigo"],
                                      int(ai) if ai else None, int(af) if af else None))
    p.apelidos = regras.apelidos_centros(pasta / "centros_apelidos.csv")
    for r in ler_csv("maquinas_papel.csv", pasta):
        m = _num(r.get("maquina"))
        if m is not None:
            p.maquinas[int(m)] = (r.get("unidade", ""), r.get("centro", ""), r.get("tipo_cert", ""))
    for r in ler_csv("tipos_cert.csv", pasta):
        if r.get("tipo_cert"):
            cert = {"S": True, "N": False}.get(r.get("certificado", "").upper()[:1])
            p.tipos_cert[norm(r["tipo_cert"])] = (r.get("grupo") or r["tipo_cert"], cert, int(_num(r.get("ordem")) or 50))
    p.tmvs = dict(regras.aprovadas(pasta / "tmvs_ke.csv"))
    for r in ler_csv("zs69_grupos.csv", pasta):
        if r.get("grupo") and r.get("linha_faturamento") and r.get("status", "").lower() in ("aprovado", "proposta"):
            cert = {"S": True, "N": False}.get(r.get("certificado", "").upper()[:1])
            p.zs69[r["grupo"].upper()] = (r["linha_faturamento"], cert)
            if r.get("status", "").lower() == "proposta":
                p.zs69_proposta.add(r["grupo"].upper())
    for r in ler_csv("total_waste.csv", pasta):
        a, m, v = _num(r.get("ano")), _num(r.get("mes")), _num(r.get("refugo_pct"))
        if r.get("unidade") and a and m and v is not None:
            p.tw[(r["unidade"].upper(), int(a), int(m))] = (v, r.get("fonte", ""))
    h = hashlib.sha256()
    for nome in ARQUIVOS:
        arq = pasta / nome
        h.update(nome.encode())
        h.update(arq.read_bytes() if arq.exists() else b"")
    p.hash = h.hexdigest()[:16]
    return p
