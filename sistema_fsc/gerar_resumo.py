#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
gerar_resumo.py - Preenche a planilha "Resumo KE" com os dados das planilhas Movs.

DE ONDE VEM CADA DADO
    Planilhas "Movs - <centro> Atualizado.xlsx" (pasta "saida"):
      Recebimento Insumos        <- movimentos X11, X12, 101, 102
      Consumo na Produção        <- movimentos 261, 262
      Transferências (saídas)    <- movimentos 303, 304
      Transferências (entradas)  <- movimentos 305, 306
      Estoques                   <- aba "Dados Estoques" (estoque do ultimo dia do mes;
                                    dezembro do ano anterior vai para a coluna "Inicial")
    Faturamento Embalagens/Chapas <- export do BI Analyzer ("Volume Faturado"), o mesmo arquivo
      do consolidar_faturamento_fsc.py (S = certificado, N = nao certificado). Aceita tambem o
      consolidado que aquele script gera. Refile/PSA/Tubetes (ZS69): formato simples (LER_FATURAMENTO).
    Consolidação MP: as linhas de formula ja seguem as abas acima. As linhas de OUTRAS
      movimentacoes (Inventario 701/702, Transferencia para PSA 309/310, Devolucao 122,
      TMv 301/302 ...) sao preenchidas lendo os CODIGOS que estao no proprio rotulo da
      linha (e o deposito, se o rotulo disser, ex.: "(DP01)"), por unidade e categoria.
      Linhas sem codigo (ex.: "Estorno incorreto") e "Apontamento PSA (261/262)" ficam
      para preenchimento manual.

COMO FUNCIONA
    - Cada centro e uma unidade do Resumo (veja parametros/centros_apelidos.csv se o codigo diferir).
    - As TMvs de cada aba vem de parametros/tmvs_ke.csv (tabela homologada); TMv sem regra = EXCECAO.
    - So os meses que existem na planilha Movs sao escritos (o resto do Resumo,
      como os meses ja digitados a mao, nao e tocado).
    - Os valores sao gravados direto no arquivo (logo, comentarios, formatacao e
      formulas ficam como estao). O Excel recalcula tudo ao abrir.

USO (linha de comando)
    python gerar_resumo.py [pasta_com_o_modelo]      (padrao: pasta "entrada_resumo")
"""
import re
import sys
import json
import shutil
import zipfile
import datetime as dt
from collections import defaultdict, Counter
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook

import gerar_movs as gm
import regras

# ----------------------------------------------------------------------------
# CONFIGURACAO
# ----------------------------------------------------------------------------
PASTA_ENTRADA_RESUMO = "entrada_resumo"
PASTA_RESUMO = "resumo"          # dentro da pasta "saida"

ABA_RECEB, ABA_CONSUMO = "Recebimento Insumos", "Consumo na Produção"
ABA_SAIDAS, ABA_ENTRADAS = "Transferências (saídas)", "Transferências (entradas)"
ABA_ESTOQUES, ABA_FATURAMENTO, ABA_RESUMO = "Estoques", "Faturamento", "Resumo"
ABA_CONS = "Consolidação MP"
ABAS_MOV = [ABA_RECEB, ABA_CONSUMO, ABA_SAIDAS, ABA_ENTRADAS]

# Tipos de movimento SAP (MB51) que alimentam cada aba. Vem da tabela de TMvs homologada
# (parametros/tmvs_ke.csv, coluna "aba_resumo"); para mudar uma regra, edite o CSV.
TIPOS_MOV = {aba: regras.tipos_por_aba().get(aba, set()) for aba in ABAS_MOV}
TIPO_PARA_ABA = {t: aba for aba, ts in TIPOS_MOV.items() for t in ts}

# Codigo do centro na planilha Movs -> codigo da unidade no Resumo, quando forem diferentes.
# Vem de parametros/centros_apelidos.csv (ex.: IT01 -> ITA1, FS01 -> FST1, RV01 -> RD01).
CENTRO_PARA_UNIDADE = regras.apelidos_centros()

# Faturamento: textos aceitos na coluna "Item" do arquivo simples -> (secao, rotulo na planilha)
LER_FATURAMENTO = """
Arquivo .xlsx com cabecalho na 1a linha e as colunas (em qualquer ordem):
  Centro | Ano | Mes | Item | Toneladas
Item: "Embalagens - Certificado", "Embalagens - Nao Certificado", "Chapas - Certificado",
      "Chapas - Nao Certificado", "Aparas Proprias KE (Refile KE)", "Caixas Desclassificadas",
      "Chapas Desclassificadas", "Chapas-Transf", "PSA-N", "Aparas Proprias KE (Pre)",
      "Caixas Desclassificadas (Pre)", "Chapas Desclassificadas (Pre)", "PSA-N (Pre)", "Tubetes Usados"
"""

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


# ----------------------------------------------------------------------------
# UTILITARIOS
# ----------------------------------------------------------------------------
def txt(v):
    return "" if v is None else str(v).replace("\xa0", " ").strip()


def col_letras(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_indice(letras):
    n = 0
    for ch in letras:
        n = n * 26 + ord(ch) - 64
    return n


def chave_cert(rotulo):
    """'FSC Misto 70%' / 'FSC MISTO 70%' -> 'misto70' ; 'CREDITO MISTO' -> 'creditomisto'."""
    t = gm.norm(rotulo)
    t = re.sub(r"\b(fsc|papeis)\b", "", t)                 # 'Papeis FSC Misto 70%' = 'FSC Misto 70%'
    t = re.sub(r"\bcred\b", "credito", t)                   # 'FSC Cred. Misto' = 'FSC Credito Misto'
    return t.replace(" ", "")


def classificar(cert):
    """Tipo Cert do Movs -> chave de categoria; 'NC' = nao certificado; None = nao classificavel."""
    if cert in (0, "", None) or (isinstance(cert, str) and cert.startswith("#")):
        return None
    k = chave_cert(str(cert))
    return "NC" if k in ("na", "naocertificado", "naocertificada", "nc") else k


def arred(v):
    v = round(float(v), 3)
    return 0.0 if abs(v) < 0.0005 else v


# ----------------------------------------------------------------------------
# LEITURA DAS PLANILHAS MOVS
# ----------------------------------------------------------------------------
class DadosCentro:
    def __init__(self):
        self.movs = {a: defaultdict(lambda: defaultdict(float)) for a in ABAS_MOV}   # aba -> mes -> (chave, grupo) -> t
        self.meses_mov = set()
        self.est = defaultdict(lambda: defaultdict(float))     # slot (0=Inicial, 1..12) -> (chave, grupo) -> t
        self.slots_est = set()
        self.por_tipo = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: defaultdict(float))))  # tipo->dep->mes->chave->t
        self.tipos_abs = Counter()                             # tipo -> soma dos modulos (t)
        self.nao_class = Counter()                             # motivo -> linhas
        self.n_mov = self.n_est = 0
        self.outros_anos = Counter()
        self.excecoes = defaultdict(lambda: [0, 0.0])           # motivo -> [linhas, t] (lote sem certificacao -> NAO certificado)
        self.fonte = {a: defaultdict(float) for a in ABAS_MOV}  # aba -> mes -> t (soma na origem, p/ validar o fechamento)
        self.fonte_est = defaultdict(float)                     # slot -> t

    def soma(self, tipos, deps, mes, chave):
        """Soma (t) dos tipos de movimento para o mes/categoria, filtrando por deposito se houver."""
        total = 0.0
        for t in tipos:
            for dep, meses in self.por_tipo.get(t, {}).items():
                if deps and dep not in deps:
                    continue
                total += meses.get(mes, {}).get(chave, 0.0)
        return total


def _indices(cabecalho):
    idx = {}
    for j, c in enumerate(cabecalho):
        canon = gm.ALIASES.get(gm.norm(c)) if c is not None else None
        if canon and canon not in idx:
            idx[canon] = j
    return idx


def ler_dados_centro(caminho, ano):
    d = DadosCentro()
    num_mes = {gm.norm(m): i for i, m in enumerate(gm.MESES, 1)}
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        unidades = []
        if gm.ABA_UNIDADES in wb.sheetnames:
            for r in wb[gm.ABA_UNIDADES].iter_rows(min_row=2, values_only=True):
                if r and isinstance(r[0], (int, float)):
                    g = lambda k: (txt(r[k]) or None) if len(r) > k else None
                    unidades.append((int(r[0]), g(1), g(2), g(3)))
        lookup = {u[0]: u for u in (unidades or gm.UNIDADES_PADRAO)}

        def cert_de(material, lote, tipo):
            return gm.calcular_derivados(material, lote, tipo, lookup)[6]

        if "Dados Totais" in wb.sheetnames:
            it = wb["Dados Totais"].iter_rows(values_only=True)
            idx = _indices(next(it, []))
            necess = ("Ano", "Mês", "Tipo de movimento", "Material", "Lote", "Quantidade")
            i_dep = idx.get("Depósito")
            if all(k in idx for k in necess):
                for r in it:
                    a, m = r[idx["Ano"]], num_mes.get(gm.norm(r[idx["Mês"]] or ""))
                    if not m or not isinstance(a, (int, float)):
                        continue
                    if int(a) != ano:
                        d.outros_anos[int(a)] += 1
                        continue
                    d.meses_mov.add(m)
                    tipo = gm.para_texto(r[idx["Tipo de movimento"]])
                    aba = TIPO_PARA_ABA.get(tipo)
                    qtd = gm.para_numero(r[idx["Quantidade"]])
                    material, lote = gm.para_texto(r[idx["Material"]]), gm.para_texto(r[idx["Lote"]])
                    dep = gm.para_texto(r[i_dep]).upper() if i_dep is not None else ""
                    chave = classificar(cert_de(material, lote, "totais"))
                    if qtd is None:
                        continue
                    d.tipos_abs[tipo] += abs(qtd)
                    if chave is None and not lote:          # sem lote (ex.: bobinas 'B-...'): fora do Resumo, como antes
                        if aba:
                            d.nao_class[f"tipo {tipo}: linhas sem lote"] += 1
                        continue
                    if chave is None:                       # lote sem certificacao: NAO certificado + excecao
                        chave = "NC"
                        if aba or abs(qtd) >= 0.0005:
                            ex = d.excecoes[f"tipo {tipo}: lote '{lote[:2] or '?'}...' sem tipo de certificado"]
                            ex[0] += 1
                            ex[1] += abs(qtd)
                    d.por_tipo[tipo][dep][m][chave] += qtd
                    if aba:
                        d.n_mov += 1
                        d.movs[aba][m][(chave, material[:5])] += qtd
                        d.fonte[aba][m] += qtd

        if "Dados Estoques" in wb.sheetnames:
            it = wb["Dados Estoques"].iter_rows(values_only=True)
            idx = _indices(next(it, []))
            necess = ("Ano", "Mês", "Material", "Lote", "Peso (t)")
            if all(k in idx for k in necess):
                for r in it:
                    a, m = r[idx["Ano"]], num_mes.get(gm.norm(r[idx["Mês"]] or ""))
                    if not m or not isinstance(a, (int, float)):
                        continue
                    a = int(a)
                    slot = m if a == ano else (0 if (a == ano - 1 and m == 12) else None)
                    if slot is None:
                        continue
                    d.slots_est.add(slot)
                    peso = gm.para_numero(r[idx["Peso (t)"]])
                    material, lote = gm.para_texto(r[idx["Material"]]), gm.para_texto(r[idx["Lote"]])
                    chave = classificar(cert_de(material, lote, "estoques"))
                    d.n_est += 1
                    if peso is None:
                        continue
                    if chave is None and not lote:
                        d.nao_class["Estoques: linhas sem lote"] += 1
                        continue
                    if chave is None:
                        chave = "NC"
                        ex = d.excecoes[f"Estoques: lote '{lote[:2] or '?'}...' sem tipo de certificado"]
                        ex[0] += 1
                        ex[1] += abs(peso)
                    d.est[slot][(chave, material[:5])] += peso
                    d.fonte_est[slot] += peso
    finally:
        wb.close()
    return d


# ----------------------------------------------------------------------------
# ESTRUTURA DO MODELO (blocos por unidade e categorias)
# ----------------------------------------------------------------------------
def achar_blocos(ws):
    """[(nome_unidade, linha_ini, linha_fim)] a partir da coluna A."""
    marcas = [(r, txt(ws.cell(r, 1).value)) for r in range(8, ws.max_row + 1) if txt(ws.cell(r, 1).value)]
    rodape = lambda v: v.lower() in ("ke", "total ke") or v.lower().startswith("dados")
    fim_global = next((r for r, v in marcas if rodape(v)), ws.max_row + 1)      # a linha 'KE' encerra as unidades
    unid = [(r, v) for r, v in marcas if r < fim_global and v.lower() != "unidade"]
    return [(v, r, (unid[i + 1][0] if i + 1 < len(unid) else fim_global) - 1) for i, (r, v) in enumerate(unid)]


def eh_linha_de_formula(ws, r, ultima_col):
    """True se alguma celula de valor (E..ultima_col) tem formula de verdade (ex.: =SUM(...)).
    Numeros digitados como formula (=-6.028+3.014) nao contam. Identifica linhas de total
    mesmo quando o rotulo 'Total ...' esta faltando."""
    for c in range(5, ultima_col + 1):
        v = ws.cell(r, c).value
        if isinstance(v, str) and v.startswith("=") and not re.fullmatch(r"[\d.+\-*/() ]+", v[1:]):
            return True
    return False


def achar_categorias(ws, ini, fim, ultima_col=16):
    """({chave: [(linha, rotulo_D)]}, categoria_assumida) - NC = nao certificados; demais = chave do tipo FSC.
    Se a 1a categoria certificada estiver sem rotulo (so os Grupo Mat), ela e assumida como 'misto70'."""
    cats, atual, linhas, assumida = {}, None, [], False

    def fechar():
        nonlocal atual, linhas
        if atual is not None and atual not in cats:
            cats[atual] = linhas
        atual, linhas = None, []

    for r in range(ini, fim + 1):
        b, c, d = txt(ws.cell(r, 2).value), txt(ws.cell(r, 3).value), txt(ws.cell(r, 4).value)
        if c.lower().startswith("total"):                     # 'Total - Papeis Certificados': fim das categorias
            fechar()
            break
        if d.lower().startswith("total") or (atual is not None and eh_linha_de_formula(ws, r, ultima_col)):
            fechar()
            continue
        if atual is None:
            if gm.norm(b).startswith("papeis nao certificados"):
                atual = "NC"
            elif c and not c.startswith("="):
                k = chave_cert(c)
                if re.search(r"(misto|reciclado)", k):
                    atual = k
            elif d and "NC" in cats and len(cats) == 1:         # Grupo Mat sem titulo de categoria
                atual, assumida = "misto70", True
        if atual is not None:
            linhas.append((r, d))
    fechar()
    return cats, assumida


ROT_FORMULA = ("estoque inicial", "entrada", "consumo na producao", "transferencias realizadas",
               "transferencias recebidas", "estoque final", "consolidacao")


def extrair_codigos(rotulo):
    """'TMv 313/314' -> ({'313','314'}, set()) ; 'TMv 601/602 (DP01 e TOCO)' -> ({'601','602'}, {'DP01','TOCO'})."""
    up = rotulo.upper()
    tipos = set(re.findall(r"(?<![A-Z0-9])([A-Z]\d{2}|\d{3})(?![A-Z0-9])", up))
    deps = set(re.findall(r"\b(DP\d{2}|TOCO)\b", up))
    return tipos, deps


def achar_manuais(ws, ini, fim):
    """Linhas de 'outras movimentacoes' da Consolidacao MP por categoria:
    {chave: [{linha, rotulo, tipos, deps, motivo}]} (motivo != None = nao preenchivel automaticamente)."""
    cats, cat = {}, None
    for r in range(ini, fim + 1):
        b, c = txt(ws.cell(r, 2).value), txt(ws.cell(r, 3).value)
        nb = gm.norm(b)
        novo = None
        if nb.startswith("papeis nao certificados"):
            novo = "NC"
        elif nb.startswith("papeis certificados"):
            novo = chave_cert(re.sub(r"(?i)^pap[eé]is certificados", "", b))
        if novo is not None:
            cat = novo + ("#dup" if novo in cats else "")      # titulo repetido na mesma unidade: so o 1o bloco recebe dados
            cats[cat] = []
        if cat is None or not c:
            continue
        nc = gm.norm(c)
        if nc.startswith(ROT_FORMULA):
            continue
        tipos, deps = extrair_codigos(c)
        motivo = None
        if "psa" in nc and tipos & {"261", "262"}:
            motivo = "Apontamento PSA (261/262): falta a regra para separar do consumo"
        elif not tipos:
            motivo = "sem codigo de movimento no rotulo"
        cats[cat].append({"linha": r, "rotulo": c, "tipos": tipos, "deps": deps, "motivo": motivo})
    return cats


def ler_modelo(caminho):
    """Le a estrutura do modelo: unidades, categorias por aba e linhas do faturamento."""
    wb = load_workbook(caminho)                               # formulas como texto; so leitura
    try:
        faltam = [a for a in ABAS_MOV + [ABA_ESTOQUES, ABA_FATURAMENTO] if a not in wb.sheetnames]
        if faltam:
            raise ValueError("Esta nao parece ser a planilha de Resumo KE (faltam as abas: " + ", ".join(faltam) + ")")
        ano_m = re.search(r"(20\d{2})", txt(wb[ABA_RESUMO]["C2"].value)) if ABA_RESUMO in wb.sheetnames else None
        ano = int(ano_m.group(1)) if ano_m else None

        ref = achar_blocos(wb[ABA_RECEB])
        unidades = []
        for nome, _, _ in ref:
            m = re.search(r"\(([A-Za-z0-9]{3,5})\)", nome)
            unidades.append((nome, m.group(1).upper() if m else ""))
        estrut, assumidas = {}, []
        for aba in ABAS_MOV + [ABA_ESTOQUES]:
            ws = wb[aba]
            blocos = achar_blocos(ws)
            if len(blocos) != len(unidades):
                raise ValueError(f"A aba '{aba}' tem {len(blocos)} unidades e 'Recebimento Insumos' tem {len(unidades)}.")
            ultima = 17 if aba == ABA_ESTOQUES else 16          # Estoques usa Inicial + 12 meses (E..Q)
            lista = []
            for (nome_b, ini, fim) in blocos:
                cats, ass = achar_categorias(ws, ini, fim, ultima)
                lista.append(cats)
                if ass:
                    assumidas.append(f"{aba} / {nome_b}: categoria sem titulo assumida como 'FSC Misto 70%'")
            estrut[aba] = lista
        # faturamento: linhas por secao/rotulo
        fat, fat_val = [], {}
        ws = wb[ABA_FATURAMENTO]
        blocos = achar_blocos(ws)
        if len(blocos) != len(unidades):
            raise ValueError(f"A aba 'Faturamento' tem {len(blocos)} unidades e 'Recebimento Insumos' tem {len(unidades)}.")
        for _, ini, fim in blocos:
            sec, lin = "", []
            for r in range(ini, fim + 1):
                if txt(ws.cell(r, 2).value):
                    sec = txt(ws.cell(r, 2).value)
                c = txt(ws.cell(r, 3).value)
                formula = txt(ws.cell(r, 4).value).startswith("=")
                if c and not formula:
                    lin.append((r, sec, c))
                    vals = {}
                    for m in range(1, 13):
                        v = ws.cell(r, 3 + m).value
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            vals[m] = float(v)
                    fat_val[r] = vals
            fat.append(lin)
        cons = None
        if ABA_CONS in wb.sheetnames:
            wsc = wb[ABA_CONS]
            bl = achar_blocos(wsc)
            if len(bl) == len(unidades):
                cons = [achar_manuais(wsc, ini, fim) for _, ini, fim in bl]
        return {"ano": ano, "unidades": unidades, "estrut": estrut, "fat": fat, "fat_val": fat_val, "cons": cons, "assumidas": assumidas}
    finally:
        wb.close()


# ----------------------------------------------------------------------------
# EDITOR DE XLSX (altera so as celulas pedidas, direto no XML)
# ----------------------------------------------------------------------------
ROW_RE = re.compile(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', re.S)
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)


class EditorXlsx:
    def __init__(self, caminho):
        with zipfile.ZipFile(caminho) as z:
            self.info = z.infolist()
            self.dados = {i.filename: z.read(i.filename) for i in self.info}
        wb = self.dados["xl/workbook.xml"].decode("utf8")
        rels = self.dados["xl/_rels/workbook.xml.rels"].decode("utf8")
        alvo = {}
        for m in re.finditer(r'<Relationship\b[^>]*>', rels):
            rid = re.search(r'Id="([^"]+)"', m.group(0)).group(1)
            tgt = re.search(r'Target="([^"]+)"', m.group(0)).group(1)
            alvo[rid] = tgt
        self.abas = {}
        for m in re.finditer(r'<sheet\b[^>]*>', wb):
            nome = re.search(r'name="([^"]+)"', m.group(0)).group(1)
            nome = nome.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'")
            rid = re.search(r'r:id="([^"]+)"', m.group(0)).group(1)
            t = alvo[rid].lstrip("/")
            self.abas[nome] = t if t.startswith("xl/") else "xl/" + t
        self.edits = defaultdict(lambda: defaultdict(dict))     # aba -> linha -> col -> (tipo, valor)
        self.pulados = []                                       # celulas com formula (nao alteradas)
        self.removeu_formula = False

    def numero(self, aba, col, linha, v):
        self.edits[aba][linha][col] = ("n", v)

    def texto(self, aba, col, linha, s):
        self.edits[aba][linha][col] = ("s", s)

    def limpar(self, aba, col, linha):
        self.edits[aba][linha].setdefault(col, ("c", None))

    # --- aplica as edicoes de uma aba
    def _linha(self, aba, xml_linha, nlinha, cols):
        m = re.match(r"(<row\b[^>]*?)(/>|>)(.*?)(</row>)?$", xml_linha, re.S)
        cabeca, miolo = m.group(1), (m.group(3) if m.group(2) == ">" else "")
        celulas = [(col_indice(c.group(1)), c) for c in CELL_RE.finditer(miolo)]
        novas = {}
        for col, (tipo, v) in cols.items():
            existente = next((c for ci, c in celulas if ci == col), None)
            estilo = ""
            if existente is not None:
                inner = existente.group(4) or ""
                if "<f" in inner:
                    ft = re.search(r"<f\b[^>]*>(.*?)</f>", inner, re.S)
                    if ft and re.fullmatch(r"[\d.+\-*/() ]+", ft.group(1)):    # ex.: =-6.028+3.014 (numero digitado)
                        self.removeu_formula = True
                    else:
                        self.pulados.append((aba, f"{col_letras(col)}{nlinha}"))
                        continue
                sm = re.search(r'\ss="(\d+)"', existente.group(3))
                estilo = f' s="{sm.group(1)}"' if sm else ""
            ref = f"{col_letras(col)}{nlinha}"
            if tipo == "n":
                x = f'<c r="{ref}"{estilo}><v>{repr(float(arred(v)))}</v></c>'
            elif tipo == "s":
                x = f'<c r="{ref}"{estilo} t="inlineStr"><is><t>{escape(v)}</t></is></c>'
            else:
                x = f'<c r="{ref}"{estilo}/>'
            novas[col] = x
        partes = {ci: c.group(0) for ci, c in celulas}
        partes.update(novas)
        corpo = "".join(partes[k] for k in sorted(partes))
        return f"{cabeca}>{corpo}</row>"

    def aplicar(self):
        for aba, linhas in self.edits.items():
            caminho = self.abas[aba]
            xml = self.dados[caminho].decode("utf8")
            existentes = set()

            def troca(m):
                n = int(m.group(1))
                existentes.add(n)
                return self._linha(aba, m.group(0), n, linhas[n]) if n in linhas else m.group(0)

            xml = ROW_RE.sub(troca, xml)
            for n in sorted(set(linhas) - existentes):          # linhas que nao existiam no XML
                nova = self._linha(aba, f'<row r="{n}"/>', n, linhas[n])
                prox = next((int(m.group(1)) for m in ROW_RE.finditer(xml) if int(m.group(1)) > n), None)
                if prox is None:
                    xml = xml.replace("</sheetData>", nova + "</sheetData>", 1)
                else:
                    xml = xml.replace(f'<row r="{prox}"', nova + f'<row r="{prox}"', 1)
            self.dados[caminho] = xml.encode("utf8")
        if self.removeu_formula and "xl/calcChain.xml" in self.dados:     # o Excel recria a cadeia de calculo sozinho
            del self.dados["xl/calcChain.xml"]
            self.info = [i for i in self.info if i.filename != "xl/calcChain.xml"]
            ct = self.dados["[Content_Types].xml"].decode("utf8")
            self.dados["[Content_Types].xml"] = re.sub(r'<Override[^>]*calcChain[^>]*/>', "", ct).encode("utf8")
            rl = self.dados["xl/_rels/workbook.xml.rels"].decode("utf8")
            self.dados["xl/_rels/workbook.xml.rels"] = re.sub(r'<Relationship[^>]*calcChain[^>]*/>', "", rl).encode("utf8")
        # forca o Excel a recalcular todas as formulas ao abrir
        wb = self.dados["xl/workbook.xml"].decode("utf8")
        if "<calcPr" in wb:
            if "fullCalcOnLoad" not in wb:
                wb = re.sub(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', wb, count=1)
        else:
            wb = wb.replace("</sheets>", '</sheets><calcPr fullCalcOnLoad="1"/>', 1)
        self.dados["xl/workbook.xml"] = wb.encode("utf8")

    def salvar(self, destino):
        self.aplicar()
        tmp = Path(str(destino) + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for i in self.info:
                z.writestr(i.filename, self.dados[i.filename])
        tmp.replace(destino)


# ----------------------------------------------------------------------------
# PREENCHIMENTO
# ----------------------------------------------------------------------------
def atribuir_linhas(linhas, demanda, eh_nc):
    """Decide em que linha cada Grupo Mat fica. linhas=[(r, rotulo)], demanda={grupo: total}.
    Devolve ({grupo: linha}, {linha: rotulo_novo}, [grupos_que_nao_couberam])."""
    por_rotulo = {rot: r for r, rot in linhas if rot}
    livres = [r for r, rot in linhas if not rot]
    mapa, novos, sobra = {}, {}, []
    ordem = sorted(demanda, key=lambda g: -abs(demanda[g]))
    for g in sorted(ordem, key=lambda g: (g not in por_rotulo, ordem.index(g))):
        if g in por_rotulo:
            mapa[g] = por_rotulo[g]
        elif livres:
            r = livres.pop(0)
            mapa[g], novos[r] = r, g
        else:
            sobra.append(g)
    if sobra and eh_nc and linhas:                            # nao certificados: junta o excedente em "Outros"
        ult = max(r for r, _ in linhas)
        r_out = ult if not por_rotulo.get("Outros") else por_rotulo["Outros"]
        novos[r_out] = "Outros"
        for g in [g for g, r in mapa.items() if r == r_out] + sobra:
            mapa[g] = r_out
        sobra = []
    return mapa, novos, sobra


def preencher_unidade(ed, aba, estrut_unid, valores_por_mes, col_do_mes, nome_unid, avisos):
    """valores_por_mes: {mes_ou_slot: {(chave, grupo): t}}. Limpa e grava as colunas desses meses."""
    # 1) para cada categoria, decide as linhas dos grupos (considerando todos os meses)
    demanda = defaultdict(lambda: defaultdict(float))
    for vals in valores_por_mes.values():
        for (chave, grupo), v in vals.items():
            demanda[chave][grupo] += v
    mapas = {}
    for chave, dem in demanda.items():
        if chave not in estrut_unid:
            avisos.append(f"{nome_unid} / {aba}: categoria '{chave}' nao existe no modelo "
                          f"({sum(abs(v) for v in dem.values()):.3f} t nao lancadas)")
            continue
        mapa, novos, sobra = atribuir_linhas(estrut_unid[chave], dem, chave == "NC")
        for r, rot in novos.items():
            ed.texto(aba, 4, r, rot)
        if sobra:
            avisos.append(f"{nome_unid} / {aba} / {chave}: sem linha livre para {', '.join(sobra)} - inclua linhas no modelo")
        mapas[chave] = mapa
    # 2) limpa e grava cada mes
    colocado = {}
    for mes, vals in valores_por_mes.items():
        col = col_do_mes(mes)
        for linhas in estrut_unid.values():
            for r, _ in linhas:
                ed.limpar(aba, col, r)
        soma_linha = defaultdict(float)
        for (chave, grupo), v in vals.items():
            r = mapas.get(chave, {}).get(grupo)
            if r is not None:
                soma_linha[r] += v
        for r, v in soma_linha.items():
            ed.numero(aba, col, r, v)
        colocado[mes] = sum(soma_linha.values())
    return colocado


def preencher_consolidacao(ed, cons, d, nome_u, avisos):
    """Preenche as linhas de outras movimentacoes da Consolidacao MP. Devolve quantas celulas escreveu."""
    usados, n, manuais = set(), 0, []
    for chave, itens in cons.items():
        if chave.endswith("#dup"):
            continue
        feitos = []
        for it in itens:
            if it["motivo"]:
                manuais.append(f"'{it['rotulo']}' ({chave})")
                continue
            conflito = next((f for f in feitos if f["tipos"] & it["tipos"]
                             and (not f["deps"] or not it["deps"] or f["deps"] & it["deps"])), None)
            if conflito:
                avisos.append(f"{nome_u} / Consolidação / {chave}: a linha '{it['rotulo']}' repete os tipos de "
                              f"'{conflito['rotulo']}' - ficou para preenchimento manual")
                continue
            feitos.append(it)
            usados |= it["tipos"]
            for m in d.meses_mov:
                v = d.soma(it["tipos"], it["deps"], m, chave)
                if abs(v) >= 0.0005:
                    ed.numero(ABA_CONS, 3 + m, it["linha"], v)
                    n += 1
                else:
                    ed.limpar(ABA_CONS, 3 + m, it["linha"])
    if manuais:
        avisos.append(f"{nome_u} / Consolidação: {len(manuais)} linha(s) para preencher à mão "
                      f"(ex.: {', '.join(manuais[:2])})")
    # categorias com movimento mas sem bloco na consolidacao
    cats_dados = {c for t, deps in d.por_tipo.items() if t in usados for meses in deps.values()
                  for mm in meses.values() for c in mm}
    for c in sorted(cats_dados - {k for k in cons if not k.endswith("#dup")}):
        avisos.append(f"{nome_u} / Consolidação: categoria '{c}' tem movimentos mas nao ha bloco para ela")
    # tipos de movimento que nao entram em nenhuma linha (aparecem como diferenca na consolidacao)
    mapeados = set(TIPO_PARA_ABA) | usados
    soltos = [(t, v) for t, v in d.tipos_abs.most_common() if t not in mapeados and v >= 0.0005]
    if soltos:
        avisos.append(f"{nome_u} / Consolidação: tipos sem linha (viram diferença): "
                      + ", ".join(f"{t} ({v:.1f} t)" for t, v in soltos[:6]))
    sem_regra = regras.tmvs_sem_regra(t for t, v in d.tipos_abs.most_common() if v >= 0.0005)
    if sem_regra:
        avisos.append(f"EXCEÇÃO {nome_u}: TMv sem regra aprovada em parametros/tmvs_ke.csv: "
                      + ", ".join(f"{t} ({d.tipos_abs[t]:.1f} t)" for t in sem_regra)
                      + " - classifique antes de publicar o Resumo")
    return n


def achar_unidade(centro, unidades):
    cod = CENTRO_PARA_UNIDADE.get(centro.upper(), centro.upper())
    for i, (_, c) in enumerate(unidades):
        if c == cod:
            return i
    return None


# ----------------------------------------------------------------------------
# FATURAMENTO (formato simples)
# ----------------------------------------------------------------------------
def ler_faturamento(caminho):
    """Devolve lista de (centro, ano, mes, item, toneladas) ou None se o arquivo nao for desse formato."""
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        it = ws.iter_rows(values_only=True)
        cab = [gm.norm(c) if c is not None else "" for c in next(it, [])]
        ach = lambda *nomes: next((i for i, c in enumerate(cab) if c in nomes), None)
        i_c, i_a, i_m = ach("centro", "unidade", "planta"), ach("ano"), ach("mes")
        i_i, i_t = ach("item", "produto"), ach("toneladas", "peso", "t", "faturamento t", "quantidade")
        if None in (i_c, i_a, i_m, i_i, i_t):
            return None
        nm = {gm.norm(m): k for k, m in enumerate(gm.MESES, 1)}
        out = []
        for r in it:
            mes = r[i_m] if isinstance(r[i_m], (int, float)) else nm.get(gm.norm(r[i_m] or ""))
            v = gm.para_numero(r[i_t])
            if r[i_c] and r[i_a] and mes and v is not None and r[i_i]:
                out.append((txt(r[i_c]).upper(), int(r[i_a]), int(mes), txt(r[i_i]), v))
        return out
    finally:
        wb.close()


def linha_do_item(item, linhas_fat):
    """Escolhe a linha do bloco de faturamento para o texto do item. Devolve (linha, grupo) ou None."""
    n = gm.norm(item)
    pre = " pre" in f" {n}"
    for prod, sec_b in (("embalagens", "embalagens"), ("chapas", "chapas")):
        if n.startswith(prod + " "):
            if not set(n.split()[1:]) <= {"nao", "certificado", "certificada"}:
                continue                                       # ex.: 'Chapas Desclassificadas' nao e 'Chapas - Certificado'
            nao = "nao" in n.split()
            alvo = "faturamento nao certificado" if nao else "faturamento certificado"
            for r, sec, c in linhas_fat:
                if gm.norm(sec) == sec_b and gm.norm(c) == alvo:
                    return r, sec_b
    for r, sec, c in linhas_fat:
        cn = gm.norm(c)
        if gm.norm(sec) in ("embalagens", "chapas"):
            continue
        if cn == n or (n.startswith("psa n") and cn.startswith("psa n") and (" pre" in f" {cn}") == pre):
            return r, None
    return None


# ----------------------------------------------------------------------------
# PROCESSO PRINCIPAL
# ----------------------------------------------------------------------------
# ----------------------------------------------------------------------------
# FATURAMENTO - export do BI Analyzer ("Volume Faturado")
# ----------------------------------------------------------------------------
# Mesma logica do consolidar_faturamento_fsc.py: aba "Table", cabecalho achado pelos 13 campos
# de dimensao e as 9 colunas numericas logo depois de "Composicao do Papel", na ordem
# Peso/Qtde/Area de N, de S e de #. Aqui: S = certificado, N = nao certificado.
BI_DIMENSOES = {
    "ano": ["Ano Faturamento"], "mes": ["Mes Faturamento"],
    "local": ["Local", "Unidade", "Unidade de Faturamento"],
    "cliente": ["Cliente Faturamento", "Cliente"],
    "grupo_cliente": ["Grupo Cliente Faturamento", "Grp Cliente Fatur", "Grp. Cliente Fatur."],
    "fe": ["Nr da FE", "Numero da FE", "No da FE"],
    "referencia": ["Referencia", "Referencia do Cliente"],
    "grupo_produtos": ["Grupo de Produtos", "Grupo Produtos"],
    "tipo_docto": ["Tipo Docto", "Tipo Documento", "Tipo de Documento"],
    "dt_fat": ["Dt Faturamento", "Data Faturamento", "Data do Faturamento"],
    "nf": ["Nr NF", "Numero NF", "Numero da Nota Fiscal", "No NF"],
    "pedido": ["Nr do Pedido", "Numero do Pedido", "No do Pedido"],
    "composicao": ["Composicao do Papel", "Certif FSC", "Certif. FSC", "Certf FSC", "Certf. FSC"],
}
BI_MAPA = {gm.norm(v): k for k, vs in BI_DIMENSOES.items() for v in vs}
BI_MESES = {"JAN": 1, "FEV": 2, "MAR": 3, "ABR": 4, "MAI": 5, "JUN": 6,
            "JUL": 7, "AGO": 8, "SET": 9, "OUT": 10, "NOV": 11, "DEZ": 12}
BI_LINHAS_TITULO_MAX = 40
# Grupos de produtos do BI que NAO entram em Embalagens/Chapas (vem de outra fonte, a ZS69)
GRUPOS_IGNORAR = ("refile", "tubete", "psa", "apara")
# Se o texto da coluna "Local" nao casar com nenhuma unidade, mapeie aqui: {"texto do local": "CODIGO"}
LOCAL_PARA_UNIDADE = {}


def resolver_unidade(texto, unidades):
    """Descobre a unidade do Resumo a partir de um codigo ou nome de local. Devolve o indice ou None."""
    t = txt(texto)
    if not t:
        return None
    n = gm.norm(t)
    cod = LOCAL_PARA_UNIDADE.get(t) or LOCAL_PARA_UNIDADE.get(n) or CENTRO_PARA_UNIDADE.get(t.upper(), t.upper())
    for i, (_, c) in enumerate(unidades):
        if c and c == str(cod).upper():
            return i
    for i, (_, c) in enumerate(unidades):                          # codigo dentro do texto ("KE ITA1")
        if c and re.search(rf"\b{re.escape(c.lower())}\b", n):
            return i
    cand = []
    for i, (nome, _) in enumerate(unidades):                       # nome da unidade dentro do texto
        base = gm.norm(re.sub(r"\(.*?\)", "", nome))
        if base and re.search(rf"\b{re.escape(base)}\b", n):
            cand.append((len(base), -i, i))
    return max(cand)[2] if cand else None


def _num_bi(v):
    """Aceita numero do Excel ou texto ('1234.56', '1.234,56', '1,234.56'); vazio/traco = 0."""
    if v is None or isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return 0.0 if v != v else float(v)
    t = str(v).strip()
    if t in ("", "-", "—", "nan", "None", "NaT"):
        return 0.0
    if "." in t and "," in t:
        t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
    elif "," in t:
        t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return 0.0


def ler_faturamento_bi(caminho):
    """Le um export do BI Analyzer (ou o consolidado gerado pelo consolidar_faturamento_fsc.py).
    Devolve {(local, ano, mes, grupo_de_produtos): [peso_N, peso_S, peso_#]} ou None se nao reconhecer."""
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        melhor = (0, None, None, None)
        for ws in wb.worksheets:                                   # a aba de dados (normalmente 'Table')
            topo = [list(r) for r in ws.iter_rows(min_row=1, max_row=BI_LINHAS_TITULO_MAX, values_only=True)]
            for i, lin in enumerate(topo):
                mapa = {}
                for j, c in enumerate(lin):
                    k = BI_MAPA.get(gm.norm(c)) if c is not None else None
                    if k and k not in mapa:
                        mapa[k] = j
                if len(mapa) > melhor[0]:
                    melhor = (len(mapa), ws.title, i, mapa)
        pontos, aba, i_cab, mapa = melhor
        if pontos < 6 or not {"ano", "mes", "local", "composicao"} <= set(mapa):
            return None
        base = mapa["composicao"] + 1                              # 9 colunas numericas apos a composicao
        col_n, col_s, col_h = base, base + 3, base + 6             # Peso N, Peso S, Peso #
        get = lambda r, j: r[j] if j is not None and j < len(r) else None
        regs = defaultdict(lambda: [0.0, 0.0, 0.0])
        for r in wb[aba].iter_rows(min_row=i_cab + 2, values_only=True):
            ano, mes = get(r, mapa["ano"]), get(r, mapa["mes"])
            if isinstance(ano, str) and ano.strip().isdigit():       # o BI exporta o ano como texto ('2026')
                ano = int(ano.strip())
            if not isinstance(ano, (int, float)) or not 2000 <= ano <= 2100:
                continue                                           # linhas de total ('Result.global')
            m = BI_MESES.get(txt(mes).upper()[:3]) if not isinstance(mes, (int, float)) else int(mes)
            if not m or not 1 <= m <= 12 or txt(mes).upper().startswith("RESULT"):
                continue                                           # linhas de total ('Resultado')
            chave = (txt(get(r, mapa["local"])), int(ano), m, txt(get(r, mapa.get("grupo_produtos"))))
            acc = regs[chave]
            acc[0] += _num_bi(get(r, col_n))
            acc[1] += _num_bi(get(r, col_s))
            acc[2] += _num_bi(get(r, col_h))
        return dict(regs)
    finally:
        wb.close()


def registros_bi(caminho, unidades, avisos):
    """Converte o export do BI em registros (i_unidade, ano, mes, item, toneladas) ou None."""
    regs = ler_faturamento_bi(caminho)
    if regs is None:
        return None
    saida = []
    sem_unidade, grupos, ignorados, nao_atrib = Counter(), Counter(), Counter(), 0.0
    for (local, a, m, grupo), (n, s_, h) in regs.items():
        i = resolver_unidade(local, unidades)
        if i is None:
            sem_unidade[local or "(vazio)"] += n + s_
            continue
        g = gm.norm(grupo)
        if any(x in g for x in GRUPOS_IGNORAR):
            ignorados[grupo] += n + s_
            continue
        sec = "Chapas" if "chapa" in g else "Embalagens"
        grupos[(grupo or "(sem grupo)", sec)] += n + s_
        nao_atrib += h
        saida.append((i, a, m, f"{sec} - Certificado", s_))
        saida.append((i, a, m, f"{sec} - Não Certificado", n))
    print("  Grupos de produtos -> secao do Resumo: "
          + "; ".join(f"{g} -> {sec} ({v:.1f} t)" for (g, sec), v in grupos.most_common(8)))
    for loc, v in sem_unidade.most_common(5):
        avisos.append(f"Faturamento: local '{loc}' ({v:.1f} t) nao corresponde a nenhuma unidade - "
                      f"ajuste LOCAL_PARA_UNIDADE no gerar_resumo.py")
    if ignorados:
        avisos.append("Faturamento: grupos ignorados (vem da ZS69): "
                      + ", ".join(f"{g} ({v:.1f} t)" for g, v in ignorados.most_common(4)))
    if nao_atrib > 0.0005:
        avisos.append(f"Faturamento: {nao_atrib:.1f} t estao na coluna '#' (certificacao nao atribuida) e nao foram lancadas")
    return saida


def aplicar_faturamento(ed, info, unidades, ano, arquivos, avisos, saida_dir=None):
    """Preenche a aba Faturamento. Devolve o numero de celulas escritas."""
    nfat = 0
    for f in arquivos:
        f = Path(f)
        if f.suffix.lower() == ".txt":
            regs, origem = registros_zs69(f, info, unidades, ano, avisos, saida_dir), "ZS69"
            if regs is None:
                avisos.append(f"{f.name}: nao reconheci como ZS69")
                continue
        else:
            regs, origem = registros_bi(f, unidades, avisos), "BI Analyzer"
        if regs is None:                                           # formato simples
            simples = ler_faturamento(f)
            if simples is None:
                avisos.append(f"{f.name}: nao reconheci como arquivo de faturamento (BI Analyzer ou formato simples)")
                continue
            regs, origem = [], "formato simples"
            for centro, a, m, item, v in simples:
                i = resolver_unidade(centro, unidades)
                if i is None:
                    avisos.append(f"Faturamento: centro/unidade '{centro}' nao encontrado no Resumo")
                    continue
                regs.append((i, a, m, item, v))
        print(f"\n--- Faturamento ({origem}): {f.name} ({len(regs)} registros) ---")
        por_unid = defaultdict(lambda: defaultdict(float))
        for i, a, m, item, v in regs:
            if a != ano:
                continue
            achado = linha_do_item(item, info["fat"][i])
            if achado is None:
                avisos.append(f"Faturamento: item '{item}' sem linha correspondente em {unidades[i][0]}")
                continue
            r, prod = achado
            por_unid[(i, r, m)][prod] += v
        meses_por_unid = defaultdict(set)
        for (i, r, m) in por_unid:
            meses_por_unid[i].add(m)
        for (i, r, m), d_ in por_unid.items():
            ed.numero(ABA_FATURAMENTO, 3 + m, r, sum(d_.values()))
            nfat += 1
        for i, meses in meses_por_unid.items():                    # 'Faturamento Geral' = nao certificado + certificado
            lin = {(sec, gm.norm(c)): r for r, sec, c in info["fat"][i]}
            for prod in ("Embalagens", "Chapas"):
                rn, rc, rg = (lin.get((prod, k)) for k in ("faturamento nao certificado", "faturamento certificado", "faturamento geral"))
                if rg is None:
                    continue
                for m in meses:
                    if any(ii == i and mm == m and r in (rn, rc) for (ii, r, mm) in por_unid):
                        tot = sum(v for (ii, r, mm), d_ in por_unid.items() if ii == i and mm == m and r in (rn, rc) for v in d_.values())
                        ed.numero(ABA_FATURAMENTO, 3 + m, rg, tot)
        for i in sorted(meses_por_unid):
            print(f"  {unidades[i][0]}: " + ", ".join(gm.MESES[m - 1] for m in sorted(meses_por_unid[i])))
    return nfat


# ----------------------------------------------------------------------------
# FATURAMENTO - ZS69 (txt do SAP): Refile / PSA / Aparas / Tubetes ("Outros")
# ----------------------------------------------------------------------------
# Posicoes das colunas (inicio, fim) no txt da ZS69
ZS69_COLUNAS = {"Grupo Produto": (113, 120), "Peso Líquido": (158, 172), "Unid Med": (186, 190),
                "Qtde OV": (197, 212), "Un Med OV": (212, 219)}
RE_DATA = re.compile(r"^\d{2}\.\d{2}\.\d{4}\s+\d{2}:\d{2}:\d{2}")
RE_CONT = re.compile(r"^\s{10,}\d{2}:\d{2}:\d{2}")
RE_CENTRO = re.compile(r"^Centro:\s*(\S+)", re.I)
ZS69_PARA_TONELADA = {"TO": 1.0, "T": 1.0, "TON": 1.0, "KG": 0.001, "KGM": 0.001}
ARQ_MAPEAMENTO_ZS69 = "mapeamento_zs69.json"


def _campo(linha, nome):
    a, b = ZS69_COLUNAS[nome]
    return linha[a:b].strip()


def ler_zs69(caminho):
    """Le o txt da ZS69. Devolve {(centro, ano, mes, grupo): toneladas} ou None se nao reconhecer."""
    try:
        linhas = Path(caminho).read_text(encoding="latin-1", errors="replace").splitlines()
    except OSError:
        return None
    centro, data, tot, achou = "", None, defaultdict(float), False
    for lin in linhas:
        mc = RE_CENTRO.match(lin.strip())
        if mc:
            # o cabeçalho (com "Centro:") se repete a cada página: só zera a data se o centro mudou
            if mc.group(1).upper() != centro:
                centro, data = mc.group(1).upper(), None
            continue
        if "total" in lin.lower():
            # "Total do Dia" não zera a data: depois de uma quebra de página a mesma data continua sem
            # ser repetida (5 linhas de BE01 em set/26 se perdiam assim). Só o total do centro zera.
            if "centro" in lin.lower() or "organiza" in lin.lower():
                data = None
            continue
        md = RE_DATA.match(lin)
        if md:
            d, m, a = lin[:10].split(".")
            data = (int(a), int(m))
        elif not RE_CONT.match(lin):
            continue
        if data is None or not centro:
            continue
        grupo = _campo(lin, "Grupo Produto")
        # Peso Líquido embarcado. A "Qtd Ordem" é a quantidade da ORDEM de venda inteira (ex.: 1.800 t numa
        # carga de 18 t) e não pode ser somada: conferido com o Resumo manual de jun/26 (BE01 ARA = 1.139,010 t).
        qtd, un = _num_bi(_campo(lin, "Peso Líquido")), _campo(lin, "Unid Med").upper()
        fator = ZS69_PARA_TONELADA.get(un)
        if not grupo or not qtd or fator is None:
            continue
        achou = True
        tot[(centro, data[0], data[1], grupo.upper())] += qtd * fator
    return dict(tot) if achou else None


def rotulo_generico(rotulo, unidades):
    """'PSA-N-ITA1 (Pré)' -> 'PSA-N (Pré)': tira o codigo da unidade do rotulo."""
    cods = [c for _, c in unidades if c]
    t = re.sub(r"[-\s]*\b(?:%s)\b" % "|".join(map(re.escape, cods)), "", rotulo, flags=re.I) if cods else rotulo
    return re.sub(r"\s+", " ", t).strip()


def aprender_mapeamento(totais, info, unidades, ano, mapa):
    """Descobre grupo ZS69 -> linha de 'Outros' comparando os totais com valores ja digitados no modelo."""
    votos = defaultdict(Counter)
    for (centro, a, m, g), t in totais.items():
        i = resolver_unidade(centro, unidades)
        if i is None or a != ano or g in mapa or abs(t) < 0.0005:
            continue
        for r, sec, c in info["fat"][i]:
            if gm.norm(sec) in ("embalagens", "chapas"):
                continue
            v = info["fat_val"].get(r, {}).get(m)
            if v is not None and abs(v - t) <= 0.0015:
                votos[g][rotulo_generico(c, unidades)] += 1
    for g, c in votos.items():
        ranking = c.most_common()
        n1, n2 = ranking[0][1], (ranking[1][1] if len(ranking) > 1 else 0)
        if n1 >= 2 and n1 >= 2 * n2:
            mapa[g] = ranking[0][0]
            print(f"  ZS69: grupo {g} -> '{ranking[0][0]}' (aprendido por {n1} coincidencias com valores do modelo)")


def registros_zs69(caminho, info, unidades, ano, avisos, saida_dir=None):
    """Converte a ZS69 em registros (i_unidade, ano, mes, rotulo_da_linha, t) ou None."""
    totais = ler_zs69(caminho)
    if totais is None:
        return None
    arq = Path(saida_dir) / ARQ_MAPEAMENTO_ZS69 if saida_dir else None
    mapa = {}
    if arq and arq.exists():
        try:
            mapa = {k.upper(): v for k, v in json.loads(arq.read_text(encoding="utf8")).items() if v}
        except (OSError, ValueError):
            avisos.append(f"{ARQ_MAPEAMENTO_ZS69} ilegivel - ignorado")
    antes = dict(mapa)
    aprender_mapeamento(totais, info, unidades, ano, mapa)
    sem, saida = Counter(), []
    for (centro, a, m, g), t in totais.items():
        i = resolver_unidade(centro, unidades)
        if i is None:
            sem[f"centro {centro}"] += t
            continue
        alvo = mapa.get(g)
        if not alvo:
            sem[g] += t
            continue
        linha = next((c for r, sec, c in info["fat"][i] if gm.norm(sec) not in ("embalagens", "chapas")
                      and gm.norm(rotulo_generico(c, unidades)) == gm.norm(alvo)), None)
        if linha is None:
            avisos.append(f"ZS69: '{alvo}' (grupo {g}) nao existe em {unidades[i][0]}")
            continue
        saida.append((i, a, m, linha, t))
    if arq and (mapa != antes or (sem and not arq.exists())):
        modelo = dict(mapa)
        for g in sem:
            if not g.startswith("centro "):
                modelo.setdefault(g, "")
        try:
            arq.parent.mkdir(parents=True, exist_ok=True)
            arq.write_text(json.dumps(modelo, ensure_ascii=False, indent=2), encoding="utf8")
        except OSError:
            pass
    for g, v in sem.most_common(6):
        if g.startswith("centro "):
            avisos.append(f"ZS69: {g} ({v:.1f} t) nao corresponde a nenhuma unidade do Resumo")
        else:
            avisos.append(f"ZS69: grupo {g} ({v:.1f} t) sem linha definida - preencha em saida/{ARQ_MAPEAMENTO_ZS69} "
                          f"(ex.: \"{g}\": \"Aparas Proprias KE (Refile KE)\") e rode de novo")
    return saida


def eh_modelo(caminho):
    try:
        wb = load_workbook(caminho, read_only=True)
        ok = ABA_RECEB in wb.sheetnames and ABA_ESTOQUES in wb.sheetnames and ABA_FATURAMENTO in wb.sheetnames
        wb.close()
        return ok
    except Exception:
        return False


def gerar(modelo, saida_dir, faturamentos=()):
    """Gera o Resumo preenchido. Devolve o caminho do arquivo gerado (ou None)."""
    saida_dir = Path(saida_dir)
    modelo = Path(modelo)
    print(f"Modelo: {modelo.name}")
    info = ler_modelo(modelo)
    unidades = info["unidades"]
    ano = info["ano"] or dt.date.today().year
    print(f"Ano do resumo: {ano} | unidades no modelo: {len(unidades)}")

    movs = gm.centros_existentes(saida_dir)
    if not movs:
        print(f"[ERRO ] Nenhuma planilha 'Movs - <centro> Atualizado.xlsx' encontrada em {saida_dir}.\n"
              f"        Gere as planilhas Movs antes (paginas Atualizar / Criar).")
        return None

    if info.get("cons") is None:
        print(f"[AVISO] aba '{ABA_CONS}' nao encontrada ou com numero de unidades diferente - consolidacao nao atualizada")
    ed = EditorXlsx(modelo)
    avisos, usadas, n_conf = list(info.get("assumidas", [])), [], 0
    for centro, caminho in sorted(movs.items()):
        i = achar_unidade(centro, unidades)
        print(f"\n--- Centro {centro} ({caminho.name}) ---")
        if i is None:
            print(f"[AVISO] centro {centro} nao corresponde a nenhuma unidade do Resumo - ignorado. "
                  f"Se for o mesmo que uma unidade com outro codigo, inclua o codigo em parametros/centros_apelidos.csv.")
            continue
        nome_u = unidades[i][0]
        print(f"  Unidade no Resumo: {nome_u}")
        try:
            d = ler_dados_centro(caminho, ano)
        except Exception as e:
            print(f"[ERRO ] nao consegui ler {caminho.name}: {e}")
            continue
        if d.outros_anos:
            print(f"  (linhas de outros anos ignoradas: {dict(d.outros_anos)})")
        for motivo, n in d.nao_class.most_common(4):
            avisos.append(f"{nome_u}: {n} linha(s) fora do Resumo - {motivo}")
        for motivo, (n, t) in sorted(d.excecoes.items(), key=lambda kv: -kv[1][1])[:5]:
            avisos.append(f"EXCEÇÃO {nome_u}: {n} linha(s), {t:.3f} t - {motivo}; lançadas como NÃO CERTIFICADO")
        if not d.meses_mov and not d.slots_est:
            print(f"  Sem dados de {ano} nesta planilha.")
            continue
        usadas.append(centro)
        for aba in ABAS_MOV:
            vals = {m: dict(d.movs[aba].get(m, {})) for m in d.meses_mov}
            col = preencher_unidade(ed, aba, info["estrut"][aba][i], vals, lambda m: 4 + m, nome_u, avisos)
            for m in d.meses_mov:
                n_conf += 1
                dif = d.fonte[aba].get(m, 0.0) - col.get(m, 0.0)
                if abs(dif) > 0.0015:
                    avisos.append(f"DIFERENÇA {nome_u} / {aba} / {gm.MESES[m - 1]}: origem x Resumo = {dif:+.3f} t")
        vals_e = {s: dict(d.est.get(s, {})) for s in d.slots_est}
        col = preencher_unidade(ed, ABA_ESTOQUES, info["estrut"][ABA_ESTOQUES][i], vals_e, lambda s: 5 + s, nome_u, avisos)
        for sl in d.slots_est:
            n_conf += 1
            dif = d.fonte_est.get(sl, 0.0) - col.get(sl, 0.0)
            if abs(dif) > 0.0015:
                avisos.append(f"DIFERENÇA {nome_u} / Estoques / {'Inicial' if sl == 0 else gm.MESES[sl - 1]}: "
                              f"origem x Resumo = {dif:+.3f} t")
        if info.get("cons") is not None:
            ncel = preencher_consolidacao(ed, info["cons"][i], d, nome_u, avisos)
            print(f"  Consolidação MP: {ncel} celulas de outras movimentacoes preenchidas")
        meses = ", ".join(gm.MESES[m - 1] for m in sorted(d.meses_mov)) or "-"
        slots = ", ".join("Inicial" if s == 0 else gm.MESES[s - 1] for s in sorted(d.slots_est)) or "-"
        print(f"  Movimentacoes ({d.n_mov} linhas de interesse): {meses}")
        print(f"  Estoque ({d.n_est} linhas): {slots}")

    # --- faturamento (BI Analyzer, ou formato simples)
    nfat = aplicar_faturamento(ed, info, unidades, ano, faturamentos, avisos, saida_dir)
    if nfat:
        print(f"  {nfat} celulas de faturamento preenchidas")

    if not usadas and not nfat:
        print("\n[ERRO ] Nada foi preenchido.")
        for a in avisos:
            print("[AVISO] " + a)
        return None

    destino_dir = saida_dir / PASTA_RESUMO
    destino_dir.mkdir(parents=True, exist_ok=True)
    destino = destino_dir / modelo.name
    if destino.exists():
        gm.fazer_backup(destino, saida_dir)
    ed.salvar(destino)
    for aba, cel in ed.pulados[:5]:
        avisos.append(f"celula com formula nao alterada: {aba}!{cel}")
    print()
    n_dif = sum(1 for a in avisos if a.startswith("DIFERENÇA"))
    if n_dif == 0:
        print(f"Validação de fechamento (origem x Resumo): {n_conf} conferências, todas com diferença zero")
    else:
        print(f"Validação de fechamento (origem x Resumo): {n_dif} diferença(s) em {n_conf} conferências")
    for a in avisos:
        print("[AVISO] " + a)
    print(f"Resumo gerado: {destino}")
    return destino


def executar(pasta, saida_dir):
    """Usado pelo sistema: 'pasta' tem o modelo (opcional) e arquivos de faturamento (opcionais)."""
    pasta, saida_dir = Path(pasta), Path(saida_dir)
    arquivos = sorted(p for p in pasta.rglob("*") if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".txt"))
    modelo = next((a for a in arquivos if a.suffix.lower() != ".txt" and eh_modelo(a)), None)
    fats = [a for a in arquivos if a != modelo]
    if modelo is None:                                         # sem modelo novo: continua do ultimo Resumo gerado
        anteriores = sorted((saida_dir / PASTA_RESUMO).glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True) \
            if (saida_dir / PASTA_RESUMO).exists() else []
        anteriores = [a for a in anteriores if not a.name.startswith("~$") and eh_modelo(a)]
        if not anteriores:
            print("[ERRO ] Solte tambem a planilha de Resumo KE (modelo) - ainda nao ha um Resumo anterior para continuar.")
            return None
        modelo = anteriores[0]
        print(f"Sem modelo novo: continuando a partir do ultimo resumo gerado ({modelo.name}).")
    return gerar(modelo, saida_dir, fats)


def ultimo_resumo(saida_dir):
    pasta = Path(saida_dir) / PASTA_RESUMO
    if not pasta.exists():
        return None
    cands = [a for a in pasta.glob("*.xlsx") if not a.name.startswith("~$") and eh_modelo(a)]
    return max(cands, key=lambda p: p.stat().st_mtime) if cands else None


def atualizar_ultimo(saida_dir):
    """Regera o Resumo (e a Consolidacao) a partir do ultimo Resumo gerado. Usado depois de atualizar as planilhas Movs."""
    modelo = ultimo_resumo(saida_dir)
    if modelo is None:
        print("\n[info ] Resumo nao atualizado: ainda nao existe um Resumo gerado (use a pagina Resumo uma vez).")
        return None
    print(f"\n=== Resumo e Consolidação (a partir de {modelo.name}) ===")
    return gerar(modelo, saida_dir, ())


def main():
    aqui = Path(__file__).resolve().parent
    pasta = Path(sys.argv[1]) if len(sys.argv) > 1 else aqui / PASTA_ENTRADA_RESUMO
    if not pasta.exists():
        pasta.mkdir(parents=True)
        print(f"Pasta criada: {pasta}\nColoque nela a planilha de Resumo KE (e o faturamento, se tiver) e rode de novo.")
        return
    executar(pasta, aqui / gm.PASTA_SAIDA)


if __name__ == "__main__":
    main()
