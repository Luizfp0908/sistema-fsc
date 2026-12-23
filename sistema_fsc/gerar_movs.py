#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
gerar_movs.py - Gera a planilha "Movs - <centro>" a partir de arquivos do SAP.
Serve para qualquer centro (IT01, OR10, MA01...) e para qualquer quantidade de meses.

COMO USAR
    1) pip install openpyxl xlsxwriter        (so na primeira vez)
    2) Coloque os arquivos (.xlsx e .txt do SAP) na pasta "entrada", ao lado
       deste script. Duas formas de organizar (pode misturar):
         a) entrada/IT01/, entrada/OR10/ ...   -> uma subpasta por centro
         b) arquivos soltos em entrada/        -> o script separa por centro
            usando a coluna "Centro" dos movimentos
       Pode colocar quantos meses quiser (12, 24...) - tudo vai junto.
    3) python gerar_movs.py
       python gerar_movs.py "C:\\caminho\\da\\pasta"
    4) As planilhas saem na pasta "saida": "Movs - it01 Atualizado.xlsx", etc.

O QUE ELE FAZ
    - Le todos os .xlsx e .txt e descobre sozinho, pelo cabecalho, se o arquivo
      e de MOVIMENTOS (-> aba "Dados Totais") ou de ESTOQUE (-> "Dados Estoques").
    - Arquivos de ESTOQUE nao tem coluna Centro: ele fica com o centro da
      subpasta, ou com o centro que aparece no NOME do arquivo (ex.: "estoque
      it01 janeiro.xlsx"). Se so ha um centro, vai tudo para ele.
    - Converte o txt de ESTOQUE do relatorio ZPPR (colunas por espacos; Material so
      na 1a linha do grupo; mes/ano pelo nome do arquivo, ex.: "Estoque Mai26.txt")
      e os demais .txt do SAP (colunas separadas por | , tab ou ;): numeros no
      formato brasileiro, sinal negativo no final ("2,394-"), datas e horas.
    - Remove as linhas de SUBTOTAL do SAP (sem Doc.material e sem Lote), que
      duplicariam as somas, e remove linhas repetidas entre arquivos diferentes.
    - Preenche Ano e Mes pela "Data de entrada" (ou pelo nome do arquivo).
    - Monta as abas com as mesmas colunas/formulas do modelo e cria as 4
      tabelas dinamicas (atualizam sozinhas quando o Excel abre o arquivo).
"""
import re
import sys
import shutil
from collections import Counter
import zipfile
import datetime as dt
import unicodedata
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

import xlsxwriter
from xlsxwriter.exceptions import FileCreateError
from openpyxl import load_workbook

# ----------------------------------------------------------------------------
# CONFIGURACAO
# ----------------------------------------------------------------------------
PASTA_ENTRADA = "entrada"                       # relativa a pasta do script
PASTA_SAIDA = "saida"                           # onde as planilhas sao gravadas
NOME_SAIDA = "Movs - {centro} Atualizado.xlsx"  # {centro} vira it01, or10...
REMOVER_SUBTOTAIS = True                        # False = mantem linhas de subtotal
DEDUPLICAR_ENTRE_ARQUIVOS = True                # remove linha igual vinda de 2 arquivos
SUBSTITUIR_MES_EXISTENTE = True                 # (atualizar_movs.py) mes que chega de novo substitui o antigo
PASTA_BACKUP = "backup"                         # (atualizar_movs.py) copia da planilha antes de sobrescrever
FONTE = ("Aptos Narrow", 11)                    # mesma fonte do modelo

# Tabela padrao (aba "Unidades e Máquinas de Papel"). Se algum .xlsx da pasta
# tiver uma aba com esse nome, ela substitui esta tabela.
UNIDADES_PADRAO = [
    (1, "Monte Alegre", "MA01", "FSC MISTO 70%"), (2, "Monte Alegre", "MA01", "NA"),
    (3, None, None, None), (4, "Monte Alegre", "MA01", "NA"), (5, None, None, None),
    (6, "Monte Alegre", "MA01", "FSC MISTO 70%"), (7, "Monte Alegre", "MA01", "CRÉDITO MISTO"),
    (8, None, None, None), (9, "Monte Alegre", "MA01", "CRÉDITO MISTO"), (10, None, None, None),
    (11, "Otacilio Costa", "OTA1", "FSC MISTO 70%"), (12, "Otacilio Costa", "OTA1", "FSC MISTO 70%"),
    (13, "Otacilio Costa", "OTA1", "FSC MISTO 70%"), (14, "Angatuba", "ANG1", "FSC MISTO 70%"),
    (15, "Ponte Nova", "PTN1", "NA"), (16, "Correia Pinto", "CP01", "FSC MISTO 70%"),
    (17, "Goiana", "GO02", "FSC MISTO 70%"), (18, "Guapimirim", "GU01", "NA"),
    (19, "Guapimirim", "GU01", "NA"), (20, "Piracicaba", "PI02", "FSC MISTO 70%"),
    (21, "Piracicaba", "PI02", "FSC MISTO 70%"), (22, None, None, None),
    (23, "Correia Pinto", "CP01", "FSC MISTO 70%"), (24, "Goiana", "GO02", "FSC MISTO 70%"),
    (27, "Ortigueira", "OR10", "FSC MISTO 70%"), (28, "Ortigueira", "OR10", "FSC MISTO 70%"),
    (29, "Paulinia", "PL02", "FSC RECICLADO 100%"), (30, "Franco da Rocha", "FR01", "NA"),
    (69, "Ortigueira", "OR10", "NA"), (72, "Monte Alegre", "MA01", "NA"),
]
ABA_UNIDADES = "Unidades e Máquinas de Papel"

# ----------------------------------------------------------------------------
# COLUNAS (mesmos nomes/ordem do modelo)
# ----------------------------------------------------------------------------
TOTAIS_RAW = [
    "Centro", "Ordem do cliente", "Item ord.cliente", "Tipo de movimento",
    "Estoque especial", "Material", "Referência", "Data de entrada",
    "Hora do registro", "Ordem", "Lote", "Quantidade", "UM registro", "UMB",
    "Qtd.  UM registro", "Nome do usuário", "Depósito", "Doc.material",
    "Moeda", "Montante em MI",
]
TOTAIS_DERIV = ["Grupo Mat", "Máquina", "Ano Fabr", "Mês Fabr", "Dia Fabr", "Origem", "Tipo Cert"]
TOTAIS_COLS = ["Ano", "Mês"] + TOTAIS_RAW + TOTAIS_DERIV            # A..AC (29)

ESTOQ_RAW = ["Material", "Lote", "Peso (t)", "Qualidade", "Depósito", "Diam Ext", "Largura"]
ESTOQ_DERIV = ["Grupo Mat", "Máquina", "Ano Fabr", "Mês Fabr", "Dia Fabr", "Origem", "Tipo Cert"]
ESTOQ_COLS = ["Ano", "Mês"] + ESTOQ_RAW + ESTOQ_DERIV              # A..P (16)

CAMPOS_NUM = {"Quantidade", "Qtd.  UM registro", "Montante em MI", "Peso (t)"}
CAMPOS_DATA = {"Data de entrada"}
CAMPOS_HORA = {"Hora do registro"}
CAMPOS_INT_OU_TXT = {"Diam Ext", "Largura"}

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]


def norm(s):
    """minusculo, sem acento/pontuacao, espacos colapsados (p/ comparar cabecalhos)."""
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    s = re.sub(r"[^a-z0-9]+", " ", s.lower())
    return s.strip()


# Cabecalho (normalizado) -> nome canonico. Inclua aqui outros nomes se o seu
# export do SAP vier com titulos diferentes.
ALIASES = {norm(c): c for c in TOTAIS_RAW + ESTOQ_RAW + ["Ano", "Mês"]}
ALIASES.update({
    norm("Tp.mov."): "Tipo de movimento", norm("Tipo mov"): "Tipo de movimento",
    norm("Qtd. UM registro"): "Qtd.  UM registro", norm("Qtd em UM registro"): "Qtd.  UM registro",
    norm("Peso"): "Peso (t)", norm("Peso t"): "Peso (t)",
    norm("Utilização livre"): "Peso (t)", norm("Estoque utilização livre"): "Peso (t)",
    norm("Estoque livre"): "Peso (t)",
    norm("Diâmetro externo"): "Diam Ext", norm("Diametro Ext"): "Diam Ext",
    norm("Nome do usuario"): "Nome do usuário", norm("Deposito"): "Depósito",
    # títulos curtos do export da MB51 em .txt ("Lista de documentos de material")
    norm("Cen."): "Centro", norm("TMv"): "Tipo de movimento", norm("OrdCliente"): "Ordem do cliente",
    norm("NºItOCl"): "Item ord.cliente", norm("E"): "Estoque especial", norm("Entrado"): "Data de entrada",
    norm("Hora"): "Hora do registro", norm("UMR"): "UM registro", norm("Qtd UMReg."): "Qtd.  UM registro",
    norm("Usuário"): "Nome do usuário", norm("Dep."): "Depósito", norm("Doc.mat."): "Doc.material",
})


def detectar_tipo(canonicos):
    if {"Tipo de movimento", "Quantidade", "Material"} <= canonicos:
        return "totais"
    if {"Lote", "Peso (t)"} <= canonicos:
        return "estoques"
    return None


# ----------------------------------------------------------------------------
# CONVERSORES
# ----------------------------------------------------------------------------
def para_texto(v):
    if v is None:
        return ""
    if isinstance(v, float):
        if v != v:
            return ""
        return str(int(v)) if v.is_integer() else str(v)
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        return str(v)
    return str(v).replace("\xa0", " ").strip()


def para_numero(v):
    """Aceita numero do Excel ou texto do SAP ('1.234,567-', '2,394-', '-5463,56')."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if v != v else float(v)
    s = para_texto(v).replace(" ", "")
    if not s:
        return None
    neg = s.endswith("-") or s.startswith("-")
    s = s.strip("-+")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if neg else n


def para_data(v):
    if isinstance(v, dt.datetime):
        return v.replace(hour=0, minute=0, second=0, microsecond=0)
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    s = para_texto(v)
    for f in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%d.%m.%y", "%d/%m/%y", "%Y-%m-%d %H:%M:%S"):
        try:
            return dt.datetime.strptime(s, f)
        except ValueError:
            pass
    return None


def para_hora(v):
    if isinstance(v, dt.datetime):
        return v.time()
    if isinstance(v, dt.time):
        return v
    s = para_texto(v)
    for f in ("%H:%M:%S", "%H:%M"):
        try:
            return dt.datetime.strptime(s, f).time()
        except ValueError:
            pass
    return None


def int_ou_texto(v):
    n = para_numero(v) if not isinstance(v, str) or re.fullmatch(r"\s*\d+([.,]0+)?\s*", v) else None
    if n is not None and float(n).is_integer():
        return int(n)
    return para_texto(v) or None


def mes_ano_do_nome(nome):
    """Tenta achar mes/ano no nome do arquivo (ex.: 'Movs janeiro 2026', '2026-01', 'jan_26')."""
    n = norm(nome)
    sig = {"jan": 1, "fev": 2, "mar": 3, "abr": 4, "mai": 5, "jun": 6,
           "jul": 7, "ago": 8, "set": 9, "out": 10, "nov": 11, "dez": 12}
    m0 = re.search(r"(Jan|Fev|Mar|Abr|Mai|Jun|Jul|Ago|Set|Out|Nov|Dez)(\d{4}|\d{2})(?!\d)", nome, re.IGNORECASE)
    if m0:                                           # ex.: 'Mai26', 'Set2026'
        a = int(m0.group(2))
        return sig[m0.group(1).lower()], (a if a > 99 else 2000 + a)
    ano = re.search(r"(?<!\d)(20\d{2})(?!\d)", nome)
    ano = int(ano.group(1)) if ano else None
    mes = None
    for i, m in enumerate(MESES, 1):
        if norm(m) in n:
            mes = i
    if mes is None:
        ab = {"jan": 1, "fev": 2, "mar": 3, "abr": 4, "mai": 5, "jun": 6,
              "jul": 7, "ago": 8, "set": 9, "out": 10, "nov": 11, "dez": 12}
        m = re.search(r"(?<![a-z])(" + "|".join(ab) + r")(?![a-z])", n)
        if m:
            mes = ab[m.group(1)]
    if mes is None:
        m = re.search(r"(20\d{2})[\-_. /](0[1-9]|1[0-2])(?!\d)", nome) or None
        if m:
            mes = int(m.group(2))
        else:
            m = re.search(r"(?<!\d)(0[1-9]|1[0-2])[\-_. /](20\d{2})", nome)
            if m:
                mes = int(m.group(1))
    return mes, ano


# ----------------------------------------------------------------------------
# LEITURA DOS ARQUIVOS
# ----------------------------------------------------------------------------
def montar_tabela(linhas):
    """linhas = lista de listas (celulas). Acha o cabecalho e devolve (tipo, registros)."""
    cab_idx = cab_map = tipo = None
    for i, lin in enumerate(linhas[:80]):
        mapa = {}
        for j, c in enumerate(lin):
            if c is not None and norm(c) in ALIASES:
                mapa.setdefault(j, ALIASES[norm(c)])
        t = detectar_tipo(set(mapa.values()))
        if t:
            cab_idx, cab_map, tipo = i, mapa, t
            break
    if tipo is None:
        return None, []
    regs = []
    for lin in linhas[cab_idx + 1:]:
        reg = {}
        for j, canon in cab_map.items():
            if canon not in reg:
                reg[canon] = lin[j] if j < len(lin) else None
        # pula cabecalho repetido (quebra de pagina do SAP) e linhas vazias
        repetidos = sum(1 for c, v in reg.items() if v is not None and norm(v) == norm(c))
        if repetidos >= 3 or all(para_texto(v) == "" for v in reg.values()):
            continue
        regs.append(reg)
    return tipo, regs


def ler_xlsx(caminho):
    """Devolve (lista de (tipo, registros), tabela_unidades_ou_None)."""
    achados, unidades = [], None
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            linhas = [list(r) for r in ws.iter_rows(values_only=True)]
            if norm(ws.title) == norm(ABA_UNIDADES):
                unidades = []
                for r in linhas[1:]:
                    if r and isinstance(r[0], (int, float)):
                        g = lambda k: (para_texto(r[k]) or None) if len(r) > k else None
                        unidades.append((int(r[0]), g(1), g(2), g(3)))
                continue
            tipo, regs = montar_tabela(linhas)
            if tipo:
                achados.append((tipo, regs))
    finally:
        wb.close()
    return achados, unidades


def ler_texto(caminho):
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return Path(caminho).read_text(encoding=enc)
        except UnicodeDecodeError:
            continue


def ler_estoque_zppr(texto):
    """Relatorio de estoque ZPPR em txt (colunas por espacos). Mesma logica do
    script original: o Material so aparece na 1a linha do grupo (margem 0);
    Diam Ext e Largura sao as 2 ultimas colunas. Se houver uma linha 'Centro: XXXX'
    no cabecalho, o codigo e guardado para separar por centro."""
    ignoradas = ["---", "Pág:", "ZPPR", "KLABIN", "Centro:", "Período:", "Material", "Total"]
    regs, material_atual, centro_atual, ruins = [], "", "", 0
    for linha in texto.splitlines():
        if "Centro:" in linha:
            m = re.search(r"Centro:\s*([A-Za-z0-9]{4})\b", linha)
            if m and re.search(r"\d", m.group(1)):
                centro_atual = m.group(1).upper()
        limpa = linha.strip()
        if not limpa or any(w in linha for w in ignoradas):
            continue
        partes = limpa.split()
        if len(partes) < 6:
            continue
        if linha[0] != " ":                      # linha com Material na margem
            material_atual, lote, peso, qual, dep = partes[0], partes[1], partes[2], partes[3], partes[4]
        else:
            lote, peso, qual, dep = partes[0], partes[1], partes[2], partes[3]
        if para_numero(peso) is None:
            ruins += 1
            continue
        regs.append({"Centro": centro_atual, "Material": material_atual, "Lote": lote,
                     "Peso (t)": peso, "Qualidade": qual, "Depósito": dep,
                     "Diam Ext": partes[-2], "Largura": partes[-1]})
    if ruins:
        print(f"          [AVISO] {ruins} linha(s) do relatorio com peso ilegivel foram puladas")
    return regs


def ler_txt(caminho):
    """Converte um .txt do SAP em registros. Separador: | , tab ou ; (detectado)."""
    texto = ler_texto(caminho)
    if "ZPPR" in texto:
        regs = ler_estoque_zppr(texto)
        if regs:
            return "estoques", regs
    linhas = texto.splitlines()
    if sum(1 for l in linhas if l.count("|") >= 3) >= 3:
        delim = "|"
    elif sum(1 for l in linhas if "\t" in l) >= 3:
        delim = "\t"
    elif sum(1 for l in linhas if l.count(";") >= 3) >= 3:
        delim = ";"
    else:
        regs = ler_estoque_zppr(texto)           # ultimo recurso: layout em espacos
        return ("estoques", regs) if regs else (None, [])
    tabela = []
    for l in linhas:
        if not l.strip() or re.fullmatch(r"[\s\-=_+|]+", l):
            continue                      # linha em branco ou separador (-----)
        if delim == "|":
            s = l.strip()
            s = s[1:] if s.startswith("|") else s
            s = s[:-1] if s.endswith("|") else s
            partes = s.split("|")
        else:
            partes = l.rstrip("\r\n").split(delim)
        tabela.append([para_texto(p) or None for p in partes])
    return montar_tabela(tabela)


# ----------------------------------------------------------------------------
# TRATAMENTO
# ----------------------------------------------------------------------------
def tratar_registros(tipo, regs, arquivo, avisos):
    """Converte tipos, remove subtotais e preenche Ano/Mes. Devolve (lista, n_subtotais)."""
    raw = TOTAIS_RAW if tipo == "totais" else ESTOQ_RAW
    mes_nome, ano_nome = mes_ano_do_nome(Path(arquivo).stem)
    out, subtotais = [], 0
    for reg in regs:
        r = {}
        for c in raw:
            v = reg.get(c)
            if c in CAMPOS_NUM:
                r[c] = para_numero(v)
            elif c in CAMPOS_DATA:
                r[c] = para_data(v)
            elif c in CAMPOS_HORA:
                r[c] = para_hora(v)
            elif c in CAMPOS_INT_OU_TXT:
                r[c] = int_ou_texto(v)
            else:
                r[c] = para_texto(v)
        if tipo == "totais" and REMOVER_SUBTOTAIS and not r["Doc.material"] and not r["Lote"]:
            subtotais += 1
            continue
        # Ano / Mês: data da linha > colunas Ano/Mês do arquivo > nome do arquivo
        ano = mes = None
        if tipo == "totais" and r["Data de entrada"]:
            ano, mes = r["Data de entrada"].year, r["Data de entrada"].month
        else:
            a, m = para_numero(reg.get("Ano")), para_texto(reg.get("Mês"))
            if a:
                ano = int(a)
            if m:
                mes = next((i for i, n in enumerate(MESES, 1) if norm(n) == norm(m)), None)
        r["_ano"], r["_mes"], r["_arq"] = ano, mes, Path(arquivo).name
        if tipo == "estoques":
            r["_centro_arq"] = para_texto(reg.get("Centro")).upper()
        out.append(r)
    # linhas sem data: usa o mes predominante do arquivo, senao o nome do arquivo
    com_mes = [(r["_ano"], r["_mes"]) for r in out if r["_mes"]]
    if com_mes:
        padrao = max(set(com_mes), key=com_mes.count)
    elif mes_nome:
        padrao = (ano_nome, mes_nome)
    else:
        padrao = (None, None)
    for r in out:
        if not r["_mes"]:
            r["_ano"], r["_mes"] = r["_ano"] or padrao[0] or ano_nome, padrao[1]
        elif not r["_ano"]:
            r["_ano"] = padrao[0] or ano_nome
    return out, subtotais


def deduplicar(registros, chaves):
    """Remove linhas identicas vindas de arquivos DIFERENTES (repetidas dentro do
    mesmo arquivo sao preservadas)."""
    vistos, cont, out, rem = set(), {}, [], 0
    for r in registros:
        key = tuple(str(r.get(c)) for c in chaves)
        n = cont.get((r["_arq"], key), 0)
        cont[(r["_arq"], key)] = n + 1
        if (key, n) in vistos:
            rem += 1
            continue
        vistos.add((key, n))
        out.append(r)
    return out, rem


# ----------------------------------------------------------------------------
# COLUNAS CALCULADAS (mesmas formulas do modelo + valor em cache p/ a dinamica)
# ----------------------------------------------------------------------------
ERRO_VALOR, ERRO_NA = "#VALUE!", "#N/A"


def _esq(s, n): return s[:n]
def _dir(s, n): return s[-n:] if n > 0 else ""


def calcular_derivados(material, lote, tipo, lookup):
    """Reproduz em Python o que as formulas do Excel devolvem."""
    grupo = _esq(material, 5)
    m = re.fullmatch(r"\s*\d+\s*", _esq(lote, 2))
    maquina = int(_esq(lote, 2)) if m else ERRO_VALOR            # VALUE(LEFT(lote,2))
    ano_f = _dir(_esq(lote, 3), 1)
    mes_f = _dir(_esq(lote, 4), 2 if tipo == "totais" else 1)
    dia_f = _dir(_esq(lote, 6), 2)
    if maquina == ERRO_VALOR:
        origem = cert = ERRO_VALOR
    elif maquina in lookup:
        _, _, centro, tcert = lookup[maquina]
        origem, cert = (centro if centro else 0), (tcert if tcert else 0)   # XLOOKUP de celula vazia = 0
    else:
        origem = cert = ERRO_NA
    return [grupo, maquina, ano_f, mes_f, dia_f, origem, cert]


# ----------------------------------------------------------------------------
# GRAVACAO DA PLANILHA
# ----------------------------------------------------------------------------
def gravar_planilha(caminho, unidades, totais, estoques):
    lookup = {u[0]: u for u in unidades}
    wb = xlsxwriter.Workbook(str(caminho), {
        "default_format_properties": {"font_name": FONTE[0], "font_size": FONTE[1]},
        "nan_inf_to_errors": True,
    })
    f_bold = wb.add_format({"bold": True})
    f_cinza = wb.add_format({"bg_color": "#DDDDDD"})
    f_data = wb.add_format({"num_format": 14})
    f_hora = wb.add_format({"num_format": "[$-F400]h:mm:ss\\ AM/PM"})
    f_q3 = wb.add_format({"num_format": "#,##0.000"})
    f_q2 = wb.add_format({"num_format": "#,##0.00"})

    # --- 1) Unidades e Máquinas de Papel
    ws = wb.add_worksheet(ABA_UNIDADES)
    for j, h in enumerate(["Máquina", "Unidade", "Centro (SAP)", "Tipo de declaração de Certificado"]):
        ws.write_string(0, j, h, f_bold)
    for i, (maq, uni, cen, tip) in enumerate(unidades, 1):
        ws.write_number(i, 0, maq)
        for j, v in enumerate((uni, cen, tip), 1):
            if v:
                ws.write_string(i, j, v)
    ws.set_column(0, 0, 9)
    ws.set_column(1, 1, 16)
    ws.set_column(2, 2, 12.6)
    ws.set_column(3, 3, 31.7)

    q = f"'{ABA_UNIDADES}'"

    def lookup_f(linha, col_ret):
        return f"=_xlfn.XLOOKUP(X{linha},{q}!A:A,{q}!{col_ret}:{col_ret})"

    # --- 2) Dados Totais
    ws_t = wb.add_worksheet("Dados Totais")
    for j, h in enumerate(TOTAIS_COLS):
        fmt = f_bold if h in TOTAIS_DERIV else (f_cinza if h in TOTAIS_RAW else None)
        ws_t.write_string(0, j, h, fmt)
    for i, r in enumerate(totais, 1):
        lin = i + 1                                       # numero da linha no Excel
        ws_t.write_number(i, 0, r["_ano"]) if r["_ano"] else None
        ws_t.write_string(i, 1, MESES[r["_mes"] - 1]) if r["_mes"] else None
        for j, c in enumerate(TOTAIS_RAW, 2):
            v = r[c]
            if v is None or v == "":
                continue
            if c in CAMPOS_DATA:
                ws_t.write_datetime(i, j, v, f_data)
            elif c in CAMPOS_HORA:
                ws_t.write_datetime(i, j, v, f_hora)
            elif c in CAMPOS_NUM:
                ws_t.write_number(i, j, v, f_q2 if c == "Montante em MI" else f_q3)
            else:
                ws_t.write_string(i, j, v)
        d = calcular_derivados(r["Material"], r["Lote"], "totais", lookup)
        base = 2 + len(TOTAIS_RAW)                        # coluna W
        ws_t.write_formula(i, base + 0, f"=LEFT(H{lin},5)", None, d[0])
        ws_t.write_formula(i, base + 1, f"=VALUE(LEFT(M{lin},2))", None, d[1])
        ws_t.write_formula(i, base + 2, f"=RIGHT(LEFT(M{lin},3),1)", None, d[2])
        ws_t.write_formula(i, base + 3, f"=(RIGHT(LEFT(M{lin},4),2))", None, d[3])
        ws_t.write_formula(i, base + 4, f"=(RIGHT(LEFT(M{lin},6),2))", None, d[4])
        ws_t.write_formula(i, base + 5, lookup_f(lin, "C"), None, d[5])
        ws_t.write_formula(i, base + 6, lookup_f(lin, "D"), None, d[6])
    larg_t = [5.4, 9.3, 6.7, 16.1, 14.9, 18, 16, 20, 11, 15.1, 15.3, 13.9, 11.6, 11.4, 11,
              5, 15.7, 16.4, 8.9, 12.4, 7, 15.1, 10.3, 8.6, 8.7, 9, 8.3, 8.4, 14.3]
    for j, w in enumerate(larg_t):
        ws_t.set_column(j, j, w)
    ws_t.freeze_panes(1, 0)
    ws_t.autofilter(0, 0, max(len(totais), 1), len(TOTAIS_COLS) - 1)

    # --- 3) Dados Estoques
    ws_e = wb.add_worksheet("Dados Estoques")
    for j, h in enumerate(ESTOQ_COLS):
        ws_e.write_string(0, j, h, f_bold if h in ESTOQ_DERIV else None)
    for i, r in enumerate(estoques, 1):
        lin = i + 1
        ws_e.write_number(i, 0, r["_ano"]) if r["_ano"] else None
        ws_e.write_string(i, 1, MESES[r["_mes"] - 1]) if r["_mes"] else None
        for j, c in enumerate(ESTOQ_RAW, 2):
            v = r[c]
            if v is None or v == "":
                continue
            if c in CAMPOS_NUM:
                ws_e.write_number(i, j, v)
            elif isinstance(v, int):
                ws_e.write_number(i, j, v)
            else:
                ws_e.write_string(i, j, v)
        d = calcular_derivados(r["Material"], r["Lote"], "estoques", lookup)
        ws_e.write_formula(i, 9, f"=LEFT(C{lin},5)", None, d[0])
        ws_e.write_formula(i, 10, f"=VALUE(LEFT(D{lin},2))", None, d[1])
        ws_e.write_formula(i, 11, f"=RIGHT(LEFT(D{lin},3),1)", None, d[2])
        ws_e.write_formula(i, 12, f"=RIGHT(LEFT(D{lin},4),1)", None, d[3])
        ws_e.write_formula(i, 13, f"=(RIGHT(LEFT(D{lin},6),2))", None, d[4])
        ws_e.write_formula(i, 14, f"=_xlfn.XLOOKUP(K{lin},{q}!A:A,{q}!C:C)", None, d[5])
        ws_e.write_formula(i, 15, f"=_xlfn.XLOOKUP(K{lin},{q}!A:A,{q}!D:D)", None, d[6])
    for j, w in enumerate([5.4, 9.3, 20, 11.6, 7.7, 10.3, 8.9, 8.6, 7.7, 10.3, 8.6, 8.7, 9, 8.3, 7.6, 14.3]):
        ws_e.set_column(j, j, w)
    ws_e.freeze_panes(1, 0)
    ws_e.autofilter(0, 0, max(len(estoques), 1), len(ESTOQ_COLS) - 1)

    # --- 4) Abas das dinamicas (vazias; as tabelas sao injetadas depois)
    for spec in PIVOTS:
        w = wb.add_worksheet(spec["aba"])
        w.set_column(0, 0, 24)
        w.set_column(1, 12, 14)

    ws_t.activate()
    wb.close()
    return {"totais": f"A1:AC{max(len(totais), 1) + 1}", "estoques": f"A1:P{max(len(estoques), 1) + 1}"}


# ----------------------------------------------------------------------------
# TABELAS DINAMICAS (injetadas no .xlsx; o Excel as monta ao abrir)
# ----------------------------------------------------------------------------
PIVOTS = [
    dict(aba="Dinamica Estoque", nome="Tabela Dinâmica1", cache="estoques",
         paginas=["Ano", "Depósito"], linhas=["Tipo Cert", "Grupo Mat"], colunas=["Mês"],
         valor="Peso (t)"),
    dict(aba="Dinâmica Mensal", nome="Tabela Dinâmica2", cache="totais",
         paginas=["Ano", "Mês", "Ordem", "Depósito"], linhas=["Tipo Cert", "Grupo Mat"],
         colunas=["Tipo de movimento"], valor="Quantidade"),
    dict(aba="Dinâmica Totais", nome="Tabela Dinâmica3", cache="totais",
         paginas=["Ano", "Depósito", "Tipo de movimento", "Ordem"], linhas=["Tipo Cert", "Grupo Mat"],
         colunas=["Mês"], valor="Quantidade"),
    dict(aba="Dinâmica Origem", nome="Tabela Dinâmica4", cache="totais",
         paginas=["Ano", "Mês", "Tipo de movimento", "Ordem"], linhas=["Grupo Mat"],
         colunas=["Origem"], valor="Quantidade"),
]
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT = "application/vnd.openxmlformats-officedocument.spreadsheetml"
XML_HDR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def _rels(itens):
    corpo = "".join(f'<Relationship Id="{i}" Type="{REL}/{t}" Target={quoteattr(a)}/>' for i, t, a in itens)
    return (XML_HDR + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + corpo + "</Relationships>")


def xml_cache(aba, ref, campos, idx):
    serial = (dt.date.today() - dt.date(1899, 12, 30)).days
    cf = "".join(f'<cacheField name={quoteattr(c)} numFmtId="0"><sharedItems/></cacheField>' for c in campos)
    return (XML_HDR + f'<pivotCacheDefinition xmlns="{NS}" xmlns:r="{NS_R}" r:id="rId1" '
            f'refreshOnLoad="1" refreshedBy="gerar_movs.py" refreshedDate="{serial}" createdVersion="6" '
            f'refreshedVersion="6" minRefreshableVersion="3" recordCount="0">'
            f'<cacheSource type="worksheet"><worksheetSource ref="{ref}" sheet={quoteattr(aba)}/></cacheSource>'
            f'<cacheFields count="{len(campos)}">{cf}</cacheFields></pivotCacheDefinition>')


def xml_pivot(spec, campos, cache_id, fmt_id):
    pos = {c: i for i, c in enumerate(campos)}
    pf = []
    for c in campos:
        if c in spec["paginas"]:
            ax = "axisPage"
        elif c in spec["linhas"]:
            ax = "axisRow"
        elif c in spec["colunas"]:
            ax = "axisCol"
        else:
            ax = None
        if c == spec["valor"]:
            pf.append('<pivotField dataField="1" showAll="0"/>')
        elif ax:
            pf.append(f'<pivotField axis="{ax}" showAll="0"><items count="1"><item t="default"/></items></pivotField>')
        else:
            pf.append('<pivotField showAll="0"/>')
    campos_xml = lambda tag, lst: (f'<{tag}s count="{len(lst)}">'
                                   + "".join(f'<field x="{pos[c]}"/>' for c in lst) + f"</{tag}s>")
    pag = ('<pageFields count="%d">' % len(spec["paginas"])
           + "".join(f'<pageField fld="{pos[c]}" hier="-1"/>' for c in spec["paginas"]) + "</pageFields>")
    topo = len(spec["paginas"]) + 2                      # linhas dos filtros + 1 em branco
    nome_dado = f"Soma de {spec['valor']}"
    return (XML_HDR + f'<pivotTableDefinition xmlns="{NS}" name={quoteattr(spec["nome"])} cacheId="{cache_id}" '
            'applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" '
            'applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Valores" updatedVersion="6" '
            'minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" '
            'outline="1" outlineData="1" multipleFieldFilters="0">'
            f'<location ref="A{topo}:C{topo + 2}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1" '
            f'rowPageCount="{len(spec["paginas"])}" colPageCount="1"/>'
            f'<pivotFields count="{len(campos)}">{"".join(pf)}</pivotFields>'
            + campos_xml("rowField", spec["linhas"]) + campos_xml("colField", spec["colunas"]) + pag
            + f'<dataFields count="1"><dataField name={quoteattr(nome_dado)} fld="{pos[spec["valor"]]}" '
              f'baseField="0" baseItem="0" numFmtId="{fmt_id}"/></dataFields>'
            '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" '
            'showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')


def injetar_dinamicas(caminho, refs):
    """Reabre o .xlsx gerado e adiciona caches + tabelas dinamicas (refreshOnLoad)."""
    caminho = Path(caminho)
    with zipfile.ZipFile(caminho) as z:
        arquivos = {n: z.read(n) for n in z.namelist()}

    estilos = arquivos["xl/styles.xml"].decode("utf8")
    m = re.search(r'<numFmt numFmtId="(\d+)" formatCode="#,##0\.000"', estilos)
    fmt_id = m.group(1) if m else "4"

    caches = {"estoques": (1, "Dados Estoques", refs["estoques"], ESTOQ_COLS),
              "totais": (2, "Dados Totais", refs["totais"], TOTAIS_COLS)}
    ct_extra, wb_rels, caches_xml = [], [], []
    for chave, (cid, aba, ref, campos) in caches.items():
        base = f"xl/pivotCache/pivotCacheDefinition{cid}.xml"
        arquivos[base] = xml_cache(aba, ref, campos, cid).encode("utf8")
        arquivos[f"xl/pivotCache/pivotCacheRecords{cid}.xml"] = (
            XML_HDR + f'<pivotCacheRecords xmlns="{NS}" count="0"/>').encode("utf8")
        arquivos[f"xl/pivotCache/_rels/pivotCacheDefinition{cid}.xml.rels"] = _rels(
            [("rId1", "pivotCacheRecords", f"pivotCacheRecords{cid}.xml")]).encode("utf8")
        ct_extra += [f'<Override PartName="/{base}" ContentType="{CT}.pivotCacheDefinition+xml"/>',
                     f'<Override PartName="/xl/pivotCache/pivotCacheRecords{cid}.xml" '
                     f'ContentType="{CT}.pivotCacheRecords+xml"/>']
        wb_rels.append((f"rIdPC{cid}", "pivotCacheDefinition", f"pivotCache/pivotCacheDefinition{cid}.xml"))
        caches_xml.append(f'<pivotCache cacheId="{cid}" r:id="rIdPC{cid}"/>')

    # numero do arquivo sheetN.xml de cada aba de dinamica (ordem de criacao)
    primeira_dinamica = 4
    for k, spec in enumerate(PIVOTS, 1):
        cid, _, _, campos = caches[spec["cache"]]
        arquivos[f"xl/pivotTables/pivotTable{k}.xml"] = xml_pivot(spec, campos, cid, fmt_id).encode("utf8")
        arquivos[f"xl/pivotTables/_rels/pivotTable{k}.xml.rels"] = _rels(
            [("rId1", "pivotCacheDefinition", f"../pivotCache/pivotCacheDefinition{cid}.xml")]).encode("utf8")
        ct_extra.append(f'<Override PartName="/xl/pivotTables/pivotTable{k}.xml" ContentType="{CT}.pivotTable+xml"/>')
        sheet_rels = f"xl/worksheets/_rels/sheet{primeira_dinamica + k - 1}.xml.rels"
        arquivos[sheet_rels] = _rels([("rId1", "pivotTable", f"../pivotTables/pivotTable{k}.xml")]).encode("utf8")

    ct = arquivos["[Content_Types].xml"].decode("utf8")
    arquivos["[Content_Types].xml"] = ct.replace("</Types>", "".join(ct_extra) + "</Types>").encode("utf8")

    rels = arquivos["xl/_rels/workbook.xml.rels"].decode("utf8")
    novos = "".join(f'<Relationship Id="{i}" Type="{REL}/{t}" Target="{a}"/>' for i, t, a in wb_rels)
    arquivos["xl/_rels/workbook.xml.rels"] = rels.replace("</Relationships>", novos + "</Relationships>").encode("utf8")

    wbx = arquivos["xl/workbook.xml"].decode("utf8")
    bloco = f'<pivotCaches>{"".join(caches_xml)}</pivotCaches>'
    wbx, n = re.subn(r"(<calcPr[^>]*/>)", r"\1" + bloco, wbx, count=1)
    if n != 1:
        raise RuntimeError("Nao encontrei <calcPr> no workbook.xml para anexar as dinamicas.")
    arquivos["xl/workbook.xml"] = wbx.encode("utf8")

    tmp = caminho.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        ordem = ["[Content_Types].xml"] + [n for n in arquivos if n != "[Content_Types].xml"]
        for n in ordem:
            z.writestr(n, arquivos[n])
    tmp.replace(caminho)


# ----------------------------------------------------------------------------
# PRINCIPAL
# ----------------------------------------------------------------------------
def listar_arquivos(pasta):
    return sorted(p for p in pasta.iterdir()
                  if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".txt")
                  and not p.name.startswith("~$"))


def ler_pasta(pasta):
    """Le todos os arquivos de uma pasta. Devolve (movimentos, estoques, unidades)."""
    totais, estoques, unidades = [], [], None
    arquivos = listar_arquivos(pasta)
    print(f"Lendo {len(arquivos)} arquivo(s) de {pasta} ...")
    for arq in arquivos:
        try:
            if arq.suffix.lower() == ".txt":
                tipo, regs = ler_txt(arq)
                achados, u = ([(tipo, regs)] if tipo else []), None
            else:
                achados, u = ler_xlsx(arq)
        except Exception as e:                                   # arquivo corrompido, aberto, etc.
            print(f"  [ERRO ] {arq.name}: {e}")
            continue
        if u:
            unidades = u
            print(f"  [info ] {arq.name}: tabela de unidades/maquinas lida do arquivo ({len(u)} maquinas)")
        if not achados:
            if not u:
                print(f"  [AVISO] {arq.name}: cabecalho nao reconhecido - arquivo ignorado")
                if arq.suffix.lower() == ".txt":
                    ls = [l.strip()[:160] for l in (ler_texto(arq) or "").splitlines() if l.strip()][:6]
                    print("          primeiras linhas do arquivo:")
                    for l in ls:
                        print("            " + l)
            continue
        for tipo, regs in achados:
            lista, sub = tratar_registros(tipo, regs, arq, [])
            (totais if tipo == "totais" else estoques).extend(lista)
            extra = f", {sub} subtotais removidos" if sub else ""
            print(f"  [{'MOVS ' if tipo == 'totais' else 'ESTOQ'}] {arq.name}: {len(lista)} linhas{extra}")
    return totais, estoques, unidades


def codigo(txt):
    return re.sub(r"[^a-z0-9]+", "", norm(txt))


def centros_existentes(saida_dir):
    """{CENTRO: caminho} das planilhas ja geradas (so o nome padrao, sem sufixo de hora)."""
    achados = {}
    pre, suf = NOME_SAIDA.split("{centro}")
    if saida_dir.exists():
        for f in sorted(saida_dir.glob("*.xlsx")):
            if f.name.startswith(pre) and f.name.endswith(suf) and not f.name.startswith("~$"):
                meio = f.name[len(pre):len(f.name) - len(suf)]
                if meio:
                    achados[meio.upper()] = f
    return achados


def mesclar_com_existente(caminho, centro, tot_novo, est_novo):
    """Le a planilha existente e junta com os dados novos. Devolve (tot, est, unidades)
    ou None se nao conseguir ler (nesse caso NADA e sobrescrito)."""
    try:
        achados, unid = ler_xlsx(caminho)
    except Exception as e:
        print(f"[ERRO ] Nao consegui ler a planilha existente '{caminho.name}': {e}\n"
              f"        Nada foi alterado neste centro. Feche o arquivo e rode de novo.")
        return None
    ant_t, ant_e = [], []
    for tipo, regs in achados:
        lista, _ = tratar_registros(tipo, regs, caminho, [])
        (ant_t if tipo == "totais" else ant_e).extend(lista)
    for r in ant_e:
        r["_centro"] = centro
    n_ant_t, n_ant_e = len(ant_t), len(ant_e)

    sub_t = sub_e = 0
    if SUBSTITUIR_MES_EXISTENTE:
        mt = {(r["_ano"], r["_mes"]) for r in tot_novo}
        me = {(r["_ano"], r["_mes"]) for r in est_novo}
        sub_t = sum(1 for r in ant_t if (r["_ano"], r["_mes"]) in mt)
        sub_e = sum(1 for r in ant_e if (r["_ano"], r["_mes"]) in me)
        ant_t = [r for r in ant_t if (r["_ano"], r["_mes"]) not in mt]
        ant_e = [r for r in ant_e if (r["_ano"], r["_mes"]) not in me]
    tot, est = ant_t + tot_novo, ant_e + est_novo
    if DEDUPLICAR_ENTRE_ARQUIVOS:
        tot, d1 = deduplicar(tot, TOTAIS_RAW)
        est, d2 = deduplicar(est, ESTOQ_RAW + ["_ano", "_mes", "_centro"])
    else:
        d1 = d2 = 0
    print(f"  Planilha existente: {n_ant_t} movimentos, {n_ant_e} estoques")
    print(f"  Novos: {len(tot_novo)} movimentos, {len(est_novo)} estoques")
    if sub_t or sub_e:
        print(f"  Meses que ja existiam e foram substituidos: {sub_t} movimentos, {sub_e} estoques antigos")
    if d1 or d2:
        print(f"  Linhas ja existentes (iguais) ignoradas: {d1} movimentos, {d2} estoques")
    return tot, est, unid


def fazer_backup(caminho, saida_dir):
    try:
        pasta = saida_dir / PASTA_BACKUP
        pasta.mkdir(parents=True, exist_ok=True)
        destino = pasta / f"{caminho.stem} {dt.datetime.now():%Y-%m-%d %Hh%Mm%S}{caminho.suffix}"
        shutil.copy2(caminho, destino)
        print(f"  Backup salvo em: {destino}")
    except Exception as e:
        print(f"  [AVISO] nao consegui fazer backup ({e}); seguindo mesmo assim.")


def processar_pasta(pasta, saida_dir, atualizar=False):
    totais, estoques, unidades = ler_pasta(pasta)
    if not totais and not estoques:
        print("  (nada para gerar nesta pasta)")
        return

    # --- descobre os centros e atribui um centro a cada linha de estoque
    cont = Counter(r["Centro"].strip().upper() for r in totais if r["Centro"].strip())
    centros = [c for c, _ in cont.most_common()]
    for r in estoques:                                # estoque que ja traz a coluna Centro
        c = r.get("_centro_arq", "")
        if c and c not in centros:
            centros.append(c)
    existentes = centros_existentes(saida_dir) if atualizar else {}
    candidatos = list(centros) + [c for c in existentes if c not in centros]
    if not candidatos:
        candidatos = [re.sub(r"[^A-Za-z0-9]+", "", pasta.name).upper() or "CENTRO"]
    padrao_centro = (centros or candidatos)[0]
    for r in totais:
        if not r["Centro"].strip():
            r["Centro"] = padrao_centro
    sem_centro = set()
    for r in estoques:
        if r.get("_centro_arq"):
            r["_centro"] = r["_centro_arq"]
        elif len(candidatos) == 1:
            r["_centro"] = candidatos[0]
        else:
            nome = codigo(r["_arq"]) + "|" + codigo(pasta.name)
            r["_centro"] = next((c for c in candidatos if codigo(c) in nome), None)
            if r["_centro"] is None:
                sem_centro.add(r["_arq"])
    for a in sorted(sem_centro):
        print(f"[AVISO] estoque de '{a}' sem centro identificavel (varios centros) - ignorado. "
              f"Ponha o codigo do centro no nome do arquivo ou use uma subpasta por centro.")
    estoques = [r for r in estoques if r["_centro"]]

    if DEDUPLICAR_ENTRE_ARQUIVOS:
        totais, r1 = deduplicar(totais, TOTAIS_RAW)
        estoques, r2 = deduplicar(estoques, ESTOQ_RAW + ["_ano", "_mes", "_centro"])
        if r1 or r2:
            print(f"Linhas repetidas entre arquivos removidas: {r1} (movimentos), {r2} (estoque)")

    # estoque sem mes identificavel: usa o mes dos movimentos, se for um so
    meses_mov = {(r["_ano"], r["_mes"]) for r in totais}
    for r in estoques:
        if not r["_mes"] and len(meses_mov) == 1:
            r["_ano"], r["_mes"] = next(iter(meses_mov))
    # mes sem ano (ex.: 'estoque setembro.xlsx'): usa o ano dos movimentos
    anos_mov = {r["_ano"] for r in totais if r["_ano"]}
    ano_padrao = next(iter(anos_mov)) if len(anos_mov) == 1 else dt.date.today().year
    for r in totais + estoques:
        if r["_mes"] and not r["_ano"]:
            r["_ano"] = ano_padrao
    sem_mes = sum(1 for r in totais + estoques if not r["_mes"])
    if sem_mes:
        print(f"[AVISO] {sem_mes} linha(s) sem mes identificado - ignoradas. "
              f"Ponha o mes no nome do arquivo (ex.: 'janeiro 2026').")
        totais = [r for r in totais if r["_mes"]]
        estoques = [r for r in estoques if r["_mes"]]

    grupos = {c: ([r for r in totais if r["Centro"].strip().upper() == c],
                  [r for r in estoques if r["_centro"] == c]) for c in candidatos}
    chave = lambda r: (r["_ano"] or 0, r["_mes"] or 0)
    saida_dir.mkdir(parents=True, exist_ok=True)
    for c, (tot, est) in grupos.items():
        if atualizar and not tot and not est:
            continue                                             # nada novo para este centro: nao mexe
        saida = saida_dir / NOME_SAIDA.format(centro=c.lower())
        unid = unidades
        if atualizar:
            print(f"\n--- Centro {c} ---")
            if c in existentes:
                resultado = mesclar_com_existente(existentes[c], c, tot, est)
                if resultado is None:
                    continue
                tot, est, unid_ant = resultado
                unid = unidades or unid_ant                      # mantem a tabela de maquinas da planilha
                fazer_backup(existentes[c], saida_dir)
            else:
                print("  Nao ha planilha anterior deste centro: criando uma nova.")
        elif saida.exists():
            print(f"\n--- Centro {c} ---")
            print("  Ja existe uma planilha deste centro: ela sera substituida (copia em backup).")
            fazer_backup(saida, saida_dir)
        tot.sort(key=chave)                                      # sort estavel: preserva a ordem dentro do mes
        est.sort(key=chave)
        # Se o arquivo estiver aberto no Excel (ou travado pelo OneDrive), o Windows
        # nega o acesso: nesse caso salva com a hora no nome em vez de parar.
        alternativo = saida.with_name(f"{saida.stem} {dt.datetime.now():%Hh%Mm%S}{saida.suffix}")
        gravou = False
        for destino in (saida, alternativo):
            try:
                refs = gravar_planilha(destino, unid or UNIDADES_PADRAO, tot, est)
                injetar_dinamicas(destino, refs)
                if destino != saida:
                    print(f"[AVISO] '{saida.name}' esta aberto/travado (Excel ou OneDrive). "
                          f"Salvei como '{destino.name}'. Feche o original para sobrescrever na proxima vez.")
                saida, gravou = destino, True
                break
            except (PermissionError, FileCreateError, OSError):
                continue
        if not gravou:
            print(f"[ERRO ] Nao consegui gravar {saida.name} em {saida_dir}. Feche o arquivo no Excel, "
                  f"confira se a pasta 'saida' nao esta protegida e rode de novo.")
            continue
        print(f"\nPlanilha {'atualizada' if atualizar else 'gerada'}: {saida}")
        print(f"  Dados Totais: {len(tot)} linhas | Dados Estoques: {len(est)} linhas")
        for (a, m) in sorted({chave(r) for r in tot + est}):
            n1 = sum(1 for r in tot if chave(r) == (a, m))
            n2 = sum(1 for r in est if chave(r) == (a, m))
            print(f"    {MESES[m - 1]}/{a}: {n1} movimentos, {n2} estoques")


def executar(base, saida_dir, atualizar=False):
    """Processa a pasta base (e subpastas = centros). Devolve False se nao ha arquivos."""
    jobs = [d for d in sorted(base.iterdir()) if d.is_dir() and listar_arquivos(d)]
    if listar_arquivos(base):
        jobs.insert(0, base)
    if not jobs:
        print(f"Nenhum .xlsx/.txt encontrado em {base}")
        return False
    for pasta in jobs:
        print(f"\n=== {pasta.name} ===")
        processar_pasta(pasta, saida_dir, atualizar)
    return True


def main(atualizar=False):
    aqui = Path(__file__).resolve().parent
    base = Path(sys.argv[1]) if len(sys.argv) > 1 else aqui / PASTA_ENTRADA
    saida_dir = aqui / PASTA_SAIDA
    if not base.exists():
        base.mkdir(parents=True)
        print(f"Pasta criada: {base}\nColoque os arquivos .xlsx e .txt nela e rode de novo.")
        return
    if not executar(base, saida_dir, atualizar):
        return
    print("\nAbra no Excel e clique em 'Habilitar edicao' - as tabelas dinamicas sao atualizadas ao abrir.")


if __name__ == "__main__":
    main()
