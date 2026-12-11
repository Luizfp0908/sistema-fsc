"""Importa para o banco os arquivos do fechamento, reconhecendo cada um pelo conteúdo:

    MB51   .xlsx (export direto, aba "Data", ou planilha Movs "Dados Totais") ou .txt   -> movimentos
    ZPP12  .txt do robô ("01 - Est Pap Klabin BE01 31Jan26.txt")                         -> estoques
    ZS69   .txt do robô ("01 - Faturamento SAP BE01 Jan26.txt")                         -> faturamento (Outros)
    BI     .xlsx do BI Analyzer, query QRYFATUR_CARTPED_40 (Volume Faturado)              -> faturamento (Embalagens/Chapas)

Regras de carga (para poder importar a mesma pasta várias vezes sem duplicar):
    - arquivo com o mesmo conteúdo (SHA-256) de um já importado é pulado;
    - MB51: linha igual vinda de outro arquivo não entra de novo (mesma regra do gerar_movs);
    - ZPP12: um arquivo novo do mesmo centro/mês/grupo SUBSTITUI o anterior (posição de estoque refeita);
    - BI e ZS69: os meses/unidades que vêm no arquivo novo substituem os do arquivo anterior.
"""
from __future__ import annotations

import hashlib
import re
from collections import Counter, defaultdict
from pathlib import Path

from . import banco
from .parametros import Parametros

import gerar_movs as gm          # leitores já usados no sistema (MB51/ZPP12)  # noqa: E402
import gerar_resumo as gr        # leitores do BI e da ZS69                      # noqa: E402

EXTENSOES = (".xlsx", ".xlsm", ".txt")
# Arquivos que ficam na mesma pasta mas não são fonte de dados
IGNORAR_NOMES = ("~$", "contagem tmvs", "tmvs_ke_homologacao", "homologacao", "resumo ke", "0 - resumo",
                 "movs - ", "log_extracao", "campos_")
ZS69_PARA_TONELADA = gr.ZS69_PARA_TONELADA


def sha256(caminho: Path) -> str:
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        for bloco in iter(lambda: f.read(1 << 20), b""):
            h.update(bloco)
    return h.hexdigest()


def listar(pastas) -> list[Path]:
    out = []
    for pasta in pastas:
        pasta = Path(pasta)
        itens = [pasta] if pasta.is_file() else sorted(pasta.rglob("*"))
        for p in itens:
            nome = p.name.lower()
            if p.is_file() and p.suffix.lower() in EXTENSOES and not any(nome.startswith(x) or x in nome
                                                                        for x in IGNORAR_NOMES):
                out.append(p)
    return out


# ----------------------------------------------------------------------------------------------
# Leitura (sem banco): devolve (fonte, dados) ou (None, motivo)
# ----------------------------------------------------------------------------------------------
RE_CENTRO_NOME = re.compile(r"\b([A-Z]{2}[A-Z0-9]\d)\b")


def centro_do_nome(nome: str, p: Parametros) -> str:
    """'01 - Faturamento SAP BE01 Jan26.txt' -> 'BE01' (só aceita códigos conhecidos)."""
    conhecidos = {u.codigo for u in p.unidades} | set(p.apelidos)
    for m in RE_CENTRO_NOME.finditer(nome.upper()):
        if m.group(1) in conhecidos:
            return m.group(1)
    return ""


def ler_zs69(caminho: Path, p: Parametros):
    """ZS69 em txt (layout de colunas fixas do relatório). Igual ao gerar_resumo.ler_zs69, mais:
    centro pelo nome do arquivo quando o relatório não traz a linha 'Centro:', e aviso das linhas
    puladas por unidade de medida desconhecida (antes eram puladas em silêncio).
    Devolve ({(centro, ano, mes, grupo): t}, avisos) ou (None, [])."""
    try:
        linhas = Path(caminho).read_text(encoding="latin-1", errors="replace").splitlines()
    except OSError:
        return None, []
    centro_arq = centro_do_nome(Path(caminho).name, p)
    centro, data, tot, achou = "", None, defaultdict(float), False
    unid_desconhecidas = Counter()
    for lin in linhas:
        mc = gr.RE_CENTRO.match(lin.strip())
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
        md = gr.RE_DATA.match(lin)
        if md:
            d, m, a = lin[:10].split(".")
            data = (int(a), int(m))
        elif not gr.RE_CONT.match(lin):
            continue
        cen = centro or centro_arq
        if data is None or not cen:
            continue
        grupo = gr._campo(lin, "Grupo Produto")
        # Peso Líquido embarcado. A "Qtd Ordem" é a quantidade da ORDEM de venda inteira (ex.: 1.800 t numa
        # carga de 18 t) e não pode ser somada: conferido com o Resumo manual de jun/26 (BE01 ARA = 1.139,010 t).
        qtd, un = gr._num_bi(gr._campo(lin, "Peso Líquido")), gr._campo(lin, "Unid Med").upper()
        if not grupo or not qtd:
            continue
        fator = ZS69_PARA_TONELADA.get(un)
        if fator is None:
            unid_desconhecidas[(grupo, un or "(vazio)")] += qtd
            continue
        achou = True
        tot[(cen, data[0], data[1], grupo.upper())] += qtd * fator
    avisos = [f"ZS69 {Path(caminho).name}: grupo {g} com unidade {u} ({q:,.3f}) não convertida para toneladas - "
              "linha fora do total" for (g, u), q in unid_desconhecidas.most_common()]
    return (dict(tot) if achou else None), avisos


def ler_arquivo(caminho: Path, p: Parametros):
    """Reconhece o arquivo e devolve (fonte, dados, avisos)."""
    suf = caminho.suffix.lower()
    if suf == ".txt":
        regs_zs69, avisos = ler_zs69(caminho, p)
        if regs_zs69:
            return "ZS69", regs_zs69, avisos
        tipo, regs = gm.ler_txt(caminho)
        if tipo == "estoques" and regs:
            return "ZPP12", regs, []
        if tipo == "totais" and regs:
            return "MB51", regs, []
        return None, "não reconheci o .txt (nem MB51, nem ZPP12, nem ZS69)", []
    bi = None
    try:
        bi = gr.ler_faturamento_bi(caminho)
    except Exception:                                          # noqa: BLE001
        bi = None
    if bi:
        return "BI", bi, []
    achados, _ = gm.ler_xlsx(caminho)
    mov = [r for t, r in achados if t == "totais"]
    est = [r for t, r in achados if t == "estoques"]
    if mov:
        return "MB51", [x for regs in mov for x in regs], ([] if not est else
                                                            [f"{caminho.name}: aba de estoques ignorada (use a ZPP12 em .txt)"])
    if est:
        return "ZPP12", [x for regs in est for x in regs], []
    return None, "não reconheci a planilha (nem MB51, nem export do BI)", []


# ----------------------------------------------------------------------------------------------
# Carga no banco
# ----------------------------------------------------------------------------------------------
def _registrar_arquivo(con, caminho: Path, fonte: str, h: str, chave_conteudo: str = "") -> int:
    cur = con.execute(
        "INSERT INTO arquivos (nome, caminho, fonte, sha256, bytes, chave_conteudo, importado_em, importado_por) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        (caminho.name, str(caminho), fonte, h, caminho.stat().st_size, chave_conteudo, banco.agora(), banco.usuario()))
    return cur.lastrowid


def _f(v, casas=6):
    return None if v is None else round(float(v), casas)


def carregar_mb51(con, arq_id: int, caminho: Path, regs, p: Parametros) -> tuple[int, int, list[str]]:
    """O mês de cada linha é o mês da EXTRAÇÃO (o robô filtra a MB51 pela data de lançamento do mês, e é
    essa data que casa com a posição de estoque da ZPP12 no fim do mês). A coluna 'Data de entrada' do
    layout é a data de digitação: um lançamento de 30/11 digitado em 01/12 continua em novembro.
    Só quando o nome do arquivo não diz o mês (planilha com vários meses) vale a Data de entrada."""
    lista, _ = gm.tratar_registros("totais", regs, caminho, [])
    mes_nome, ano_nome = gm.mes_ano_do_nome(caminho.stem)
    periodo = (ano_nome, mes_nome) if mes_nome and ano_nome else None
    linhas, ocorr = [], Counter()
    sem_data, digitadas_depois = 0, Counter()
    for r in lista:
        if periodo:
            if (r["_ano"], r["_mes"]) != periodo and r["_mes"]:
                digitadas_depois[(r["_ano"], r["_mes"])] += 1
            r["_ano"], r["_mes"] = periodo
        if r["_ano"] is None or r["_mes"] is None:
            sem_data += 1
            continue
        centro = (r.get("Centro") or "").upper()
        tmv = gm.para_texto(r.get("Tipo de movimento")).upper()
        material, lote = r.get("Material") or "", r.get("Lote") or ""
        qtd = r.get("Quantidade")
        if qtd is None:
            continue
        dep = (r.get("Depósito") or "").upper()
        chave = "|".join([centro, tmv, r.get("Doc.material") or "", material, lote, f"{qtd:.6f}", dep])
        chave = hashlib.sha1(chave.encode()).hexdigest()
        ocorr[chave] += 1
        grupo, cert, maq, origem = p.grupo_cert(lote)
        data = r.get("Data de entrada")
        hora = r.get("Hora do registro")
        linhas.append((arq_id, chave, ocorr[chave], centro, p.unidade_do_centro(centro), r["_ano"], r["_mes"],
                       data.isoformat() if hasattr(data, "isoformat") else (str(data) if data else None),
                       hora.isoformat() if hasattr(hora, "isoformat") else (str(hora) if hora else None),
                       tmv, material, material[:5], lote, maq, origem, grupo,
                       None if cert is None else int(cert), dep, _f(qtd), r.get("UM registro") or "",
                       r.get("Doc.material") or "", r.get("Ordem") or "", r.get("Nome do usuário") or ""))
    antes = con.total_changes
    con.executemany(
        "INSERT OR IGNORE INTO movimentos (arquivo_id, chave, ocorrencia, centro, unidade, ano, mes, data, hora, "
        "tmv, material, grupo_mat, lote, maquina, origem, grupo_cert, certificado, deposito, quantidade, um, "
        "doc_material, ordem, usuario) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", linhas)
    novas = con.total_changes - antes
    avisos = [f"{caminho.name}: {sem_data} linha(s) sem data/mês ignoradas"] if sem_data else []
    for (a, m), n in sorted(digitadas_depois.items()):
        avisos.append(f"{n} linha(s) com Data de entrada em {m:02d}/{a}: ficam em {mes_nome:02d}/{ano_nome}, "
                      "mês da extração (data de lançamento)")
    return novas, len(linhas) - novas, avisos


def carregar_zpp12(con, arq_id: int, caminho: Path, regs, p: Parametros) -> tuple[int, str, list[str]]:
    lista, _ = gm.tratar_registros("estoques", regs, caminho, [])
    centro_arq = centro_do_nome(caminho.name, p)
    linhas, cobre, avisos = [], set(), []
    for r in lista:
        if r["_ano"] is None or r["_mes"] is None:
            continue
        centro = (r.get("_centro_arq") or centro_arq or "").upper()
        unidade = p.unidade_do_centro(centro)
        peso = r.get("Peso (t)")
        if peso is None:
            continue
        material, lote = r.get("Material") or "", r.get("Lote") or ""
        grupo, cert, maq, origem = p.grupo_cert(lote)
        cobre.add((unidade, r["_ano"], r["_mes"]))
        linhas.append((arq_id, centro, unidade, r["_ano"], r["_mes"], material, material[:5], lote, maq, origem,
                       grupo, None if cert is None else int(cert), (r.get("Depósito") or "").upper(), _f(peso),
                       r.get("Qualidade") or ""))
    if not linhas:
        avisos.append(f"{caminho.name}: nenhuma linha de estoque com mês e peso (confira o nome do arquivo: precisa ter o mês, ex. 31Jan26)")
    con.executemany("INSERT INTO estoques (arquivo_id, centro, unidade, ano, mes, material, grupo_mat, lote, maquina, "
                    "origem, grupo_cert, certificado, deposito, peso, qualidade) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    linhas)
    rot = re.search(r"Est\s+Pap\s+(\w+)", caminho.name, re.I)
    rotulo = rot.group(1).capitalize() if rot else caminho.stem
    chave = "ZPP12|" + ",".join(f"{u}:{a}-{m:02d}" for u, a, m in sorted(cobre)) + "|" + rotulo
    return len(linhas), chave, avisos


def _substituir_faturamento(con, arq_id: int, fonte: str, cobre: set):
    """Apaga o faturamento da mesma fonte e unidade/mês vindo de arquivos anteriores."""
    afetados = set()
    for u, a, m in cobre:
        for (aid,) in con.execute("SELECT DISTINCT arquivo_id FROM faturamento WHERE fonte = ? AND unidade = ? AND "
                                  "ano = ? AND mes = ? AND arquivo_id <> ?", (fonte, u, a, m, arq_id)):
            afetados.add(aid)
        con.execute("DELETE FROM faturamento WHERE fonte = ? AND unidade = ? AND ano = ? AND mes = ? AND arquivo_id <> ?",
                    (fonte, u, a, m, arq_id))
    for aid in afetados:
        resta = con.execute("SELECT COUNT(*) FROM faturamento WHERE arquivo_id = ?", (aid,)).fetchone()[0]
        if not resta:
            con.execute("UPDATE arquivos SET substituido_por = ? WHERE id = ?", (arq_id, aid))


def carregar_bi(con, arq_id: int, caminho: Path, regs, p: Parametros) -> tuple[int, list[str]]:
    linhas, cobre, sem_unid, ignorados = [], set(), Counter(), Counter()
    for (local, a, m, grupo), (n, s, h) in regs.items():
        u = p.resolver_unidade(local)
        if u is None:
            sem_unid[local or "(vazio)"] += n + s + h
            continue
        g = gm.norm(grupo)
        if any(x in g for x in gr.GRUPOS_IGNORAR):              # refile, tubete, PSA, aparas: vêm da ZS69
            ignorados[grupo] += n + s + h
            continue
        secao = "Chapas" if "chapa" in g else "Embalagens"
        cobre.add((u, a, m))
        for cert, v in ((0, n), (1, s), (None, h)):
            if abs(v) > 0.0000005:
                linhas.append((arq_id, "BI", u, local, a, m, secao, grupo, cert, _f(v)))
    _substituir_faturamento(con, arq_id, "BI", cobre)
    con.executemany("INSERT INTO faturamento (arquivo_id, fonte, unidade, local, ano, mes, secao, item, certificado, "
                    "toneladas) VALUES (?,?,?,?,?,?,?,?,?,?)", linhas)
    avisos = [f"BI {caminho.name}: local '{l}' ({v:,.1f} t) não corresponde a nenhuma unidade - ajuste "
              "parametros/centros_apelidos.csv ou unidades_ke.csv" for l, v in sem_unid.most_common(8)]
    if ignorados:
        avisos.append(f"BI {caminho.name}: grupos que vêm da ZS69 e foram ignorados aqui: "
                      + ", ".join(f"{g} ({v:,.1f} t)" for g, v in ignorados.most_common(5)))
    return len(linhas), avisos


def carregar_zs69(con, arq_id: int, caminho: Path, regs, p: Parametros) -> tuple[int, list[str]]:
    linhas, cobre, sem_unid = [], set(), Counter()
    for (centro, a, m, grupo), t in regs.items():
        u = p.resolver_unidade(centro)
        if u is None:
            sem_unid[centro] += t
            continue
        regra = p.zs69.get(grupo.upper())
        cert = None if not regra or regra[1] is None else int(regra[1])
        cobre.add((u, a, m))
        linhas.append((arq_id, "ZS69", u, centro, a, m, "Outros", grupo.upper(), cert, _f(t)))
    _substituir_faturamento(con, arq_id, "ZS69", cobre)
    con.executemany("INSERT INTO faturamento (arquivo_id, fonte, unidade, local, ano, mes, secao, item, certificado, "
                    "toneladas) VALUES (?,?,?,?,?,?,?,?,?,?)", linhas)
    return len(linhas), [f"ZS69 {caminho.name}: centro {c} ({v:,.1f} t) sem unidade no Resumo"
                         for c, v in sem_unid.most_common(5)]


def importar(con, pastas, p: Parametros, avisar=print) -> list[dict]:
    """Importa todos os arquivos reconhecidos das pastas. Devolve um relatório por arquivo."""
    relatorio = []
    arquivos = listar(pastas)
    avisar(f"{len(arquivos)} arquivo(s) para conferir")
    for caminho in arquivos:
        item = {"arquivo": caminho.name, "caminho": str(caminho), "fonte": "", "status": "", "linhas": 0,
                "repetidas": 0, "avisos": []}
        relatorio.append(item)
        try:
            h = sha256(caminho)
            ja = con.execute("SELECT id, fonte FROM arquivos WHERE sha256 = ?", (h,)).fetchone()
            if ja:
                item.update(fonte=ja["fonte"], status="JÁ IMPORTADO")
                continue
            fonte, dados, avisos = ler_arquivo(caminho, p)
            if fonte is None:
                item.update(status="IGNORADO", avisos=[dados])
                continue
            item["fonte"] = fonte
            item["avisos"].extend(avisos)
            with con:                                          # tudo do arquivo entra junto, ou nada
                arq_id = _registrar_arquivo(con, caminho, fonte, h)
                if fonte == "MB51":
                    novas, rep, av = carregar_mb51(con, arq_id, caminho, dados, p)
                    item.update(linhas=novas, repetidas=rep)
                    item["avisos"].extend(av)
                elif fonte == "ZPP12":
                    n, chave, av = carregar_zpp12(con, arq_id, caminho, dados, p)
                    item["linhas"] = n
                    item["avisos"].extend(av)
                    antigos = con.execute("SELECT id FROM arquivos WHERE fonte = 'ZPP12' AND chave_conteudo = ? "
                                          "AND id <> ? AND substituido_por IS NULL", (chave, arq_id)).fetchall()
                    for (aid,) in antigos:
                        con.execute("DELETE FROM estoques WHERE arquivo_id = ?", (aid,))
                        con.execute("UPDATE arquivos SET substituido_por = ? WHERE id = ?", (arq_id, aid))
                        item["avisos"].append("substituiu a posição de estoque importada antes para o mesmo centro/mês")
                    con.execute("UPDATE arquivos SET chave_conteudo = ? WHERE id = ?", (chave, arq_id))
                elif fonte == "BI":
                    n, av = carregar_bi(con, arq_id, caminho, dados, p)
                    item["linhas"] = n
                    item["avisos"].extend(av)
                elif fonte == "ZS69":
                    n, av = carregar_zs69(con, arq_id, caminho, dados, p)
                    item["linhas"] = n
                    item["avisos"].extend(av)
                con.execute("UPDATE arquivos SET linhas = ?, linhas_repetidas = ?, obs = ? WHERE id = ?",
                            (item["linhas"], item["repetidas"], "; ".join(item["avisos"])[:2000], arq_id))
            item["status"] = "IMPORTADO"
        except Exception as e:                                 # noqa: BLE001
            item.update(status="ERRO", avisos=item["avisos"] + [f"{type(e).__name__}: {e}"])
        finally:
            extra = f", {item['repetidas']} repetida(s)" if item["repetidas"] else ""
            avisar(f"  [{item['status']:12}] {item['fonte'] or '-':5} {item['arquivo']}: {item['linhas']} linha(s){extra}")
            for a in item["avisos"]:
                avisar(f"      aviso: {a}")
    return relatorio
