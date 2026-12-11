"""Cálculo do Resumo KE a partir do banco: Movs por unidade (TMv x mês), Resumo (15 indicadores),
Consolidação MP e as conferências (exceções).

Mesmas fórmulas da planilha "Resumo KE" (aba Resumo, linhas 9 a 23 de cada unidade):
    Estoque inicial do mês m        = posição ZPP12 no fim do mês m-1 (janeiro = 31/12 do ano anterior)
    Recebimento                     = TMvs da aba "Recebimento Insumos" + "Transferências (entradas)"
    Consumo                         = TMvs da aba "Consumo na Produção"
    Faturamento cert. (chapas/emb.) = BI, peso S;  não certificado = BI, peso N
    Faturamento cert. (outros)      = ZS69 certificada + "Papel Certificado" (= -TMvs da aba
                                      "Transferências (saídas)" com lote certificado pela tabela de máquinas)
    Fator de conversão global       = (100 - Refugo %) / 100
    Consolidação MP                 = estoque inicial + todas as TMvs do mês - estoque final (deve dar 0)
Certificado / não certificado: Tipo Cert pela tabela de máquinas (2 primeiros dígitos do lote).
"""
from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field

from .parametros import GRUPO_NC, GRUPO_SEM_CERT, GRUPO_SEM_LOTE, Parametros

MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
TOLERANCIA_T = 0.01            # consolidação acima disso (em t) vira exceção
ABAS_RECEBIMENTO = ("Recebimento Insumos", "Transferências (entradas)")
ABA_CONSUMO = "Consumo na Produção"
ABA_TRANSF_SAIDAS = "Transferências (saídas)"
SEMPRE_NA_CONSOLIDACAO = ("Consumo na produção (261/262)",)

IND_RESUMO = [
    "Estoque inicial de matéria-prima certificada",
    "Estoque inicial de matéria-prima não certificada",
    "Estoque de MP total",
    "Recebimento de matéria-prima certificada",
    "Recebimento de matéria-prima não certificada",
    "Recebimento de MP total",
    "Consumo de MP certificada",
    "Consumo de MP não certificada",
    "Consumo de MP total",
    "Faturamento certificado (chapas e embalagens)",
    "Faturamento certificado (outros)",
    "Faturamento não certificado (opcional)",
    "Faturamento total",
    "Refugo total (%)",
    "Fator de conversão global",
]
FONTE_IND = {
    0: "ZPP12", 1: "ZPP12", 2: "ZPP12", 3: "MB51", 4: "MB51", 5: "MB51", 6: "MB51", 7: "MB51", 8: "MB51",
    9: "BI", 10: "ZS69 + MB51 (papel cert. transferido)", 11: "BI", 12: "BI + ZS69", 13: "Controladoria", 14: "calculado",
}
SEM_TOTAL = {0, 1, 2, 13, 14}           # linhas sem total anual (estoques e índices)


def faixa_meses(ms) -> str:
    """[1,2,3,5] -> 'Jan a Mar, Mai'."""
    ms, out, i = sorted(ms), [], 0
    while i < len(ms):
        j = i
        while j + 1 < len(ms) and ms[j + 1] == ms[j] + 1:
            j += 1
        out.append(MESES[ms[i] - 1] if i == j else f"{MESES[ms[i] - 1]} a {MESES[ms[j] - 1]}")
        i = j + 1
    return ", ".join(out)


def _soma(vs):
    vs = [v for v in vs if v is not None]
    return sum(vs) if vs else None


@dataclass
class Unidade:
    codigo: str
    nome: str
    meses_mb51: set = field(default_factory=set)
    meses_estoque: set = field(default_factory=set)        # slots com ZPP12 (0 = dez do ano anterior)
    meses_fat: set = field(default_factory=set)
    # Movs: grupo -> tmv -> [12 meses]; detalhe por grupo de material
    movs: dict = field(default_factory=dict)
    movs_mat: dict = field(default_factory=dict)          # (grupo, tmv) -> grupo_mat -> [12]
    resumo: list = field(default_factory=list)            # [(indicador, fonte, [12], total)]
    disponibilidade: dict = field(default_factory=dict)
    consolidacao: dict = field(default_factory=dict)      # grupo -> [(linha, tipo, [12])]


@dataclass
class Resultado:
    ano: int
    unidades: list = field(default_factory=list)
    excecoes: list = field(default_factory=list)
    ultimo_mes: int = 0
    totais_fonte: dict = field(default_factory=dict)


def calcular(con, p: Parametros, ano: int) -> Resultado:
    res = Resultado(ano=ano)
    exc = res.excecoes

    def excecao(grav, tipo, msg, unidade=None, mes=None, t=None):
        exc.append({"gravidade": grav, "tipo": tipo, "mensagem": msg, "unidade": unidade, "ano": ano,
                    "mes": mes, "toneladas": None if t is None else round(t, 3)})

    ativas = p.unidades_do_ano(ano)
    codigos = {u.codigo for u in ativas}
    aba_da_tmv = {t: r.get("aba_resumo", "") for t, r in p.tmvs.items()}
    linha_da_tmv = {t: (r.get("linha_consolidacao") or f"TMv {t}") for t, r in p.tmvs.items()}
    ordem_linhas = list(dict.fromkeys(linha_da_tmv.values()))

    # --- dados fora das unidades do ano (centro sem cadastro, PL01 em 2026...) ---------------
    for r in con.execute("SELECT unidade, COUNT(*) n, SUM(ABS(quantidade)) t FROM movimentos WHERE ano = ? "
                         "GROUP BY unidade", (ano,)):
        if r["unidade"] not in codigos:
            fora = next((u for u in p.unidades if u.codigo == r["unidade"]), None)
            motivo = (f"{fora.rotulo} não entra no Resumo KE de {ano} (unidades_ke.csv)" if fora else
                      f"centro {r['unidade']} não está em unidades_ke.csv nem em centros_apelidos.csv")
            excecao("ATENÇÃO", "Centro fora do Resumo", f"{motivo}: {r['n']} linha(s) da MB51 não usadas",
                    r["unidade"], t=r["t"])
    # Mês de referência: o último mês com MB51 em pelo menos metade das unidades (lançamentos soltos do
    # começo do mês seguinte, que vêm junto no export, não contam como mês fechado)
    por_mes = dict(con.execute("SELECT mes, COUNT(DISTINCT unidade) FROM movimentos WHERE ano = ? GROUP BY mes",
                               (ano,)).fetchall())
    n_unid = con.execute("SELECT COUNT(DISTINCT unidade) FROM movimentos WHERE ano = ?", (ano,)).fetchone()[0]
    res.ultimo_mes = max((m for m, n in por_mes.items() if n * 2 >= n_unid), default=0)

    for u in ativas:
        un = Unidade(u.codigo, u.rotulo)
        res.unidades.append(un)
        cod = u.codigo

        # --- Movs: TMv x mês por grupo de certificação ----------------------------------------
        movs = defaultdict(lambda: defaultdict(lambda: [0.0] * 12))
        mat = defaultdict(lambda: defaultdict(lambda: [0.0] * 12))
        linhas_mb51 = 0
        for r in con.execute("SELECT grupo_cert, tmv, grupo_mat, mes, SUM(quantidade) q, COUNT(*) n FROM movimentos "
                             "WHERE unidade = ? AND ano = ? GROUP BY grupo_cert, tmv, grupo_mat, mes",
                             (cod, ano)):
            g, t, m = r["grupo_cert"], r["tmv"], r["mes"]
            movs[g][t][m - 1] += r["q"]
            mat[(g, t)][r["grupo_mat"] or "(sem material)"][m - 1] += r["q"]
            un.meses_mb51.add(m)
            linhas_mb51 += r["n"]
        ordem_g = sorted(movs, key=lambda g: (p.ordem_grupo(g), g))
        un.movs = {g: dict(sorted(movs[g].items())) for g in ordem_g}
        un.movs_mat = {k: dict(sorted(v.items())) for k, v in mat.items()}

        # --- Estoques (slot 0 = dez do ano anterior, 1..12 = fim de cada mês) ------------------
        est = defaultdict(lambda: [None] * 13)
        for r in con.execute("SELECT grupo_cert, ano, mes, SUM(peso) t FROM estoques WHERE unidade = ? AND "
                             "(ano = ? OR (ano = ? AND mes = 12)) GROUP BY grupo_cert, ano, mes",
                             (cod, ano, ano - 1)):
            slot = r["mes"] if r["ano"] == ano else 0
            est[r["grupo_cert"]][slot] = (est[r["grupo_cert"]][slot] or 0.0) + r["t"]
            un.meses_estoque.add(slot)
        for slot in un.meses_estoque:                       # grupo sem estoque num mês com ZPP12 = 0
            for g in est:
                if est[g][slot] is None:
                    est[g][slot] = 0.0

        def estoque(slot, cert):
            if slot not in un.meses_estoque:
                return None
            return sum(v[slot] or 0.0 for g, v in est.items() if g != GRUPO_SEM_LOTE and
                       bool(p.grupo_certificado(g)) == cert)

        # --- Faturamento -------------------------------------------------------------------------
        fat = defaultdict(lambda: [0.0] * 12)              # chave -> meses
        sem_regra_zs69 = defaultdict(float)
        zs69_proposta = defaultdict(float)
        for r in con.execute("SELECT fonte, secao, item, certificado, mes, SUM(toneladas) t FROM faturamento "
                             "WHERE unidade = ? AND ano = ? GROUP BY fonte, secao, item, certificado, mes",
                             (cod, ano)):
            m = r["mes"] - 1
            un.meses_fat.add(r["mes"])
            if r["fonte"] == "BI":
                if r["certificado"] == 1:
                    fat["bi_cert"][m] += r["t"]
                elif r["certificado"] == 0:
                    fat["bi_nc"][m] += r["t"]
                else:
                    fat["bi_sem_atrib"][m] += r["t"]
            else:
                if (r["item"] or "").upper() in p.zs69_proposta:
                    zs69_proposta[r["item"]] += r["t"]
                if r["certificado"] == 1:
                    fat["zs_cert"][m] += r["t"]
                elif r["certificado"] == 0:
                    fat["zs_nc"][m] += r["t"]
                else:
                    sem_regra_zs69[r["item"]] += r["t"]
        for g, t in sem_regra_zs69.items():
            excecao("EXCEÇÃO", "ZS69 sem regra", f"grupo {g} da ZS69 sem linha definida em parametros/zs69_grupos.csv "
                    "(fica fora do Faturamento certificado)", cod, t=t)
        for g, t in zs69_proposta.items():
            excecao("ATENÇÃO", "ZS69 regra em proposta", f"grupo {g} da ZS69 usa regra ainda em proposta "
                    "(parametros/zs69_grupos.csv), confirmar com o gestor", cod, t=t)
        if any(abs(v) > 0.0005 for v in fat["bi_sem_atrib"]):
            excecao("ATENÇÃO", "BI sem certificação", "faturamento do BI na coluna '#' (certificação não atribuída) "
                    "fora do Resumo", cod, t=sum(fat["bi_sem_atrib"]))

        # --- Resumo (15 indicadores) ------------------------------------------------------------
        def soma_aba(abas, cert, m):
            if (m + 1) not in un.meses_mb51:
                return None
            tot = 0.0
            for g, tmvs in movs.items():
                if g == GRUPO_SEM_LOTE or bool(p.grupo_certificado(g)) != cert:
                    continue
                for t, vs in tmvs.items():
                    if aba_da_tmv.get(t) in abas:
                        tot += vs[m]
            return tot

        def fat_mes(chave, m):
            return fat[chave][m] if (m + 1) in un.meses_fat else None

        linhas = [[None] * 12 for _ in IND_RESUMO]
        for m in range(12):
            ei_c, ei_n = estoque(m, True), estoque(m, False)
            linhas[0][m], linhas[1][m] = ei_c, ei_n
            linhas[2][m] = None if ei_c is None else ei_c + (ei_n or 0.0)
            rc, rn = soma_aba(ABAS_RECEBIMENTO, True, m), soma_aba(ABAS_RECEBIMENTO, False, m)
            linhas[3][m], linhas[4][m] = rc, rn
            linhas[5][m] = None if rc is None else rc + rn
            cc, cn = soma_aba((ABA_CONSUMO,), True, m), soma_aba((ABA_CONSUMO,), False, m)
            linhas[6][m], linhas[7][m] = cc, cn
            linhas[8][m] = None if cc is None else cc + cn
            fc, fz, fn = fat_mes("bi_cert", m), fat_mes("zs_cert", m), fat_mes("bi_nc", m)
            ts = soma_aba((ABA_TRANSF_SAIDAS,), True, m)
            papel_cert = None if ts is None else -ts          # "Papel Certificado" da aba Faturamento
            fo = None if fz is None and papel_cert is None else (fz or 0.0) + (papel_cert or 0.0)
            linhas[9][m], linhas[10][m], linhas[11][m] = fc, fo, fn
            linhas[12][m] = None if fc is None else fc + (fo or 0.0) + (fn or 0.0)
            tw = p.tw.get((cod, ano, m + 1))
            linhas[13][m] = tw[0] if tw else None
            linhas[14][m] = (100 - tw[0]) / 100 if tw and tw[0] > 0 else None
        un.resumo = [(IND_RESUMO[i], FONTE_IND[i], linhas[i], None if i in SEM_TOTAL else _soma(linhas[i]))
                     for i in range(len(IND_RESUMO))]

        # --- Disponibilidade (coluna Q da planilha: faturamento / MP disponível x fator médio) ----
        fechados = [m for m in range(1, 13) if m in un.meses_mb51 and (m - 1) in un.meses_estoque
                    and m in un.meses_estoque]
        if fechados:
            m0, m1 = fechados[0], fechados[-1]
            disp = (estoque(m0 - 1, True) + estoque(m0 - 1, False) + sum(linhas[5][m - 1] for m in fechados)
                    - estoque(m1, True) - estoque(m1, False))
            fat_prod = sum((linhas[9][m - 1] or 0.0) + (linhas[11][m - 1] or 0.0) for m in fechados)
            fatores = [linhas[14][m - 1] for m in fechados if linhas[14][m - 1] is not None]
            fmed = sum(fatores) / len(fatores) if fatores else None
            razao = fat_prod / disp if disp else None
            un.disponibilidade = {"meses": f"{MESES[m0 - 1]} a {MESES[m1 - 1]}", "mp_disponivel": disp,
                                  "faturamento_produtos": fat_prod, "razao": razao, "fator_medio": fmed,
                                  "resultado": (None if razao is None or fmed is None or not fat_prod else
                                                ("menor" if razao < fmed else "maior"))}
            if un.disponibilidade["resultado"] == "maior":
                excecao("EXCEÇÃO", "Disponibilidade", f"faturamento/MP disponível = {razao:.2f} maior que o fator "
                        f"de conversão médio {fmed:.2f} ({un.disponibilidade['meses']})", cod)

        # --- Consolidação MP -------------------------------------------------------------------
        grupos = [g for g in sorted(set(movs) | set(est), key=lambda g: (p.ordem_grupo(g), g)) if g != GRUPO_SEM_LOTE]
        for g in grupos:
            por_linha = defaultdict(lambda: [0.0] * 12)
            for t, vs in movs.get(g, {}).items():
                nome = linha_da_tmv.get(t, f"TMv {t} — SEM REGRA (exceção)")
                for m in range(12):
                    por_linha[nome][m] += vs[m]
            ei = [est[g][m] if m in un.meses_estoque else None for m in range(12)]
            ef = [est[g][m + 1] if (m + 1) in un.meses_estoque else None for m in range(12)]
            corpo = []
            for nome in ordem_linhas + sorted(n for n in por_linha if n not in ordem_linhas):
                vs = por_linha.get(nome)
                if nome in SEMPRE_NA_CONSOLIDACAO or (vs and any(abs(v) > 0.0005 for v in vs)):
                    corpo.append((nome, "sem_regra" if "SEM REGRA" in nome else "mov",
                                  [vs[m] if vs and (m + 1) in un.meses_mb51 else None for m in range(12)]))
            dif = []
            for m in range(12):
                if ei[m] is None or ef[m] is None or (m + 1) not in un.meses_mb51:
                    dif.append(None)
                    continue
                dif.append(ei[m] + sum(v[m] or 0.0 for _, _, v in corpo) - ef[m])
                if abs(dif[-1]) > TOLERANCIA_T:
                    excecao("EXCEÇÃO", "Consolidação MP", f"{g}: estoque inicial + movimentos - estoque final = "
                            f"{dif[-1]:,.3f} t (deveria ser 0)", cod, m + 1, dif[-1])
            un.consolidacao[g] = ([("Estoque inicial (ZPP12)", "est", ei)] + corpo +
                                  [("Estoque final (ZPP12)", "est", ef), (f"Consolidação {g}", "dif", dif)])

        # --- conferências da unidade --------------------------------------------------------------
        for r in con.execute("SELECT tmv, COUNT(*) n, SUM(quantidade) t FROM movimentos WHERE unidade = ? AND ano = ? "
                             "GROUP BY tmv", (cod, ano)):
            if r["tmv"] not in p.tmvs:
                excecao("EXCEÇÃO", "TMv sem regra", f"TMv {r['tmv']} sem regra aprovada em parametros/tmvs_ke.csv "
                        f"({r['n']} linha(s)) - classifique antes de publicar", cod, t=r["t"])
        for r in con.execute("SELECT grupo_cert, maquina, COUNT(*) n, SUM(ABS(quantidade)) t FROM movimentos "
                             "WHERE unidade = ? AND ano = ? AND grupo_cert IN (?, ?) GROUP BY grupo_cert, maquina",
                             (cod, ano, GRUPO_SEM_CERT, GRUPO_SEM_LOTE)):
            if r["grupo_cert"] == GRUPO_SEM_CERT:
                excecao("ATENÇÃO", "Lote sem certificação", f"{r['n']} linha(s) da MB51 com lote da máquina "
                        f"{r['maquina'] if r['maquina'] is not None else '?'} fora da tabela de máquinas: tratadas "
                        "como NÃO certificadas", cod, t=r["t"])
            else:
                excecao("INFO", "Linhas sem lote", f"{r['n']} linha(s) da MB51 sem lote ficam fora do Resumo "
                        "(aparecem na aba Movs)", cod, t=r["t"])
        limite = res.ultimo_mes
        faltas = defaultdict(list)
        for m in range(1, limite + 1):
            if m not in un.meses_mb51:
                faltas["Falta MB51"].append(m)
                continue
            if (m - 1) not in un.meses_estoque or m not in un.meses_estoque:
                faltas["Falta ZPP12"].append(m)
            if m not in un.meses_fat:
                faltas["Falta faturamento"].append(m)
            if (cod, ano, m) not in p.tw:
                faltas["Falta Total Waste"].append(m)
        textos = {
            "Falta MB51": "sem movimentos da MB51 importados",
            "Falta ZPP12": "sem a posição de estoque (ZPP12) do fim do mês e/ou do mês anterior: estoque e "
                           "consolidação ficam em branco",
            "Falta faturamento": "sem faturamento (export do BI e ZS69) importado",
            "Falta Total Waste": "refugo (%) não informado em parametros/total_waste.csv",
        }
        depois = sorted(m for m in un.meses_mb51 if m > limite)
        if depois:
            excecao("ATENÇÃO", "Mês parcial", f"{faixa_meses(depois)}: há lançamentos da MB51 depois do mês de "
                    f"referência ({MESES[limite - 1]}); o mês aparece incompleto até a extração dele", cod,
                    depois[0] if len(depois) == 1 else None,
                    sum(abs(vs[m - 1]) for tm in movs.values() for vs in tm.values() for m in depois))
        for tipo, ms in faltas.items():
            excecao("ATENÇÃO", tipo, f"{faixa_meses(ms)}: {textos[tipo]}", cod, ms[0] if len(ms) == 1 else None)
        res.totais_fonte[cod] = linhas_mb51

    ordem = {"EXCEÇÃO": 0, "ATENÇÃO": 1, "INFO": 2}
    ordem_u = {u.codigo: i for i, u in enumerate(p.unidades)}
    exc.sort(key=lambda e: (ordem[e["gravidade"]], e["tipo"], ordem_u.get(e["unidade"], 99), e["mes"] or 0))
    return res
