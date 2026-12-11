"""Relatório HTML do Resumo KE (um arquivo só, abre em qualquer navegador, sem internet).

Abas:
    Movs por unidade   tabela dinâmica TMv x mês (Jan..Dez + Total), agrupada por Tipo Cert;
                       clique numa TMv para abrir os grupos de material que a formam
    Resumo             os 15 indicadores por unidade (mesmas linhas da aba Resumo da planilha)
    Consolidação MP    estoque inicial + movimentos - estoque final, por grupo de certificação
    Conferências       exceções e avisos (o que precisa ser resolvido antes de publicar)
    Arquivos           de onde veio cada dado (arquivo, fonte, hash) e versão dos parâmetros
"""
from __future__ import annotations

import datetime as dt
import html
from pathlib import Path

from .calculo import MESES, Resultado
from .parametros import GRUPO_SEM_CERT, GRUPO_SEM_LOTE, Parametros


def esc(v) -> str:
    return html.escape(str(v if v is not None else ""))


def num(v, casas=1, vazio="") -> str:
    if v is None:
        return vazio
    if abs(v) < 0.5 * 10 ** -casas:
        v = 0.0
    s = f"{v:,.{casas}f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def cel(v, casas=1, vazio="", cls="") -> str:
    classes = ["n"] + ([cls] if cls else []) + (["neg"] if v is not None and v < -0.0005 else [])
    titulo = f' title="{num(v, 3)}"' if v is not None else ""
    return f'<td class="{" ".join(classes)}"{titulo}>{num(v, casas, vazio)}</td>'


CSS = """
:root{--tinta:#1d2733;--suave:#5b6b7c;--linha:#dfe5eb;--fundo:#f5f7f9;--card:#fff;--verde:#1f6f4a;--verde-cl:#e7f3ec;
--azul:#1f4e79;--azul-cl:#e9f0f7;--verm:#a4262c;--verm-cl:#fbeaea;--amar:#8a5a00;--amar-cl:#fdf3dc}
*{box-sizing:border-box}body{margin:0;font:14px/1.45 "Segoe UI",system-ui,sans-serif;color:var(--tinta);background:var(--fundo)}
header{background:var(--card);border-bottom:1px solid var(--linha);padding:14px 24px 0;position:sticky;top:0;z-index:5}
h1{font-size:19px;margin:0 0 2px}.sub{color:var(--suave);font-size:12.5px}
.barra{display:flex;gap:16px;align-items:flex-end;flex-wrap:wrap;margin-top:10px}
nav{display:flex;gap:2px}nav button{border:0;background:none;padding:9px 14px;font:inherit;color:var(--suave);cursor:pointer;border-bottom:3px solid transparent}
nav button[aria-selected=true]{color:var(--tinta);border-bottom-color:var(--azul);font-weight:600}
nav .qt{display:inline-block;min-width:18px;padding:0 5px;margin-left:4px;border-radius:9px;font-size:11px;background:var(--verm-cl);color:var(--verm)}
label.filtro{margin-left:auto;padding-bottom:8px;color:var(--suave);font-size:13px}select{font:inherit;padding:4px 6px;border:1px solid var(--linha);border-radius:4px;margin-left:6px}
main{padding:18px 24px 40px}section.aba{display:none}section.aba.ativa{display:block}
.unid{background:var(--card);border:1px solid var(--linha);border-radius:6px;margin:0 0 18px;overflow:auto}
.unid h2{font-size:15px;margin:0;padding:10px 14px;border-bottom:1px solid var(--linha);display:flex;gap:12px;align-items:baseline}
.unid h2 .meta{font-weight:400;color:var(--suave);font-size:12px}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th,td{padding:4px 8px;border-bottom:1px solid var(--linha);white-space:nowrap}th{font-size:12px;color:var(--suave);font-weight:600;text-align:right;background:#fafbfc;position:sticky;top:0}
th.t,td.t{text-align:left}td.n{text-align:right}td.neg{color:var(--verm)}td.tot,th.tot{font-weight:600;background:#f7f9fb}
td.desc{color:var(--suave);max-width:280px;overflow:hidden;text-overflow:ellipsis}
tr.grupo td{background:var(--azul-cl);font-weight:600;color:var(--azul)}tr.geral td{font-weight:700;border-top:2px solid var(--tinta)}
tr.tmv{cursor:pointer}tr.tmv:hover td{background:#f2f6fa}tr.tmv td.t:first-child::before{content:"▸ ";color:var(--suave)}
tr.tmv.aberta td.t:first-child::before{content:"▾ "}tr.det td{font-size:12.5px;color:var(--suave);background:#fcfdfd}tr.det td.t:first-child{padding-left:28px}
tr.det[hidden]{display:none}
.selo{display:inline-block;padding:0 6px;border-radius:3px;font-size:11px;font-weight:600}
.selo.exc{background:var(--verm-cl);color:var(--verm)}.selo.ate{background:var(--amar-cl);color:var(--amar)}.selo.inf{background:var(--azul-cl);color:var(--azul)}.selo.ok{background:var(--verde-cl);color:var(--verde)}
tr.dif td{font-weight:600}tr.dif td.ruim{background:var(--verm-cl);color:var(--verm)}tr.dif td.bom{color:var(--verde)}
tr.est td{background:#fafbfc}tr.semregra td{background:var(--verm-cl)}
td.fonte{color:var(--suave);font-size:11.5px;text-align:left}
.nota{color:var(--suave);font-size:12.5px;margin:0 0 14px;max-width:1100px}
.disp{padding:8px 14px;font-size:13px;border-top:1px solid var(--linha);background:#fafbfc}
.vazio{padding:14px;color:var(--suave)}
.resumo-exc{display:flex;gap:10px;margin-bottom:14px;flex-wrap:wrap}.resumo-exc div{background:var(--card);border:1px solid var(--linha);border-radius:6px;padding:10px 14px;min-width:150px}
.resumo-exc b{display:block;font-size:22px}
@media print{header{position:static}nav,label.filtro{display:none}section.aba{display:block!important;page-break-before:always}}
"""

JS = """
const abas=[...document.querySelectorAll('nav button')];
function mostrar(id){abas.forEach(b=>b.setAttribute('aria-selected',b.dataset.aba===id));
 document.querySelectorAll('section.aba').forEach(s=>s.classList.toggle('ativa',s.id===id));history.replaceState(null,'','#'+id);}
abas.forEach(b=>b.addEventListener('click',()=>mostrar(b.dataset.aba)));
mostrar((location.hash||'#movs').slice(1));
document.getElementById('unidade').addEventListener('change',e=>{const u=e.target.value;
 document.querySelectorAll('[data-unidade]').forEach(el=>{el.hidden=!!u&&el.dataset.unidade!==u;});});
document.querySelectorAll('tr.tmv').forEach(tr=>tr.addEventListener('click',()=>{const k=tr.dataset.k;const ab=!tr.classList.contains('aberta');
 tr.classList.toggle('aberta',ab);document.querySelectorAll('tr.det[data-k="'+k+'"]').forEach(d=>d.hidden=!ab);}));
"""


def _cab_meses(primeira="TMv", segunda="Descrição", total="Total Geral"):
    cols = f'<th class="t">{esc(primeira)}</th>' + (f'<th class="t">{esc(segunda)}</th>' if segunda else "")
    return "<tr>" + cols + "".join(f"<th>{m}</th>" for m in MESES) + f'<th class="tot">{esc(total)}</th></tr>'


def aba_movs(res: Resultado, p: Parametros) -> str:
    partes = ['<p class="nota">Soma da quantidade (t) da MB51 por tipo de movimento e mês, como a tabela dinâmica da '
              'planilha Movs, mas com as TMvs no lugar dos materiais. O agrupamento é o Tipo Cert do lote (tabela de '
              'máquinas). Clique numa TMv para ver os grupos de material.</p>']
    k = 0
    for u in res.unidades:
        meta = (f"{len(u.meses_mb51)} mês(es) com MB51" if u.meses_mb51 else "sem MB51 importada")
        partes.append(f'<div class="unid" data-unidade="{esc(u.codigo)}"><h2>{esc(u.nome)}<span class="meta">{meta}</span></h2>')
        if not u.movs:
            partes.append('<div class="vazio">Nenhum movimento importado para esta unidade.</div></div>')
            continue
        linhas = [f"<table>{_cab_meses()}"]
        geral = [0.0] * 12
        tem = [m + 1 in u.meses_mb51 for m in range(12)]

        def mes(vs):                                   # mês sem MB51 fica em branco, como na dinâmica
            return "".join(cel(v if tem[m] else None) for m, v in enumerate(vs))
        for g, tmvs in u.movs.items():
            sub = [sum(vs[m] for vs in tmvs.values()) for m in range(12)]
            rot = g + (" (fora do Resumo)" if g == GRUPO_SEM_LOTE else
                       " (tratado como não certificado)" if g == GRUPO_SEM_CERT else "")
            linhas.append(f'<tr class="grupo"><td class="t" colspan="2">{esc(rot)}</td>'
                          + mes(sub) + cel(sum(sub), cls="tot") + "</tr>")
            for t, vs in tmvs.items():
                k += 1
                regra = p.regra_tmv(t)
                desc = esc(regra.get("descricao", "")) if regra else '<span class="selo exc">SEM REGRA</span>'
                linhas.append(f'<tr class="tmv" data-k="{k}"><td class="t">{esc(t)}</td><td class="t desc">{desc}</td>'
                              + mes(vs) + cel(sum(vs), cls="tot") + "</tr>")
                for gm_, vm in u.movs_mat.get((g, t), {}).items():
                    linhas.append(f'<tr class="det" data-k="{k}" hidden><td class="t">{esc(gm_)}</td><td></td>'
                                  + mes(vm) + cel(sum(vm), cls="tot") + "</tr>")
            if g != GRUPO_SEM_LOTE:
                geral = [a + b for a, b in zip(geral, sub)]
        linhas.append('<tr class="geral"><td class="t" colspan="2">Total geral (sem as linhas sem lote)</td>'
                      + mes(geral) + cel(sum(geral), cls="tot") + "</tr></table></div>")
        partes.extend(linhas)
    return "\n".join(partes)


def aba_resumo(res: Resultado) -> str:
    partes = ['<p class="nota">Mesmas linhas da aba Resumo da planilha. Estoque inicial do mês = posição da ZPP12 no '
              'fim do mês anterior. Recebimento = Recebimento Insumos + Transferências (entradas). Célula vazia = '
              'dado ainda não importado (diferente de zero).</p>']
    for u in res.unidades:
        partes.append(f'<div class="unid" data-unidade="{esc(u.codigo)}"><h2>{esc(u.nome)}</h2><table>'
                      + _cab_meses("Item", "Fonte", "Total"))
        for i, (ind, fonte, vs, tot) in enumerate(u.resumo):
            casas = 2 if i == 13 else (3 if i == 14 else 1)
            forte = ' class="tot"' if i in (2, 5, 8, 12) else ""
            partes.append(f'<tr{forte}><td class="t">{esc(ind)}</td><td class="fonte">{esc(fonte)}</td>'
                          + "".join(cel(v, casas) for v in vs) + cel(tot, casas, cls="tot") + "</tr>")
        partes.append("</table>")
        d = u.disponibilidade
        if d and d.get("resultado"):
            selo = "ok" if d["resultado"] == "menor" else "exc"
            partes.append(f'<div class="disp">Disponibilidade ({esc(d["meses"])}): faturamento de produtos '
                          f'{num(d["faturamento_produtos"])} t ÷ MP disponível {num(d["mp_disponivel"])} t = '
                          f'<b>{num(d["razao"], 2)}</b>, fator de conversão médio <b>{num(d["fator_medio"], 2)}</b> '
                          f'<span class="selo {selo}">{esc(d["resultado"])}</span></div>')
        elif d:
            partes.append(f'<div class="disp">Disponibilidade ({esc(d["meses"])}): MP disponível '
                          f'{num(d["mp_disponivel"])} t; falta faturamento ou refugo para comparar.</div>')
        partes.append("</div>")
    return "\n".join(partes)


def aba_consolidacao(res: Resultado) -> str:
    partes = ['<p class="nota">Por grupo de certificação: estoque inicial (ZPP12) + todas as TMvs do mês (MB51) − '
              'estoque final (ZPP12). O resultado deve ser zero; diferença acima de 0,01 t aparece em vermelho e vai '
              'para as Conferências. A linha de cada TMv vem de parametros/tmvs_ke.csv.</p>']
    for u in res.unidades:
        partes.append(f'<div class="unid" data-unidade="{esc(u.codigo)}"><h2>{esc(u.nome)}</h2>')
        if not u.consolidacao:
            partes.append('<div class="vazio">Sem dados.</div></div>')
            continue
        partes.append(f"<table>{_cab_meses('Grupo', 'Item', 'Total')}")
        for g, linhas in u.consolidacao.items():
            for j, (nome, tipo, vs) in enumerate(linhas):
                grupo_cel = f'<td class="t"><b>{esc(g)}</b></td>' if j == 0 else '<td class="t"></td>'
                if tipo == "dif":
                    cels = "".join(('<td class="n"></td>' if v is None else
                                    f'<td class="n {"ruim" if abs(v) > 0.01 else "bom"}" title="{num(v, 3)}">'
                                    f'{num(v, 2)}</td>') for v in vs)
                    partes.append(f'<tr class="dif">{grupo_cel}<td class="t">{esc(nome)}</td>{cels}<td></td></tr>')
                else:
                    cls = {"est": "est", "sem_regra": "semregra"}.get(tipo, "")
                    tot = None if tipo == "est" else (sum(v for v in vs if v is not None) if any(v is not None for v in vs) else None)
                    partes.append(f'<tr class="{cls}">{grupo_cel}<td class="t">{esc(nome)}</td>'
                                  + "".join(cel(v) for v in vs) + cel(tot, cls="tot") + "</tr>")
        partes.append("</table></div>")
    return "\n".join(partes)


def aba_conferencias(res: Resultado, p: Parametros) -> str:
    cont = {g: sum(1 for e in res.excecoes if e["gravidade"] == g) for g in ("EXCEÇÃO", "ATENÇÃO", "INFO")}
    partes = ['<p class="nota">EXCEÇÃO precisa ser resolvida (ou justificada) antes de publicar o Resumo. ATENÇÃO é '
              'dado faltando ou tratado por regra. As mesmas linhas ficam gravadas no banco (tabela excecoes).</p>',
              '<div class="resumo-exc">' + "".join(f'<div><span class="selo {c}">{g}</span><b>{cont[g]}</b></div>'
                                                   for g, c in (("EXCEÇÃO", "exc"), ("ATENÇÃO", "ate"), ("INFO", "inf")))
              + "</div>"]
    if not res.excecoes:
        return "\n".join(partes + ['<div class="unid"><div class="vazio">Nenhuma conferência pendente.</div></div>'])
    partes.append('<div class="unid"><table><tr><th class="t">Gravidade</th><th class="t">Tipo</th>'
                  '<th class="t">Unidade</th><th class="t">Mês</th><th>t</th><th class="t">O que fazer / detalhe</th></tr>')
    for e in res.excecoes:
        c = {"EXCEÇÃO": "exc", "ATENÇÃO": "ate"}.get(e["gravidade"], "inf")
        unid = e["unidade"] or ""
        attr = f' data-unidade="{esc(unid)}"' if unid else ""
        partes.append(f'<tr{attr}><td class="t"><span class="selo {c}">{esc(e["gravidade"])}</span></td>'
                      f'<td class="t">{esc(e["tipo"])}</td><td class="t">{esc(p.nome_unidade(unid) if unid else "")}</td>'
                      f'<td class="t">{esc(MESES[e["mes"] - 1] if e.get("mes") else "")}</td>{cel(e.get("toneladas"))}'
                      f'<td class="t" style="white-space:normal">{esc(e["mensagem"])}</td></tr>')
    partes.append("</table></div>")
    return "\n".join(partes)


def aba_arquivos(arquivos, p: Parametros, execucao: dict) -> str:
    partes = [f'<p class="nota">Execução nº {esc(execucao.get("id", ""))} em {esc(execucao.get("quando", ""))} por '
              f'{esc(execucao.get("usuario", ""))}. Parâmetros (pasta parametros/) versão <b>{esc(p.hash)}</b>. '
              'O SHA-256 identifica cada arquivo de origem: se o arquivo mudar, o código muda.</p>',
              '<div class="unid"><table><tr><th class="t">Fonte</th><th class="t">Arquivo</th><th>Linhas</th>'
              '<th>Repetidas</th><th class="t">Importado em</th><th class="t">SHA-256</th><th class="t">Avisos</th></tr>']
    for a in arquivos:
        partes.append(f'<tr><td class="t">{esc(a["fonte"])}</td><td class="t">{esc(a["nome"])}</td>'
                      f'<td class="n">{a["linhas"]:,}</td><td class="n">{a["linhas_repetidas"]:,}</td>'
                      f'<td class="t">{esc((a["importado_em"] or "").replace("T", " "))}</td>'
                      f'<td class="t"><code>{esc(a["sha256"][:16])}…</code></td>'
                      f'<td class="t" style="white-space:normal">{esc(a["obs"] or "")}</td></tr>')
    if not arquivos:
        partes.append('<tr><td class="t" colspan="7">Nenhum arquivo importado.</td></tr>')
    partes.append("</table></div>")
    return "\n".join(partes)


def gerar(res: Resultado, p: Parametros, arquivos, destino: Path, execucao: dict | None = None) -> Path:
    execucao = execucao or {}
    n_exc = sum(1 for e in res.excecoes if e["gravidade"] == "EXCEÇÃO")
    opcoes = "".join(f'<option value="{esc(u.codigo)}">{esc(u.nome)}</option>' for u in res.unidades)
    periodo = f"MB51 até {MESES[res.ultimo_mes - 1].lower()}/{res.ano}" if res.ultimo_mes else "sem MB51 importada"
    corpo = f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Resumo FSC KE {res.ano}</title><style>{CSS}</style></head><body>
<header><h1>Resumo FSC KE {res.ano}</h1>
<div class="sub">{esc(periodo)} · {len(res.unidades)} unidades · gerado em {dt.datetime.now():%d/%m/%Y %H:%M}
 · parâmetros {esc(p.hash)}{' · <b style="color:#a4262c">' + str(n_exc) + ' exceção(ões) pendente(s)</b>' if n_exc else ''}</div>
<div class="barra"><nav role="tablist">
<button data-aba="movs">Movs por unidade</button><button data-aba="resumo">Resumo</button>
<button data-aba="consolidacao">Consolidação MP</button>
<button data-aba="conferencias">Conferências{f'<span class="qt">{n_exc}</span>' if n_exc else ''}</button>
<button data-aba="arquivos">Arquivos</button></nav>
<label class="filtro">Unidade<select id="unidade"><option value="">Todas</option>{opcoes}</select></label></div></header>
<main>
<section class="aba" id="movs">{aba_movs(res, p)}</section>
<section class="aba" id="resumo">{aba_resumo(res)}</section>
<section class="aba" id="consolidacao">{aba_consolidacao(res)}</section>
<section class="aba" id="conferencias">{aba_conferencias(res, p)}</section>
<section class="aba" id="arquivos">{aba_arquivos(arquivos, p, execucao)}</section>
</main><script>{JS}</script></body></html>"""
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(corpo, encoding="utf-8")
    return destino
