"""Robô do SAP sem SAP: o que acontece quando a sessão cai (caso real da ZPP12, dez/2026)."""
import csv

import pytest

import extrair_sap as ex
from sap_falso import HR_OCUPADO, ComErroFalso, SessaoFalsa

CENTROS = ["BE01", "FST1", "GO01", "HZ01", "ITA1"]


def config(tmp_path, **extra):
    cfg = {
        "pasta_saida": str(tmp_path), "estrutura_pastas": "", "pausa_segundos": 0,
        "espera_sessao_segundos": 0, "formato_data": "%d.%m.%Y",
        "KE": {"centros": CENTROS, "transacoes": {"ZPP12": {
            "tcode": "ZPP12", "grupos": {"B": ["B-*"], "IT": ["I-*", "T-*"]},
            "arquivo": "ZPP12 {centro} {grupo} {mm}",          # sem extensão: o teste não grava arquivo
            "passos": [{"acao": "texto", "id": "wnd[0]/usr/ctxtWERKS-LOW", "valor": "{centro}"},
                       {"acao": "executar"}]}}},
    }
    cfg.update(extra)
    return cfg


def rodar(monkeypatch, tmp_path, sessao, reconexao=(None, "o SAP Logon não tem sessão aberta"), **extra):
    monkeypatch.setattr(ex, "conectar_sap", lambda *a, **k: sessao)
    monkeypatch.setattr(ex, "reconectar_sap", lambda cfg: reconexao)
    monkeypatch.setattr(ex, "janelas_windows_abertas", lambda: [])
    linhas = []
    res = ex.extrair(config(tmp_path, **extra), "KE", 2026, 1, 1, avisar=linhas.append)
    return res, linhas


def test_plano_tem_um_item_por_centro_e_grupo(tmp_path):
    plano = ex.montar_plano(config(tmp_path), "KE", 2026, 1, 1, None, None)
    assert len(plano) == len(CENTROS) * 2


def test_tudo_certo_grava_ok_em_todos(monkeypatch, tmp_path):
    res, _ = rodar(monkeypatch, tmp_path, SessaoFalsa())
    assert [r["status"] for r in res] == ["OK"] * 10


def test_sessao_cai_e_nao_volta_para_a_extracao_em_vez_de_385_erros(monkeypatch, tmp_path):
    """O caso do print: a sessão morre no 3º item. Antes: 1 erro por item até o fim. Agora: para."""
    sessao = SessaoFalsa(morre_na_transacao=3)
    res, linhas = rodar(monkeypatch, tmp_path, sessao)
    assert [r["status"] for r in res] == ["OK", "OK", "ERRO"]
    assert "não responde" in res[-1]["mensagem"]
    parado = [l for l in linhas if l.startswith("PARADO:")]
    assert len(parado) == 1 and "não consegui reconectar" in parado[0]
    assert "o SAP Logon não tem sessão aberta" in parado[0]
    assert any("7 não rodado(s)" in l for l in linhas)
    log = list(csv.reader(open(tmp_path / "KE" / "log_extracao.csv", encoding="utf-8-sig"), delimiter=";"))
    assert log[-1][7] == "PARADO"


def test_sessao_cai_e_reconecta_refaz_o_item_e_segue(monkeypatch, tmp_path):
    nova = SessaoFalsa()
    res, linhas = rodar(monkeypatch, tmp_path, SessaoFalsa(morre_na_transacao=3), reconexao=(nova, ""))
    assert [r["status"] for r in res] == ["OK"] * 10
    assert any("reconectei" in l for l in linhas)
    assert nova.transacoes[0] == "ZPP12"          # o item que falhou foi refeito na sessão nova


def test_sessao_que_cai_de_novo_depois_de_reconectar_para(monkeypatch, tmp_path):
    nova = SessaoFalsa(morre_na_transacao=1)
    res, linhas = rodar(monkeypatch, tmp_path, SessaoFalsa(morre_na_transacao=3), reconexao=(nova, ""))
    assert [r["status"] for r in res] == ["OK", "OK", "ERRO"]
    assert any(l.startswith("PARADO:") and "caiu de novo" in l for l in linhas)


def test_sap_ocupado_desenhando_lista_nao_vira_erro(monkeypatch, tmp_path):
    res, _ = rodar(monkeypatch, tmp_path, SessaoFalsa(ocupada_por=5))
    assert [r["status"] for r in res] == ["OK"] * 10


def test_erros_seguidos_param_a_extracao_e_salvam_print(monkeypatch, tmp_path):
    sessao = SessaoFalsa(erro_no_f8="Centro FST1 não existe")
    res, linhas = rodar(monkeypatch, tmp_path, sessao, max_erros_seguidos=4)
    assert [r["status"] for r in res] == ["ERRO"] * 4
    assert "Centro FST1 não existe" in res[0]["mensagem"]
    assert "print da tela" in res[0]["mensagem"]
    assert len(list((tmp_path / "KE" / "erros").glob("*.png"))) == 4
    assert any(l.startswith("PARADO:") and "4 erros seguidos" in l for l in linhas)


def test_abrir_transacao_mostra_o_erro_real_do_start_transaction():
    robo = ex.Robo(SessaoFalsa(start_falha=True, sem_campo_comando=True), {"pausa_segundos": 0})
    with pytest.raises(ex.ErroPasso) as e:
        robo.abrir_transacao("ZPP12")
    assert "Transação bloqueada pelo teste" in str(e.value)
    assert not isinstance(e.value, ex.ErroSessao)      # a sessão está viva: é erro da transação


def test_texto_do_erro_le_a_descricao_do_com():
    e = ComErroFalso(HR_OCUPADO, "Call was rejected by callee.")
    assert ex.sap_ocupado(e)
    assert "Call was rejected" in ex.texto_do_erro(e) and "0x80010001" in ex.texto_do_erro(e)
    assert ex.texto_do_erro(ValueError("xyz")) == "xyz"


def test_simulacao_continua_funcionando(tmp_path):
    linhas = []
    res = ex.extrair(config(tmp_path), "KE", 2026, 1, 1, simular=True, avisar=linhas.append)
    assert [r["status"] for r in res] == ["OK"] * 10


def test_tela_mostra_o_item_que_esta_rodando_antes_de_terminar(monkeypatch, tmp_path):
    _, linhas = rodar(monkeypatch, tmp_path, SessaoFalsa())
    inicio = [l for l in linhas if "→" in l and l.startswith("[")]
    assert len(inicio) == 10 and inicio[0].startswith("[1/10] ZPP12 BE01 B 01/2026 →")
    assert linhas.index(inicio[0]) < linhas.index("[1/10] ZPP12 BE01 B 01/2026: OK")


class RoboParado:
    passo_atual = "passo 7/8 executar (F8, esperando o SAP montar a lista)"
    passo_desde = 0.0                      # parado desde sempre


def test_vigia_avisa_onde_travou_e_quais_janelas_estao_abertas(monkeypatch):
    import time
    monkeypatch.setattr(ex, "janelas_windows_abertas", lambda: ["Segurança do SAP GUI"])
    avisos = []
    v = ex.VigiaTravamento(RoboParado(), avisos.append, limite=0, intervalo=0.01)
    v.item = "MB51 GO01 B 11/2026"
    v.start()
    time.sleep(0.15)
    v.parar()
    v.join(1)
    assert len(avisos) == 1                                   # avisa uma vez por passo (de novo só após 5 min)
    assert "MB51 GO01" in avisos[0] and "F8" in avisos[0] and "Segurança do SAP GUI" in avisos[0]


def test_vigia_fica_quieto_quando_o_passo_anda(monkeypatch):
    import time

    class RoboAndando:
        passo_atual = "passo 1/8 texto"

        @property
        def passo_desde(self):
            return time.time()
    avisos = []
    v = ex.VigiaTravamento(RoboAndando(), avisos.append, limite=60, intervalo=0.01)
    v.start()
    time.sleep(0.08)
    v.parar()
    v.join(1)
    assert avisos == []
