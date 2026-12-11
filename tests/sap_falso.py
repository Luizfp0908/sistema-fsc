"""Sessão falsa do SAP GUI Scripting para testar o robô sem SAP.

Imita só o que o Robo usa: findById, Info, Busy, StartTransaction, a barra de status, o campo de comando
e o F8. Dá para fazer a sessão "morrer" depois de N transações (como no erro da ZPP12), ficar "ocupada"
por algumas chamadas ou responder erro do SAP na barra de status depois do F8.
"""
from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace

HR_OBJETO_SUMIU = -2147417848      # RPC_E_DISCONNECTED: o objeto do SAP GUI deixou de existir
HR_OCUPADO = -2147418111           # RPC_E_CALL_REJECTED: SAP GUI ocupado


class ComErroFalso(Exception):
    """Mesmo formato do pywintypes.com_error: (hresult, texto, excepinfo, argerr)."""

    def __init__(self, hr=HR_OBJETO_SUMIU, desc="The object invoked has disconnected from its clients."):
        super().__init__(hr, "Exception occurred.", (0, "SAP Frontend Server", desc, None, 0, hr), None)


class Elemento:
    def __init__(self, sessao: "SessaoFalsa", id_: str):
        object.__setattr__(self, "_s", sessao)
        object.__setattr__(self, "Id", id_)

    def __getattr__(self, nome):
        s = self._s
        s._checar()
        if nome == "MessageType":
            return s.barra[0]
        if nome == "Text":
            return s.barra[1] if self.Id.endswith("sbar") else s.campos.get(self.Id, "")
        if nome == "text":
            return s.campos.get(self.Id, "")
        raise AttributeError(nome)

    def __setattr__(self, nome, valor):
        self._s._checar()
        if nome in ("text", "selected", "key"):
            self._s.campos[self.Id] = valor
            self._s.acoes.append((self.Id, nome, valor))
        else:
            object.__setattr__(self, nome, valor)

    def sendVKey(self, n):
        self._s._checar()
        self._s._tecla(self.Id, n)

    def press(self):
        self._s._checar()
        self._s.acoes.append((self.Id, "press", None))

    def setFocus(self):
        pass

    def HardCopy(self, caminho, tipo=None):
        Path(caminho).write_bytes(b"PNG falso")
        return caminho


class SessaoFalsa:
    def __init__(self, morre_na_transacao: int | None = None, ocupada_por: int = 0, erro_no_f8: str = "",
                 start_falha: bool = False, sem_campo_comando: bool = False):
        self.morre_na_transacao = morre_na_transacao   # a N-ésima StartTransaction derruba a sessão
        self.ocupada_por = ocupada_por                 # nº de leituras do Busy que dão "ocupado" (COM)
        self.erro_no_f8 = erro_no_f8                   # mensagem E na barra depois do F8
        self.start_falha = start_falha
        self.sem_campo_comando = sem_campo_comando
        self.morta = False
        self.transacoes: list[str] = []
        self.campos: dict = {}
        self.acoes: list = []
        self.barra = ("", "")
        self.tcode, self.tela = "SESSION_MANAGER", 100

    def _checar(self):
        if self.morta:
            raise ComErroFalso()

    # --- API do SAP GUI Scripting usada pelo robô ---
    @property
    def Busy(self):
        self._checar()
        if self.ocupada_por > 0:
            self.ocupada_por -= 1
            raise ComErroFalso(HR_OCUPADO, "Call was rejected by callee.")
        return False

    @property
    def Info(self):
        self._checar()
        return SimpleNamespace(Transaction=self.tcode, Program=f"SAPL{self.tcode}", ScreenNumber=self.tela,
                               SystemName="PRD", Client="300", User="ROBO", Language="PT")

    def findById(self, id_, raise_error=True):
        self._checar()
        if id_.startswith(("wnd[1]", "wnd[2]", "wnd[3]")):
            return None
        if id_ == "wnd[0]/tbar[0]/okcd" and self.sem_campo_comando:
            return None
        return Elemento(self, id_)

    def StartTransaction(self, tcode):
        self._checar()
        if self.start_falha:
            raise ComErroFalso(-2147352567, "Transação bloqueada pelo teste")
        self.transacoes.append(tcode)
        if self.morre_na_transacao and len(self.transacoes) >= self.morre_na_transacao:
            self.morta = True
            raise ComErroFalso()
        self.tcode, self.tela, self.barra = tcode, 1000, ("", "")

    # --- comportamento das teclas ---
    def _tecla(self, id_, n):
        if n == 8:                                     # F8: executa o relatório
            if self.erro_no_f8:
                self.barra = ("E", self.erro_no_f8)
            else:
                self.tela = 2000
        elif n == 0 and id_ == "wnd[0]":               # Enter no campo de comando
            cmd = str(self.campos.get("wnd[0]/tbar[0]/okcd", ""))
            if cmd.lower().startswith("/n"):
                self.tcode = cmd[2:].upper() or "SESSION_MANAGER"
                self.tela, self.barra = 1000, ("", "")
