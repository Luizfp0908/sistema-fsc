"""
Extrator SAP — faz sozinho a extração manual do Resumo FSC (KE e KR) pelo SAP GUI Scripting.

Faz no SAP GUI o mesmo passo a passo do manual (Relatorio_FSC_KE_KR):
    KE:  MB51 (por centro x grupo de material x mês) · ZPP12 (posição no último dia do mês) · ZS69 (embarques)
    KR:  MB51 (insumos da aba Insumos) · ZSDR2 · MB5B (só totais) · ZPP50
e grava cada arquivo na pasta de saída com um nome que o App FSC reconhece.

Os passos de cada transação ficam no config_extracao.json (campos, seleções múltiplas, exportação),
então dá para ajustar uma transação Z sem mexer no código. Para descobrir os IDs dos campos de uma
transação, use o modo --descobrir (lista todos os campos da tela de seleção com o rótulo de cada um).

Uso (com o SAP Logon aberto e logado no PROD):
    python extrair_sap.py --trilha KE --ano 2026 --de 1 --ate 10
    python extrair_sap.py --trilha KR --ano 2026 --de 11 --ate 11 --transacoes MB5B ZSDR2
    python extrair_sap.py --descobrir ZPP12            (lista os campos da tela de seleção)
    python extrair_sap.py --trilha KE --ano 2026 --de 1 --ate 1 --simular   (mostra os passos sem SAP)

Precisa: Windows, SAP GUI com scripting habilitado, Python 3.10+ com pywin32 e openpyxl.
"""
from __future__ import annotations

import argparse
import calendar
import csv
import datetime as dt
import json
import os
import re
import sys
import threading
import time
from pathlib import Path

AQUI = Path(__file__).resolve().parent
MESES_ABREV = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
PENDENTE = "PREENCHER"   # marca de ID ainda não descoberto no config


class ErroPasso(Exception):
    pass


class ErroSessao(ErroPasso):
    """A sessão do SAP parou de responder (fechou, caiu ou ficou presa numa janela do Windows)."""


# Códigos do COM para "o SAP GUI está ocupado, tente de novo" (não é erro de verdade: é só esperar)
_HR_OCUPADO = {-2147418111, -2147417846}      # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER


def _hresult(e: BaseException):
    args = getattr(e, "args", ())
    return args[0] if args and isinstance(args[0], int) else None


def sap_ocupado(e: BaseException) -> bool:
    """O erro do COM só quer dizer que o SAP GUI está ocupado (desenhando uma lista grande, por exemplo)."""
    return _hresult(e) in _HR_OCUPADO


def texto_do_erro(e: BaseException) -> str:
    """Mensagem legível de um erro do COM (pywintypes.com_error) ou de qualquer exceção.
    O com_error vem como (hresult, texto, excepinfo, argerr); a descrição útil fica em excepinfo[2]."""
    args = getattr(e, "args", ())
    hr = _hresult(e)
    if hr is not None and len(args) >= 2:
        desc = ""
        info = args[2] if len(args) >= 3 else None
        if isinstance(info, tuple) and len(info) >= 3 and info[2]:
            desc = str(info[2]).strip()
        return f"{desc or args[1]} [COM {hr & 0xFFFFFFFF:#010x}]"
    return str(e) or type(e).__name__


def janelas_windows_abertas() -> list[str]:
    """Títulos das janelinhas do Windows (diálogos) visíveis agora, ex.: 'Segurança do SAP GUI'.
    Uma janela dessas aberta trava o scripting do SAP: tudo passa a falhar até alguém fechar."""
    try:
        import win32gui
    except ImportError:
        return []
    out: list[str] = []

    def cb(h, acc):
        try:
            if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) == "#32770":
                t = win32gui.GetWindowText(h).strip()
                if t and t not in acc:
                    acc.append(t)
        except Exception:
            pass
        return True
    try:
        win32gui.EnumWindows(cb, out)
    except Exception:
        return []
    return out


# ==============================================================================================
# Conexão com o SAP GUI
# ==============================================================================================
def _motor_sap():
    try:
        import win32com.client  # pywin32
    except ImportError:
        raise SystemExit("Falta o pywin32. Rode:  python -m pip install pywin32")
    try:
        import pythoncom
        pythoncom.CoInitialize()   # necessário quando roda a partir da tela (outra thread)
    except Exception:
        pass
    try:
        sapgui = win32com.client.GetObject("SAPGUI")
    except Exception:
        raise SystemExit("Não achei o SAP GUI aberto. Abra o SAP Logon, entre no PROD e rode de novo.")
    app = sapgui.GetScriptingEngine
    if app is None:
        raise SystemExit("O SAP GUI Scripting está desligado. Veja o LEIA-ME (como habilitar o scripting).")
    return app


def conectar_sap(indice_conexao: int = 0, indice_sessao: int = 0):
    app = _motor_sap()
    if app.Children.Count == 0:
        raise SystemExit("Nenhuma conexão aberta no SAP Logon. Entre no PROD e rode de novo.")
    con = app.Children(indice_conexao)
    if con.Children.Count == 0:
        raise SystemExit("A conexão não tem sessão aberta. Entre no PROD e rode de novo.")
    return con.Children(indice_sessao)


def sessao_responde(sessao) -> bool:
    """A sessão existe e responde (não fechou, não caiu, não está presa numa janela do Windows)."""
    try:
        _ = sessao.Info.Transaction
        return sessao.findById("wnd[0]", False) is not None
    except Exception:
        return False


def reconectar_sap(cfg: dict):
    """Depois que a sessão caiu: pega de novo a sessão do config; se ela não existir mais, a primeira
    sessão que responder no SAP Logon. Devolve (sessão, "") ou (None, motivo)."""
    try:
        app = _motor_sap()
    except SystemExit as e:
        return None, str(e)
    except Exception as e:                                   # noqa: BLE001
        return None, texto_do_erro(e)
    candidatas = []
    try:
        ic, iss = int(cfg.get("conexao", 0)), int(cfg.get("sessao", 0))
        try:
            candidatas.append(app.Children(ic).Children(iss))
        except Exception:
            pass
        for i in range(app.Children.Count):
            con = app.Children(i)
            for j in range(con.Children.Count):
                candidatas.append(con.Children(j))
    except Exception as e:                                   # noqa: BLE001
        return None, f"o SAP Logon não respondeu ({texto_do_erro(e)})"
    for s in candidatas:
        if sessao_responde(s):
            return s, ""
    if not candidatas:
        return None, "não há nenhuma sessão aberta no SAP Logon (a janela do SAP foi fechada ou o login caiu)"
    return None, "as sessões abertas no SAP Logon não respondem"


# ==============================================================================================
# Sessão simulada (modo --simular): registra os passos, não precisa de SAP
# ==============================================================================================
class _ElemSim:
    def __init__(self, sess, id_):
        self._s, self.Id = sess, id_
        self.Type, self.Text, self.MessageType = "Sim", "", "S"

    def __setattr__(self, k, v):
        object.__setattr__(self, k, v)
        if k in ("text", "selected", "key") and not k.startswith("_"):
            self._s.log(f"  {self.Id}.{k} = {v!r}")

    def press(self):
        self._s.log(f"  {self.Id}.press()")

    def select(self):
        self._s.log(f"  {self.Id}.select()")

    def sendVKey(self, n):
        self._s.log(f"  {self.Id}.sendVKey({n})")

    def pressToolbarContextButton(self, b):
        self._s.log(f"  {self.Id}.pressToolbarContextButton({b!r})")

    def selectContextMenuItem(self, b):
        self._s.log(f"  {self.Id}.selectContextMenuItem({b!r})")

    def setFocus(self):
        pass


class SessaoSimulada:
    def __init__(self, pasta_log: Path | None = None):
        self.linhas = []
        self.Busy = False

    def log(self, s):
        self.linhas.append(s)
        print(s)

    def findById(self, id_, raise_error=True):
        return _ElemSim(self, id_)

    def StartTransaction(self, t):
        self.log(f"  /n{t}")


# ==============================================================================================
# Ações sobre a tela
# ==============================================================================================
class VigiaJanelas(threading.Thread):
    """Roda em paralelo enquanto o robô exporta. Quando o SAP abre janelas do Windows (que o scripting
    não alcança e que deixam o comando do robô parado até fecharem), ela resolve sozinha:
      - 'Salvar como' / 'Save As'    -> escreve pasta+nome do arquivo e clica Salvar
      - 'Confirmar ... substituir'   -> Sim
      - 'Segurança do SAP GUI'       -> marca 'Lembrar minha decisão' e clica Permitir (passo 5.1.7 do manual)
    Usa só a API de janelas do Windows (win32gui), sem teclado nem mouse."""

    TITULOS_SALVAR = ("salvar como", "save as", "gravar como", "salvar", "save")

    def __init__(self, caminho: Path, limite: float = 300):
        super().__init__(daemon=True)
        self.caminho, self.limite = caminho, limite
        self.ativo = True
        self.tratadas: set = set()
        self.eventos: list[str] = []

    def parar(self):
        self.ativo = False

    def run(self):
        try:
            import win32gui  # noqa: F401
        except ImportError:
            return
        t0 = time.time()
        while self.ativo and time.time() - t0 < self.limite:
            try:
                self._varrer()
            except Exception:
                pass
            time.sleep(0.25)

    # --- utilidades win32 ---
    @staticmethod
    def _filhos(hwnd):
        import win32gui
        out = []
        win32gui.EnumChildWindows(hwnd, lambda h, acc: acc.append(h) or True, out)
        return out

    @staticmethod
    def _txt(h):
        import win32gui
        return win32gui.GetWindowText(h).replace("&", "").strip().lower()

    def _clicar(self, hwnd, textos) -> bool:
        import win32gui, win32con
        for h in self._filhos(hwnd):
            if win32gui.GetClassName(h) == "Button" and self._txt(h) in textos:
                win32gui.PostMessage(h, win32con.BM_CLICK, 0, 0)
                return True
        return False

    def _varrer(self):
        import win32gui, win32con
        janelas = []
        win32gui.EnumWindows(lambda h, acc: acc.append(h) or True, janelas)
        for h in janelas:
            if not win32gui.IsWindowVisible(h) or win32gui.GetClassName(h) != "#32770":
                continue
            titulo = self._txt(h)
            chave = (h, titulo)
            if chave in self.tratadas:
                continue
            if titulo in self.TITULOS_SALVAR or titulo.startswith(("export", "salvar", "save")) or self._parece_salvar(h):
                if self._preencher_salvar(h):
                    self.tratadas.add(chave)
                    self.eventos.append(f"janela '{titulo}': gravado como {self.caminho}")
            elif "confirm" in titulo or "substitu" in titulo or "replace" in titulo:
                if self._clicar(h, ("sim", "yes")):
                    self.tratadas.add(chave)
                    self.eventos.append("confirmou substituir o arquivo")
            elif "segurança" in titulo or "security" in titulo:
                for c in self._filhos(h):                       # marca "Lembrar minha decisão"
                    if win32gui.GetClassName(c) == "Button" and ("lembrar" in self._txt(c) or "remember" in self._txt(c)):
                        win32gui.SendMessage(c, win32con.BM_SETCHECK, win32con.BST_CHECKED, 0)
                if self._clicar(h, ("permitir", "allow")):
                    self.tratadas.add(chave)
                    self.eventos.append("clicou Permitir no aviso de segurança do SAP GUI")

    def _parece_salvar(self, hwnd) -> bool:
        """Janela de salvar do Windows: tem a caixa do nome do arquivo (id 1148) e o botão OK (id 1)."""
        import win32gui
        ids = {win32gui.GetDlgCtrlID(h) for h in self._filhos(hwnd)}
        return 1148 in ids and 1 in ids

    def _preencher_salvar(self, hwnd) -> bool:
        import win32gui, win32con
        filhos = self._filhos(hwnd)
        edit = None
        for h in filhos:                                      # campo "Nome" = Edit dentro do ComboBoxEx (id 1148)
            if win32gui.GetClassName(h) == "ComboBoxEx32" or win32gui.GetDlgCtrlID(h) == 1148:
                edits = [c for c in self._filhos(h) if win32gui.GetClassName(c) == "Edit"]
                if edits:
                    edit = edits[0]
                    break
        if edit is None:
            edits = [h for h in filhos if win32gui.GetClassName(h) == "Edit" and win32gui.IsWindowVisible(h)]
            edit = edits[0] if edits else None
        if edit is None:
            return False
        win32gui.SendMessage(edit, win32con.WM_SETTEXT, 0, str(self.caminho))
        time.sleep(0.3)
        for h in filhos:                                      # botão Salvar = id 1 (IDOK)
            if win32gui.GetClassName(h) == "Button" and win32gui.GetDlgCtrlID(h) == 1:
                win32gui.PostMessage(h, win32con.BM_CLICK, 0, 0)
                return True
        return self._clicar(hwnd, ("salvar", "save", "gravar"))


class VigiaTravamento(threading.Thread):
    """Quando um passo do robô passa de `limite` segundos sem andar, escreve no registro em qual passo ele
    está e quais janelinhas do Windows estão abertas (uma janela dessas — aviso de segurança, 'Salvar como',
    pergunta do Excel — trava o SAP GUI Scripting sem dar erro). Repete a cada 5 minutos enquanto não andar."""

    def __init__(self, robo, avisar, limite: float = 90, intervalo: float = 5):
        super().__init__(daemon=True)
        self.robo, self.avisar, self.limite, self.intervalo = robo, avisar, limite, intervalo
        self.item = ""
        self._fim = threading.Event()

    def parar(self):
        self._fim.set()

    def run(self):
        avisado = (None, 0.0)
        while not self._fim.wait(self.intervalo):
            passo, desde = self.robo.passo_atual, self.robo.passo_desde
            parado = time.time() - desde
            if not passo or parado < self.limite:
                continue
            chave = (passo, desde)
            if avisado[0] == chave and time.time() - avisado[1] < 300:
                continue
            avisado = (chave, time.time())
            janelas = janelas_windows_abertas()
            self.avisar(f"AVISO {self.item}: parado há {int(parado)} s em '{passo}'."
                        + (f" Janela(s) do Windows aberta(s): {', '.join(janelas)} — feche ou responda e o robô segue."
                           if janelas else " Nenhuma janelinha do Windows aberta; olhe a tela do SAP."))


class Robo:
    def __init__(self, sessao, cfg: dict, simular: bool = False):
        self.s, self.cfg, self.simular = sessao, cfg, simular
        self.notas: list[str] = []
        self.pausa = float(cfg.get("pausa_segundos", 0.3))
        self.passo_atual, self.passo_desde = "", time.time()     # o vigia de travamento lê isso

    def marcar_passo(self, texto: str):
        self.passo_atual, self.passo_desde = texto, time.time()

    # --- utilidades -------------------------------------------------------------------------
    def esperar(self, limite=1800):
        if self.simular:
            return
        t0 = time.time()
        while True:
            try:
                ocupado = bool(self.s.Busy)
            except Exception as e:                            # noqa: BLE001
                if not sap_ocupado(e):                        # sessão fechou/caiu: não adianta esperar
                    raise ErroSessao(f"a sessão do SAP não responde ({texto_do_erro(e)})")
                ocupado = True                                # SAP GUI ocupado desenhando a lista: espera
            if not ocupado:
                break
            if time.time() - t0 > limite:
                raise ErroPasso("O SAP ficou ocupado por tempo demais.")
            time.sleep(0.2)
        time.sleep(self.pausa)

    def sessao_viva(self) -> bool:
        return True if self.simular else sessao_responde(self.s)

    def aguardar_sessao(self, limite: float) -> bool:
        """Espera a sessão voltar a responder (lista grande ainda sendo desenhada) por até `limite` s."""
        t0 = time.time()
        while True:
            if self.sessao_viva():
                return True
            if time.time() - t0 >= limite:
                return False
            time.sleep(2)

    def foto(self, caminho: Path) -> Path | None:
        """Print da janela do SAP (wnd[0].HardCopy) para entender um erro depois. Nunca levanta erro."""
        if self.simular:
            return None
        try:
            caminho.parent.mkdir(parents=True, exist_ok=True)
            janela = self.s.findById("wnd[0]")
        except Exception:
            return None
        for args in ((str(caminho), "PNG"), (str(caminho), 2), (str(caminho.with_suffix(".bmp")),)):
            try:
                janela.HardCopy(*args)
            except Exception:
                continue
            if Path(args[0]).exists():
                return Path(args[0])
        return None

    def achar(self, id_, obrigatorio=True):
        if PENDENTE in id_:
            raise ErroPasso(f"ID ainda não preenchido no config: {id_} (use --descobrir)")
        try:
            el = self.s.findById(id_, False) if not self.simular else self.s.findById(id_)
        except Exception:
            el = None
        if el is None and obrigatorio:
            raise ErroPasso(f"Não achei o campo/botão na tela: {id_}")
        return el

    def existe(self, id_) -> bool:
        if self.simular:
            return True
        try:
            return self.s.findById(id_, False) is not None
        except Exception:
            return False

    def barra(self) -> tuple[str, str]:
        if self.simular:
            return "S", ""
        sb = self.achar("wnd[0]/sbar", False)
        return (sb.MessageType, sb.Text) if sb is not None else ("", "")

    def okcode(self, cod):
        campo = self.achar("wnd[0]/tbar[0]/okcd")
        campo.text = cod
        self.achar("wnd[0]").sendVKey(0)
        self.esperar()

    def fechar_popups_info(self):
        """Fecha janelinhas de informação (wnd[1]) que aparecem depois de executar."""
        for _ in range(3):
            if not self.simular and self.existe("wnd[1]"):
                self.achar("wnd[1]").sendVKey(0)
                self.esperar()

    def copiar_para_area_transferencia(self, valores: list[str]):
        texto = "\r\n".join(valores)
        if self.simular:
            self.s.log(f"  [área de transferência] {len(valores)} valor(es): {', '.join(valores[:6])}{' ...' if len(valores) > 6 else ''}")
            return
        import win32clipboard
        for tentativa in range(10):          # outro programa (Teams, Excel, OneDrive) pode estar segurando a área
            try:
                win32clipboard.OpenClipboard()
                break
            except Exception:
                if tentativa == 9:
                    raise
                time.sleep(0.2)
        try:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(texto, win32clipboard.CF_UNICODETEXT)
        finally:
            win32clipboard.CloseClipboard()

    def voltar_ao_inicio(self):
        """Depois de um erro: fecha janelas abertas e volta para a tela inicial."""
        if self.simular:
            return
        for j in (3, 2, 1):
            try:
                if self.existe(f"wnd[{j}]"):
                    self.s.findById(f"wnd[{j}]").sendVKey(12)   # Cancelar
                    self.esperar()
            except Exception:
                pass
        try:
            self.okcode("/n")
        except Exception:
            pass

    # --- achar campos pelo rótulo da tela (sem precisar do ID) ---------------------------------
    @staticmethod
    def _norm(t: str) -> str:
        t = str(t or "").replace("\u2013", "-").replace("\u2014", "-").replace(":", "")
        return " ".join(t.split()).strip().lower()

    def _mapa_tela(self):
        if getattr(self, "_mapa", None) is not None:
            return self._mapa
        itens = []

        def varrer(el):
            try:
                n = el.Children.Count
            except Exception:
                return
            for i in range(n):
                c = el.Children(i)
                try:
                    itens.append(dict(id=c.Id[c.Id.find("wnd["):], tipo=c.Type, texto=getattr(c, "Text", ""),
                                      top=c.ScreenTop, left=c.ScreenLeft,
                                      editavel=bool(getattr(c, "Changeable", False))))
                except Exception:
                    pass
                varrer(c)
        varrer(self.achar("wnd[0]/usr"))
        self._mapa = itens
        return itens

    def elementos(self, raiz: str) -> list[dict]:
        """Todos os elementos de uma janela/área (ex.: 'wnd[1]'), com tipo, texto e posição."""
        itens = []

        def varrer(el):
            try:
                n = el.Children.Count
            except Exception:
                return
            for i in range(n):
                c = el.Children(i)
                try:
                    itens.append(dict(id=c.Id[c.Id.find("wnd["):], tipo=c.Type, texto=getattr(c, "Text", ""),
                                      top=c.ScreenTop, left=c.ScreenLeft,
                                      editavel=bool(getattr(c, "Changeable", False)), obj=c))
                except Exception:
                    pass
                varrer(c)
        el = self.achar(raiz, False)
        if el is not None:
            varrer(el)
        return itens

    def campo_ao_lado(self, itens, rotulos, tipos=("GuiCTextField", "GuiTextField", "GuiComboBox")):
        """Campo editável na mesma linha, à direita, do primeiro rótulo que bater (aceita várias grafias)."""
        alvos = [self._norm(r) for r in rotulos]
        for it in itens:
            if it["tipo"] in ("GuiLabel", "GuiTextField") and not it["editavel"]:
                t = self._norm(it["texto"])
                if any(t == a or t.startswith(a) for a in alvos):
                    linha = [x for x in itens if x["tipo"] in tipos and abs(x["top"] - it["top"]) <= 6
                             and x["left"] > it["left"] and (x["editavel"] or x["tipo"] == "GuiComboBox")]
                    if linha:
                        return min(linha, key=lambda x: x["left"])["obj"]
        return None

    def por_rotulo(self, rotulo: str, campo: str = "de") -> str:
        """Devolve o ID do campo da linha cujo rótulo é `rotulo`.
        campo: 'de' (1º campo), 'ate' (2º campo), 'multipla' (botão da seleção múltipla), 'opcao' (radio/checkbox)."""
        if self.simular:
            return f"[{rotulo} → {campo}]"
        alvo = self._norm(rotulo)
        itens = self._mapa_tela()
        if campo == "opcao":
            for it in itens:
                if it["tipo"] in ("GuiRadioButton", "GuiCheckBox") and self._norm(it["texto"]) == alvo:
                    return it["id"]
            for it in itens:
                if it["tipo"] in ("GuiRadioButton", "GuiCheckBox") and self._norm(it["texto"]).startswith(alvo):
                    return it["id"]
            raise ErroPasso(f"Não achei a opção '{rotulo}' na tela")
        rotulos = [it for it in itens if it["tipo"] in ("GuiLabel", "GuiTextField") and not it["editavel"]
                   and self._norm(it["texto"]) == alvo]
        if not rotulos:
            rotulos = [it for it in itens if it["tipo"] in ("GuiLabel", "GuiTextField") and not it["editavel"]
                       and self._norm(it["texto"]).startswith(alvo)]
        if not rotulos:
            raise ErroPasso(f"Não achei o campo '{rotulo}' na tela (confira o nome exato, ou use --descobrir)")
        lab = rotulos[0]
        linha = [it for it in itens if abs(it["top"] - lab["top"]) <= 6 and it["left"] > lab["left"]]
        if campo == "multipla":
            linha_bt = [it for it in itens if abs(it["top"] - lab["top"]) <= 10 and it["left"] > lab["left"]]
            bts = [it for it in linha_bt if it["tipo"] == "GuiButton" and "VALU_PUSH" in it["id"]]
            if bts:
                return bts[0]["id"]
            # plano B: monta o ID padrão a partir do campo da linha (ctxtS_MATNR-LOW -> btn%_S_MATNR_%_APP_%-VALU_PUSH)
            for it in sorted(linha_bt, key=lambda x: x["left"]):
                m = re.search(r"(?:ctxt|txt)([^/\[]+?)-LOW$", it["id"])
                if m:
                    cand = f"wnd[0]/usr/btn%_{m.group(1)}_%_APP_%-VALU_PUSH"
                    if self.existe(cand):
                        return cand
            outros = [it for it in linha_bt if it["tipo"] == "GuiButton"]
            if outros:                                         # o botão mais à direita da linha (a setinha)
                return max(outros, key=lambda x: x["left"])["id"]
            raise ErroPasso(f"O campo '{rotulo}' não tem botão de seleção múltipla (achei: "
                            + ", ".join(f"{x['tipo']} {x['id']}" for x in linha_bt)[:300] + ")")
        entradas = sorted([it for it in linha if it["tipo"] in ("GuiCTextField", "GuiTextField") and it["editavel"]],
                          key=lambda it: it["left"])
        i = 1 if campo == "ate" else 0
        if len(entradas) <= i:
            raise ErroPasso(f"O campo '{rotulo}' não tem o campo '{campo}'")
        return entradas[i]["id"]

    def alvo(self, p: dict, chave: str, campo_padrao: str) -> str:
        if p.get(chave):
            return p[chave]
        if p.get("rotulo"):
            return self.por_rotulo(p["rotulo"], p.get("campo", campo_padrao))
        raise ErroPasso(f"passo sem '{chave}' nem 'rotulo'")

    # --- passos -----------------------------------------------------------------------------
    def onde_estou(self) -> str:
        """Texto curto de onde o SAP está (para mensagens de erro)."""
        if self.simular:
            return "simulação"
        partes = []
        try:
            partes.append(f"transação {self.s.Info.Transaction}")
        except Exception:
            pass
        try:
            partes.append(f"tela '{self.s.findById('wnd[0]').Text}'")
        except Exception:
            pass
        tipo, msg = self.barra()
        if msg:
            partes.append(f"barra: {msg}")
        return " · ".join(partes) or "?"

    def abrir_transacao(self, tcode):
        """Abre a transação do zero (como digitar /nTCODE). Fecha janelinhas abertas antes."""
        self._mapa = None
        if self.simular:
            self.okcode(f"/n{tcode}")
            return
        for j in (3, 2, 1):                                   # janelas que ficaram abertas
            if self.existe(f"wnd[{j}]"):
                try:
                    self.s.findById(f"wnd[{j}]").sendVKey(12)
                    self.esperar()
                except Exception:
                    pass
        try:
            self.s.StartTransaction(tcode)                    # jeito mais seguro
            self.esperar()
        except Exception as e1:                               # noqa: BLE001
            try:
                self.okcode(f"/n{tcode}")                     # plano B: campo de comando
            except Exception as e2:                           # noqa: BLE001
                detalhe = f"StartTransaction: {texto_do_erro(e1)} · campo de comando: {texto_do_erro(e2)}"
                if not self.sessao_viva():
                    raise ErroSessao(f"Não consegui abrir a {tcode}: a sessão do SAP não responde ({detalhe})")
                raise ErroPasso(f"Não consegui abrir a {tcode} ({detalhe}). Onde o SAP está: {self.onde_estou()}")
        tipo, msg = self.barra()
        if tipo in ("E", "A"):
            raise ErroPasso(f"O SAP não abriu a {tcode}: {msg}")
        try:
            atual = str(self.s.Info.Transaction).upper()
        except Exception:
            atual = tcode.upper()
        if atual in ("SESSION_MANAGER", "SMEN", "S000"):
            raise ErroPasso(f"A {tcode} não abriu (continuou no menu). Onde o SAP está: {self.onde_estou()}")

    def texto(self, id_, valor):
        el = self.achar(id_)
        el.text = valor

    def marcar(self, id_, valor=True):
        el = self.achar(id_)
        el.selected = bool(valor)
        self.esperar()               # rádio/checkbox com código de função faz o SAP redesenhar a tela

    def combo(self, id_, chave):
        el = self.achar(id_)
        el.key = chave

    def _e_selecao_multipla(self) -> bool:
        if self.simular:
            return True
        if self.existe("wnd[1]/usr/tabsTAB_STRIP"):
            return True
        try:
            t = self._norm(self.s.findById("wnd[1]").Text)
        except Exception:
            return False
        return "seleção múltipla" in t or "selecao multipla" in t or "multiple selection" in t

    def _tecla_popup(self, vkey: int, botao: str):
        """Aperta a função na janela de seleção múltipla: pelo botão se existir, senão pela tecla de atalho."""
        if self.simular or self.existe(botao):
            self.achar(botao).press()
        else:
            self.s.findById("wnd[1]").sendVKey(vkey)
        self.esperar()

    def selecao_multipla(self, botao, valores: list[str], excluir: bool = False):
        """Abre a seleção múltipla (setinha amarela), apaga o que havia, cola os valores e transfere."""
        self.achar(botao).press()
        self.esperar()
        if not self.simular and not self.existe("wnd[1]"):
            raise ErroPasso(f"A seleção múltipla não abriu ({botao}). Onde o SAP está: {self.onde_estou()}")
        if not self._e_selecao_multipla():
            titulo = self.s.findById("wnd[1]").Text
            self.s.findById("wnd[1]").sendVKey(12)              # fecha a janela errada
            self.esperar()
            raise ErroPasso(f"O botão {botao} abriu '{titulo}' em vez da seleção múltipla.")
        try:
            self._tecla_popup(16, "wnd[1]/tbar[0]/btn[16]")     # Eliminar seleção completa (Shift+F4)
        except Exception:
            pass                                                # sem essa função: os campos já foram limpos antes
        if excluir:
            self._selecionar_aba_excluir()
        if valores:
            colou = False
            try:
                self.copiar_para_area_transferencia(valores)
                self._tecla_popup(24, "wnd[1]/tbar[0]/btn[24]")  # Carregar da área de transferência (Shift+F12)
                colou = True
            except Exception:
                pass
            # Confere o que entrou: se a área de transferência falhou calada, o Transferir iria
            # sem filtro (ex.: ZPP12 de TODOS os materiais). Nesse caso digita linha a linha.
            if not self.simular:
                # a tabela só mostra as linhas visíveis: confere as primeiras (a lista colada vem em ordem)
                visiveis = len(self._campos_da_tabela(excluir)) or len(valores)
                esperados = {v.upper() for v in valores[:visiveis]}
                if not colou or esperados - {v.upper() for v in self._valores_na_tabela(excluir)}:
                    self._tecla_popup(16, "wnd[1]/tbar[0]/btn[16]")
                    if excluir:
                        self._selecionar_aba_excluir()
                    self._digitar_na_tabela(valores, excluir)
                    faltando = esperados - {v.upper() for v in self._valores_na_tabela(excluir)}
                    if faltando:
                        raise ErroPasso("Não consegui colocar na seleção múltipla: " + ", ".join(sorted(faltando)))
        self._tecla_popup(8, "wnd[1]/tbar[0]/btn[8]")         # Transferir (F8)
        if not self.simular and self.existe("wnd[1]"):
            raise ErroPasso("A seleção múltipla não fechou depois de Transferir. " + self.onde_estou())

    def _selecionar_aba_excluir(self):
        aba = "wnd[1]/usr/tabsTAB_STRIP/tabpNOSV"
        if self.simular or self.existe(aba):
            self.achar(aba).select()                           # aba "Excluir val. individuais"
            self.esperar()
            return
        abas = [x for x in self.elementos("wnd[1]") if x["tipo"] == "GuiTab"]
        alvo = next((x for x in abas if "exclu" in self._norm(x["texto"])), None)
        if alvo is None:
            raise ErroPasso("Não achei a aba 'Excluir val. individuais' na seleção múltipla.")
        alvo["obj"].select()
        self.esperar()

    def _campos_da_tabela(self, excluir):
        lado = "SLOW_E" if excluir else "SLOW_I"
        campos = [x for x in self.elementos("wnd[1]/usr") if x["tipo"] in ("GuiCTextField", "GuiTextField")
                  and re.search(lado + r"\[1,\d+\]$", x["id"])]
        return sorted(campos, key=lambda x: x["top"])

    def _valores_na_tabela(self, excluir) -> list[str]:
        out = []
        for c in self._campos_da_tabela(excluir):
            try:
                t = str(c["obj"].Text or "").strip()
            except Exception:
                t = ""
            if t:
                out.append(t)
        return out

    def _digitar_na_tabela(self, valores, excluir):
        """Plano B da seleção múltipla: escreve cada valor numa linha da tabela da aba aberta."""
        campos = [c for c in self._campos_da_tabela(excluir) if c["editavel"]]
        if len(campos) < len(valores):
            raise ErroPasso(f"A seleção múltipla só mostra {len(campos)} linhas para {len(valores)} valores.")
        for c, v in zip(campos, valores):
            c["obj"].text = v
        self.s.findById("wnd[1]").sendVKey(0)                # Enter: o SAP valida as linhas digitadas
        self.esperar()

    NADA = ("nenhum dado", "nenhuma entrada", "nenhum registro", "nenhum material", "nenhum documento",
            "nenhum valor", "nenhuma linha", "nenhum estoque", "não foram encontrad", "nao foram encontrad",
            "no data", "no entries", "nenhuma sele", "nenhum item", "não existem", "nao existem", "não há dados", "nao ha dados",
            "não foi selecionad", "nao foi selecionad", "não foram selecionad", "nao foram selecionad",
            "lista não contém dados", "lista nao contem dados", "sem dados")

    def _tela(self):
        """(programa, nº da tela) — para saber se o F8 saiu da tela de seleção."""
        try:
            return str(self.s.Info.Program), int(self.s.Info.ScreenNumber)
        except Exception:
            return None

    def _texto_janela(self, raiz: str) -> str:
        partes = []
        try:
            partes.append(str(self.s.findById(raiz).Text))
        except Exception:
            pass
        for x in self.elementos(raiz + "/usr"):
            if x["tipo"] in ("GuiLabel", "GuiTextField", "GuiTextedit") and x["texto"]:
                partes.append(str(x["texto"]))
        return " ".join(partes)

    def _e_sem_dados(self, texto: str) -> bool:
        t = texto.lower()
        return any(p in t for p in self.NADA)

    def executar(self) -> bool:
        """F8. Devolve False se o SAP disser que não há dados para a seleção.
        O 'sem dados' pode vir na barra de status, numa janelinha de informação ou simplesmente o SAP
        continuar na tela de seleção — antes, esse último caso seguia para o 'Salvar' e virava ERRO."""
        antes = None if self.simular else self._tela()
        self.achar("wnd[0]").sendVKey(8)
        self.esperar()
        if self.simular:
            return True
        tipo, msg = self.barra()
        if self.existe("wnd[1]"):                             # janelinha depois do F8: lê antes de fechar
            texto = self._texto_janela("wnd[1]")
            if self._e_sem_dados(texto):
                self.fechar_popups_info()
                return False
        if self._e_sem_dados(msg):
            return False
        if tipo in ("E", "A"):
            raise ErroPasso(f"SAP: {msg}")
        self.fechar_popups_info()
        if antes is not None and self._tela() == antes and tipo == "W":
            self.achar("wnd[0]").sendVKey(8)                  # aviso amarelo: o SAP segue com um 2º F8
            self.esperar()
            self.fechar_popups_info()
        if antes is not None and self._tela() == antes:       # não saiu da tela de seleção
            tipo, msg = self.barra()
            if self._e_sem_dados(msg) or not msg:
                return False
            raise ErroPasso(f"O relatório não rodou (continuou na tela de seleção): {msg}")
        return True

    def _preparar_arquivo(self, caminho: Path):
        caminho.parent.mkdir(parents=True, exist_ok=True)
        if caminho.exists():
            caminho.unlink()

    def _iniciar_vigia(self, caminho: Path):
        if self.simular:
            return None
        v = VigiaJanelas(caminho)
        v.start()
        return v

    def _dialogo_arquivo(self, caminho: Path):
        """Depois de escolher o formato: se abriu a janela do próprio SAP (Diretório + Nome do arquivo),
        preenche e clica Gerar. Se foi a 'Salvar como' do Windows, o vigia já cuidou dela."""
        if self.simular or self.existe("wnd[1]/usr/ctxtDY_PATH"):
            self.texto("wnd[1]/usr/ctxtDY_PATH", str(caminho.parent) + os.sep)
            self.texto("wnd[1]/usr/ctxtDY_FILENAME", caminho.name)
            if self.existe("wnd[1]/usr/ctxtDY_FILE_ENCODING") and self.cfg.get("codificacao_txt"):
                self.texto("wnd[1]/usr/ctxtDY_FILE_ENCODING", self.cfg["codificacao_txt"])
            self.achar("wnd[1]/tbar[0]/btn[0]").press()       # Gerar
            self.esperar()
        self._esperar_arquivo(caminho)

    def _esperar_arquivo(self, caminho: Path, limite=120):
        """Espera o arquivo aparecer no disco (lista grande demora). Se não aparecer, provavelmente
        o aviso de segurança 'Permitir' do SAP GUI ficou aberto esperando clique."""
        if self.simular:
            return
        self.marcar_passo(f"esperando o arquivo {caminho.name} aparecer na pasta")
        t0 = time.time()
        while time.time() - t0 < limite:
            if caminho.exists() and caminho.stat().st_size > 0:
                time.sleep(0.5)
                return
            time.sleep(0.5)
        raise ErroPasso(f"O arquivo não foi gravado em {limite}s. Se apareceu o aviso de segurança do SAP GUI, "
                        "clique em Permitir e marque 'Lembrar minha decisão' (ou crie a regra da pasta, ver LEIA-ME).")

    def _grade_alv(self):
        """Procura uma grade ALV (GuiGridView) na tela de resultado."""
        if self.simular:
            return self.s.findById("wnd[0]/usr/cntlGRID1/shellcont/shell")
        candidatos = ["wnd[0]/usr/cntlGRID1/shellcont/shell", "wnd[0]/usr/cntlCONTAINER/shellcont/shell",
                      "wnd[0]/shellcont/shell"]
        for c in candidatos:
            if self.existe(c):
                return self.achar(c)
        def busca(el):
            try:
                if getattr(el, "Type", "") == "GuiShell" and getattr(el, "SubType", "") == "GridView":
                    return el
                for i in range(el.Children.Count):
                    r = busca(el.Children(i))
                    if r is not None:
                        return r
            except Exception:
                return None
            return None
        return busca(self.achar("wnd[0]/usr"))

    def salvar_txt(self, caminho: Path):
        """Manual: Lista > Gravar/enviar > File... > 'não convertido' > pasta e nome > Permitir."""
        self._preparar_arquivo(caminho)
        vigia = self._iniciar_vigia(caminho)
        try:
            self.okcode("%PC")
            if not self.simular and not self.existe("wnd[1]"):
                grade = self._grade_alv()                      # em grade ALV o %PC vem pelo menu da grade
                if grade is None:
                    raise ErroPasso("Não consegui abrir 'Gravar lista em arquivo' (nem lista, nem grade ALV).")
                grade.pressToolbarContextButton("&MB_EXPORT")
                grade.selectContextMenuItem("&PC")
                self.esperar()
            radio = "wnd[1]/usr/subSUBSCREEN_STEPLOOP:SAPLSPO5:0150/sub:SAPLSPO5:0150/radSPOPLI-SELFLAG[0,0]"
            if self.simular or self.existe(radio):
                self.marcar(radio)                             # "não convertido"
                self.achar("wnd[1]/tbar[0]/btn[0]").press()    # pode abrir o 'Salvar como' do Windows (vigia)
                self.esperar()
            self._dialogo_arquivo(caminho)
        finally:
            if vigia:
                vigia.parar()
                for e in vigia.eventos:
                    self.notas.append(e)

    def menu(self, *caminho_textos) -> bool:
        """Seleciona um item do menu pelo texto, ex.: menu("Lista", "Exportar", "Planilha").
        Compara o começo do texto, sem acento de diferença de maiúsculas. Devolve False se não achar."""
        if self.simular:
            self.s.log(f"  menu: {' > '.join(caminho_textos)}")
            return True
        atual = self.achar("wnd[0]/mbar", False)
        if atual is None:
            return False
        for alvo in caminho_textos:
            alvo_n, achou = self._norm(alvo), None
            try:
                for i in range(atual.Children.Count):
                    c = atual.Children(i)
                    if self._norm(getattr(c, "Text", "")).replace("&", "").startswith(alvo_n):
                        achou = c
                        break
            except Exception:
                return False
            if achou is None:
                return False
            atual = achou
        atual.select()
        self.esperar()
        return True

    def _exportar_como(self, caminho: Path) -> bool:
        """Janela 'Export As' / 'Exportar como' do SAP GUI novo:
        Nome arq. = nome do arquivo, Formato = Excel (*.xlsx), Destino = Local, botão 'Exportar para...'.
        O botão abre o 'Salvar como' do Windows, que o vigia preenche com a pasta + nome."""
        if not self.existe("wnd[1]"):
            return False
        itens = self.elementos("wnd[1]")
        nome = self.campo_ao_lado(itens, ("Nome arq.", "Nome arq", "Nome do arquivo", "File Name", "Nome"),
                                  tipos=("GuiCTextField", "GuiTextField"))
        botao = next((x["obj"] for x in itens if x["tipo"] == "GuiButton" and
                      self._norm(x["texto"]).startswith(("exportar", "export"))), None)
        if nome is None or botao is None:
            return False                                       # não é a janela nova
        nome.text = caminho.stem
        formato = self.campo_ao_lado(itens, ("Formato", "Format"), tipos=("GuiComboBox",))
        if formato is not None:
            self._escolher_no_combo(formato, ("xlsx",))
        destino = self.campo_ao_lado(itens, ("Destino", "Destination"), tipos=("GuiComboBox",))
        if destino is not None:
            self._escolher_no_combo(destino, ("local",))
        botao.press()                                          # abre o 'Salvar como' (vigia preenche)
        self.esperar()
        if self.existe("wnd[1]/usr/ctxtDY_PATH"):               # algumas versões abrem a janela antiga depois
            self._dialogo_arquivo(caminho)
        else:
            self._esperar_arquivo(caminho)
        return True

    @staticmethod
    def _escolher_no_combo(combo, textos):
        try:
            atual = str(combo.Value).lower()
            if any(t in atual for t in textos):
                return
            for i in range(combo.Entries.Count):
                e = combo.Entries(i)
                if any(t in str(e.Value).lower() for t in textos):
                    combo.key = e.Key
                    return
        except Exception:
            pass

    def salvar_xlsx(self, caminho: Path):
        """Manual 5.1.4 a 5.1.9: Lista > Exportar > Planilha eletrônica > Excel (XLSX) > pasta e nome >
        Permitir > o SAP abre o Excel > fechar a planilha."""
        self._preparar_arquivo(caminho)
        vigia = self._iniciar_vigia(caminho)                   # cuida do 'Salvar como' e do 'Permitir'
        try:
            if not (self.menu("Lista", "Exportar", "Planilha") or self.menu("List", "Export", "Spreadsheet")):
                grade = self._grade_alv()                      # sem o menu: botão Exportar da grade ALV
                if grade is not None:
                    grade.pressToolbarContextButton("&MB_EXPORT")
                    grade.selectContextMenuItem("&XXL")
                    self.esperar()
                else:
                    raise ErroPasso("Não achei Lista > Exportar > Planilha eletrônica nesta tela.")
            if not self.simular and self._exportar_como(caminho):
                pass                                           # janela nova "Export As" (já tratada)
            elif self.simular or self.existe("wnd[1]/usr/cmbG_LISTBOX"):
                if not self.simular and self.existe("wnd[1]/usr/radRB_OTHERS"):
                    self.marcar("wnd[1]/usr/radRB_OTHERS")
                self.combo("wnd[1]/usr/cmbG_LISTBOX", "31")  # Excel - formato XLSX Office 2007
                self.achar("wnd[1]/tbar[0]/btn[0]").press()    # aqui o SAP abre o 'Salvar como' (vigia preenche)
                self.esperar()
            self._dialogo_arquivo(caminho)
        finally:
            if vigia:
                vigia.parar()
                for e in vigia.eventos:
                    self.notas.append(e)
        self.fechar_excel(caminho.name)

    def fechar_excel(self, nome):
        """Manual 5.1.9: depois da exportação o SAP abre o Excel; fecha só essa planilha."""
        if self.simular:
            self.s.log(f"  fecha a planilha {nome} no Excel")
            return
        try:
            import win32com.client
        except ImportError:
            return
        self.marcar_passo(f"fechando {nome} no Excel")
        for _ in range(20):                                  # até ~10 s esperando o Excel abrir
            try:
                xl = win32com.client.GetObject(Class="Excel.Application")
                for wb in list(xl.Workbooks):
                    if wb.Name.lower() == nome.lower():
                        wb.Close(SaveChanges=False)
                        if xl.Workbooks.Count == 0:
                            xl.Quit()
                        return
            except Exception:
                pass
            time.sleep(0.5)

    # --- interpretador de passos do config ----------------------------------------------------
    def rodar_passos(self, passos: list[dict], ctx: dict, caminho: Path) -> str:
        for i, p in enumerate(passos, 1):
            acao = p["acao"]
            alvo_txt = p.get("rotulo") or p.get("id") or p.get("botao") or ""
            self.marcar_passo(f"passo {i}/{len(passos)} {acao}{(' ' + str(alvo_txt)) if alvo_txt else ''}"
                              + (" (F8, esperando o SAP montar a lista)" if acao == "executar" else
                                 " (exportando o arquivo)" if acao.startswith("salvar") else ""))
            # A tela muda depois de cada passo (o "Analítico" mostra/esconde campos, a seleção múltipla
            # redesenha a linha): o mapa de rótulos guardado do passo anterior pode estar velho.
            self._mapa = None
            try:
                if acao == "texto":
                    self.texto(self.alvo(p, "id", "de"), fmt(p.get("valor", ""), ctx))
                elif acao == "limpar":
                    self.texto(self.alvo(p, "id", "de"), "")
                elif acao == "marcar":
                    self.marcar(self.alvo(p, "id", "opcao"), p.get("valor", True))
                elif acao == "combo":
                    self.combo(self.alvo(p, "id", "de"), fmt(p["valor"], ctx))
                elif acao in ("multipla", "multipla_excluir"):
                    valores = lista(p["valores"], ctx)
                    if p.get("rotulo") and not self.simular:
                        # deixa o 1º valor já no campo (campo obrigatório não trava a setinha) e limpa o "até";
                        # na exclusão o campo fica vazio (senão o valor entraria como incluído)
                        primeiro = "" if acao == "multipla_excluir" or not valores else valores[0]
                        for lado, v in (("de", primeiro), ("ate", "")):
                            try:
                                self.texto(self.por_rotulo(p["rotulo"], lado), v)
                            except Exception:
                                pass
                    self.selecao_multipla(self.alvo(p, "botao", "multipla"), valores, excluir=(acao == "multipla_excluir"))
                elif acao == "tecla":
                    self.achar(p.get("janela", "wnd[0]")).sendVKey(int(p["valor"]))
                    self.esperar()
                elif acao == "botao":
                    self.achar(p["id"]).press()
                    self.esperar()
                elif acao == "executar":
                    if not self.executar():
                        return "SEM DADOS"
                elif acao == "salvar_txt":
                    self.salvar_txt(caminho)
                elif acao == "salvar_xlsx":
                    self.salvar_xlsx(caminho)
                else:
                    raise ErroPasso(f"Ação desconhecida no config: {acao}")
            except ErroPasso as e:
                raise type(e)(f"passo {i} ({acao}): {e}")
            except Exception as e:  # erro do COM
                classe = ErroPasso if self.sessao_viva() else ErroSessao
                raise classe(f"passo {i} ({acao}) {p.get('id') or p.get('botao') or p.get('rotulo') or ''}: {texto_do_erro(e)}")
        tipo, msg = self.barra()
        if not self.simular and caminho.suffix and not caminho.exists():
            raise ErroPasso(f"O arquivo não foi gravado. Barra de status: {msg}")
        return "OK"


# ==============================================================================================
# Datas, placeholders e listas
# ==============================================================================================
def fmt(modelo, ctx: dict) -> str:
    return str(modelo).format(**ctx)


def lista(valores, ctx: dict) -> list[str]:
    """Aceita lista ou um placeholder que vira lista (ex.: "{materiais}")."""
    if isinstance(valores, str):
        m = re.fullmatch(r"\{(\w+)\}", valores.strip())
        if m and isinstance(ctx.get(m.group(1)), list):
            return [str(v) for v in ctx[m.group(1)]]
        return [fmt(valores, ctx)]
    out = []
    for v in valores:
        out.extend(lista(v, ctx) if isinstance(v, str) and re.fullmatch(r"\{\w+\}", v.strip()) else [fmt(v, ctx)])
    return out


def contexto_mes(ano: int, mes: int, formato_data: str) -> dict:
    ult = calendar.monthrange(ano, mes)[1]
    d_ini, d_fim = dt.date(ano, mes, 1), dt.date(ano, mes, ult)
    return {
        "ano": ano, "mes": mes, "mm": f"{mes:02d}", "aa": f"{ano % 100:02d}", "mesabrev": MESES_ABREV[mes - 1],
        "dd_fim": f"{ult:02d}", "data_ini": d_ini.strftime(formato_data), "data_fim": d_fim.strftime(formato_data),
        "data_posicao": d_fim.strftime(formato_data),
    }


def meses_do_periodo(ano: int, de: int, ate: int, incluir_anterior: bool) -> list[tuple[int, int]]:
    out = [(ano, m) for m in range(de, ate + 1)]
    if incluir_anterior and de == 1:
        out.insert(0, (ano - 1, 12))                      # janeiro: estoque de dezembro do ano anterior
    return out


def ler_insumos_kr(cfg_kr: dict, centro: str) -> list[str]:
    """Códigos SAP da aba Insumos do arquivo Mov Insumos (KR)."""
    caminho = cfg_kr.get("arquivo_insumos", "")
    caminho = caminho.replace("{centro}", centro)
    if not caminho or not Path(caminho).exists():
        raise ErroPasso(f"Arquivo de insumos do KR não encontrado: {caminho!r} (ajuste 'arquivo_insumos' no config)")
    import openpyxl
    wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    ws = wb[cfg_kr.get("aba_insumos", "Insumos")]
    col_nome = cfg_kr.get("coluna_codigo", "Código SAP").strip().lower()
    col, codigos = None, []
    for row in ws.iter_rows(values_only=True):
        if col is None:
            nomes = [str(c or "").strip().lower() for c in row]
            if col_nome in nomes:
                col = nomes.index(col_nome)
            continue
        v = row[col] if col < len(row) else None
        if v not in (None, ""):
            s = str(v).strip()
            s = s[:-2] if re.fullmatch(r"\d+\.0", s) else s
            codigos.append(s)
    if col is None:
        raise ErroPasso(f"Coluna '{cfg_kr.get('coluna_codigo')}' não encontrada na aba {ws.title} de {caminho}")
    return sorted(set(codigos))


# ==============================================================================================
# Plano de extração: quais arquivos gerar
# ==============================================================================================
def montar_plano(cfg: dict, trilha: str, ano: int, de: int, ate: int, transacoes: list[str] | None,
                 centros: list[str] | None, meses: list[int] | None = None) -> list[dict]:
    ct = cfg[trilha]
    fmt_data = cfg.get("formato_data", "%d.%m.%Y")
    plano = []
    for nome, tr in ct["transacoes"].items():
        if transacoes and nome.upper() not in [t.upper() for t in transacoes]:
            continue
        if not tr.get("ativa", True):
            continue
        if meses_escolhidos := sorted(set(meses or [])):
            lista_meses = {(ano, m) for m in meses_escolhidos}
            if tr.get("incluir_mes_anterior", False) and 1 in meses_escolhidos:
                lista_meses.add((ano - 1, 12))             # janeiro: estoque de dezembro do ano anterior
            meses_tr = sorted(lista_meses)
        else:
            meses_tr = meses_do_periodo(ano, de, ate, tr.get("incluir_mes_anterior", False))
        cents = centros or ct["centros"]
        por_centro = tr.get("por_centro", True)
        grupos = tr.get("grupos") or {"": []}
        for (a, m) in meses_tr:
            ctx_m = contexto_mes(a, m, fmt_data)
            for centro in (cents if por_centro else ["TODOS"]):
                for gnome, gvals in grupos.items():
                    ctx = dict(ctx_m, centro=centro, centros=list(cents), grupo=gnome, materiais=list(gvals),
                               trilha=trilha, transacao=nome)
                    ctx.update({k: v for k, v in tr.get("valores", {}).items()})
                    for campo, mapa in tr.get("valores_por_centro", {}).items():   # ex.: depósito de cada centro
                        ctx[campo] = mapa.get(centro, mapa.get("*", ""))
                    for campo, mapa in tr.get("valores_por_grupo", {}).items():    # ex.: Pap / Terc no nome
                        ctx[campo] = mapa.get(gnome, mapa.get("*", gnome))
                    arquivo = fmt(tr["arquivo"], ctx)
                    plano.append({"trilha": trilha, "transacao": nome, "tcode": tr.get("tcode", nome),
                                  "centro": centro, "grupo": gnome, "ano": a, "mes": m, "ctx": ctx,
                                  "passos": tr["passos"], "arquivo": arquivo,
                                  "insumos_kr": tr.get("materiais_da_aba_insumos", False)})
    return plano


def pendencias_config(cfg: dict, trilha: str, transacoes=None) -> list[str]:
    out = []
    for nome, tr in cfg[trilha]["transacoes"].items():
        if transacoes and nome.upper() not in [t.upper() for t in transacoes]:
            continue
        if not tr.get("ativa", True):
            continue
        txt = json.dumps(tr["passos"], ensure_ascii=False)
        n = txt.count(PENDENTE)
        if n:
            out.append(f"{nome}: {n} campo(s) com '{PENDENTE}' no config — rode  python extrair_sap.py --descobrir {tr.get('tcode', nome)}")
    return out


# ==============================================================================================
# Execução
# ==============================================================================================
def extrair(cfg: dict, trilha: str, ano: int, de: int, ate: int, transacoes=None, centros=None,
            simular=False, refazer=False, avisar=print, meses=None, parar=None) -> list[dict]:
    pasta = Path(cfg.get("pasta_saida", AQUI / "extracoes")) / trilha
    pasta.mkdir(parents=True, exist_ok=True)
    pend = pendencias_config(cfg, trilha, transacoes)
    plano = montar_plano(cfg, trilha, ano, de, ate, transacoes, centros, meses)
    bloqueadas = {p.split(":")[0] for p in pend}
    for p in pend:
        avisar("AVISO " + p)
    if not simular:
        plano = [p for p in plano if p["transacao"] not in bloqueadas]
    if not plano:
        avisar("Nada a extrair (confira trilha, transações e pendências do config).")
        return []

    sessao = SessaoSimulada() if simular else conectar_sap(cfg.get("conexao", 0), cfg.get("sessao", 0))
    robo = Robo(sessao, cfg, simular)
    if not simular:
        try:
            inf = sessao.Info
            avisar(f"Conectado no SAP {inf.SystemName} · mandante {inf.Client} · usuário {inf.User}")
        except Exception:
            pass
    log_path = pasta / "log_extracao.csv"
    try:
        f_log = open(log_path, "a", newline="", encoding="utf-8-sig")
    except PermissionError:                     # log aberto no Excel: grava num log do dia, sem parar a extração
        log_path = pasta / f"log_extracao {dt.datetime.now():%Y-%m-%d %Hh%Mm%S}.csv"
        f_log = open(log_path, "a", newline="", encoding="utf-8-sig")
        avisar(f"AVISO log_extracao.csv está aberto (Excel?). Registro desta vez em {log_path.name}")
    novo = f_log.tell() == 0
    resultados = []
    insumos_cache = {}
    # Proteções contra o "erro em cascata" (ex.: 385 erros na ZPP12 porque a sessão do SAP caiu no começo):
    #  - antes de dar ERRO, confere se a sessão ainda responde; se não, espera um pouco (lista grande ainda
    #    sendo desenhada), tenta reconectar uma vez e refaz o item;
    #  - se não voltar, PARA a extração com uma mensagem clara em vez de seguir errando item por item;
    #  - para também depois de N erros seguidos (max_erros_seguidos no config).
    max_seguidos = int(cfg.get("max_erros_seguidos", 6))
    espera_sessao = float(cfg.get("espera_sessao_segundos", 60))
    pasta_erros = pasta / "erros"
    seguidos, interrompido = 0, ""
    avisar(f"{len(plano)} extração(ões) planejada(s) → {pasta}")
    vigia_trava = None if simular else VigiaTravamento(robo, avisar, float(cfg.get("aviso_travado_segundos", 90)))

    def rodar_item(item, caminho):
        if item["insumos_kr"]:
            if simular:
                item["ctx"]["materiais"] = ["<códigos da aba Insumos>"]
            else:
                if item["centro"] not in insumos_cache:
                    insumos_cache[item["centro"]] = ler_insumos_kr(cfg[item["trilha"]], item["centro"])
                item["ctx"]["materiais"] = insumos_cache[item["centro"]]
        robo.notas = []
        robo.abrir_transacao(item["tcode"])
        st = robo.rodar_passos(item["passos"], item["ctx"], caminho)
        return st, "; ".join(robo.notas)

    if vigia_trava:
        vigia_trava.start()
    with f_log as f:
        w = csv.writer(f, delimiter=";")
        if novo:
            w.writerow(["DataHora", "Trilha", "Transacao", "Centro", "Grupo", "Ano", "Mes", "Status", "Arquivo", "Mensagem", "Segundos"])
        for n, item in enumerate(plano, 1):
            if parar and parar():
                avisar("Parado pelo usuário.")
                break
            sub = fmt(cfg.get("estrutura_pastas", ""), dict(item["ctx"], transacao=item["transacao"])).strip("/\\")
            caminho = pasta / sub / item["arquivo"] if sub else pasta / item["arquivo"]
            rotulo = f"[{n}/{len(plano)}] {item['transacao']} {item['centro']} {item['grupo']} {item['mes']:02d}/{item['ano']}".replace("  ", " ")
            if caminho.exists() and not refazer and not simular:
                status, msg, seg = "JÁ EXISTIA", "use --refazer para baixar de novo", 0
            else:
                t0 = time.time()
                avisar(f"{rotulo} → {caminho.name}")         # a tela mostra o item que está rodando agora
                if vigia_trava:
                    vigia_trava.item = rotulo.split("] ", 1)[-1]
                robo.marcar_passo("abrindo a transação " + item["tcode"])
                refeito = False
                while True:
                    try:
                        status, msg = rodar_item(item, caminho)
                        break
                    except Exception as e:                    # noqa: BLE001
                        status, msg = "ERRO", (str(e) if isinstance(e, ErroPasso) else texto_do_erro(e))
                        if simular:
                            break
                        viva = robo.sessao_viva() or robo.aguardar_sessao(espera_sessao)
                        if viva:
                            nome_foto = f"{dt.datetime.now():%Y%m%d-%H%M%S} {item['transacao']} {item['centro']} {item['grupo']} {item['mes']:02d}-{item['ano']}.png"
                            foto = robo.foto(pasta_erros / " ".join(nome_foto.split()))
                            if foto:
                                msg += f" · print da tela: {foto}"
                            robo.voltar_ao_inicio()
                            if not isinstance(e, ErroSessao) or refeito:
                                break
                            refeito = True                    # a sessão só estava ocupada: tenta de novo
                            continue
                        janelas = janelas_windows_abertas()
                        if janelas:
                            msg += " · janela(s) do Windows aberta(s): " + ", ".join(janelas)
                        if not refeito:
                            nova, motivo = reconectar_sap(cfg)
                            if nova is not None:
                                robo.s = nova
                                refeito = True
                                avisar(f"AVISO a sessão do SAP parou de responder em {rotulo.split('] ', 1)[-1]}; "
                                       "reconectei e vou refazer este item.")
                                continue
                        else:
                            motivo = "a sessão caiu de novo logo depois de reconectar"
                        interrompido = (f"a sessão do SAP parou de responder e não consegui reconectar ({motivo}). "
                                        "Confira se o SAP está aberto e logado e se não ficou nenhuma janela do "
                                        "Windows aberta (aviso de segurança, Salvar como); depois rode de novo: "
                                        "os arquivos já gravados são pulados.")
                        if janelas:
                            interrompido += " Janela(s) aberta(s) agora: " + ", ".join(janelas) + "."
                        break
                seg = round(time.time() - t0, 1)
            avisar(f"{rotulo}: {status}{(' — ' + msg) if msg else ''}")
            w.writerow([dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S"), item["trilha"], item["transacao"], item["centro"],
                        item["grupo"], item["ano"], item["mes"], status, str(caminho), msg, seg])
            f.flush()
            resultados.append(dict(item, status=status, mensagem=msg, caminho=str(caminho)))
            seguidos = seguidos + 1 if status == "ERRO" else 0
            if not interrompido and not simular and max_seguidos and seguidos >= max_seguidos:
                interrompido = (f"{seguidos} erros seguidos. Parei para não repetir o mesmo erro nos "
                                f"{len(plano) - n} item(ns) que faltam. Último erro: {msg}")
            if interrompido:
                faltam = len(plano) - n
                avisar(f"PARADO: {interrompido}")
                w.writerow([dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S"), item["trilha"], "", "", "", "", "",
                            "PARADO", "", f"{interrompido} ({faltam} item(ns) não rodados)", 0])
                f.flush()
                break
    if vigia_trava:
        vigia_trava.parar()
    ok = sum(r["status"] == "OK" for r in resultados)
    erros = [r for r in resultados if r["status"] == "ERRO"]
    sem = sum(r["status"] == "SEM DADOS" for r in resultados)
    nao_rodados = len(plano) - len(resultados)
    avisar(f"\nConcluído: {ok} arquivo(s) gravado(s), {sem} sem dados, {len(erros)} erro(s)"
           f"{f', {nao_rodados} não rodado(s)' if nao_rodados else ''}. Log: {log_path}")
    return resultados


# ==============================================================================================
# Teste de conexão (botão "Testar SAP" da tela)
# ==============================================================================================
def testar_sap(cfg: dict, tcode: str = "MB51") -> list[str]:
    out = []
    sessao = conectar_sap(cfg.get("conexao", 0), cfg.get("sessao", 0))
    inf = sessao.Info
    out.append(f"OK  Conectado: SAP {inf.SystemName} · mandante {inf.Client} · usuário {inf.User} · idioma {inf.Language}")
    robo = Robo(sessao, cfg)
    try:
        robo.abrir_transacao(tcode)
        out.append(f"OK  Abriu a {tcode} ({robo.onde_estou()})")
    except ErroPasso as e:
        out.append(f"ERRO  {e}")
        return out
    if tcode.upper() == "MB51":
        for id_ in ("wnd[0]/usr/ctxtBUDAT-LOW", "wnd[0]/usr/btn%_MATNR_%_APP_%-VALU_PUSH",
                    "wnd[0]/usr/btn%_WERKS_%_APP_%-VALU_PUSH", "wnd[0]/usr/btn%_LGORT_%_APP_%-VALU_PUSH",
                    "wnd[0]/usr/ctxtALV_DEF"):
            out.append(("OK  " if robo.existe(id_) else "ERRO  não achei ") + id_)
    else:
        n = len(robo._mapa_tela())
        out.append(f"OK  {n} elementos na tela de seleção")
    robo.voltar_ao_inicio()
    return out


# ==============================================================================================
# Descobrir campos de uma transação
# ==============================================================================================
def descobrir(tcode: str, cfg: dict, avisar=print) -> Path:
    sessao = conectar_sap(cfg.get("conexao", 0), cfg.get("sessao", 0))
    robo = Robo(sessao, cfg)
    robo.abrir_transacao(tcode)
    usr = sessao.findById("wnd[0]/usr")
    itens = []

    def varrer(el):
        try:
            n = el.Children.Count
        except Exception:
            n = 0
        for i in range(n):
            c = el.Children(i)
            try:
                itens.append(dict(id=c.Id[c.Id.find("wnd["):],
                                  tipo=c.Type, nome=getattr(c, "Name", ""), texto=getattr(c, "Text", ""),
                                  dica=getattr(c, "Tooltip", ""), top=getattr(c, "ScreenTop", 0),
                                  left=getattr(c, "ScreenLeft", 0)))
            except Exception:
                pass
            varrer(c)
    varrer(usr)
    labels = [i for i in itens if i["tipo"] in ("GuiLabel", "GuiTextField") and i["texto"] and not i["id"].endswith(("-LOW", "-HIGH"))]

    def rotulo(it):
        mesma = [l for l in labels if abs(l["top"] - it["top"]) <= 6 and l["left"] < it["left"]]
        return max(mesma, key=lambda l: l["left"])["texto"].strip() if mesma else it.get("dica", "")

    linhas = [f"Campos da tela de seleção da {tcode}  ({dt.datetime.now():%d/%m/%Y %H:%M})", ""]
    linhas.append(f"{'Rótulo':40} {'Tipo':16} ID para o config")
    linhas.append("-" * 120)
    for it in sorted(itens, key=lambda x: (x["top"], x["left"])):
        if it["tipo"] in ("GuiCTextField", "GuiTextField", "GuiCheckBox", "GuiRadioButton", "GuiComboBox", "GuiButton"):
            if it["tipo"] == "GuiTextField" and it in labels:
                continue
            id_ = it["id"]
            r = rotulo(it) if it["tipo"] != "GuiButton" else (it["dica"] or it["texto"])
            if it["tipo"] in ("GuiCheckBox", "GuiRadioButton"):
                r = it["texto"] or r
            extra = "   ← seleção múltipla" if "VALU_PUSH" in id_ else ""
            linhas.append(f"{str(r)[:40]:40} {it['tipo']:16} {id_}{extra}")
    saida = AQUI / f"campos_{tcode.upper()}.txt"
    saida.write_text("\n".join(linhas), encoding="utf-8")
    avisar("\n".join(linhas))
    avisar(f"\nGravado em {saida}. Copie os IDs para os passos da {tcode} no config_extracao.json.")
    return saida


# ==============================================================================================
def carregar_config(caminho: Path | None = None) -> dict:
    caminho = caminho or AQUI / "config_extracao.json"
    return json.loads(Path(caminho).read_text(encoding="utf-8"))


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Extração SAP do Resumo FSC (KE/KR) pelo SAP GUI Scripting.")
    ap.add_argument("--trilha", choices=["KE", "KR"])
    ap.add_argument("--ano", type=int, help="ano (padrão: o do mês anterior)")
    ap.add_argument("--de", type=int, help="mês inicial (1-12)")
    ap.add_argument("--ate", type=int, help="mês final (1-12)")
    ap.add_argument("--meses", type=int, nargs="*", help="meses soltos (ex.: 3 6 9), no lugar de --de/--ate")
    ap.add_argument("--transacoes", nargs="*", help="só estas (ex.: MB51 ZPP12)")
    ap.add_argument("--centros", nargs="*", help="só estes centros (ex.: BE01 GO01)")
    ap.add_argument("--refazer", action="store_true", help="baixa de novo mesmo se o arquivo já existir")
    ap.add_argument("--simular", action="store_true", help="mostra os passos sem abrir o SAP")
    ap.add_argument("--descobrir", metavar="TCODE", help="lista os campos da tela de seleção da transação")
    ap.add_argument("--config", type=Path)
    a = ap.parse_args(argv)
    cfg = carregar_config(a.config)
    if a.descobrir:
        descobrir(a.descobrir, cfg)
        return 0
    if not a.trilha:
        ap.error("informe --trilha KE ou KR (ou --descobrir TCODE)")
    hoje = dt.date.today()
    mes_padrao = hoje.month - 1 or 12
    ano = a.ano if a.ano else (hoje.year if hoje.month > 1 else hoje.year - 1)   # em janeiro: dezembro do ano passado
    de, ate = a.de or mes_padrao, a.ate or a.de or mes_padrao
    res = extrair(cfg, a.trilha, ano, de, ate, a.transacoes, a.centros, a.simular, a.refazer, meses=a.meses)
    return 1 if any(r["status"] == "ERRO" for r in res) else 0


if __name__ == "__main__":
    sys.exit(main())
