// ROBÔ DE CONSOLE – MB51 no SAP GUI para HTML (dentro do Fiori)
// ---------------------------------------------------------------------------------------------
// O que faz: para cada centro e grupo de material (B-* e I-*/T-*), preenche a tela de seleção da MB51,
// executa, grava a lista em TXT ("Texto com tabuladores", mesmo formato do arquivo que o sistema já lê)
// com o nome que o sistema reconhece (ex.: "11 - Mov Pap BE01 Nov26.txt") e volta para a seleção.
// Os arquivos caem na pasta Downloads do navegador.
//
// Como usar:
//   1. Abra a MB51 no Fiori (tela de seleção) e deixe a aba numa janela própria, sem minimizar.
//   2. F12 > Console, cole este arquivo inteiro e Enter.
//   3. Para parar no meio: digite  FSC_PARAR = true  no console e Enter.
// Na primeira vez o navegador pergunta se permite "vários downloads": permita.
// No fim ele baixa um "log_extracao_console ... .txt" com o que deu certo, o que veio sem dados e o que falhou.
// ---------------------------------------------------------------------------------------------
(async () => {
  // ========================= O QUE EXTRAIR (ajuste aqui) =====================================
  const ANO = 2026, MES = 11;
  const TESTE = { ativo: true, centros: ["BE01"], dia_ini: 1, dia_fim: 3 };   // teste pequeno; ativo:false = mês todo
  const CENTROS = ["BE01", "FS01", "GO01", "HZ01", "IT01", "JD01", "JT01", "MN01", "MU01", "PC01", "PI01",
                   "RV01", "RN01", "SL01", "SZ01"];
  const DEPOSITO = { GO01: "DP02", PI01: "DP02", "*": "DP01" };
  const GRUPOS = [{ rotulo: "Pap", materiais: ["B-*"] }, { rotulo: "Terc", materiais: ["I-*", "T-*"] }];
  const LAYOUT = "/FSCKE111";
  const FORMATO = /tabulador/i;          // opção da janela de formato
  // ===========================================================================================

  const MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
  const ID = {
    matDe: "M0:46:::1:34", matMulti: "M0:46:::1:78",
    cenDe: "M0:46:::2:34", cenAte: "M0:46:::2:59",
    depDe: "M0:46:::3:34", depAte: "M0:46:::3:59",
    dataDe: "M0:46:::20:34", dataAte: "M0:46:::20:59",
    layout: "M0:46:::29:34", executar: "M0:50::btn[8]",
    multiLimpar: "M1:48::btn[16]", multiOk: "M1:48::btn[8]", multiCancelar: "M1:50::btn[12]",
    menu: "cua2sapmenu_btn", mLista: "wnd[0]/mbar/menu[0]", mExportar: "wnd[0]/mbar/menu[0]/menu[1]",
    mArquivo: "wnd[0]/mbar/menu[0]/menu[1]/menu[1]",
    fmtAvancar: "M1:50::btn[0]",
    nomeArq: "popupDialogInputField", nomeOk: "UpDownDialogChoose", nomeCancelar: "UpDownDialogCancel",
  };

  window.FSC_PARAR = false;
  const log = [], resultado = [];
  const agora = () => new Date().toLocaleTimeString("pt-BR");
  const dizer = (s) => { const l = `${agora()}  ${s}`; log.push(l); console.log("[FSC] " + l); };
  const dorme = (ms) => new Promise(r => setTimeout(r, ms));

  // documento do WebGUI: dentro da moldura do Fiori, ou o próprio documento se já estiver nela
  const doc = () => {
    const f = document.getElementById("application-Shell-startGUI-iframe");
    return (f && f.contentDocument) || document;
  };
  const el = (id) => doc().getElementById(id);

  // espera a tela parar de mudar (o WebGUI redesenha por partes)
  async function quieto(ms = 700, limite = 120000) {
    const d = doc(); let ultimo = Date.now(); const t0 = Date.now();
    const obs = new MutationObserver(() => { ultimo = Date.now(); });
    obs.observe(d.body || d.documentElement, { subtree: true, childList: true, attributes: true, characterData: true });
    try {
      while (Date.now() - ultimo < ms) {
        if (Date.now() - t0 > limite) throw new Error("a tela não parou de carregar");
        await dorme(150);
      }
    } finally { obs.disconnect(); }
  }
  async function esperar(cond, oque, limite = 300000) {
    const t0 = Date.now();
    while (true) {
      if (window.FSC_PARAR) throw new Error("PARADO pelo usuário");
      let ok = false; try { ok = !!cond(); } catch (e) { ok = false; }
      if (ok) return;
      if (Date.now() - t0 > limite) throw new Error(`esperei ${Math.round(limite / 1000)} s e não apareceu: ${oque}`);
      await dorme(250);
    }
  }
  function clicar(id) {
    const e = typeof id === "string" ? el(id) : id;
    if (!e) throw new Error(`não achei na tela: ${id}`);
    const w = e.ownerDocument.defaultView;
    for (const t of ["pointerdown", "mousedown", "pointerup", "mouseup", "click"])
      e.dispatchEvent(new w.MouseEvent(t, { bubbles: true, cancelable: true, view: w }));
  }
  async function digitar(id, valor) {
    const e = el(id);
    if (!e) throw new Error(`não achei o campo: ${id}`);
    const d = e.ownerDocument, w = d.defaultView;
    e.focus(); e.select && e.select();
    if (!d.execCommand("insertText", false, valor) || e.value !== valor) {   // plano B
      e.value = valor; e.dispatchEvent(new w.Event("input", { bubbles: true }));
    }
    e.dispatchEvent(new w.Event("change", { bubbles: true }));
    e.dispatchEvent(new w.FocusEvent("focusout", { bubbles: true }));
    e.blur();
    await dorme(120);
  }
  const popupAberto = () => !!doc().querySelector('[id^="M1:"]');
  const linhasDaGrade = () => doc().querySelectorAll('[id^="grid#"][id*="#1,"]').length;
  const temGrade = () => !!doc().querySelector('[id^="grid#"][id*="#0,"]');
  const naSelecao = () => !!el(ID.cenDe) && !!el(ID.executar);
  const barraStatus = () => {
    const s = doc().querySelector('[id*="sbar"], .lsMessageBar, [role="status"]');
    return s ? s.textContent.replace(/\s+/g, " ").trim().slice(0, 150) : "";
  };

  async function selecaoMultipla(botao, valores) {
    clicar(botao);
    await esperar(popupAberto, "janela de seleção múltipla", 30000); await quieto();
    if (el(ID.multiLimpar)) { clicar(ID.multiLimpar); await quieto(); }
    const linhas = () => [...doc().querySelectorAll('input[id^="M1:"][id$="_c"]')]
      .filter(i => /\[\d+,2\]_c$/.test(i.id))
      .sort((a, b) => +a.id.match(/\[(\d+),2\]_c$/)[1] - +b.id.match(/\[(\d+),2\]_c$/)[1]);
    if (linhas().length < valores.length) throw new Error("janela de seleção múltipla sem linhas suficientes");
    for (let i = 0; i < valores.length; i++) await digitar(linhas()[i].id, valores[i]);
    clicar(ID.multiOk);
    await esperar(() => !popupAberto(), "fechar a seleção múltipla", 30000); await quieto();
  }

  async function voltarParaSelecao() {
    for (let tentativa = 0; tentativa < 4 && !naSelecao(); tentativa++) {
      const voltar = doc().querySelector('[role="button"][title="(F3)"]') || el("M0:56::btn[3]");
      if (voltar) clicar(voltar);
      else doc().body.dispatchEvent(new (doc().defaultView.KeyboardEvent)("keydown", { key: "F3", code: "F3", keyCode: 114, bubbles: true }));
      await quieto(900);
    }
    if (!naSelecao()) throw new Error("não consegui voltar para a tela de seleção da MB51");
  }

  async function gravarLista(nome) {
    clicar(ID.menu); await quieto(400);
    clicar(ID.mLista); await quieto(300);
    clicar(ID.mExportar); await quieto(300);
    clicar(ID.mArquivo);
    await esperar(popupAberto, "janela de formato", 30000); await quieto();
    const radios = [...doc().querySelectorAll('[id^="M1:"][role="radio"], [id^="M1:"] input[type="radio"], [id^="M1:46:2:1::"]')];
    const alvo = radios.find(r => FORMATO.test(r.textContent || r.title || r.getAttribute("aria-label") || ""))
      || el("M1:46:2:1::1:0");                                // "Texto com tabuladores" (2ª opção)
    if (!alvo) throw new Error("não achei a opção de formato com tabuladores");
    clicar(alvo); await quieto(300);
    clicar(ID.fmtAvancar);
    await esperar(() => el(ID.nomeArq), "janela do nome do arquivo", 30000); await quieto(400);
    await digitar(ID.nomeArq, nome);
    clicar(ID.nomeOk);
    await esperar(() => !el(ID.nomeArq), "fechar a janela do nome do arquivo", 60000); await quieto(900);
  }

  // ------------------------------------------------ roteiro --------------------------------
  const ultimoDia = new Date(ANO, MES, 0).getDate();
  const dd = (d) => `${String(d).padStart(2, "0")}.${String(MES).padStart(2, "0")}.${ANO}`;
  const dIni = TESTE.ativo ? TESTE.dia_ini : 1, dFim = TESTE.ativo ? Math.min(TESTE.dia_fim, ultimoDia) : ultimoDia;
  const centros = TESTE.ativo ? TESTE.centros : CENTROS;
  const sufixo = TESTE.ativo ? ` TESTE ${String(dIni).padStart(2, "0")}-${String(dFim).padStart(2, "0")}` : "";

  if (!naSelecao()) { console.error("[FSC] Abra a tela de seleção da MB51 antes de rodar."); return; }
  dizer(`Início: MB51 ${String(MES).padStart(2, "0")}/${ANO}, ${dd(dIni)} a ${dd(dFim)}, ${centros.length} centro(s)${TESTE.ativo ? " (TESTE)" : ""}`);

  for (const centro of centros) {
    for (const g of GRUPOS) {
      const nome = `${String(MES).padStart(2, "0")} - Mov ${g.rotulo} ${centro} ${MESES[MES - 1]}${String(ANO % 100).padStart(2, "0")}${sufixo}.txt`;
      const item = { centro, grupo: g.rotulo, arquivo: nome, status: "", obs: "" };
      resultado.push(item);
      const t0 = Date.now();
      try {
        if (window.FSC_PARAR) throw new Error("PARADO pelo usuário");
        await voltarParaSelecao();
        if (g.materiais.length === 1) {
          await selecaoMultipla(ID.matMulti, []);                 // limpa o que havia na múltipla
          await digitar(ID.matDe, g.materiais[0]);
        } else {
          await digitar(ID.matDe, "");
          await selecaoMultipla(ID.matMulti, g.materiais);
        }
        await digitar(ID.cenDe, centro); await digitar(ID.cenAte, "");
        await digitar(ID.depDe, DEPOSITO[centro] || DEPOSITO["*"]); await digitar(ID.depAte, "");
        await digitar(ID.dataDe, dd(dIni)); await digitar(ID.dataAte, dd(dFim));
        await digitar(ID.layout, LAYOUT);
        dizer(`${centro} ${g.rotulo}: executando...`);
        clicar(ID.executar);
        await esperar(() => !naSelecao() || barraStatus().length > 0 && /nenhum|não exist|nao exist/i.test(barraStatus()),
          "a lista da MB51", 30 * 60000);
        await quieto(1200);
        if (naSelecao()) {                                       // ficou na seleção: mensagem do SAP
          item.status = "SEM DADOS"; item.obs = barraStatus();
        } else if (!temGrade() || linhasDaGrade() === 0) {
          item.status = "SEM DADOS"; item.obs = "lista só com cabeçalho";
        } else {
          await gravarLista(nome);
          item.status = "SALVO";
        }
      } catch (e) {
        item.status = /PARADO/.test(e.message) ? "PARADO" : "ERRO"; item.obs = e.message;
        try { if (popupAberto()) { clicar(el(ID.multiCancelar) || el(ID.nomeCancelar) || ID.multiCancelar); await quieto(); } } catch (_) { }
      }
      dizer(`${centro} ${g.rotulo}: ${item.status}${item.obs ? " – " + item.obs : ""} (${Math.round((Date.now() - t0) / 1000)} s)`);
      if (item.status === "PARADO") break;
    }
    if (window.FSC_PARAR) break;
  }
  try { await voltarParaSelecao(); } catch (_) { }

  const cont = resultado.reduce((a, r) => (a[r.status] = (a[r.status] || 0) + 1, a), {});
  dizer("Fim: " + Object.entries(cont).map(([k, v]) => `${v} ${k}`).join(", "));
  console.table(resultado);
  const txt = log.join("\r\n") + "\r\n\r\ncentro;grupo;status;arquivo;obs\r\n" +
    resultado.map(r => [r.centro, r.grupo, r.status, r.arquivo, r.obs].join(";")).join("\r\n");
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([txt], { type: "text/plain" }));
  a.download = `log_extracao_console MB51 ${ANO}-${String(MES).padStart(2, "0")} ${Date.now()}.txt`; a.click();
})();
