// ROBÔ DE CONSOLE – ZPP12 (Relatório de Estoques) no SAP GUI para HTML (dentro do Fiori)
// ---------------------------------------------------------------------------------------------
// SUPOSIÇÃO ATÉ O TESTE REAL: a tela de seleção foi mapeada; a gravação da lista ainda não. Como a ZPP12 é
// uma lista simples (não grade), o robô procura no botão "Menu" o caminho de gravar em arquivo local pelos
// TEXTOS dos itens (tenta "Sistema > Lista > Gravar > Arquivo local" e "Lista > Gravar > Arquivo"),
// escolhe "Não convertido" (o formato que o sistema já lê) e grava, por centro e grupo:
//   posição no fim do mês anterior e no fim do mês:  "10 - Est Pap Klabin BE01 31Out26.txt", "11 - ... 30Nov26.txt"
// Como usar: abra a ZPP12 no Fiori (tela de seleção), F12 > Console, cole tudo, Enter. Parar: FSC_PARAR = true
// ---------------------------------------------------------------------------------------------
(async () => {
  // ========================= O QUE EXTRAIR (ajuste aqui) =====================================
  const ANO = 2026, MES = 11;
  const TESTE = { ativo: true, centros: ["BE01"], so_mes: true };   // so_mes: não tira o mês anterior no teste
  const CENTROS = ["BE01", "FS01", "GO01", "HZ01", "IT01", "JD01", "JT01", "MN01", "MU01", "PC01", "PI01",
                   "RV01", "RN01", "SL01", "SZ01"];
  const GRUPOS = [{ rotulo: "Klabin", materiais: ["B-*"] }, { rotulo: "Terc", materiais: ["I-*", "T-*"] }];
  const TIPOS = ["FERT", "HALB", "HIBE", "ROH"];
  const EXCLUIR_DEPOSITOS = ["DPTR"];
  const FORMATO = /n[aã]o convertido/i;
  const CAMINHOS_GRAVAR = [[/^sistema$/i, /^lista$/i, /^gravar$/i, /arquivo local/i],
                           [/^lista$/i, /^gravar$/i, /arquivo/i],
                           [/^lista$/i, /^exportar$/i, /(file|arquivo) local/i]];
  // ===========================================================================================

  const MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
  const ID = {
    cenDe: "M0:46:::1:34", cenAte: "M0:46:::1:59",
    matDe: "M0:46:::2:34", matMulti: "M0:46:::2:78",
    tipoDe: "M0:46:::3:34", tipoMulti: "M0:46:::3:78",
    depDe: "M0:46:::4:34", depMulti: "M0:46:::4:78",
    analitico: "M0:46:::12:5", dataPos: "M0:46:::14:34", executar: "M0:50::btn[8]",
    multiLimpar: "M1:48::btn[16]", multiOk: "M1:48::btn[8]", multiCancelar: "M1:50::btn[12]",
    abaExcluir: "M1:46:1::0:2-title", abaIncluir: "M1:46:1::0:0-title",
    menu: "cua2sapmenu_btn", fmtAvancar: "M1:50::btn[0]",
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

  async function selecaoMultipla(botao, valores, excluir = false) {
    clicar(botao);
    await esperar(popupAberto, "janela de seleção múltipla", 30000); await quieto();
    if (el(ID.multiLimpar)) { clicar(ID.multiLimpar); await quieto(); }
    if (excluir) {
      if (!el(ID.abaExcluir)) throw new Error("não achei a aba 'Excluir valores'");
      clicar(ID.abaExcluir); await quieto();
    }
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
    if (!naSelecao()) throw new Error("não consegui voltar para a tela de seleção da ZPP12");
  }

  const textoDe = (e) => (e.textContent || "").replace(/\s+/g, " ").replace(/\(.*?\)/g, "").replace(/\.\.\./g, "").trim();
  const itensDeMenu = () => [...doc().querySelectorAll('[role^="menuitem"], [id^="wnd[0]/mbar/menu"]')]
    .filter(e => e.getBoundingClientRect().width > 0 || e.id.startsWith("wnd[0]/mbar"));
  async function abrirPeloMenu(caminho) {
    clicar(ID.menu); await quieto(400);
    for (const passo of caminho) {
      const item = itensDeMenu().filter(e => passo.test(textoDe(e))).pop();   // o submenu abre por último
      if (!item) return false;
      clicar(item); await quieto(350);
    }
    return true;
  }
  async function gravarLista(nome) {
    let ok = false;
    for (const c of CAMINHOS_GRAVAR) {
      if (await abrirPeloMenu(c)) { ok = true; break; }
      doc().body.dispatchEvent(new (doc().defaultView.KeyboardEvent)("keydown", { key: "Escape", keyCode: 27, bubbles: true }));
      await quieto(300);
    }
    if (!ok) throw new Error("não achei no Menu o caminho para gravar em arquivo local (mande o raio-x com o menu aberto)");
    await esperar(popupAberto, "janela de formato", 30000); await quieto();
    const radios = [...doc().querySelectorAll('[id^="M1:"][role="radio"], [id^="M1:"] input[type="radio"], [id^="M1:46:2:1::"]')];
    const alvo = radios.find(r => FORMATO.test(r.textContent || r.title || r.getAttribute("aria-label") || ""))
      || el("M1:46:2:1::0:0");                                // "Não convertido" (1ª opção)
    if (!alvo) throw new Error("não achei a opção 'Não convertido'");
    clicar(alvo); await quieto(300);
    clicar(ID.fmtAvancar);
    await esperar(() => el(ID.nomeArq), "janela do nome do arquivo", 30000); await quieto(400);
    await digitar(ID.nomeArq, nome);
    clicar(ID.nomeOk);
    await esperar(() => !el(ID.nomeArq), "fechar a janela do nome do arquivo", 60000); await quieto(900);
  }

  // ------------------------------------------------ roteiro --------------------------------
  const pad = (n) => String(n).padStart(2, "0");
  const fimDoMes = (a, m) => new Date(a, m, 0).getDate();
  const periodos = [];
  if (!(TESTE.ativo && TESTE.so_mes)) periodos.push(MES === 1 ? [ANO - 1, 12] : [ANO, MES - 1]);
  periodos.push([ANO, MES]);
  const centros = TESTE.ativo ? TESTE.centros : CENTROS;

  if (!naSelecao()) { console.error("[FSC] Abra a tela de seleção da ZPP12 antes de rodar."); return; }
  dizer(`Início: ZPP12, posição em ${periodos.map(([a, m]) => `${fimDoMes(a, m)}/${pad(m)}/${a}`).join(" e ")}, ${centros.length} centro(s)${TESTE.ativo ? " (TESTE)" : ""}`);

  for (const [a, m] of periodos) {
    const dia = fimDoMes(a, m), posicao = `${pad(dia)}.${pad(m)}.${a}`;
    for (const centro of centros) {
      for (const g of GRUPOS) {
        const nome = `${pad(m)} - Est Pap ${g.rotulo} ${centro} ${pad(dia)}${MESES[m - 1]}${pad(a % 100)}.txt`;
        const item = { centro, grupo: g.rotulo, posicao, arquivo: nome, status: "", obs: "" };
        resultado.push(item);
        const t0 = Date.now();
        try {
          if (window.FSC_PARAR) throw new Error("PARADO pelo usuário");
          await voltarParaSelecao();
          await digitar(ID.cenDe, centro); await digitar(ID.cenAte, "");
          await digitar(ID.tipoDe, TIPOS[0]);                     // obrigatório antes de abrir qualquer múltipla
          await digitar(ID.dataPos, posicao);
          clicar(ID.analitico); await quieto(300);
          if (g.materiais.length === 1) { await selecaoMultipla(ID.matMulti, []); await digitar(ID.matDe, g.materiais[0]); }
          else { await digitar(ID.matDe, ""); await selecaoMultipla(ID.matMulti, g.materiais); }
          await selecaoMultipla(ID.tipoMulti, TIPOS);              // a 1ª linha da múltipla é o próprio "de" (FERT)
          await digitar(ID.depDe, "");
          await selecaoMultipla(ID.depMulti, EXCLUIR_DEPOSITOS, true);
          dizer(`${centro} ${g.rotulo} ${posicao}: executando...`);
          clicar(ID.executar);
          await esperar(() => !naSelecao() || /nenhum|não exist|nao exist|sem dados/i.test(barraStatus()),
            "a lista da ZPP12", 30 * 60000);
          await quieto(1200);
          if (naSelecao()) { item.status = "SEM DADOS"; item.obs = barraStatus(); }
          else { await gravarLista(nome); item.status = "SALVO"; }
        } catch (e) {
          item.status = /PARADO/.test(e.message) ? "PARADO" : "ERRO"; item.obs = e.message;
          try { if (popupAberto()) { clicar(el(ID.multiCancelar) || el(ID.nomeCancelar) || ID.multiCancelar); await quieto(); } } catch (_) { }
        }
        dizer(`${centro} ${g.rotulo} ${posicao}: ${item.status}${item.obs ? " – " + item.obs : ""} (${Math.round((Date.now() - t0) / 1000)} s)`);
        if (item.status === "PARADO" || window.FSC_PARAR) break;
      }
      if (window.FSC_PARAR) break;
    }
    if (window.FSC_PARAR) break;
  }
  try { await voltarParaSelecao(); } catch (_) { }

  const cont = resultado.reduce((a, r) => (a[r.status] = (a[r.status] || 0) + 1, a), {});
  dizer("Fim: " + Object.entries(cont).map(([k, v]) => `${v} ${k}`).join(", "));
  console.table(resultado);
  const txt = log.join("\r\n") + "\r\n\r\ncentro;grupo;posicao;status;arquivo;obs\r\n" +
    resultado.map(r => [r.centro, r.grupo, r.posicao, r.status, r.arquivo, r.obs].join(";")).join("\r\n");
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([txt], { type: "text/plain" }));
  a.download = `log_extracao_console ZPP12 ${ANO}-${String(MES).padStart(2, "0")} ${Date.now()}.txt`; a.click();
})();
