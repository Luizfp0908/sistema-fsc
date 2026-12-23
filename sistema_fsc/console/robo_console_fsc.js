// ROBÔ DE CONSOLE DO FSC – MB51, ZPP12 e ZS69 no SAP GUI para HTML (dentro do Fiori)
// ---------------------------------------------------------------------------------------------
// Um arquivo só para as três transações. Ele descobre sozinho qual transação está aberta pelo título
// da tela. Para cada centro (e grupo de material), preenche a seleção, executa, grava o TXT com o
// nome que o sistema reconhece e volta para a seleção. Os arquivos caem em Downloads, junto com um
// "log_extracao_console ... .txt".
//
//   MB51  -> "11 - Mov Pap BE01 Nov26.txt" / "11 - Mov Terc BE01 Nov26.txt"   (Texto com tabuladores)
//   ZPP12 -> "10 - Est Pap Klabin BE01 31Out26.txt" ... "11 - Est Pap Terc BE01 30Nov26.txt" (Não convertido)
//   ZS69  -> "11 - Faturamento SAP BE01 Nov26.txt"                             (Não convertido)
//
// Como usar: abra a transação no Fiori, na tela de seleção. F12 > Console, cole tudo, Enter.
// Parar no meio: digite  FSC_PARAR = true  e Enter. Na primeira vez, permita "vários downloads".
// Os campos são achados pelo nome técnico do SAP (lsdata), não pela posição na tela.
// ---------------------------------------------------------------------------------------------
(async () => {
  // ========================= O QUE EXTRAIR (ajuste aqui) =====================================
  const ANO = 2026, MES = 11;
  const TESTE = { ativo: true, centros: ["BE01"], dia_ini: 1, dia_fim: 3 };  // MB51/ZS69: só estes dias; ZPP12: só o fim do mês
  const CENTROS = ["BE01", "FS01", "GO01", "HZ01", "IT01", "JD01", "JT01", "MN01", "MU01", "PC01", "PI01",
                   "RV01", "RN01", "SL01", "SZ01"];
  const DEPOSITO_MB51 = { GO01: "DP02", PI01: "DP02", "*": "DP01" };
  const LAYOUT_MB51 = "/FSCKE111";
  const TIPOS_ZPP12 = ["FERT", "HALB", "HIBE", "ROH"];
  const ORGS_ZS69 = ["0020", "1220"];
  const GRUPOS_ZS69 = ["ARA", "A-N", "BET", "APA", "IXA"];
  // ===========================================================================================

  const MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
  const pad = (n) => String(n).padStart(2, "0");
  window.FSC_PARAR = false;
  const log = [], resultado = [];
  const dizer = (s) => { const l = `${new Date().toLocaleTimeString("pt-BR")}  ${s}`; log.push(l); console.log("[FSC] " + l); };
  const dorme = (ms) => new Promise(r => setTimeout(r, ms));

  // --------------------------------------------- acesso à tela ---------------------------------
  const doc = () => { const f = document.getElementById("application-Shell-startGUI-iframe"); return (f && f.contentDocument) || document; };
  const sidDe = (e) => ((e.getAttribute("lsdata") || "").match(/wnd\[\d\][^"'\\}]*/) || [""])[0];
  const visivel = (e) => { if (!e || !e.isConnected) return false; const r = e.getBoundingClientRect();
    const st = e.ownerDocument.defaultView.getComputedStyle(e); return r.width > 0 && r.height > 0 && st.visibility !== "hidden" && st.display !== "none"; };
  function porSid(sid) {                     // janelas fechadas ficam escondidas no HTML: prefere o que está visível
    const todos = [...doc().querySelectorAll("[lsdata]")].filter(e => sidDe(e) === sid);
    const achado = todos.find(visivel) || todos[0];
    if (!achado) return null;
    if (/^(INPUT|TEXTAREA)$/.test(achado.tagName)) return achado;
    return achado.querySelector("input,textarea") || achado;
  }
  const porId = (id) => { const t = [...doc().querySelectorAll(`[id="${id.replace(/"/g, '\\"')}"]`)]; return t.find(visivel) || t[0] || null; };
  const ache = (sid, id) => porSid(sid) || (id ? porId(id) : null);

  async function quieto(ms = 700, limite = 120000) {
    const d = doc(); let ultimo = Date.now(); const t0 = Date.now();
    const obs = new MutationObserver(() => { ultimo = Date.now(); });
    obs.observe(d.body || d.documentElement, { subtree: true, childList: true, attributes: true, characterData: true });
    try { while (Date.now() - ultimo < ms) { if (Date.now() - t0 > limite) throw new Error("a tela não parou de carregar"); await dorme(150); } }
    finally { obs.disconnect(); }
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
  function clicar(e, nome) {
    if (!e) throw new Error(`não achei na tela: ${nome || "?"}`);
    const w = e.ownerDocument.defaultView;
    for (const t of ["pointerdown", "mousedown", "pointerup", "mouseup", "click"])
      e.dispatchEvent(new w.MouseEvent(t, { bubbles: true, cancelable: true, view: w, detail: 1 }));
  }
  async function digitar(e, valor, nome) {
    if (!e) throw new Error(`não achei o campo: ${nome || "?"}`);
    const d = e.ownerDocument, w = d.defaultView;
    e.focus(); e.select && e.select();
    if (!(valor && d.execCommand("insertText", false, valor)) || e.value !== valor) {
      e.value = valor; e.dispatchEvent(new w.Event("input", { bubbles: true }));
    }
    e.dispatchEvent(new w.Event("change", { bubbles: true }));
    e.dispatchEvent(new w.FocusEvent("focusout", { bubbles: true }));
    e.blur();
    await dorme(120);
  }
  // o WebGUI deixa janelas fechadas escondidas no HTML: só vale o que está VISÍVEL
  const dialogo = () => [...doc().querySelectorAll('[id^="M1:"]')].some(visivel);
  const botaoDialogo = (n, id) => { const e = ache(`wnd[1]/tbar[0]/btn[${n}]`, id); return visivel(e) ? e : null; };
  function tecla(nome, codigo, alvo) {             // só dentro da janela: F8 solto na tela principal = Executar
    const w = alvo.ownerDocument.defaultView;
    for (const t of ["keydown", "keyup"]) alvo.dispatchEvent(new w.KeyboardEvent(t, { key: nome, code: nome, keyCode: codigo, which: codigo, bubbles: true, cancelable: true }));
  }
  const diagnostico = () => {
    const ids = [...doc().querySelectorAll('[id^="M1:"]')].filter(visivel).map(e => e.id).slice(0, 8).join(", ");
    return ` [janela aberta: ${dialogo() ? "sim" : "não"}${ids ? " (" + ids + ")" : ""}; barra: ${statusBar() || "-"}]`;
  };
  const campo = (nome) => ache(`wnd[0]/usr/${nome}`);
  const executarBtn = () => ache("wnd[0]/tbar[1]/btn[8]", "M0:50::btn[8]");
  const naSelecao = () => !!executarBtn();
  const msgInfo = () => { const e = ache("wnd[1]/usr/txtMESSTXT1", "M1:46:::0:5"); return visivel(e) ? e : null; };
  const statusBar = () => { const s = ache("wnd[0]/sbar"); return s ? s.textContent.replace(/\s+/g, " ").trim() : ""; };

  async function fecharDialogo(n, id, oque) {
    const botao = botaoDialogo(n, id);
    clicar(botao, oque);
    for (let i = 0; i < 2; i++) {                                  // se o clique não pegou, tenta pelo teclado
      try { await esperar(() => !dialogo(), `fechar: ${oque}`, 8000); return; }
      catch (e) { if (!visivel(botao)) break; botao.focus && botao.focus(); tecla(n === 8 ? "F8" : "Enter", n === 8 ? 119 : 13, botao); }
    }
    await esperar(() => !dialogo(), `fechar: ${oque}`, 15000);
  }
  async function multipla(sidBotao, valores, excluir = false) {
    if (dialogo()) throw new Error("já havia uma janela aberta antes da seleção múltipla");
    clicar(ache(`wnd[0]/usr/${sidBotao}`), sidBotao);
    await esperar(() => botaoDialogo(8, "M1:48::btn[8]"), `seleção múltipla (${sidBotao})`, 30000); await quieto();
    clicar(botaoDialogo(16, "M1:48::btn[16]"), "Limpar tudo"); await quieto();
    if (excluir) { clicar(porId("M1:46:1::0:2-title"), "aba Excluir valores"); await quieto(); }
    const sufixo = excluir ? "SLOW_E" : "SLOW_I";
    const linhas = () => [...doc().querySelectorAll("[lsdata]")]
      .map(e => ({ e, m: sidDe(e).match(new RegExp(`RSCSEL_255-${sufixo}\\[(\\d+),0\\]$`)) }))
      .filter(x => x.m && visivel(x.e)).sort((a, b) => +a.m[1] - +b.m[1])
      .map(x => /^(INPUT|TEXTAREA)$/.test(x.e.tagName) ? x.e : (x.e.querySelector("input") || x.e));
    if (linhas().length < valores.length) throw new Error(`a seleção múltipla mostrou só ${linhas().length} linhas`);
    for (let i = 0; i < valores.length; i++) await digitar(linhas()[i], valores[i], `linha ${i + 1}`);
    await quieto(400);
    await fecharDialogo(8, "M1:48::btn[8]", "Transferir da seleção múltipla"); await quieto();
  }

  async function voltarParaSelecao() {
    for (let i = 0; i < 4 && !naSelecao(); i++) {
      if (msgInfo()) { await fecharDialogo(0, "M1:50::btn[0]", "Informação"); await quieto(900); continue; }
      if (dialogo()) { const c = botaoDialogo(12, "M1:54::btn[12]") || botaoDialogo(12, "M1:50::btn[12]"); if (c) { clicar(c); await quieto(900); continue; } }
      const voltar = document.getElementById("backBtn") || ache("wnd[0]/tbar[0]/btn[3]", "M0:56::btn[3]");
      clicar(voltar, "Voltar"); await quieto(1200);
    }
    if (!naSelecao()) throw new Error("não consegui voltar para a tela de seleção");
  }

  async function gravar(nome, caminhoMenu, formato, posFormato) {
    clicar(porId("cua2sapmenu_btn"), "Menu"); await quieto(400);
    for (const id of caminhoMenu) { clicar(porId(id) || ache(id), id); await quieto(350); }
    await esperar(() => [...doc().querySelectorAll("[lsdata]")].some(e => /radSPOPLI-SELFLAG/.test(sidDe(e)) && visivel(e)), "janela de formato", 30000); await quieto();
    const radios = [...doc().querySelectorAll("[lsdata]")].filter(e => /radSPOPLI-SELFLAG\[\d+,0\]$/.test(sidDe(e)) && visivel(e));
    const alvo = radios.find(r => formato.test((r.textContent || "") + " " + (r.title || "") + " " + (r.getAttribute("aria-label") || "")))
      || radios.find(r => sidDe(r).endsWith(`SELFLAG[${posFormato},0]`)) || porId(`M1:46:2:1::${posFormato}:0`);
    clicar(alvo, "opção de formato"); await quieto(300);
    clicar(botaoDialogo(0, "M1:50::btn[0]"), "Avançar");
    await esperar(() => visivel(porId("popupDialogInputField")), "janela do nome do arquivo", 30000); await quieto(400);
    await digitar(porId("popupDialogInputField"), nome, "nome do arquivo");
    clicar(porId("UpDownDialogChoose"), "OK");
    await esperar(() => !visivel(porId("popupDialogInputField")), "fechar a janela do nome do arquivo", 60000); await quieto(900);
  }

  // espera o resultado: 'LISTA', 'SEM DADOS' (popup Informação / grade vazia) ou erro
  async function executarEEsperar(temResultado) {
    clicar(executarBtn(), "Executar");
    await esperar(() => temResultado() || msgInfo() || (naSelecao() && /preencher|obrigat|inv[aá]lid/i.test(statusBar())),
      "o resultado", 30 * 60000);
    await quieto(1200);
    if (msgInfo()) { const t = msgInfo().textContent.replace(/\s+/g, " ").trim(); await fecharDialogo(0, "M1:50::btn[0]", "Informação"); await quieto(900); return ["SEM DADOS", t]; }
    if (naSelecao() && !temResultado()) throw new Error("o SAP recusou a seleção: " + statusBar());
    return ["LISTA", ""];
  }

  // --------------------------------------------- receitas ----------------------------------------
  const titulo = (doc().title || "") + " " + (document.title || "");
  const T = /documentos de material/i.test(titulo) ? "MB51" : /estoques/i.test(titulo) ? "ZPP12" : /embarques/i.test(titulo) ? "ZS69" : "";
  if (!T || !naSelecao()) { console.error("[FSC] Abra a tela de seleção da MB51, ZPP12 ou ZS69 antes de rodar. Título: " + titulo); return; }
  const centros = TESTE.ativo ? TESTE.centros : CENTROS;
  const ultimo = new Date(ANO, MES, 0).getDate();
  const dIni = TESTE.ativo ? TESTE.dia_ini : 1, dFim = TESTE.ativo ? Math.min(TESTE.dia_fim, ultimo) : ultimo;
  const data = (d, m = MES, a = ANO) => `${pad(d)}.${pad(m)}.${a}`;
  const teste = TESTE.ativo && T !== "ZPP12" ? ` TESTE ${pad(dIni)}-${pad(dFim)}` : "";
  const tarefas = [];

  if (T === "MB51") {
    for (const c of centros) for (const [rot, mats] of [["Pap", ["B-*"]], ["Terc", ["I-*", "T-*"]]])
      tarefas.push({
        rotulo: `${c} ${rot}`, arquivo: `${pad(MES)} - Mov ${rot} ${c} ${MESES[MES - 1]}${pad(ANO % 100)}${teste}.txt`,
        async preencher() {
          await digitar(campo("ctxtMATNR-LOW"), "", "Material"); await multipla("btn%_MATNR_%_APP_%-VALU_PUSH", mats);
          await digitar(campo("ctxtWERKS-LOW"), c, "Centro"); await digitar(campo("ctxtWERKS-HIGH"), "", "Centro até");
          await digitar(campo("ctxtLGORT-LOW"), DEPOSITO_MB51[c] || DEPOSITO_MB51["*"], "Depósito"); await digitar(campo("ctxtLGORT-HIGH"), "", "Depósito até");
          await digitar(campo("ctxtBUDAT-LOW"), data(dIni), "Data de"); await digitar(campo("ctxtBUDAT-HIGH"), data(dFim), "Data até");
          await digitar(campo("ctxtALV_DEF"), LAYOUT_MB51, "Layout");
        },
        temResultado: () => !!doc().querySelector('[id^="grid#"][id*="#0,"]'),
        vazio: () => !doc().querySelector('[id^="grid#"][id*="#1,"]'),
        menu: ["wnd[0]/mbar/menu[0]", "wnd[0]/mbar/menu[0]/menu[1]", "wnd[0]/mbar/menu[0]/menu[1]/menu[1]"],
        formato: /tabulador/i, posFormato: 1,
      });
  } else if (T === "ZPP12") {
    const periodos = TESTE.ativo ? [[ANO, MES]] : [MES === 1 ? [ANO - 1, 12] : [ANO, MES - 1], [ANO, MES]];
    for (const [a, m] of periodos) for (const c of centros) for (const [rot, mats] of [["Klabin", ["B-*"]], ["Terc", ["I-*", "T-*"]]]) {
      const dia = new Date(a, m, 0).getDate();
      tarefas.push({
        rotulo: `${c} ${rot} ${data(dia, m, a)}`, arquivo: `${pad(m)} - Est Pap ${rot} ${c} ${pad(dia)}${MESES[m - 1]}${pad(a % 100)}.txt`,
        async preencher() {
          await digitar(campo("ctxtS_WERKS-LOW"), c, "Centro"); await digitar(campo("ctxtS_WERKS-HIGH"), "", "Centro até");
          await digitar(campo("ctxtS_MTART-LOW"), TIPOS_ZPP12[0], "Tipo de material");     // obrigatório antes das múltiplas
          await digitar(campo("ctxtP_DTEST"), data(dia, m, a), "Data p/ posição");
          clicar(campo("radP_DET"), "Analítico"); await quieto(300);
          await digitar(campo("ctxtS_MATNR-LOW"), "", "Material"); await multipla("btn%_S_MATNR_%_APP_%-VALU_PUSH", mats);
          await multipla("btn%_S_MTART_%_APP_%-VALU_PUSH", TIPOS_ZPP12);
          await digitar(campo("ctxtS_LGORT-LOW"), "", "Depósito"); await multipla("btn%_S_LGORT_%_APP_%-VALU_PUSH", ["DPTR"], true);
        },
        temResultado: () => !!porId("userarealist0"), vazio: () => false,
        menu: ["wnd[0]/mbar/menu[0]", "wnd[0]/mbar/menu[0]/menu[1]", "wnd[0]/mbar/menu[0]/menu[1]/menu[2]"],
        formato: /n[aã]o convert/i, posFormato: 0,
      });
    }
  } else {
    for (const c of centros)
      tarefas.push({
        rotulo: c, arquivo: `${pad(MES)} - Faturamento SAP ${c} ${MESES[MES - 1]}${pad(ANO % 100)}${teste}.txt`,
        async preencher() {
          await digitar(campo("ctxtS_VKORG-LOW"), ORGS_ZS69[0], "Organização vendas");     // obrigatórios primeiro
          await digitar(campo("ctxtS_WERKS-LOW"), c, "Centro"); await digitar(campo("ctxtS_WERKS-HIGH"), "", "Centro até");
          await digitar(campo("ctxtS_DOCDAT-LOW"), data(dIni), "Data emissão de"); await digitar(campo("ctxtS_DOCDAT-HIGH"), data(dFim), "Data emissão até");
          await digitar(campo("txtS_GPROD-LOW"), GRUPOS_ZS69[0], "Grupo de Produto");
          clicar(campo("radP_DET"), "Detalhado"); await quieto(300);
          await multipla("btn%_S_VKORG_%_APP_%-VALU_PUSH", ORGS_ZS69);
          await multipla("btn%_S_GPROD_%_APP_%-VALU_PUSH", GRUPOS_ZS69);
        },
        temResultado: () => !!porId("userarealist0"), vazio: () => false,
        menu: ["wnd[0]/mbar/menu[0]", "wnd[0]/mbar/menu[0]/menu[1]", "wnd[0]/mbar/menu[0]/menu[1]/menu[2]"],
        formato: /n[aã]o convert/i, posFormato: 0,
      });
  }

  // --------------------------------------------- execução ----------------------------------------
  dizer(`Início: ${T} ${pad(MES)}/${ANO}, ${tarefas.length} arquivo(s)${TESTE.ativo ? " (TESTE)" : ""}`);
  for (const t of tarefas) {
    const item = { transacao: T, item: t.rotulo, arquivo: t.arquivo, status: "", obs: "" };
    resultado.push(item);
    const t0 = Date.now();
    try {
      if (window.FSC_PARAR) throw new Error("PARADO pelo usuário");
      await voltarParaSelecao();
      await t.preencher();
      dizer(`${t.rotulo}: executando...`);
      const [r, msg] = await executarEEsperar(t.temResultado);
      if (r === "SEM DADOS") { item.status = "SEM DADOS"; item.obs = msg; }
      else if (t.vazio()) { item.status = "SEM DADOS"; item.obs = "lista só com cabeçalho"; }
      else { await gravar(t.arquivo, t.menu, t.formato, t.posFormato); item.status = "SALVO"; }
    } catch (e) {
      item.status = /PARADO/.test(e.message) ? "PARADO" : "ERRO"; item.obs = e.message + (/PARADO/.test(e.message) ? "" : diagnostico());
      try { const c = botaoDialogo(12, "M1:54::btn[12]") || botaoDialogo(12, "M1:50::btn[12]") || (visivel(porId("UpDownDialogCancel")) ? porId("UpDownDialogCancel") : null); if (c) { clicar(c); await quieto(); } } catch (_) { }
    }
    dizer(`${t.rotulo}: ${item.status}${item.obs ? " – " + item.obs : ""} (${Math.round((Date.now() - t0) / 1000)} s)`);
    if (item.status === "PARADO") break;
  }
  try { await voltarParaSelecao(); } catch (_) { }
  const cont = resultado.reduce((a, r) => (a[r.status] = (a[r.status] || 0) + 1, a), {});
  dizer("Fim: " + Object.entries(cont).map(([k, v]) => `${v} ${k}`).join(", "));
  console.table(resultado);
  const txt = log.join("\r\n") + "\r\n\r\ntransacao;item;status;arquivo;obs\r\n" +
    resultado.map(r => [r.transacao, r.item, r.status, r.arquivo, r.obs].join(";")).join("\r\n");
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([txt], { type: "text/plain" }));
  a.download = `log_extracao_console ${T} ${ANO}-${pad(MES)} ${Date.now()}.txt`; a.click();
})();
