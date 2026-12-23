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
// Colar NÃO roda nada: só cria os comandos abaixo e mostra a ajuda. Depois, por exemplo:
//
//   FSC_RODAR({ meses: "1-11", transacoes: "todas" })  MB51, ZPP12 e ZS69 em seguida, jan a nov, 15 centros
//   FSC_RODAR({ meses: "1-11" })                       só a transação que está aberta
//   FSC_RODAR({ meses: [11], transacoes: ["ZPP12", "ZS69"] })
//   FSC_RODAR({ meses: [12] })                         só dezembro
//   FSC_RODAR({ meses: [3, 4], centros: ["BE01"] })     alguns meses e centros
//   FSC_RODAR({ meses: [11], teste: true })            teste: BE01, dias 1 a 3
//   FSC_RODAR({ meses: [11], marcar: true })           só marca no controle como SALVO (já baixado antes)
//   FSC_CONTROLE()                                     mostra o que já saiu e baixa um CSV
//   FSC_ESQUECER("Mov Pap BE01 Mar26")                 tira do controle, para baixar de novo
//   FSC_PARAR = true                                   para depois do item atual
//
// CONTROLE: o navegador guarda o que já saiu (SALVO / SEM DADOS). Rodar de novo só faz o que falta
// (ERRO ou nunca feito). Na ZPP12 entra também o fim do mês anterior ao primeiro (31/12 do ano
// anterior quando começa em janeiro). Rodada longa: aba do SAP numa janela própria, sem minimizar.
// Na primeira vez, permita "vários downloads". Os campos são achados pelo nome técnico do SAP (lsdata).
// ---------------------------------------------------------------------------------------------
(() => {
  // ========================= fixos da trilha KE ==============================================
  const CENTROS_PADRAO = ["BE01", "FS01", "GO01", "HZ01", "IT01", "JD01", "JT01", "MN01", "MU01", "PC01", "PI01",
                          "RV01", "RN01", "SL01", "SZ01"];
  const DEPOSITO_MB51 = { GO01: "DP02", PI01: "DP02", "*": "DP01" };
  const LAYOUT_MB51 = "/FSCKE111";
  const TIPOS_ZPP12 = ["FERT", "HALB", "HIBE", "ROH"];
  const ORGS_ZS69 = ["0020", "1220"];
  const GRUPOS_ZS69 = ["ARA", "A-N", "BET", "APA", "IXA"];
  const CHAVE = "FSC_CONTROLE_EXTRACAO";
  // ===========================================================================================
  const lerControle = () => { try { return JSON.parse(localStorage.getItem(CHAVE) || "{}"); } catch (_) { return {}; } };
  window.FSC_CONTROLE = (baixar = true) => {
    const c = lerControle();
    const linhas = Object.entries(c).map(([arquivo, r]) => ({ transacao: r.transacao, item: r.item, status: r.status, arquivo, quando: r.quando, obs: r.obs }))
      .sort((a, b) => (a.transacao + a.arquivo).localeCompare(b.transacao + b.arquivo));
    const resumo = {}; for (const l of linhas) { const k = `${l.transacao} ${l.status}`; resumo[k] = (resumo[k] || 0) + 1; }
    console.table(resumo); console.table(linhas);
    if (baixar) { const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob(["\ufefftransacao;item;status;arquivo;quando;obs\r\n" +
        linhas.map(l => [l.transacao, l.item, l.status, l.arquivo, l.quando, (l.obs || "").replace(/;/g, ",")].join(";")).join("\r\n")], { type: "text/csv" }));
      a.download = `controle_extracao_console ${Date.now()}.csv`; a.click(); }
    return resumo;
  };
  window.FSC_ESQUECER = (texto) => {
    const c = lerControle(); let n = 0; for (const k of Object.keys(c)) if (k.includes(texto)) { delete c[k]; n++; }
    localStorage.setItem(CHAVE, JSON.stringify(c)); return `${n} item(ns) esquecido(s)`;
  };
  const lerMeses = (v) => {
    if (typeof v === "number") return [v];
    if (Array.isArray(v)) return v.map(Number);
    const m = String(v || "").match(/^\s*(\d{1,2})\s*-\s*(\d{1,2})\s*$/);
    if (m) { const out = []; for (let k = +m[1]; k <= +m[2]; k++) out.push(k); return out; }
    return String(v || "").split(/[,; ]+/).filter(Boolean).map(Number);
  };

  const TITULOS = { MB51: /documentos de material/i, ZPP12: /estoques/i, ZS69: /embarques/i };
  const iframe = () => document.getElementById("application-Shell-startGUI-iframe");
  const aberta = () => { const f = iframe(), d = f && f.contentDocument; const t = ((d && d.title) || "") + " " + document.title;
    return Object.keys(TITULOS).find(k => TITULOS[k].test(t)) || ""; };
  const naSelecaoSimples = () => { const d = iframe() && iframe().contentDocument; if (!d) return false;
    const e = [...d.querySelectorAll("[lsdata]")].find(x => /wnd\[0\]\/tbar\[1\]\/btn\[8\]/.test(x.getAttribute("lsdata") || ""));
    const r = e && e.getBoundingClientRect(); return !!(r && r.width > 0 && !d.getElementById("userarealist0")); };
  // um alert() do Fiori (ex.: "ICMENOSESSION", sessão encerrada no servidor) congela a página até alguém
  // clicar OK. Durante a rodada, o alerta vira registro no log e o robô para sozinho.
  const prenderAlerta = (w) => { if (w && !w.__fscAlerta) { w.__fscAlerta = w.alert;
    w.alert = (msg) => { window.FSC_ALERTA = String(msg || "").replace(/\s+/g, " ").trim(); console.warn("[FSC] alerta do SAP: " + window.FSC_ALERTA); }; } };
  const soltarAlerta = (w) => { try { if (w && w.__fscAlerta) { w.alert = w.__fscAlerta; delete w.__fscAlerta; } } catch (_) { } };
  async function abrirTransacao(tc) {
    console.log(`[FSC] abrindo ${tc}...`);
    location.hash = "#Shell-startGUI?sap-ui2-tcode=" + tc;    // só troca o endereço depois do #: a página (e o robô) continuam
    const t0 = Date.now();
    while (!(aberta() === tc && naSelecaoSimples())) {
      if (window.FSC_PARAR) throw new Error("PARADO pelo usuário");
      if (window.FSC_ALERTA) throw new Error("SESSÃO: alerta do SAP: " + window.FSC_ALERTA);
      if (Date.now() - t0 > 180000) throw new Error(`a ${tc} não abriu em 3 min`);
      await new Promise(r => setTimeout(r, 500));
    }
    await new Promise(r => setTimeout(r, 2500));
  }

  window.FSC_RODAR = async (op = {}) => {
  if (window.FSC_RODANDO) { console.error("[FSC] já há uma rodada em andamento (FSC_PARAR = true para parar)"); return; }
  window.FSC_RODANDO = true; window.FSC_PARAR = false; window.FSC_ALERTA = "";
  const lista = op.transacoes === "todas" || op.transacoes === true ? ["MB51", "ZPP12", "ZS69"]
    : op.transacoes ? [].concat(op.transacoes).map(x => String(x).toUpperCase()) : [null];
  const resumo = [];
  prenderAlerta(window);
  try {
    for (const tc of lista) {
      try {
        if (tc && aberta() !== tc) await abrirTransacao(tc);
        else if (tc && !naSelecaoSimples() && aberta() === tc) { /* já aberta: o robô volta para a seleção */ }
        prenderAlerta(iframe() && iframe().contentWindow);
        const r = await rodar({ ...op, esperada: tc });
        resumo.push(`${tc || aberta() || "?"}: ${r || "ok"}`);
      } catch (e) {
        resumo.push(`${tc}: ERRO – ${e.message}`);
        console.error(`[FSC] ${tc}: ${e.message}`);
      }
      if (window.FSC_PARAR || window.FSC_ALERTA) break;   // parada pedida ou sessão caída: não adianta seguir
    }
  } finally {
    window.FSC_RODANDO = false; soltarAlerta(window); soltarAlerta(iframe() && iframe().contentWindow);
  }
  if (lista.length > 1) {
    console.log("[FSC] RESUMO DAS TRANSAÇÕES:\n  " + resumo.join("\n  ") +
      (window.FSC_ALERTA ? "\n  Sessão do SAP caiu: F5, entre de novo, cole o robô e rode o mesmo comando." : ""));
    console.table(window.FSC_CONTROLE(false));
  }
  };
  const rodar = async (op) => {
  const ANO = op.ano || 2026;
  const MESES_PEDIDOS = [...new Set(lerMeses(op.meses))].filter(m => m >= 1 && m <= 12).sort((a, b) => a - b);
  if (!MESES_PEDIDOS.length) { console.error('[FSC] diga os meses, ex.: FSC_RODAR({ meses: "1-11" })'); return; }
  const REFAZER = !!op.refazer, MARCAR = !!op.marcar;
  const TESTE = op.teste ? { ativo: true, dia_ini: (op.teste.dias || [1, 3])[0], dia_fim: (op.teste.dias || [1, 3])[1] } : { ativo: false };
  const CENTROS = op.centros ? [].concat(op.centros).map(c => String(c).toUpperCase()) : (TESTE.ativo ? ["BE01"] : CENTROS_PADRAO);
  const MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
  const pad = (n) => String(n).padStart(2, "0");
  const log = [], resultado = []; window.FSC_LOG = log; window.FSC_RESULTADO = resultado;
  const dizer = (s) => { const l = `${new Date().toLocaleTimeString("pt-BR")}  ${s}`; log.push(l); console.log("[FSC] " + l); };
  // aba em segundo plano: o Chrome segura o setTimeout da página (até 1x por minuto); o de um Worker não
  const relogio = (() => { try {
    const w = new Worker(URL.createObjectURL(new Blob(["onmessage=e=>setTimeout(()=>postMessage(e.data[0]),e.data[1])"], { type: "text/javascript" })));
    const fila = new Map(); let n = 0; w.onmessage = (e) => { const r = fila.get(e.data); fila.delete(e.data); r && r(); };
    return (ms) => new Promise(r => { const id = ++n; fila.set(id, r); w.postMessage([id, ms]); });
  } catch (_) { return null; } })();
  const dorme = (ms) => relogio ? relogio(ms) : new Promise(r => setTimeout(r, ms));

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
      if (window.FSC_ALERTA) throw new Error("SESSÃO: alerta do SAP: " + window.FSC_ALERTA);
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
  function passarMouse(e) {
    const w = e.ownerDocument.defaultView, r = e.getBoundingClientRect();
    const o = { bubbles: true, cancelable: true, view: w, clientX: r.x + 10, clientY: r.y + r.height / 2 };
    for (const t of ["pointerover", "mouseover", "pointermove", "mousemove"])
      e.dispatchEvent(new (t.startsWith("pointer") ? w.PointerEvent : w.MouseEvent)(t, o));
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
  const dialogo = () => [...doc().querySelectorAll('[id^="M1:"],[id^="M2:"],[id^="M3:"]')].some(visivel);
  // "As delimitações foram modificadas. Aceitar modificações?" (aparece ao cancelar a seleção múltipla)
  const botaoNao = () => {
    const pergunta = [...doc().querySelectorAll('[id^="M2:"],[id^="M3:"],[id^="M1:"]')].some(e => visivel(e) && /Aceitar modifica/i.test(e.textContent || "") && e.children.length < 50);
    if (!pergunta) return null;
    return [...doc().querySelectorAll('[role="button"],button,.lsButton')].find(b => visivel(b) && /^\s*N[aã]o\s*$/i.test(b.textContent || ""));
  };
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
  // o botão Executar da seleção continua escondido no HTML depois de executar: só vale se estiver VISÍVEL
  const temLista = () => visivel(porId("userarealist0"));
  const temGrade = (linha = 0) => [...doc().querySelectorAll(`[id^="grid#"][id*="#${linha},"]`)].some(visivel);
  const naSelecao = () => visivel(executarBtn()) && !temLista() && !temGrade();
  const msgInfo = () => { const e = ache("wnd[1]/usr/txtMESSTXT1", "M1:46:::0:5"); return visivel(e) ? e : null; };
  const statusBar = () => { const s = porSid("wnd[0]/sbar"); const m = s && (s.querySelector('[class*="Message"], [role="status"], [id*="msg"]') || s);
    return m && visivel(m) ? m.textContent.replace(/\s+/g, " ").replace(/Executar Destacado/g, "").trim().slice(0, 150) : ""; };

  async function fecharDialogo(n, id, oque) {
    const botao = botaoDialogo(n, id);
    clicar(botao, oque);
    for (let i = 0; i < 2; i++) {                                  // se o clique não pegou, tenta pelo teclado
      try { await esperar(() => !dialogo(), `fechar: ${oque}`, 8000); return; }
      catch (e) { if (!visivel(botao)) break; botao.focus && botao.focus(); tecla(n === 8 ? "F8" : "Enter", n === 8 ? 119 : 13, botao); }
    }
    await esperar(() => !dialogo(), `fechar: ${oque}`, 15000);
  }
  async function fecharQualquerDialogo() {
    if (visivel(porId("UpDownDialogCancel"))) { clicar(porId("UpDownDialogCancel"), "Cancelar nome do arquivo"); await quieto(900); }   // janela do nome do arquivo que sobrou
    for (let i = 0; i < 5 && dialogo(); i++) {
      const nao = botaoNao();
      if (nao) { clicar(nao, "Não (descartar modificações)"); await quieto(700); continue; }
      const c = botaoDialogo(12, "M1:54::btn[12]") || botaoDialogo(12, "M1:50::btn[12]")
        || [...doc().querySelectorAll('[id$="-close"]')].find(visivel);
      if (c) clicar(c);
      else { const alvo = [...doc().querySelectorAll('[id^="M1:"]')].find(visivel); if (alvo) tecla("Escape", 27, alvo); }
      await quieto(700);
    }
  }
  async function paraAreaDeTransferencia(texto) {
    if (typeof copy === "function") { copy(texto); return; }              // função do próprio console (F12)
    if (navigator.clipboard && navigator.clipboard.writeText) { await navigator.clipboard.writeText(texto); return; }
    const t = document.createElement("textarea"); t.value = texto; document.body.appendChild(t); t.select();
    const ok = document.execCommand("copy"); t.remove();
    if (!ok) throw new Error("o navegador não deixou copiar para a área de transferência");
  }
  async function multipla(sidBotao, valores, excluir = false) {
    if (dialogo()) await fecharQualquerDialogo();
    if (dialogo()) throw new Error("já havia uma janela aberta antes da seleção múltipla e não consegui fechar");
    clicar(ache(`wnd[0]/usr/${sidBotao}`), sidBotao);
    await esperar(() => botaoDialogo(8, "M1:48::btn[8]"), `seleção múltipla (${sidBotao})`, 30000); await quieto();
    clicar(botaoDialogo(16, "M1:48::btn[16]"), "Limpar tudo"); await quieto();
    if (excluir) { clicar(porId("M1:46:1::0:2-title"), "aba Excluir valores"); await quieto(); }
    const sufixo = excluir ? "SLOW_E" : "SLOW_I";
    // só a 1ª linha tem nome técnico; as outras são SPAN até receberem um clique (aí viram INPUT).
    // por isso acha a 1ª pelo nome e as demais pelo id da mesma coluna ("...[n,col]_c")
    const primeira = () => { const e = porSid(`wnd[1]/usr/tblSAPLALDBSINGLE${excluir ? "_E" : ""}/ctxtRSCSEL_255-${sufixo}[1,0]`)
        || [...doc().querySelectorAll("[lsdata]")].find(x => visivel(x) && new RegExp(`RSCSEL_255-${sufixo}\\[\\d+,0\\]$`).test(sidDe(x)));
      return e && (/^(INPUT|TEXTAREA)$/.test(e.tagName) ? e : (e.querySelector("input") || e)); };
    const p1 = primeira();
    const m1 = p1 && p1.id.match(/^(.*)\[(\d+),(\d+)\](_c)?$/);
    if (!m1) throw new Error("não achei a 1ª linha da seleção múltipla" + diagnostico());
    const celula = (n) => porId(`${m1[1]}[${n + +m1[2]},${m1[3]}]_c`);
    const cabem = () => { let n = 0; while (celula(n) && visivel(celula(n))) n++; return n; };
    if (cabem() >= valores.length) {
      const lido = (i) => ((celula(i) && (celula(i).value || celula(i).textContent)) || "").trim().toUpperCase();
      for (let i = 0; i < valores.length; i++) {
        for (let tent = 1; tent <= 3 && lido(i) !== valores[i].toUpperCase(); tent++) {   // a tela às vezes redesenha e perde o valor
          let c = celula(i);
          if (c.tagName !== "INPUT") { clicar(c, `linha ${i + 1}`); await esperar(() => celula(i) && celula(i).tagName === "INPUT", `linha ${i + 1} editável`, 10000); await quieto(300); c = celula(i); }
          await digitar(c, valores[i], `linha ${i + 1}`); await quieto(400);
        }
      }
      const vistos = valores.map((_, i) => lido(i));
      if (valores.some((v, i) => vistos[i] !== v.toUpperCase()))
        throw new Error(`digitei ${valores.join(", ")} mas a janela mostra ${vistos.join(", ")}`);
    } else {
      // a janela mostra poucas linhas (depende do tamanho da tela): cola todos os valores de uma vez
      await paraAreaDeTransferencia(valores.join("\r\n"));
      clicar(botaoDialogo(24, "M1:48::btn[24]"), "Upload do clipboard");
      await quieto(1200, 60000);
      const n = Math.min(cabem(), valores.length);
      const vistos = [...Array(n).keys()].map(i => ((celula(i).value || celula(i).textContent) || "").trim().toUpperCase()).filter(Boolean);
      if (valores.slice(0, n).some(v => !vistos.includes(v.toUpperCase())))
        throw new Error(`colei ${valores.join(", ")} mas a janela mostra ${vistos.join(", ") || "nada"} ` +
          "(se o navegador pediu para ver a área de transferência, clique Permitir e rode de novo)");
    }
    await quieto(400);
    await fecharDialogo(8, "M1:48::btn[8]", "Transferir da seleção múltipla"); await quieto();
  }

  async function voltarParaSelecao() {
    for (let i = 0; i < 4 && (!naSelecao() || dialogo()); i++) {
      if (msgInfo()) { await fecharDialogo(0, "M1:50::btn[0]", "Informação"); await quieto(900); continue; }
      if (dialogo()) { await fecharQualquerDialogo(); continue; }
      const voltar = document.getElementById("backBtn") || ache("wnd[0]/tbar[0]/btn[3]", "M0:56::btn[3]");
      clicar(voltar, "Voltar"); await quieto(1200);
    }
    if (!naSelecao() || dialogo()) throw new Error("não consegui voltar para a tela de seleção (janela aberta?)");
  }

  // percorre o Menu: cada passo é o id do item ou um texto (regex). Submenus só abrem com o mouse
  // PARADO em cima (um clique fecha); o último item recebe o clique
  async function menu(caminho) {
    // o menu fecha se o foco ou o mouse de verdade sair da página (ex.: console aberto): repete a trilha toda
    for (let tentativa = 1; ; tentativa++) {
      try { await menuUmaVez(caminho); return; }
      catch (e) {
        if (window.FSC_PARAR || tentativa >= 4) throw e;
        dizer(`  menu fechou sozinho, tentando de novo (${tentativa})`);
        try { if (visivel(porId("wnd[0]/mbar/menu[0]"))) clicar(porId("cua2sapmenu_btn")); } catch (_) { }   // fecha o que sobrou
        await quieto(600);
      }
    }
  }
  async function menuUmaVez(caminho) {
    if (!visivel(porId("wnd[0]/mbar/menu[0]"))) { clicar(porId("cua2sapmenu_btn"), "Menu"); await quieto(400); }
    let pai = "wnd[0]/mbar", anterior = null;
    for (let i = 0; i < caminho.length; i++) {
      const passo = caminho[i];
      const achar = () => typeof passo === "string" ? (visivel(porId(passo)) ? porId(passo) : null)
        : [...doc().querySelectorAll(`[id^="${pai}/menu["]`)].find(e => visivel(e) && /^\/menu\[\d+\]$/.test(e.id.slice(pai.length)) && passo.test(e.textContent));
      const t0 = Date.now();
      while (!achar()) {                       // reforça o "mouse em cima" do item pai enquanto espera
        if (Date.now() - t0 > 4000) throw new Error(`não apareceu no menu: ${passo}`);
        if (anterior && visivel(anterior)) passarMouse(anterior);
        await dorme(300);
      }
      const item = achar(); pai = item.id;
      if (i < caminho.length - 1) { passarMouse(item); anterior = item; } else clicar(item, String(passo));
      await quieto(400);
    }
  }
  // MB51: o layout vem só com subtotais; "Níveis de totalização > Determinar lista expandida" > nível 0
  async function menuAteAbrir(caminho, abriu, oque) {   // lista grande: o SAP às vezes engole o clique no menu enquanto ainda desenha a tela
    for (let vez = 1; ; vez++) {
      await quieto(1500, 600000);
      await menu(caminho);
      try { await esperar(abriu, oque, 90000); return; }
      catch (e) { if (window.FSC_PARAR || window.FSC_ALERTA || vez >= 5) throw e; if (dialogo()) { await esperar(abriu, oque, 600000); return; } dizer(`  ${oque} não abriu, clicando no menu de novo (${vez})`); }
    }
  }
  async function expandirTudo() {
    const celula = () => [...doc().querySelectorAll("[lsdata]")].find(e => visivel(e) && /^wnd\[1\]\/usr\/cntlGRID\/shellcont\/shell\/rowcol\/row\[\d+\]\/cell\[1\]$/.test(sidDe(e)) && /n[aã]o totais/i.test(e.textContent));
    await menuAteAbrir([/configura/i, /totaliza/i, /expandida/i], celula, "janela de nível de totalização"); await quieto(400);
    clicar(celula(), "Linhas não totais"); await quieto(400);
    await fecharDialogo(0, "M1:50::btn[0]", "Avançar (lista expandida)"); await quieto(1200, 600000);
  }
  async function gravar(nome, caminhoMenu, formato, posFormato) {
    await menuAteAbrir(caminhoMenu, () => [...doc().querySelectorAll("[lsdata]")].some(e => /radSPOPLI-SELFLAG/.test(sidDe(e)) && visivel(e)), "janela de formato"); await quieto();
    const radios = [...doc().querySelectorAll("[lsdata]")].filter(e => /radSPOPLI-SELFLAG\[\d+,0\]$/.test(sidDe(e)) && visivel(e));
    const alvo = radios.find(r => formato.test((r.textContent || "") + " " + (r.title || "") + " " + (r.getAttribute("aria-label") || "")))
      || radios.find(r => sidDe(r).endsWith(`SELFLAG[${posFormato},0]`)) || porId(`M1:46:2:1::${posFormato}:0`);
    clicar(alvo, "opção de formato"); await quieto(300);
    clicar(botaoDialogo(0, "M1:50::btn[0]"), "Avançar");
    await esperar(() => visivel(porId("popupDialogInputField")), "janela do nome do arquivo", 300000); await quieto(400);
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
  if (op.esperada && T !== op.esperada) throw new Error(`esperava a ${op.esperada}, mas a tela aberta é "${titulo.trim()}"`);
  if (T && !naSelecao()) { try { await voltarParaSelecao(); } catch (_) { } }
  if (!T || !naSelecao()) { const m = "Abra a tela de seleção da MB51, ZPP12 ou ZS69 antes de rodar. Título: " + titulo;
    if (op.esperada) throw new Error(m); console.error("[FSC] " + m); return; }
  const centros = CENTROS;
  const meses = MESES_PEDIDOS;
  const data = (d, m, a = ANO) => `${pad(d)}.${pad(m)}.${a}`;
  const fimDoMes = (a, m) => new Date(a, m, 0).getDate();
  const dias = (m) => TESTE.ativo ? [TESTE.dia_ini, Math.min(TESTE.dia_fim, fimDoMes(ANO, m))] : [1, fimDoMes(ANO, m)];
  const sufixoTeste = (m) => TESTE.ativo && T !== "ZPP12" ? ` TESTE ${pad(dias(m)[0])}-${pad(dias(m)[1])}` : "";
  const nomeMes = (m, a = ANO) => `${MESES[m - 1]}${pad(a % 100)}`;
  const tarefas = [];

  if (T === "MB51") {
    for (const m of meses) for (const c of centros) for (const [rot, mats] of [["Pap", ["B-*"]], ["Terc", ["I-*", "T-*"]]]) {
      const [d1, d2] = dias(m);
      tarefas.push({
        rotulo: `${c} ${rot} ${pad(m)}/${ANO}`, arquivo: `${pad(m)} - Mov ${rot} ${c} ${nomeMes(m)}${sufixoTeste(m)}.txt`,
        async preencher() {
          await digitar(campo("ctxtMATNR-LOW"), "", "Material"); await multipla("btn%_MATNR_%_APP_%-VALU_PUSH", mats);
          await digitar(campo("ctxtWERKS-LOW"), c, "Centro"); await digitar(campo("ctxtWERKS-HIGH"), "", "Centro até");
          await digitar(campo("ctxtLGORT-LOW"), DEPOSITO_MB51[c] || DEPOSITO_MB51["*"], "Depósito"); await digitar(campo("ctxtLGORT-HIGH"), "", "Depósito até");
          await digitar(campo("ctxtBUDAT-LOW"), data(d1, m), "Data de"); await digitar(campo("ctxtBUDAT-HIGH"), data(d2, m), "Data até");
          await digitar(campo("ctxtALV_DEF"), LAYOUT_MB51, "Layout");
        },
        temResultado: () => temGrade(0),
        vazio: () => !temGrade(1),
        depois: expandirTudo,
        menu: ["wnd[0]/mbar/menu[0]", "wnd[0]/mbar/menu[0]/menu[1]", "wnd[0]/mbar/menu[0]/menu[1]/menu[1]"],
        formato: /tabulador/i, posFormato: 1,
      });
    }
  } else if (T === "ZPP12") {
    // estoque no fim de cada mês, mais o fim do mês anterior ao primeiro (31/12 do ano anterior = inicial de janeiro)
    const periodos = (TESTE.ativo ? [] : [meses[0] === 1 ? [ANO - 1, 12] : [ANO, meses[0] - 1]]).concat(meses.map(m => [ANO, m]));
    for (const [a, m] of periodos) for (const c of centros) for (const [rot, mats] of [["Klabin", ["B-*"]], ["Terc", ["I-*", "T-*"]]]) {
      const dia = fimDoMes(a, m);
      tarefas.push({
        rotulo: `${c} ${rot} ${data(dia, m, a)}`, arquivo: `${pad(m)} - Est Pap ${rot} ${c} ${pad(dia)}${nomeMes(m, a)}.txt`,
        async preencher() {
          await digitar(campo("ctxtS_WERKS-LOW"), c, "Centro"); await digitar(campo("ctxtS_WERKS-HIGH"), "", "Centro até");
          await digitar(campo("ctxtS_MTART-LOW"), TIPOS_ZPP12[0], "Tipo de material");     // obrigatório antes das múltiplas
          await digitar(campo("ctxtP_DTEST"), data(dia, m, a), "Data p/ posição");
          clicar(campo("radP_DET"), "Analítico"); await quieto(300);
          await digitar(campo("ctxtS_MATNR-LOW"), "", "Material"); await multipla("btn%_S_MATNR_%_APP_%-VALU_PUSH", mats);
          await multipla("btn%_S_MTART_%_APP_%-VALU_PUSH", TIPOS_ZPP12);
          await digitar(campo("ctxtS_LGORT-LOW"), "", "Depósito"); await multipla("btn%_S_LGORT_%_APP_%-VALU_PUSH", ["DPTR"], true);
        },
        temResultado: temLista, vazio: () => false,
        menu: ["wnd[0]/mbar/menu[0]", "wnd[0]/mbar/menu[0]/menu[1]", "wnd[0]/mbar/menu[0]/menu[1]/menu[2]"],
        formato: /n[aã]o convert/i, posFormato: 0,
      });
    }
  } else {
    for (const m of meses) for (const c of centros) {
      const [d1, d2] = dias(m);
      tarefas.push({
        rotulo: `${c} ${pad(m)}/${ANO}`, arquivo: `${pad(m)} - Faturamento SAP ${c} ${nomeMes(m)}${sufixoTeste(m)}.txt`,
        async preencher() {
          await digitar(campo("ctxtS_VKORG-LOW"), ORGS_ZS69[0], "Organização vendas");     // obrigatórios primeiro
          await digitar(campo("ctxtS_WERKS-LOW"), c, "Centro"); await digitar(campo("ctxtS_WERKS-HIGH"), "", "Centro até");
          await digitar(campo("ctxtS_DOCDAT-LOW"), data(d1, m), "Data emissão de"); await digitar(campo("ctxtS_DOCDAT-HIGH"), data(d2, m), "Data emissão até");
          await digitar(campo("txtS_GPROD-LOW"), GRUPOS_ZS69[0], "Grupo de Produto");
          clicar(campo("radP_DET"), "Detalhado"); await quieto(300);
          await multipla("btn%_S_VKORG_%_APP_%-VALU_PUSH", ORGS_ZS69);
          await multipla("btn%_S_GPROD_%_APP_%-VALU_PUSH", GRUPOS_ZS69);
        },
        temResultado: temLista, vazio: () => false,
        menu: ["wnd[0]/mbar/menu[0]", "wnd[0]/mbar/menu[0]/menu[1]", "wnd[0]/mbar/menu[0]/menu[1]/menu[2]"],
        formato: /n[aã]o convert/i, posFormato: 0,
      });
    }
  }

  // ---------------------------------------------- controle ------------------------------------
  // guardado no próprio navegador (localStorage do Fiori): sobrevive a fechar a aba e a rodar de novo
  const anotar = (t, status, obs) => { const c = lerControle();
    c[t.arquivo] = { transacao: T, item: t.rotulo, status, obs: (obs || "").slice(0, 300), quando: new Date().toLocaleString("pt-BR") };
    localStorage.setItem(CHAVE, JSON.stringify(c)); };
  const controle = lerControle();
  const feitos = (t) => !REFAZER && controle[t.arquivo] && ["SALVO", "SEM DADOS"].includes(controle[t.arquivo].status);
  const pendentes = tarefas.filter(t => !feitos(t));

  if (MARCAR) {
    for (const t of pendentes) anotar(t, "SALVO", "marcado à mão (baixado antes do controle)");
    dizer(`${T}: ${pendentes.length} item(ns) marcados como SALVO no controle, sem rodar nada.`); return;
  }
  const faixa = meses.length > 1 ? `${pad(meses[0])}-${pad(meses[meses.length - 1])}/${ANO}` : `${pad(meses[0])}/${ANO}`;
  dizer(`Início: ${T} ${faixa}, ${tarefas.length} arquivo(s), ${tarefas.length - pendentes.length} já feitos pelo controle, ` +
        `${pendentes.length} a fazer${TESTE.ativo ? " (TESTE)" : ""}`);
  for (const [n, t] of pendentes.entries()) {
    const item = { transacao: T, item: t.rotulo, arquivo: t.arquivo, status: "", obs: "" };
    resultado.push(item);
    const t0 = Date.now();
    for (let tentativaItem = 1; tentativaItem <= 2; tentativaItem++) {
    item.status = ""; item.obs = "";
    try {
      if (window.FSC_PARAR) throw new Error("PARADO pelo usuário");
      await voltarParaSelecao();
      await t.preencher();
      dizer(`[${n + 1}/${pendentes.length}] ${t.rotulo}: executando...`);
      const [r, msg] = await executarEEsperar(t.temResultado);
      if (r === "SEM DADOS") { item.status = "SEM DADOS"; item.obs = msg; }
      else if (t.vazio() && (await dorme(6000), await quieto(1000), t.vazio())) { item.status = "SEM DADOS"; item.obs = "lista só com cabeçalho"; }
      else { if (t.depois) await t.depois(); await gravar(t.arquivo, t.menu, t.formato, t.posFormato); item.status = "SALVO"; }
    } catch (e) {
      item.status = /PARADO/.test(e.message) ? "PARADO" : "ERRO"; item.obs = e.message + (/PARADO/.test(e.message) ? "" : diagnostico());
      try { if (visivel(porId("UpDownDialogCancel"))) { clicar(porId("UpDownDialogCancel")); await quieto(); } await fecharQualquerDialogo(); } catch (_) { }
    }
    if (item.status !== "ERRO" || window.FSC_ALERTA || tentativaItem === 2) break;
    dizer(`${t.rotulo}: erro (${item.obs.slice(0, 120)}), tentando o item de novo`);
    }
    if (item.status !== "PARADO") anotar(t, item.status, item.obs);
    if (window.FSC_ALERTA) {
      dizer(`${t.rotulo}: ${item.status} – ${item.obs}`);
      dizer("O SAP encerrou a sessão (" + window.FSC_ALERTA + "). Parei. Recarregue o Fiori (F5), entre de novo, abra a transação, " +
            "cole o robô e rode o mesmo comando: o controle pula o que já saiu.");
      break;
    }
    dizer(`${t.rotulo}: ${item.status}${item.obs ? " – " + item.obs : ""} (${Math.round((Date.now() - t0) / 1000)} s)`);
    if (item.status === "PARADO") break;
    // 3 erros seguidos costumam ser sessão do SAP expirada ou tela travada: para em vez de marcar tudo como ERRO
    if (resultado.slice(-3).length === 3 && resultado.slice(-3).every(r => r.status === "ERRO")) {
      dizer("3 erros seguidos: parei. Confira se a sessão do SAP não caiu, abra a transação de novo e rode de novo (o controle pula o que já saiu).");
      break;
    }
  }
  try { await voltarParaSelecao(); } catch (_) { }
  const cont = resultado.reduce((a, r) => (a[r.status] = (a[r.status] || 0) + 1, a), {});
  const fimTxt = Object.entries(cont).map(([k, v]) => `${v} ${k}`).join(", ") || "nada a fazer";
  dizer("Fim desta rodada: " + fimTxt);
  console.table(resultado);
  const txt = log.join("\r\n") + "\r\n\r\ntransacao;item;status;arquivo;obs\r\n" +
    resultado.map(r => [r.transacao, r.item, r.status, r.arquivo, r.obs].join(";")).join("\r\n");
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([txt], { type: "text/plain" }));
  a.download = `log_extracao_console ${T} ${ANO}-${pad(meses[meses.length - 1])} ${Date.now()}.txt`; a.click();
  return fimTxt;
  };

  console.log("[FSC] Robô carregado. Nada foi executado. Exemplos:\n" +
    '  FSC_RODAR({ meses: "1-11", transacoes: "todas" })  as 3 transações, jan a nov, 15 centros\n' +
    '  FSC_RODAR({ meses: "1-11" })                 só a transação aberta\n' +
    "  FSC_RODAR({ meses: [12] })                   só dezembro\n" +
    '  FSC_RODAR({ meses: [11], centros: ["BE01"] }) um centro\n' +
    "  FSC_RODAR({ meses: [11], teste: true })      teste rápido (BE01, dias 1 a 3)\n" +
    "  FSC_RODAR({ meses: [11], marcar: true })     marca como já baixado, sem rodar\n" +
    "  FSC_CONTROLE()   FSC_ESQUECER(\"Mov Pap BE01 Mar26\")   FSC_PARAR = true");
})();
