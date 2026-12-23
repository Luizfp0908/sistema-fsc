// RAIO-X DA TELA DO SAP NO NAVEGADOR (só leitura)
// Para que serve: mostrar ao Claude onde ficam os campos, botões e menus da tela, para montar o robô de console.
// O que ele NÃO pega: valores digitados, senhas, cookies, o identificador da sessão no endereço, nem o conteúdo
// das linhas da lista (só os títulos das colunas). Só nomes, ids e rótulos de campos, botões e menus.
// Como usar: abra a transação no navegador, F12 > Console, cole tudo e Enter. Ele baixa um arquivo .json.
// Se a transação abrir dentro do Fiori (moldura), ele entra nas molduras sozinho.
(() => {
  const SEL = 'iframe,input,textarea,select,button,a,label,[role],[title],[aria-label],[class*="lsLabel"],[class*="lsMnu"],[class*="lsTbsv"]';
  const txt = s => (s || "").replace(/\s+/g, " ").trim().slice(0, 80);
  const itens = [], molduras = [];
  const COM_TEXTO = /^(button|menuitem|menuitemcheckbox|menuitemradio|tab|checkbox|radio|columnheader)$/;
  const celulaDeDado = el => /^(TD|TR|TABLE|TBODY|TH)$/.test(el.tagName) || /#[1-9]\d*,\d+/.test(el.id) ||
    /^(gridcell|row|rowheader|cell|grid|treegrid|listitem|option)$/.test(el.getAttribute("role") || "") ||
    !!el.closest('[role="gridcell"],[role="row"]:not([aria-rowindex="1"])');
  const endereco = loc => (loc && loc.pathname || "").replace(/\/sap\([^)]*\)/, "/sap(…)");   // tira o id da sessão
  const visivel = el => { const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
  function varrer(doc, caminho) {
    molduras.push({ moldura: caminho, titulo: txt(doc.title), endereco: endereco(doc.location) });
    doc.querySelectorAll(SEL).forEach(el => {
      if (el.type === "password" || el.type === "hidden") return;
      if (el.closest('#shell-header,[id*="userActions"],[id*="UserActions"]')) return;   // barra do Fiori (nome do usuário)
      if (celulaDeDado(el)) return;                                   // conteúdo da lista: fora
      const lbl = el.id && doc.querySelector(`label[for="${CSS.escape(el.id)}"]`);
      const campo = /^(INPUT|TEXTAREA|SELECT)$/.test(el.tagName);
      itens.push({
        moldura: caminho, tag: el.tagName.toLowerCase(), id: el.id || "", name: el.name || "",
        tipo: el.type || "", role: el.getAttribute("role") || "", classe: txt(el.className && el.className.baseVal === undefined ? el.className : ""),
        titulo: txt(el.title), aria: txt(el.getAttribute("aria-label")), rotulo: txt(lbl && lbl.textContent),
        texto: campo ? "" : (COM_TEXTO.test(el.getAttribute("role") || "") || /^(BUTTON|LABEL)$/.test(el.tagName) ||
          /lsLabel/.test(String(el.className)) || /#0,\d+#cp/.test(el.id) ? txt(el.textContent) : ""),
        preenchido: campo ? !!el.value : undefined, visivel: visivel(el)
      });
    });
    doc.querySelectorAll("iframe,frame").forEach((f, i) => {
      try { if (f.contentDocument) varrer(f.contentDocument, `${caminho}/${f.id || f.name || "frame" + i}`); }
      catch (e) { molduras.push({ moldura: `${caminho}/${f.id || f.name || "frame" + i}`, erro: "outra origem, sem acesso" }); }
    });
  }
  varrer(document, "top");
  const nome = txt(document.title).replace(/[^\w\- ]+/g, "").slice(0, 40) || "tela";
  const blob = new Blob([JSON.stringify({ gerado: new Date().toISOString(), molduras, itens }, null, 1)], { type: "application/json" });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob);
  a.download = `raio-x ${nome} ${Date.now()}.json`; a.click();
  console.log(`Raio-x: ${itens.length} elementos em ${molduras.length} moldura(s). Arquivo baixado.`);
})();
