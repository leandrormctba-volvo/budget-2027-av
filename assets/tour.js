/* Tour narrado: "Como foi montada a apresentação do Budget 2027".
   Abre pelo botão "Como foi montada" no rodapé ou pelo link com ?tour=1.
   A narração usa a voz do próprio navegador (português do Brasil); a legenda aparece sempre. */
(function () {
  "use strict";
  const A = () => window.B27;

  function numeros() {
    const b = A(), it = b.todosItens;
    const T = (e, tipo) => b.tot(it.filter(i => i.tipo === tipo && (!e || i.ent === e)));
    const rec = T(null, "rec").v27, desp = T(null, "desp").v27;
    const cRec = T("club", "rec"), cDesp = T("club", "desp");
    return {
      rec: b.curto(rec), desp: b.curto(desp), res: b.curto(Math.abs(rec - desp)), deficit: rec - desp < 0,
      resClub: b.curto(cRec.v27 - cDesp.v27), resSoc: b.curto(Math.abs(T("soc", "rec").v27 - T("soc", "desp").v27)),
      varRec: b.pct(cRec.var / cRec.p26), varDesp: b.pct(cDesp.var / cDesp.p26)
    };
  }
  const falar = s => s.replace(/R\$ ?/g, "").replace(/ mi\b/g, " milhões").replace(/ mil\b/g, " mil reais").replace(/(\d) milhões/g, "$1 milhões de reais").replace(/−/g, "menos ").replace(/%/g, " por cento");

  function passos() {
    const n = numeros();
    return [
      { slide: 0, txt: "Olá! Neste vídeo eu mostro como foi montada a apresentação orçamentária do Budget 2027 da Associação Volvo, com o Club e a Sociedade." },
      { slide: 0, txt: "A apresentação usa duas fontes de dados. A primeira é a planilha do Budget 2027, com as receitas e despesas do Club e da Sociedade. A segunda é o Painel Gerencial de 2026, com o previsto e o realizado de cada conta." },
      { slide: 0, txt: "Cada linha de 2027 foi ligada à conta equivalente de 2026. Assim dá para comparar item a item. Os totais foram conferidos com a planilha e batem exatamente." },
      { slide: 1, foco: "#resKpis", txt: `O primeiro slide é o resumo. Em 2027 estão previstos ${n.rec} de receitas e ${n.desp} de despesas, o que dá um ${n.deficit ? "déficit" : "superávit"} consolidado de ${n.res}.` },
      { slide: 1, foco: "#resIns", txt: `A leitura do resultado explica a composição: o Club tem superávit de ${n.resClub} e a Sociedade tem déficit de ${n.resSoc}. ${n.deficit ? "O superávit do Club não é suficiente para cobrir esse déficit." : "O superávit do Club cobre o déficit da Sociedade."}` },
      { slide: 1, foco: ".topo .periodo", txt: "No topo fica o seletor de visão. Dá para ver o consolidado, só o Club ou só a Sociedade, e todos os slides se atualizam na hora." },
      { slide: 2, foco: "#recKpis", txt: `No slide de receitas, o Budget 2027 é comparado com o Budget 2026. As receitas do Club sobem ${n.varRec}.` },
      { slide: 2, foco: "#recIns", txt: "Logo abaixo ficam as premissas de cálculo, como as contribuições de 4.400 associados a 63 reais e 50 centavos por mês, além dos maiores aumentos e das linhas novas." },
      { slide: 3, foco: ".grafs-painel", txt: "Em seguida, cada grupo de receita é detalhado. Ao passar o mouse sobre as barras, a legenda ao lado mostra os valores. A legenda também tem uma busca." },
      { slide: 3, foco: "#tabRecGrupo", txt: "O descritivo dos valores mostra cada conta com o Budget 2026, o realizado de 2026 até outubro, o Budget 2027 e a variação." },
      { slide: 4, foco: "#despKpis", txt: `As despesas seguem o mesmo modelo. No Club, o orçamento de despesas sobe ${n.varDesp} em relação a 2026.` },
      { slide: 5, foco: ".grafs-painel", txt: "Aqui as despesas são detalhadas por grupo: pessoal, ocupação, operacionais, eventos sociais, eventos esportivos, e também os grupos da Sociedade." },
      { slide: 5, detalhe: "Manutenções e pequenas obras", txt: "Clicando em qualquer item, abre uma janela de detalhe. Ela mostra o Budget 2026, o realizado de 2026, uma projeção de 12 meses e o Budget 2027, com a média mensal e a participação no total." },
      { slide: 6, foco: ".ativ-barra", fechar: true, txt: "O slide de atividades mostra todos os grupos em cartões, com uma busca para encontrar rapidamente qualquer atividade, como colônia de férias, Gympass ou festas." },
      { slide: 7, txt: "Nos destaques aparecem as maiores variações de despesa em relação a 2026. À esquerda ficam os maiores aumentos e, à direita, as maiores reduções." },
      { slide: 8, foco: "#atKpis", txt: "O slide de pontos de atenção compara o que foi realizado em 2026 com o valor orçado para 2027. Ele aponta os itens que podem estourar o orçamento e as receitas que podem ficar abaixo do previsto." },
      { slide: 8, foco: "#atTab", txt: "Por exemplo, aparecem despesas que tiveram gasto em 2026 e não têm valor em 2027, e itens que já gastaram, em 2026, mais do que está previsto para todo o ano de 2027." },
      { slide: 9, foco: "#btnPdf", txt: "Por fim, o botão PDF gera a apresentação no formato A4 paisagem, pronta para imprimir ou enviar por e-mail." },
      { slide: 9, txt: "A apresentação fica publicada na internet. Quando a planilha mudar, um script atualiza os dados e todos os números se ajustam automaticamente. Obrigado!" }
    ];
  }

  /* ---------- interface ---------- */
  const caixa = document.createElement("div");
  caixa.className = "tour";
  caixa.innerHTML = `
    <div class="tour-inicio">
      <div class="tour-inicio-caixa">
        <span class="tag">Vídeo explicativo</span>
        <h2>Como foi montada a apresentação do Budget 2027</h2>
        <p>Um tour narrado, de cerca de 3 minutos, que passa por todos os slides. Ligue o som do computador.</p>
        <div class="tour-inicio-bts">
          <button class="tour-play-grande" data-a="comecar">▶ Assistir</button>
          <button class="tour-sair" data-a="sair">Agora não</button>
        </div>
        <label class="tour-som"><input type="checkbox" checked data-a="som"> Com narração</label>
      </div>
    </div>
    <div class="tour-barra" role="region" aria-label="Tour narrado">
      <div class="tour-progresso"><span></span></div>
      <p class="tour-texto" aria-live="polite"></p>
      <div class="tour-ctrl">
        <button data-a="ant" title="Voltar">⏮</button>
        <button data-a="pausa" title="Pausar / continuar">⏸</button>
        <button data-a="prox" title="Avançar">⏭</button>
        <span class="tour-passo"></span>
        <button data-a="sair" class="tour-fechar" title="Fechar o tour">✕ Fechar</button>
      </div>
    </div>`;
  document.body.appendChild(caixa);
  const $ = s => caixa.querySelector(s);

  let lista = [], i = 0, tocando = false, timer = null, comSom = true, geracao = 0;
  const voz = () => {
    const vs = speechSynthesis.getVoices().filter(v => /^pt(-|_)?BR/i.test(v.lang) || /portugu/i.test(v.name));
    return vs.find(v => /francisca|thalita|antonio|maria|google/i.test(v.name)) || vs[0] || null;
  };
  if ("speechSynthesis" in window) speechSynthesis.getVoices();

  function limparFoco() { document.querySelectorAll(".tour-foco").forEach(e => e.classList.remove("tour-foco")); }
  function mostrar(k) {
    i = Math.max(0, Math.min(lista.length - 1, k));
    const p = lista[i], b = A();
    if (p.fechar || !p.detalhe) b.fecharDetalhe();
    if (b.slideAtual() !== p.slide) b.ir(p.slide);
    limparFoco();
    if (p.detalhe) {
      const item = b.todosItens.find(x => x.nome === p.detalhe);
      if (item) b.abrirDetalhe(item);
    }
    if (p.foco) {
      const el = document.querySelector(p.foco);
      if (el) { el.classList.add("tour-foco"); setTimeout(() => el.scrollIntoView({ behavior: "smooth", block: "center" }), 450); }
    }
    $(".tour-texto").textContent = p.txt;
    $(".tour-passo").textContent = `${i + 1} / ${lista.length}`;
    $(".tour-progresso span").style.width = ((i + 1) / lista.length) * 100 + "%";
    if (tocando) narrar();
  }
  function narrar() {
    clearTimeout(timer);
    const g = ++geracao;
    const seguir = () => { if (g === geracao && tocando) { if (i < lista.length - 1) mostrar(i + 1); else terminar(); } };
    const txt = lista[i].txt;
    const v = comSom && "speechSynthesis" in window ? voz() : null;
    if ("speechSynthesis" in window) speechSynthesis.cancel();
    if (!v) { timer = setTimeout(seguir, Math.max(4500, txt.length * 62)); return; }
    // fala frase a frase (evita que vozes on-line cortem textos longos)
    const frases = falar(txt).match(/[^.!?]+[.!?]*/g) || [txt];
    frases.forEach((f, k) => {
      const u = new SpeechSynthesisUtterance(f.trim());
      u.voice = v; u.lang = v.lang; u.rate = 1.02;
      if (k === frases.length - 1) u.onend = () => { timer = setTimeout(seguir, 700); };
      speechSynthesis.speak(u);
    });
  }
  function pausar() {
    tocando = !tocando;
    $("[data-a=pausa]").textContent = tocando ? "⏸" : "▶";
    if (tocando) narrar();
    else { clearTimeout(timer); geracao++; if ("speechSynthesis" in window) speechSynthesis.cancel(); }
  }
  function terminar() {
    tocando = false; $("[data-a=pausa]").textContent = "▶";
  }
  function abrir() {
    A().setEnt("todos");
    lista = passos();
    document.body.classList.add("em-tour");
    caixa.classList.add("aberto", "no-inicio");
    A().ir(0);
  }
  function comecar() {
    caixa.classList.remove("no-inicio");
    tocando = true; $("[data-a=pausa]").textContent = "⏸";
    mostrar(0);
  }
  function sair() {
    tocando = false; clearTimeout(timer); geracao++;
    if ("speechSynthesis" in window) speechSynthesis.cancel();
    limparFoco(); A().fecharDetalhe();
    caixa.classList.remove("aberto", "no-inicio");
    document.body.classList.remove("em-tour");
  }
  caixa.addEventListener("click", e => {
    const a = e.target.closest("[data-a]");
    if (!a) return;
    const acao = a.dataset.a;
    if (acao === "comecar") comecar();
    if (acao === "sair") sair();
    if (acao === "pausa") pausar();
    if (acao === "prox") mostrar(i + 1);
    if (acao === "ant") mostrar(i - 1);
  });
  $("[data-a=som]").addEventListener("change", e => { comSom = e.target.checked; });
  document.addEventListener("keydown", e => {
    if (!document.body.classList.contains("em-tour")) return;
    if (e.key === "Escape") { e.stopImmediatePropagation(); sair(); }
  }, true);

  document.getElementById("btnTour").addEventListener("click", abrir);
  const esperar = () => (window.B27 ? (/[?&]tour=1/.test(location.search) ? abrir() : null) : setTimeout(esperar, 200));
  esperar();
})();
