/* Budget 2027 — Associação Volvo
   Lê assets/data.js (gerado por dados/gerar_dados.py a partir da planilha "previa Budget 2027.xlsx"
   e do Budget 2026) e monta a apresentação. */
(function () {
  "use strict";

  const COR = { b26: "#b4c3d6", r26: "#7f97b8", proj: "#d4b26a", b27: "#12305a", bom: "#2a7d5f", ruim: "#c8553d", grade: "#e6eaf0", texto: "#5d6476" };
  const D = window.BUDGET27;
  const MF = D.mesesFechados2026; // realizado 2026 considerado: jan até este mês
  const MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"];
  const ROT_R26 = "Realizado 2026 (jan–" + MESES[MF - 1] + ")";
  const NOME_ENT = { club: "Club", soc: "Sociedade" };

  /* ---------- 1. Dados ---------- */
  const grupos = D.grupos.map((g, gi) => {
    g.id = "g" + gi;
    g.itens.forEach((it, ii) => {
      it.id = g.id + "-" + ii; it.grupo = g; it.ent = g.ent; it.tipo = g.tipo;
      // base de comparação: valor do Budget 2026 (itens novos do Club comparam com zero; Sociedade não tem base)
      it.base = it.p26 != null ? it.p26 : (it.novo ? 0 : null);
      it.proj = it.r26 != null ? (it.r26 / MF) * 12 : null; // projeção linear de 12 meses do realizado 2026
    });
    return g;
  });
  const porId = {};
  grupos.forEach(g => { porId[g.id] = g; g.itens.forEach(i => { porId[i.id] = i; }); });
  const todosItens = grupos.flatMap(g => g.itens);

  let ent = "todos"; // todos | club | soc
  const visivel = x => ent === "todos" || x.ent === ent;
  const gruposDe = tipo => grupos.filter(g => g.tipo === tipo && visivel(g) && g.itens.length);
  const itensDe = tipo => todosItens.filter(i => i.tipo === tipo && visivel(i));

  function tot(itens) {
    let v27 = 0, b = 0, r26 = 0, temBase = false, v27c = 0;
    itens.forEach(i => {
      v27 += i.v27;
      if (i.base != null) { b += i.base; v27c += i.v27; temBase = true; }
      if (i.r26 != null) r26 += i.r26;
    });
    return { v27, p26: temBase ? b : null, r26, var: temBase ? v27c - b : null, v27c, temBase };
  }
  const totItem = l => (l.itens ? tot(l.itens) : tot([l]));

  /* ---------- 2. Formatação ---------- */
  const fmt0 = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL", maximumFractionDigits: 0 });
  const fmt2 = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL", minimumFractionDigits: 2 });
  const exato = v => (v == null ? "—" : fmt0.format(Math.round(v)).replace("-", "−"));
  const exato2 = v => (v == null ? "—" : fmt2.format(v).replace("-", "−"));
  function curto(v) {
    if (v == null) return "—";
    const a = Math.abs(v), s = v < 0 ? "−" : "";
    if (a >= 1e6) return s + "R$ " + (a / 1e6).toLocaleString("pt-BR", { maximumFractionDigits: 2 }) + " mi";
    if (a >= 1e3) return s + "R$ " + (a / 1e3).toLocaleString("pt-BR", { maximumFractionDigits: 1 }) + " mil";
    return s + "R$ " + a.toLocaleString("pt-BR", { maximumFractionDigits: 0 });
  }
  const pct = v => (v == null || !isFinite(v) ? "—" : (v * 100).toLocaleString("pt-BR", { maximumFractionDigits: 1 }) + "%");
  const sinal = v => (v > 0.5 ? "+" : "");
  const classe = v => (v > 0.5 ? "pos" : v < -0.5 ? "neg" : "");
  // para despesas, aumento é desfavorável
  const classeVar = (tipo, d) => (d == null ? "" : tipo === "rec" ? classe(d) : classe(-d));
  const varPct = t => (t.p26 ? t.var / t.p26 : null);
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const semAcento = s => s.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
  const MINUSC = new Set(["de", "da", "do", "das", "dos", "e", "com", "s/", "a", "o"]);
  function titulo(s) {
    if (s !== s.toUpperCase() || s.length <= 4) return s;
    return s.toLowerCase().split(" ").map((w, i) => (i && MINUSC.has(w) ? w : w.charAt(0).toUpperCase() + w.slice(1))).join(" ");
  }
  const rotGrupo = g => g.nome + (ent === "todos" && g.ent === "soc" ? " · Sociedade" : "");
  function selos(i) {
    let s = "";
    if (i.ent === "soc" && ent !== "soc") s += ' <span class="selo soc">Sociedade</span>';
    if (i.novo) s += ' <span class="selo novo">novo</span>';
    if (i.sem27) s += ' <span class="selo sem27">sem valor em 2027</span>';
    return s;
  }
  const txtVar = (t, tipo) => (t.var == null ? "—" : `<span class="${classeVar(tipo, t.var)}">${sinal(t.var)}${exato(t.var)}</span>`);

  /* ---------- 3. Gráficos ---------- */
  Chart.defaults.font.family = "Montserrat, system-ui, sans-serif";
  Chart.defaults.font.size = 11.5;
  Chart.defaults.color = COR.texto;
  Chart.defaults.plugins.legend.labels.usePointStyle = true;
  Chart.defaults.plugins.legend.labels.boxWidth = 8;
  Chart.defaults.plugins.tooltip.backgroundColor = "#0a1f3d";
  Chart.defaults.plugins.tooltip.padding = 12;
  Chart.defaults.plugins.tooltip.titleFont = { weight: "700", size: 12.5 };
  Chart.defaults.plugins.tooltip.bodyFont = { size: 12.5 };
  Chart.defaults.plugins.tooltip.callbacks.label = ctx => {
    const v = ctx.chart.options.indexAxis === "y" ? ctx.parsed.x : ctx.parsed.y;
    return v == null ? null : " " + ctx.dataset.label + ": " + exato2(v);
  };
  const graficos = {};
  const eixoValor = { grid: { color: COR.grade }, border: { display: false }, ticks: { callback: v => curto(v).replace("R$ ", "") } };
  const eixoCat = { grid: { display: false }, border: { color: COR.grade } };
  function desenhar(id, config) {
    if (graficos[id]) graficos[id].destroy();
    graficos[id] = new Chart(document.getElementById(id), config);
  }
  const cortaRotulo = max => function (v) { const s = this.getLabelForValue(v); const m = window.innerWidth < 640 && !imprimindo ? 18 : max; return s.length > m ? s.slice(0, m - 1) + "…" : s; };

  // barras horizontais Budget 2026 × Budget 2027 para uma lista de grupos ou itens
  function grafComparativo(id, lista, rotulo, opc = {}) {
    const ts = lista.map(totItem);
    const corBarra = (cor, apagada) => ctx => (!opc.filtro || ctx.type !== "data" || opc.filtro().has(ctx.dataIndex) ? cor : apagada);
    desenhar(id, {
      type: "bar",
      data: {
        labels: lista.map(rotulo),
        datasets: [
          { label: "Budget 2026", data: ts.map(t => t.p26), backgroundColor: corBarra(COR.b26, "#e6ecf3"), borderRadius: 4, maxBarThickness: 18 },
          { label: "Budget 2027", data: ts.map(t => t.v27), backgroundColor: corBarra(COR.b27, "#c9d3e0"), borderRadius: 4, maxBarThickness: 18 }
        ]
      },
      options: {
        indexAxis: "y", responsive: true, maintainAspectRatio: false,
        interaction: { mode: "index", intersect: false, axis: "y" },
        plugins: {
          legend: { position: "top", align: "end" },
          tooltip: opc.semTooltip ? { enabled: false } : {
            callbacks: {
              footer: items => {
                const t = ts[items[0].dataIndex];
                return t.var == null ? "Sem base de comparação em 2026" : "Variação: " + sinal(t.var) + exato2(t.var) + (t.p26 ? "  (" + sinal(t.var) + pct(t.var / t.p26) + ")" : "");
              }
            }
          }
        },
        scales: { x: Object.assign({ beginAtZero: true }, eixoValor), y: Object.assign({}, eixoCat, { ticks: { autoSkip: false, callback: cortaRotulo(opc.max || 32) } }) },
        onClick: (e, els) => { if (els.length) abrirDetalhe(lista[els[0].index]); },
        onHover: opc.onHover || ((e, els) => { e.native.target.style.cursor = els.length ? "pointer" : "default"; })
      }
    });
  }

  /* ---------- 4. Resumo (Club, Sociedade, Consolidado) ---------- */
  function renderResumo() {
    const T = (e, tipo) => tot(todosItens.filter(i => i.tipo === tipo && (!e || i.ent === e)));
    const c = { rec: T("club", "rec"), desp: T("club", "desp") }, s = { rec: T("soc", "rec"), desp: T("soc", "desp") }, a = { rec: T(null, "rec"), desp: T(null, "desp") };
    const res = x => x.rec.v27 - x.desp.v27;
    const res26 = c.rec.p26 - c.desp.p26;
    const resR26 = c.rec.r26 - c.desp.r26;

    document.getElementById("resKpis").innerHTML = `
      <div class="kpi"><div class="kpi-nome">Receitas 2027</div><div class="kpi-val grande">${exato(a.rec.v27)}</div><div class="kpi-sub">Club ${curto(c.rec.v27)} · Sociedade ${curto(s.rec.v27)}</div></div>
      <div class="kpi"><div class="kpi-nome">Despesas 2027</div><div class="kpi-val grande">${exato(a.desp.v27)}</div><div class="kpi-sub">Club ${curto(c.desp.v27)} · Sociedade ${curto(s.desp.v27)}</div></div>
      <div class="kpi destaque"><div class="kpi-nome">Resultado consolidado 2027</div><div class="kpi-val grande ${classe(res(a))}">${sinal(res(a))}${exato(res(a))}</div>
        <div class="kpi-sub">${res(a) < 0 ? "déficit: as despesas superam as receitas previstas" : "superávit previsto"}</div></div>`;

    desenhar("gRes", {
      type: "bar",
      data: {
        labels: ["Club", "Sociedade", "Consolidado"],
        datasets: [
          { label: "Receitas", data: [c.rec.v27, s.rec.v27, a.rec.v27], backgroundColor: COR.b27, borderRadius: 4, maxBarThickness: 46 },
          { label: "Despesas", data: [c.desp.v27, s.desp.v27, a.desp.v27], backgroundColor: COR.b26, borderRadius: 4, maxBarThickness: 46 }
        ]
      },
      options: {
        responsive: true, maintainAspectRatio: false, interaction: { mode: "index", intersect: false },
        plugins: { legend: { position: "top", align: "end" }, tooltip: { callbacks: { footer: it => { const k = it[0].dataIndex; const r = [res(c), res(s), res(a)][k]; return "Resultado: " + sinal(r) + exato2(r); } } } },
        scales: { x: eixoCat, y: Object.assign({ beginAtZero: true }, eixoValor) }
      }
    });

    const cel = v => `<td>${exato(v)}</td>`;
    const celR = v => `<td class="${classe(v)}">${sinal(v)}${exato(v)}</td>`;
    document.getElementById("resTab").innerHTML = `<table>
      <thead><tr><th></th><th>Club 2026<br><small>budget</small></th><th>Club 2027</th><th>Sociedade 2027</th><th>Consolidado 2027</th></tr></thead>
      <tbody>
        <tr><td>Receitas</td>${cel(c.rec.p26)}${cel(c.rec.v27)}${cel(s.rec.v27)}${cel(a.rec.v27)}</tr>
        <tr><td>Despesas</td>${cel(c.desp.p26)}${cel(c.desp.v27)}${cel(s.desp.v27)}${cel(a.desp.v27)}</tr>
        <tr class="resultado"><td>Resultado</td>${celR(res26)}${celR(res(c))}${celR(res(s))}${celR(res(a))}</tr>
        <tr><td>Margem sobre a receita</td><td>${pct(res26 / c.rec.p26)}</td><td>${pct(res(c) / c.rec.v27)}</td><td>${pct(res(s) / s.rec.v27)}</td><td>${pct(res(a) / a.rec.v27)}</td></tr>
      </tbody></table>
      <p class="nota" style="margin-top:10px">A Sociedade não constava no Budget 2026; a comparação com 2026 é feita apenas para o Club.</p>`;

    const maioresSoc = todosItens.filter(i => i.ent === "soc" && i.tipo === "desp").sort((x, y) => y.v27 - x.v27).slice(0, 2);
    const li = [];
    li.push(`<b>Club:</b> superávit previsto de <span class="pos">${curto(res(c))}</span> (${pct(res(c) / c.rec.v27)} da receita), contra ${curto(res26)} no Budget 2026. No realizado de 2026 (jan–${MESES[MF - 1]}) o Club acumula ${sinal(resR26)}${curto(resR26)}.`);
    li.push(`<b>Sociedade:</b> receita de ${curto(s.rec.v27)} para despesas de ${curto(s.desp.v27)} → <span class="neg">déficit de ${curto(-res(s))}</span>.` +
      ` As maiores despesas são ${maioresSoc.map(i => `${esc(/^.[a-zà-ú]/.test(i.nome) ? i.nome.charAt(0).toLowerCase() + i.nome.slice(1) : i.nome)} (${curto(i.v27)})`).join(" e ")}.`);
    li.push(`<b>Consolidado:</b> o superávit do Club ${res(a) < 0 ? "não cobre" : "cobre"} o déficit da Sociedade, com resultado de <span class="${classe(res(a))}">${sinal(res(a))}${curto(res(a))}</span>. ${res(a) < 0 ? "A fonte de cobertura precisa estar definida (reserva, repasse adicional ou revisão de despesas)." : ""}`);
    document.getElementById("resIns").innerHTML = `<h3>Leitura do resultado</h3><ul>${li.map(x => `<li>${x}</li>`).join("")}</ul>`;
  }

  /* ---------- 5. Receitas / Despesas (visão por grupo) ---------- */
  function renderVisao(tipo, pre) {
    const gs = gruposDe(tipo);
    const t = tot(itensDe(tipo));
    const rec = tipo === "rec";
    const club = tot(todosItens.filter(i => i.tipo === tipo && i.ent === "club"));
    const varKpi = ent === "soc"
      ? `<div class="kpi destaque"><div class="kpi-nome">Variação vs 2026</div><div class="kpi-val grande">—</div><div class="kpi-sub">a Sociedade não constava no Budget 2026</div></div>`
      : `<div class="kpi destaque"><div class="kpi-nome">Variação vs 2026${ent === "todos" ? " · Club" : ""}</div><div class="kpi-val grande ${classeVar(tipo, club.var)}">${sinal(club.var)}${exato(club.var)}</div>
          <div class="kpi-sub">${sinal(club.var)}${pct(varPct(club))} ${rec ? (club.var >= 0 ? "a mais de arrecadação prevista" : "a menos de arrecadação prevista") : (club.var >= 0 ? "a mais de gasto previsto" : "de redução no gasto previsto")}</div></div>`;
    document.getElementById(pre + "Kpis").innerHTML = `
      <div class="kpi"><div class="kpi-nome">Budget 2027${ent !== "todos" ? " · " + NOME_ENT[ent] : ""}</div><div class="kpi-val grande">${exato(t.v27)}</div><div class="kpi-sub">média de ${curto(t.v27 / 12)} por mês</div></div>
      <div class="kpi"><div class="kpi-nome">Budget 2026${ent === "todos" ? " · Club" : ""}</div><div class="kpi-val grande">${exato(t.p26)}</div><div class="kpi-sub">${ROT_R26.toLowerCase()}: ${curto(t.r26)}</div></div>
      ${varKpi}`;

    grafComparativo(pre === "rec" ? "gRec" : "gDesp", gs, rotGrupo);

    const linhas = gs.map(g => {
      const tg = tot(g.itens);
      return `<tr class="clicavel" data-id="${g.id}"><td>${esc(g.nome)}${g.ent === "soc" && ent === "todos" ? ' <span class="selo soc">Sociedade</span>' : ""}</td>
        <td>${exato(tg.p26)}</td><td>${exato(tg.v27)}</td><td>${txtVar(tg, tipo)}</td><td>${tg.p26 ? sinal(tg.var) + pct(varPct(tg)) : "—"}</td><td>${pct(tg.v27 / t.v27)}</td></tr>`;
    }).join("");
    document.getElementById(pre + "Tab").innerHTML = `<table><thead><tr><th>Grupo</th><th>Budget 2026</th><th>Budget 2027</th><th>Variação</th><th>Var. %</th><th>Part.</th></tr></thead>
      <tbody>${linhas}<tr class="total"><td>Total</td><td>${exato(t.p26)}</td><td>${exato(t.v27)}</td><td>${t.var == null ? "—" : sinal(t.var) + exato(t.var)}</td><td>${t.p26 ? sinal(t.var) + pct(varPct(t)) : "—"}</td><td>100%</td></tr></tbody></table>` +
      (ent === "todos" ? `<p class="nota" style="margin-top:8px">A variação do total considera só o que existe nos dois anos (Club). Sociedade entra no Budget 2027 sem base em 2026.</p>` : "");
    document.querySelectorAll("#" + pre + "Tab tr[data-id]").forEach(tr => tr.addEventListener("click", () => abrirDetalhe(porId[tr.dataset.id])));

    document.getElementById(pre + "Ins").innerHTML = insights(tipo, t);
  }

  function insights(tipo, t) {
    const rec = tipo === "rec";
    const li = [];
    const its = itensDe(tipo);
    if (rec) {
      its.filter(i => i.premissa && !/^Em 2026/.test(i.premissa)).forEach(i => li.push(`<b>${esc(i.nome)}:</b> ${esc(i.premissa)} = ${exato(i.v27)}.`));
    }
    const comVar = its.filter(i => i.base != null).map(i => ({ i, d: i.v27 - i.base }));
    const sobe = comVar.filter(x => x.d > 0.5).sort((a, b) => b.d - a.d).slice(0, 4);
    const desce = comVar.filter(x => x.d < -0.5).sort((a, b) => a.d - b.d).slice(0, 3);
    const lista = arr => arr.map(x => `${esc(x.i.nome)} <span class="${classeVar(tipo, x.d)}">(${sinal(x.d)}${curto(x.d)})</span>`).join(", ");
    if (sobe.length) li.push(`<b>Maiores aumentos em relação a 2026:</b> ${lista(sobe)}.`);
    if (desce.length) li.push(`<b>Maiores reduções:</b> ${lista(desce)}.`);
    const novos = its.filter(i => i.novo);
    if (novos.length) li.push(`<b>Linhas novas em 2027:</b> ${novos.map(i => `${esc(i.nome)} (${curto(i.v27)})`).join(", ")}.`);
    const sem = its.filter(i => i.sem27 && i.r26 > 500).sort((a, b) => b.r26 - a.r26);
    if (sem.length) li.push(`<b>${rec ? "Entraram" : "Tiveram gasto"} em 2026 e não têm valor em 2027:</b> ${sem.slice(0, 5).map(i => `${esc(titulo(i.nome))} (${curto(i.r26)} realizado)`).join(", ")}${sem.length > 5 ? "…" : ""}.`);
    if (ent !== "club" && !rec) {
      const s = tot(todosItens.filter(i => i.tipo === tipo && i.ent === "soc"));
      li.push(`<b>Sociedade:</b> ${curto(s.v27)} em despesas, sem base de comparação no Budget 2026.`);
    }
    const club = tot(todosItens.filter(i => i.tipo === tipo && i.ent === "club"));
    const tituloIns = ent === "soc"
      ? (rec ? "Como se compõe a receita da Sociedade?" : "Como se compõe a despesa da Sociedade?")
      : `O que explica a variação de ${sinal(club.var)}${curto(club.var)} ${rec ? "nas receitas" : "nas despesas"} do Club?`;
    return `<h3>${tituloIns}</h3><ul>${li.map(x => `<li>${x}</li>`).join("")}</ul>`;
  }

  /* ---------- 6. Grupos detalhados (gráfico + legenda pesquisável + descritivo) ---------- */
  const buscaPainel = {};
  function renderGrupos(tipo, idGraf, idTab, idPainel) {
    const gs = gruposDe(tipo);
    let ativoIdx = 0;
    let filtro = new Set(gs.map((x, i) => i));
    grafComparativo(idGraf, gs, rotGrupo, {
      semTooltip: true, filtro: () => filtro,
      onHover: (e, els) => {
        e.native.target.style.cursor = els.length ? "pointer" : "default";
        if (els.length && els[0].index !== ativoIdx) marcar(els[0].index, true);
      }
    });
    const grafico = graficos[idGraf];

    const painel = document.getElementById(idPainel);
    const linhaItem = i => {
      const t = tot([i]);
      return `<button class="leg-item" data-id="${i.id}"><span class="leg-item-nome">${esc(titulo(i.nome))}${i.novo ? ' <span class="selo novo">novo</span>' : ""}${i.sem27 ? ' <span class="selo sem27">sem 2027</span>' : ""}</span>
        <span class="leg-item-val">2027 ${exato(i.v27)} <small>· 2026 ${exato(i.p26)}</small></span><span class="leg-item-saldo">${txtVar(t, tipo)}</span></button>`;
    };
    painel.innerHTML = `
      <div class="painel-cab">
        <h3>Legenda do gráfico</h3>
        <input type="search" class="painel-busca" placeholder="Pesquisar grupo ou item… ex.: ${tipo === "rec" ? "locação" : "manutenção"}" autocomplete="off">
      </div>
      <div class="painel-lista">
        ${gs.map((g, i) => {
          const t = tot(g.itens);
          return `<div class="leg" data-i="${i}" tabindex="0" role="button" aria-label="${esc(rotGrupo(g))}">
            <div class="leg-topo"><span class="cod"></span><span class="leg-nome">${esc(rotGrupo(g))}</span><span class="leg-saldo">${txtVar(t, tipo)}</span></div>
            <div class="leg-vals">
              <span><i class="sw sw-26"></i>Budget 2026 <b>${exato(t.p26)}</b></span>
              <span><i class="sw sw-27"></i>Budget 2027 <b>${exato(t.v27)}</b></span>
            </div>
            <div class="leg-exec">${t.p26 ? "Variação de " + sinal(t.var) + pct(varPct(t)) + " em relação a 2026" : "Sem base de comparação em 2026"}</div>
            <div class="leg-itens">${g.itens.map(linhaItem).join("")}</div>
          </div>`;
        }).join("")}
        <div class="vazio painel-vazio" hidden>Nada encontrado.</div>
      </div>`;
    const lista = painel.querySelector(".painel-lista");
    const rows = [...painel.querySelectorAll(".leg")];
    function marcar(i, rolar) {
      ativoIdx = i;
      rows.forEach((r, k) => r.classList.toggle("ativo", k === i));
      grafico.setActiveElements([{ datasetIndex: 0, index: i }, { datasetIndex: 1, index: i }]);
      grafico.update("none");
      if (rolar) {
        const r = rows[i];
        if (r.offsetTop < lista.scrollTop || r.offsetTop + r.offsetHeight > lista.scrollTop + lista.clientHeight)
          lista.scrollTo({ top: r.offsetTop - 6, behavior: "smooth" });
      }
    }
    rows.forEach((r, i) => {
      r.addEventListener("mouseenter", () => marcar(i, false));
      r.addEventListener("focus", () => marcar(i, false));
      r.addEventListener("click", e => { if (!e.target.closest(".leg-item")) abrirDetalhe(gs[i]); });
      r.addEventListener("keydown", e => { if (e.key === "Enter") abrirDetalhe(gs[i]); });
    });
    painel.querySelectorAll(".leg-item").forEach(b => b.addEventListener("click", () => abrirDetalhe(porId[b.dataset.id])));
    const busca = painel.querySelector(".painel-busca");
    function filtrar() {
      const q = semAcento(busca.value.trim());
      buscaPainel[idPainel] = busca.value;
      filtro = new Set();
      rows.forEach((r, i) => {
        const g = gs[i];
        const okGrupo = !q || semAcento(g.nome).includes(q);
        let okItem = false;
        r.querySelectorAll(".leg-item").forEach(b => {
          const ok = !!q && semAcento(porId[b.dataset.id].nome).includes(q);
          b.classList.toggle("achado", ok);
          okItem = okItem || ok;
        });
        r.hidden = !(okGrupo || okItem);
        r.classList.toggle("aberto-busca", !!q && okItem);
        if (okGrupo || okItem) filtro.add(i);
      });
      painel.querySelector(".painel-vazio").hidden = filtro.size > 0;
      grafico.update("none");
      if (filtro.size && !filtro.has(ativoIdx)) marcar([...filtro][0], true);
    }
    busca.addEventListener("input", filtrar);
    busca.addEventListener("keydown", e => { if (e.key === "Escape") { busca.value = ""; filtrar(); } });
    if (buscaPainel[idPainel]) { busca.value = buscaPainel[idPainel]; filtrar(); }
    marcar(filtro.has(0) ? 0 : [...filtro][0] || 0, false);

    // descritivo hierárquico
    let html = "";
    ["club", "soc"].forEach(e => {
      const ge = gs.filter(g => g.ent === e);
      if (!ge.length) return;
      if (ent === "todos") html += `<tr class="ent"><td colspan="6">${e === "club" ? "Associação Volvo Club" : "Associação Volvo Sociedade"}</td></tr>`;
      ge.forEach(g => {
        html += linhaHier(g, "grupo", tipo);
        g.itens.forEach(i => { html += linhaHier(i, "item", tipo); });
      });
      if (ent === "todos") {
        const te = tot(ge.flatMap(g => g.itens));
        html += `<tr class="total"><td>Total ${NOME_ENT[e]}</td><td>${exato(te.p26)}</td><td>${e === "club" ? exato(te.r26) : "—"}</td><td>${exato(te.v27)}</td><td>${te.var == null ? "—" : sinal(te.var) + exato(te.var)}</td><td>${te.p26 ? sinal(te.var) + pct(varPct(te)) : "—"}</td></tr>`;
      }
    });
    const tt = tot(gs.flatMap(g => g.itens));
    html += `<tr class="resultado"><td>Total ${rotEnt()}</td><td>${exato(tt.p26)}</td><td>${ent === "soc" ? "—" : exato(tt.r26)}</td><td>${exato(tt.v27)}</td><td>${tt.var == null ? "—" : sinal(tt.var) + exato(tt.var)}</td><td>${tt.p26 ? sinal(tt.var) + pct(varPct(tt)) : "—"}</td></tr>`;
    document.getElementById(idTab).innerHTML = `<table class="hier"><thead><tr><th>Conta</th><th>Budget 2026</th><th>${ROT_R26}</th><th>Budget 2027</th><th>Variação</th><th>Var. %</th></tr></thead><tbody>${html}</tbody></table>`;
    document.querySelectorAll("#" + idTab + " tr[data-id]").forEach(tr => tr.addEventListener("click", () => abrirDetalhe(porId[tr.dataset.id])));
  }
  const rotEnt = () => (ent === "todos" ? "consolidado" : NOME_ENT[ent]);
  function linhaHier(l, cls, tipo) {
    const t = totItem(l);
    const nome = cls === "grupo" ? esc(l.nome) : esc(titulo(l.nome)) + selos(l).replace(/ <span class="selo soc">Sociedade<\/span>/, "");
    return `<tr class="clicavel ${cls}" data-id="${l.id}"><td>${nome}${cls === "item" && l.premissa ? `<div class="sub">${esc(l.premissa)}</div>` : ""}</td>
      <td>${exato(t.p26)}</td><td>${l.ent === "soc" ? "—" : exato(t.r26)}</td><td>${exato(t.v27)}</td><td>${txtVar(t, tipo)}</td><td>${t.p26 ? sinal(t.var) + pct(varPct(t)) : t.var ? '<span class="selo novo">novo</span>' : "—"}</td></tr>`;
  }

  /* ---------- 7. Atividades ---------- */
  let aba = "desp";
  function cartaoAtiv(l, ehItem) {
    const t = totItem(l);
    const tipo = l.tipo;
    const total = tot(itensDe(tipo)).v27;
    const larg = total ? Math.min(100, (t.v27 / total) * 100 * (ehItem ? 4 : 1.6)) : 0;
    const pai = ehItem ? rotGrupo(l.grupo) : NOME_ENT[l.ent];
    return `<button class="ativ ${ehItem ? "item" : ""}" data-id="${l.id}">
      <div class="ativ-topo"><div><div class="ativ-cod">${esc(pai)}</div><div class="ativ-nome">${esc(ehItem ? titulo(l.nome) : l.nome)}${ehItem ? selos(l).replace(/ <span class="selo soc">Sociedade<\/span>/, "") : ""}</div></div><span class="ativ-seta">→</span></div>
      <div class="ativ-nums"><span>Budget 2026<b title="${exato2(t.p26)}">${curto(t.p26)}</b></span><span style="text-align:right">Budget 2027<b title="${exato2(t.v27)}">${curto(t.v27)}</b></span></div>
      <div class="ativ-barra-exec"><span style="width:${larg}%"></span></div>
      <div class="ativ-rodape"><span>${pct(total ? t.v27 / total : null)} ${tipo === "rec" ? "da receita" : "da despesa"}</span><span class="${classeVar(tipo, t.var)}">${t.var == null ? "sem base 2026" : sinal(t.var) + curto(t.var)}</span></div>
    </button>`;
  }
  function renderAtividades() {
    const q = semAcento(document.getElementById("busca").value.trim());
    const grade = document.getElementById("ativGrade");
    let html;
    if (q) {
      const achados = [...grupos.filter(g => visivel(g) && g.itens.length && semAcento(g.nome).includes(q)), ...todosItens.filter(i => visivel(i) && semAcento(i.nome).includes(q))];
      html = achados.length ? achados.map(l => cartaoAtiv(l, !l.itens)).join("") : `<div class="vazio">Nenhuma atividade encontrada para “${esc(q)}”.</div>`;
    } else {
      html = gruposDe(aba).sort((a, b) => tot(b.itens).v27 - tot(a.itens).v27).map(g => cartaoAtiv(g, false)).join("");
    }
    grade.innerHTML = html;
    grade.querySelectorAll(".ativ").forEach(b => b.addEventListener("click", () => abrirDetalhe(porId[b.dataset.id])));
  }

  /* ---------- 8. Destaques: maiores aumentos e reduções de despesa ---------- */
  function renderDestaques() {
    const its = itensDe("desp").filter(i => i.base != null).map(i => ({ i, d: i.v27 - i.base }));
    const sobe = its.filter(x => x.d > 0.5).sort((a, b) => b.d - a.d).slice(0, 7);
    const desce = its.filter(x => x.d < -0.5).sort((a, b) => a.d - b.d).slice(0, 7);
    const max = Math.max(...sobe.map(x => x.d), ...desce.map(x => -x.d), 1);
    const item = (x, cor) => `<button class="dest" data-id="${x.i.id}">
      <span class="dest-nome">${esc(titulo(x.i.nome))}${x.i.novo ? ' <span class="selo novo">novo</span>' : ""}${x.i.sem27 ? ' <span class="selo sem27">sem 2027</span>' : ""}</span><span class="dest-val ${classe(-x.d)}" title="${exato2(x.d)}">${sinal(x.d)}${curto(x.d)}</span>
      <span class="dest-sub">${esc(rotGrupo(x.i.grupo))} · 2026 ${exato(x.i.base)} → 2027 ${exato(x.i.v27)}${x.i.base ? " (" + sinal(x.d) + pct(x.d / x.i.base) + ")" : ""}</span><span></span>
      <span class="dest-barra"><span style="width:${(Math.abs(x.d) / max) * 100}%;background:${cor}"></span></span></button>`;
    const semBase = ent === "soc" ? `<div class="vazio">A Sociedade não constava no Budget 2026, por isso não há variação a mostrar. Escolha “Club” ou “Consolidado” no topo.</div>` : "";
    document.getElementById("destRuim").innerHTML = sobe.map(x => item(x, COR.ruim)).join("") || semBase || `<div class="vazio">Nenhum aumento.</div>`;
    document.getElementById("destBom").innerHTML = desce.map(x => item(x, COR.bom)).join("") || semBase || `<div class="vazio">Nenhuma redução.</div>`;
    document.querySelectorAll(".dest").forEach(b => b.addEventListener("click", () => abrirDetalhe(porId[b.dataset.id])));
  }

  /* ---------- 9. Pontos de atenção: realizado 2026 × Budget 2027 ---------- */
  function riscos() {
    const out = [];
    todosItens.filter(i => visivel(i) && i.r26 != null && i.ent === "club").forEach(i => {
      if (i.tipo === "desp") {
        const gap = i.proj - i.v27;
        if (gap > 2000 && i.proj > i.v27 * 1.05) out.push({ i, gap, status: i.r26 > i.v27 ? "ja" : "ritmo" });
      } else {
        const gap = i.v27 - i.proj;
        if (i.v27 > 0 && gap > 2000 && i.proj < i.v27 * 0.95) out.push({ i, gap, status: "rec" });
      }
    });
    return out.sort((a, b) => b.gap - a.gap);
  }
  function renderAtencao() {
    document.getElementById("atNota").textContent = `Compara o ${ROT_R26.toLowerCase()} com o Budget 2027. Projeção 2026 = realizado ÷ ${MF} × 12 (ritmo linear — itens sazonais, como 13º, PPR, colônia de férias e repasses, podem distorcer).`;
    const lista = riscos();
    const total = lista.reduce((a, x) => a + x.gap, 0);
    const rec27 = tot(itensDe("rec")).v27;
    const ja = lista.filter(x => x.status === "ja");
    if (ent === "soc") {
      document.getElementById("atKpis").innerHTML = "";
      document.getElementById("atTab").innerHTML = `<div class="vazio">A Sociedade não tem realizado de 2026 no Painel Gerencial, então não há como medir o risco. Escolha “Club” ou “Consolidado” no topo.</div>`;
      return;
    }
    document.getElementById("atKpis").innerHTML = `
      <div class="kpi"><div class="kpi-nome">Itens em atenção</div><div class="kpi-val grande">${lista.length}</div><div class="kpi-sub">${ja.length} despesas já superaram em 2026 o valor orçado para 2027 inteiro</div></div>
      <div class="kpi"><div class="kpi-nome">Valor em risco</div><div class="kpi-val grande neg">${exato(total)}</div><div class="kpi-sub">soma da diferença entre a projeção 2026 e o Budget 2027</div></div>
      <div class="kpi destaque"><div class="kpi-nome">Peso sobre a receita 2027</div><div class="kpi-val grande">${pct(total / rec27)}</div><div class="kpi-sub">da receita prevista (${curto(rec27)})</div></div>`;
    const max = Math.max(...lista.map(x => x.gap), 1);
    const st = { ja: '<span class="selo alerta">já superado em 2026</span>', ritmo: '<span class="selo atencao">no ritmo de 2026, supera</span>', rec: '<span class="selo atencao">receita abaixo do previsto</span>' };
    document.getElementById("atTab").innerHTML = `<table><thead><tr><th>Item</th><th>Budget 2027</th><th>${ROT_R26}</th><th>Projeção 2026</th><th>Diferença</th><th>Situação</th></tr></thead><tbody>
      ${lista.map(x => `<tr class="clicavel" data-id="${x.i.id}"><td>${esc(titulo(x.i.nome))}<div class="sub">${x.i.tipo === "rec" ? "Receita" : "Despesa"} · ${esc(x.i.grupo.nome)}</div></td>
        <td>${exato(x.i.v27)}</td><td>${exato(x.i.r26)}</td><td>${exato(x.i.proj)}</td>
        <td class="neg"><span class="mini-barra"><span class="acima" style="width:${(x.gap / max) * 100}%"></span></span>${exato(x.gap)}</td>
        <td>${st[x.status]}</td></tr>`).join("") || `<tr><td colspan="6"><div class="vazio">Nenhum item em atenção.</div></td></tr>`}
      ${lista.length ? `<tr class="total"><td>Total</td><td></td><td></td><td></td><td class="neg">${exato(total)}</td><td></td></tr>` : ""}
    </tbody></table>`;
    document.querySelectorAll("#atTab tr[data-id]").forEach(tr => tr.addEventListener("click", () => abrirDetalhe(porId[tr.dataset.id])));
  }

  /* ---------- 10. Detalhe (modal) ---------- */
  const modal = document.getElementById("modal");
  let atual = null;
  function abrirDetalhe(l) {
    if (!l) return;
    atual = l;
    const ehGrupo = !!l.itens;
    const g = ehGrupo ? l : l.grupo;
    const tipo = l.tipo;
    document.getElementById("mGrupo").textContent = (tipo === "rec" ? "Receitas" : "Despesas") + " · " + NOME_ENT[l.ent] + (ehGrupo ? "" : " · " + g.nome);
    document.getElementById("mTitulo").textContent = ehGrupo ? l.nome : titulo(l.nome);
    document.getElementById("mChips").innerHTML = g.itens.length > 1
      ? `<button data-id="${g.id}" class="${ehGrupo ? "ativo" : ""}">Total do grupo</button>` + g.itens.map(i => `<button data-id="${i.id}" class="${l === i ? "ativo" : ""}">${esc(titulo(i.nome))}</button>`).join("")
      : "";
    document.querySelectorAll("#mChips button").forEach(b => b.addEventListener("click", () => abrirDetalhe(porId[b.dataset.id])));

    const t = totItem(l);
    const soc = l.ent === "soc";
    const proj = soc ? null : (t.r26 / MF) * 12;
    document.getElementById("mKpis").innerHTML = [
      ["Budget 2026", exato(t.p26), ""], [ROT_R26, soc ? "—" : exato(t.r26), ""], ["Budget 2027", exato(t.v27), ""],
      ["Variação vs 2026", t.var == null ? "—" : sinal(t.var) + exato(t.var) + (t.p26 ? ` <small>(${sinal(t.var)}${pct(varPct(t))})</small>` : ""), classeVar(tipo, t.var)]
    ].map(k => `<div class="kpi"><div class="kpi-rot">${k[0]}</div><div class="kpi-val ${k[2]}">${k[1]}</div></div>`).join("");

    desenhar("gModal", {
      type: "bar",
      data: {
        labels: ["Budget 2026", ROT_R26, "Projeção 2026 (12 meses)", "Budget 2027"],
        datasets: [{ label: "Valor", data: [t.p26, soc ? null : t.r26, proj, t.v27], backgroundColor: [COR.b26, COR.r26, COR.proj, COR.b27], borderRadius: 6, maxBarThickness: 70 }]
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        plugins: { legend: { display: false } },
        scales: { x: Object.assign({}, eixoCat, { ticks: { callback: function (v) { const s = this.getLabelForValue(v); return s.length > 16 ? s.split(" (") : s; } } }), y: Object.assign({ beginAtZero: true }, eixoValor) }
      }
    });

    const totTipo = tot(todosItens.filter(i => i.tipo === tipo && i.ent === l.ent)).v27;
    const info = [];
    if (!ehGrupo && l.premissa) info.push(["Premissa / observação", esc(l.premissa)]);
    info.push(["Média mensal 2027", exato(t.v27 / 12)]);
    info.push([`Participação no total de ${tipo === "rec" ? "receitas" : "despesas"} (${NOME_ENT[l.ent]})`, pct(totTipo ? t.v27 / totTipo : null)]);
    if (!ehGrupo) info.push(["Participação no grupo", pct(tot(g.itens).v27 ? l.v27 / tot(g.itens).v27 : null)]);
    if (!soc && t.v27 && proj != null) {
      const dif = tipo === "desp" ? proj - t.v27 : t.v27 - proj;
      info.push(["Leitura", dif > 0.5
        ? (tipo === "desp" ? `No ritmo de 2026, o gasto chegaria a ${exato(proj)} — ${curto(dif)} acima do orçado para 2027.` : `No ritmo de 2026, a receita chegaria a ${exato(proj)} — ${curto(dif)} abaixo do previsto para 2027.`)
        : `O Budget 2027 cobre o ritmo de 2026 (projeção de ${exato(proj)}).`]);
    }
    if (l.novo) info.push(["Situação", "Linha nova — não existia no Budget 2026."]);
    if (l.sem27) info.push(["Situação", "Teve valor em 2026 e não tem valor previsto em 2027. Confirmar se a despesa deixa de existir ou se foi esquecida."]);
    if (soc) info.push(["Base de comparação", "A Sociedade não constava no Budget 2026 nem no Painel Gerencial."]);
    document.getElementById("mInfo").innerHTML = `<dl class="info-lista">${info.map(x => `<div><dt>${x[0]}</dt><dd>${x[1]}</dd></div>`).join("")}</dl>`;

    modal.classList.add("aberto");
    modal.setAttribute("aria-hidden", "false");
  }
  function fecharDetalhe() { modal.classList.remove("aberto"); modal.setAttribute("aria-hidden", "true"); atual = null; }
  document.getElementById("mFechar").addEventListener("click", fecharDetalhe);
  modal.addEventListener("click", e => { if (e.target === modal) fecharDetalhe(); });

  /* ---------- 11. Navegação ---------- */
  const slides = [...document.querySelectorAll(".slide")];
  const pontos = document.getElementById("pontos");
  let idx = 0;
  pontos.innerHTML = slides.map((s, i) => `<button aria-label="${s.dataset.titulo}" title="${s.dataset.titulo}" data-i="${i}"></button>`).join("");
  pontos.querySelectorAll("button").forEach(b => b.addEventListener("click", () => ir(+b.dataset.i)));
  function ir(n) {
    idx = Math.max(0, Math.min(slides.length - 1, n));
    slides.forEach((s, i) => { s.classList.toggle("ativo", i === idx); s.classList.toggle("antes", i < idx); });
    pontos.querySelectorAll("button").forEach((b, i) => b.classList.toggle("ativo", i === idx));
    document.body.classList.toggle("na-capa", slides[idx].classList.contains("capa"));
    document.getElementById("ant").disabled = idx === 0;
    document.getElementById("prox").disabled = idx === slides.length - 1;
    document.getElementById("contador").textContent = `${idx + 1} / ${slides.length} · ${slides[idx].dataset.titulo}`;
    slides[idx].scrollTop = 0;
    slides[idx].querySelectorAll("canvas").forEach(c => { const g = graficos[c.id]; if (g) { g.reset(); g.update(); } });
  }
  document.getElementById("ant").addEventListener("click", () => ir(idx - 1));
  document.getElementById("prox").addEventListener("click", () => ir(idx + 1));
  document.addEventListener("keydown", e => {
    if (e.target.tagName === "INPUT") { if (e.key === "Escape") e.target.blur(); return; }
    if (e.key === "Escape" && atual) return fecharDetalhe();
    if (atual) return;
    if (["ArrowRight", "PageDown", " "].includes(e.key)) { e.preventDefault(); ir(idx + 1); }
    if (["ArrowLeft", "PageUp"].includes(e.key)) { e.preventDefault(); ir(idx - 1); }
    if (e.key === "Home") ir(0);
    if (e.key === "End") ir(slides.length - 1);
    if (e.key.toLowerCase() === "f") telaCheia();
  });
  let toqueX = null;
  document.getElementById("palco").addEventListener("touchstart", e => { toqueX = e.touches[0].clientX; }, { passive: true });
  document.getElementById("palco").addEventListener("touchend", e => {
    if (toqueX == null) return;
    const dx = e.changedTouches[0].clientX - toqueX; toqueX = null;
    if (Math.abs(dx) > 70) ir(idx + (dx < 0 ? 1 : -1));
  });
  function telaCheia() {
    try { if (!document.fullscreenElement) document.documentElement.requestFullscreen(); else document.exitFullscreen(); } catch (e) {}
  }
  document.getElementById("btnTela").addEventListener("click", telaCheia);
  document.getElementById("capaTela").addEventListener("click", telaCheia);
  document.addEventListener("fullscreenchange", () => document.body.classList.toggle("em-tela-cheia", !!document.fullscreenElement));

  /* ---------- 12. Controles ---------- */
  document.querySelectorAll("[data-ent]").forEach(b => b.addEventListener("click", () => {
    ent = b.dataset.ent;
    document.querySelectorAll("[data-ent]").forEach(x => x.classList.toggle("ativo", x === b));
    renderTudo();
  }));
  document.querySelectorAll(".abas button").forEach(b => b.addEventListener("click", () => {
    aba = b.dataset.aba;
    document.querySelectorAll(".abas button").forEach(x => x.classList.toggle("ativo", x === b));
    document.getElementById("busca").value = "";
    renderAtividades();
  }));
  document.getElementById("busca").addEventListener("input", renderAtividades);

  function renderTudo() {
    renderResumo();
    renderVisao("rec", "rec");
    renderVisao("desp", "desp");
    renderGrupos("rec", "gRecGrupo", "tabRecGrupo", "painelRec");
    renderGrupos("desp", "gDespGrupo", "tabDespGrupo", "painelDesp");
    renderAtividades();
    renderDestaques();
    renderAtencao();
    if (atual) abrirDetalhe(atual);
  }

  /* ---------- 13. PDF / impressão ---------- */
  let imprimindo = false;
  function prepararImpressao() {
    if (imprimindo) return;
    imprimindo = true;
    if (atual) fecharDetalhe();
    document.body.classList.add("modo-impressao");
    Object.values(graficos).forEach(g => { g.options.animation = false; g.options.devicePixelRatio = 2; g.resize(); g.update("none"); });
  }
  function finalizarImpressao() {
    if (!imprimindo) return;
    imprimindo = false;
    document.body.classList.remove("modo-impressao");
    renderTudo(); ir(idx);
  }
  window.addEventListener("beforeprint", prepararImpressao);
  window.addEventListener("afterprint", finalizarImpressao);
  document.getElementById("btnPdf").addEventListener("click", () => {
    prepararImpressao();
    setTimeout(() => { window.print(); setTimeout(finalizarImpressao, 500); }, 350);
  });

  try { history.replaceState(null, "", location.pathname + location.search); } catch (e) {}
  window.irParaSlide = n => ir(n - 1);
  // usado pelo tour narrado (assets/tour.js)
  window.B27 = {
    ir, abrirDetalhe, fecharDetalhe, curto, exato, pct, tot, todosItens, porId, MF,
    slideAtual: () => idx,
    setEnt(e) { const b = document.querySelector(`[data-ent="${e}"]`); if (b && ent !== e) b.click(); }
  };
  ir(0);
  const iniciar = () => { renderTudo(); ir(idx); if (/[?&]pdf=1/.test(location.search)) prepararImpressao(); };
  (document.fonts && document.fonts.ready ? Promise.race([document.fonts.ready, new Promise(r => setTimeout(r, 2500))]) : Promise.resolve()).then(iniciar);
})();
