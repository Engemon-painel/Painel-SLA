/* =====================================================================
   AFAZ — aba "AFAZ Análise" (NOVO 10/12/2026)
   Base: planilha Analise_Afaz.xlsx, aba "qAfaz_Analise".
   - No ar: dados_afaz_analise.json (gerado pelo gerador do GitHub quando a
     planilha é enviada como analise_afaz.xlsx).
   - Direto na tela: botão "Carregar base (Analise_Afaz.xlsx)" lê a planilha
     no navegador e mostra na hora (fica guardada só neste computador).
   Não mexe nas abas "Visão geral" e "Prioridades em aberto".
   ===================================================================== */
(function () {
  'use strict';

  const ARQUIVO = 'dados_afaz_analise.json';
  const CONTAINER = 'sec-afaz';
  const CHAVE_LOCAL = 'afzAnaliseLocal';
  const XLSX_URL = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
  const COR_MO = '#4aaec5', COR_MAT = '#1b365d';
  const MAT = 'Material + Mão de Obra', MO = 'Mão de Obra';
  const FORA = ['resolvido', 'finalizado', 'pendencia claro', 'devolvido'];
  const ORDEM_ST = ['Aberto', 'Agendamento Técnico', 'Requisição de Material', 'Aguardando Aprovação', 'Envio ao Fornecedor', 'Repor Material'];

  const $ = (s, r) => (r || document).querySelector(s);
  const nf = n => Number(n || 0).toLocaleString('pt-BR');
  const pc = (a, b) => b ? (a * 100 / b).toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + '%' : '—';
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const norm = v => String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase().replace(/\s+/g, ' ');
  const aberto = i => FORA.indexOf(norm(i.st)) < 0;
  const ehMat = i => norm(i.dm) === norm(MAT);
  const ehMO = i => norm(i.dm) === norm(MO);

  let base = null;          // { geradoEm, fonte, itens, local? }
  let baseAr = null;        // a do JSON (no ar)
  const filtro = { pr: '', ts: '', ar: '', busca: '' };
  const graf = {};

  // ------------------------------------------------------------ leitura da planilha (mesma regra do gerador)
  function montarAnalise(v, fonte) {
    const cab = v[0] || [];
    const col = nome => cab.findIndex(c => norm(c) === norm(nome));
    const C = {
      id: col('id'), pr: col('Prioridade'), s: col('Site'), st: col('Status'), ts: col('Tipo Site'),
      ar: col('Área Padronizada'), ar2: col('Área/Sistema'), ca: col('Carteira'), ex: col('Execução'),
      dm: col('Demanda'), co: col('Componentes'), sv: col('Serviço'), ti: col('Titulo Corrigido'), ti2: col('Titulo'),
      resp: col('Responsável'), ab: col('Abertura'), mo: col('Modelo')
    };
    if (C.st < 0 || C.dm < 0) throw new Error('A planilha não tem as colunas "Status" e "Demanda" (aba qAfaz_Analise).');
    const t = (l, j) => j >= 0 && l[j] != null ? String(l[j]).trim() : '';
    const dt = x => {
      if (x == null || x === '') return '';
      if (typeof x === 'number') return new Date(Math.round((x - 25569) * 86400000)).toISOString().slice(0, 10);
      if (x instanceof Date) return x.toISOString().slice(0, 10);
      const m = String(x).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
      return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : String(x).slice(0, 10);
    };
    const itens = [];
    for (let i = 1; i < v.length; i++) {
      const l = v[i] || [];
      if (!t(l, C.id) && !t(l, C.s)) continue;
      itens.push({
        id: t(l, C.id), pr: t(l, C.pr), s: t(l, C.s), st: t(l, C.st), ts: t(l, C.ts),
        ar: t(l, C.ar) || t(l, C.ar2), ca: t(l, C.ca), ex: t(l, C.ex), dm: t(l, C.dm), co: t(l, C.co),
        sv: t(l, C.sv), mo: t(l, C.mo), ti: t(l, C.ti) || t(l, C.ti2), resp: t(l, C.resp), ab: C.ab >= 0 ? dt(l[C.ab]) : ''
      });
    }
    return { geradoEm: new Date().toISOString(), fonte: fonte, total: itens.length, itens: itens };
  }

  function carregarXlsxLib() {
    if (window.XLSX) return Promise.resolve();
    return new Promise((ok, erro) => {
      const s = document.createElement('script');
      s.src = XLSX_URL; s.onload = ok; s.onerror = () => erro(new Error('Não consegui carregar o leitor de Excel (sem internet?).'));
      document.head.appendChild(s);
    });
  }

  async function lerArquivo(arq) {
    await carregarXlsxLib();
    const wb = window.XLSX.read(await arq.arrayBuffer(), { type: 'array' });
    const nome = wb.SheetNames.find(n => norm(n).replace(/\s+/g, '_') === 'qafaz_analise') ||
                 wb.SheetNames.find(n => norm(n).indexOf('analise') >= 0);
    if (!nome) throw new Error('Não achei a aba "qAfaz_Analise" no arquivo ' + arq.name + '.');
    const v = window.XLSX.utils.sheet_to_json(wb.Sheets[nome], { header: 1, raw: true, defval: null });
    const b = montarAnalise(v, arq.name + ' (aba ' + nome + ')');
    b.local = true;
    try { localStorage.setItem(CHAVE_LOCAL, JSON.stringify(b)); } catch (e) { /* sem espaço: mostra só nesta sessão */ }
    return b;
  }

  function lerLocal() {
    try { const t = localStorage.getItem(CHAVE_LOCAL); return t ? JSON.parse(t) : null; } catch (e) { return null; }
  }

  async function lerJson() {
    try {
      const r = await fetch(ARQUIVO + '?v=' + Date.now(), { cache: 'no-store' });
      if (!r.ok) return null;
      const d = JSON.parse((await r.text()).replace(/^﻿/, ''));
      return d && Array.isArray(d.itens) ? d : null;
    } catch (e) { return null; }
  }

  // ------------------------------------------------------------ layout
  function css() {
    if ($('#afza-css')) return;
    const st = document.createElement('style');
    st.id = 'afza-css';
    st.textContent = `
    #afz-v-analise .afza-top{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:0 0 12px}
    #afz-v-analise .afza-top select,#afz-v-analise .afza-top input[type=search]{padding:6px 10px;border:1px solid #cbd5e1;border-radius:8px;font:inherit;font-size:13px;background:#fff}
    #afz-v-analise .afza-btn{padding:6px 12px;border:0;border-radius:8px;background:#e2e8f0;color:#0f172a;font:inherit;font-size:13px;cursor:pointer}
    #afz-v-analise .afza-btn.pri{background:#0e7c86;color:#fff}
    #afz-v-analise .afza-fonte{font-size:12px;color:#64748b;margin:-4px 0 12px}
    #afz-v-analise .afza-fonte.local{color:#92400e}
    #afz-v-analise .afza-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(125px,1fr));gap:10px;margin-bottom:14px}
    #afz-v-analise .afza-kpi{background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:12px 14px;text-align:center}
    #afz-v-analise .afza-kpi small{display:block;font-size:12px;color:#475569;font-weight:600}
    #afz-v-analise .afza-kpi b{display:block;font-size:26px;line-height:1.25;color:#1b365d}
    #afz-v-analise .afza-kpi b.ver{color:#dc2626}
    #afz-v-analise .afza-kpi b.mo{color:#4aaec5}
    #afz-v-analise .afza-kpi span{font-size:11px;color:#64748b}
    #afz-v-analise .afza-grid{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:12px}
    #afz-v-analise .afza-card{background:#fff;border:1px solid #e2e8f0;border-radius:14px;padding:12px 14px;min-width:0}
    #afz-v-analise .afza-card.c3{grid-column:span 3}
    #afz-v-analise .afza-card.c2{grid-column:span 2}
    #afz-v-analise .afza-card.full{grid-column:1/-1}
    #afz-v-analise .afza-grid>.full{grid-column:1/-1}
    #afz-v-analise .afza-grid>.afza-kpis{margin:0}
    #afz-v-analise .afza-sec{margin-top:14px}
    #afz-v-analise .afza-sec h2{margin:0;font-size:20px;color:#1b365d;border-bottom:3px solid #1b365d;display:inline-block;padding-bottom:2px}
    #afz-v-analise .afza-sec p{margin:6px 0 0;font-size:12px;color:#475569}
    #afz-v-analise .afza-card h3{margin:0 0 2px;font-size:15px;color:#0f172a;text-align:center}
    #afz-v-analise .afza-card p.sub{margin:0 0 8px;font-size:12px;color:#64748b;text-align:center}
    #afz-v-analise .afza-box{position:relative;height:380px}
    #afz-v-analise .afza-nota{font-size:12px;color:#334155;margin-top:8px}
    #afz-v-analise .afza-tab{overflow:auto;max-height:440px}
    #afz-v-analise table{width:100%;border-collapse:collapse;font-size:12px}
    #afz-v-analise th,#afz-v-analise td{padding:6px 8px;border-bottom:1px solid #e2e8f0;text-align:left;white-space:nowrap}
    #afz-v-analise td.ti{white-space:normal;min-width:260px}
    #afz-v-analise th{position:sticky;top:0;background:#f1f5f9;z-index:1}
    #afz-v-analise .afza-tag{display:inline-block;padding:1px 8px;border-radius:999px;color:#fff;font-size:11px}
    #afz-v-analise .afza-vazio{padding:28px;text-align:center;color:#475569;background:#f8fafc;border:1px dashed #cbd5e1;border-radius:14px}
    @media (max-width:900px){#afz-v-analise .afza-grid{grid-template-columns:1fr}#afz-v-analise .afza-card{grid-column:1/-1!important}}`;
    document.head.appendChild(st);
  }

  function montar(sec) {
    const abas = $('.afz-abas', sec);
    if (!abas || $('[data-aba="analise"]', abas)) return false;
    abas.insertAdjacentHTML('beforeend', '<button type="button" data-aba="analise">AFAZ Análise</button>');
    const v = document.createElement('div');
    v.id = 'afz-v-analise';
    v.hidden = true;
    v.innerHTML = `
      <div class="afza-top">
        <select data-fa="pr"><option value="">Prioridade: todas</option></select>
        <select data-fa="ts"><option value="">Tipo Site: todos</option></select>
        <select data-fa="ar"><option value="">Área: todas</option></select>
        <input data-fa="busca" type="search" placeholder="Buscar site, título, componente...">
        <button type="button" class="afza-btn" id="afza-limpar">Limpar filtros</button>
        <span style="flex:1"></span>
        <label class="afza-btn pri" style="cursor:pointer">⬆ Carregar base (Analise_Afaz.xlsx)
          <input type="file" id="afza-arq" accept=".xlsx,.xlsm,.xls" hidden></label>
      </div>
      <div class="afza-fonte" id="afza-fonte"></div>
      <div id="afza-corpo"></div>`;
    const rodape = $('#afz-rodape', sec);
    sec.insertBefore(v, rodape || null);

    // troca de aba: a nossa esconde as outras; as outras escondem a nossa
    const filtrosAfaz = $('.afz-filtros', sec);
    const mostrar = on => {
      v.hidden = !on;
      ['#afz-v-geral', '#afz-v-prio'].forEach(s => { const e = $(s, sec); if (e && on) e.hidden = true; });
      if (filtrosAfaz) filtrosAfaz.style.display = on ? 'none' : '';
      abas.querySelectorAll('button').forEach(b => b.classList.toggle('on', on ? b.dataset.aba === 'analise' : b.classList.contains('on') && b.dataset.aba !== 'analise'));
      if (on) { desenhar(); Object.values(graf).forEach(g => g && g.resize()); }
    };
    $('[data-aba="analise"]', abas).addEventListener('click', () => mostrar(true));
    abas.querySelectorAll('button:not([data-aba="analise"])').forEach(b => b.addEventListener('click', () => {
      v.hidden = true;
      if (filtrosAfaz) filtrosAfaz.style.display = '';
      $('[data-aba="analise"]', abas).classList.remove('on');
    }));

    v.querySelectorAll('[data-fa]').forEach(c => c.addEventListener(c.tagName === 'INPUT' ? 'input' : 'change', () => {
      filtro[c.dataset.fa] = c.value.trim(); desenhar();
    }));
    $('#afza-limpar', v).addEventListener('click', () => {
      Object.keys(filtro).forEach(k => filtro[k] = '');
      v.querySelectorAll('[data-fa]').forEach(c => c.value = '');
      desenhar();
    });
    $('#afza-arq', v).addEventListener('change', async e => {
      const arq = e.target.files && e.target.files[0];
      e.target.value = '';
      if (!arq) return;
      $('#afza-fonte').textContent = 'Lendo ' + arq.name + '...';
      try { base = await lerArquivo(arq); preencherFiltros(); desenhar(); }
      catch (err) { $('#afza-fonte').textContent = '⚠ ' + err.message; }
    });
    menuLateral(sec, abas);
    return true;
  }

  function preencherFiltros() {
    const it = (base && base.itens) || [];
    const opc = (campo, rot, ordem) => {
      const sel = $(`#afz-v-analise [data-fa="${campo}"]`);
      const vals = [...new Set(it.map(i => i[campo]).filter(Boolean))].sort(ordem || ((a, b) => a.localeCompare(b, 'pt-BR')));
      sel.innerHTML = `<option value="">${rot}</option>` + vals.map(x => `<option value="${esc(x)}">${esc(x)}</option>`).join('');
      sel.value = vals.indexOf(filtro[campo]) >= 0 ? filtro[campo] : (filtro[campo] = '');
    };
    opc('pr', 'Prioridade: todas');
    opc('ts', 'Tipo Site: todos');
    opc('ar', 'Área: todas');
  }

  // ------------------------------------------------------------ menu lateral (modelo do app "Controle de Frota")
  // As abas de cima continuam existindo (escondidas) para a lógica do gestao_afaz.js; o menu só clica nelas.
  const ICO = {
    inicio: '<path d="M3 11l9-7 9 7"/><path d="M5 10v10h5v-6h4v6h5V10"/>',
    geral: '<rect x="3" y="3" width="7" height="9" rx="1"/><rect x="14" y="3" width="7" height="5" rx="1"/><rect x="14" y="12" width="7" height="9" rx="1"/><rect x="3" y="16" width="7" height="5" rx="1"/>',
    prio: '<path d="M12 4l9 16H3z"/><path d="M12 10v4M12 17v.5"/>',
    analise: '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
    materiais: '<path d="M21 8l-9-5-9 5 9 5 9-5z"/><path d="M3 8v8l9 5 9-5V8"/><path d="M12 13v8"/>',
    carregar: '<path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v4h16v-4"/>',
    exportar: '<path d="M12 4v12M7 11l5 5 5-5"/><path d="M4 20h16"/>'
  };
  const SIGMA = '<svg viewBox="0 0 64 64" width="24" height="24" aria-hidden="true"><defs><linearGradient id="afzm-g" x1="1" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#004b97"/><stop offset=".55" stop-color="#002658"/><stop offset="1" stop-color="#00a3e0"/></linearGradient></defs><rect width="64" height="64" rx="10" fill="url(#afzm-g)"/><path d="M17 13h30v9h-4.5l-1-4.2H26.5l10.5 14.2-10.5 14.2h15l1-4.2H47v9H17v-3.2L29.8 32 17 16.2z" fill="#fff"/></svg>';

  function menuLateral(sec, abas) {
    if ($('#afzMenu', sec)) return;
    if (!$('#afzm-estilos')) {
      const st = document.createElement('style'); st.id = 'afzm-estilos';
      st.textContent = `
        .afzm-layout{display:flex;gap:20px;align-items:flex-start}
        .afzm-menu{width:220px;flex:0 0 220px;background:#1b2230;border:1px solid #10151f;border-radius:12px;padding:0 0 12px;
          position:sticky;top:16px;box-shadow:0 4px 14px rgba(16,21,31,.18);overflow:hidden}
        .afzm-cab{display:flex;align-items:center;gap:10px;min-height:46px;padding:0 14px;color:#fff;font-size:14.5px;font-weight:700;border-bottom:1px solid #2a3343}
        .afzm-cab svg{flex:0 0 24px;border-radius:5px}
        .afzm-cab small{display:block;font-size:10px;font-weight:600;letter-spacing:.08em;color:#7f8aa0}
        .afzm-sec{color:#7f8aa0;font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;padding:16px 14px 6px}
        .afzm-mi{display:flex;align-items:center;gap:10px;width:100%;padding:9px 14px;border:0;background:none;font:inherit;font-size:13.5px;
          color:#c3cbd8;text-align:left;cursor:pointer}
        .afzm-mi:hover{background:#252d3c;color:#fff}
        .afzm-mi.on{background:#2c3547;color:#fff;font-weight:700}
        .afzm-mi svg{width:18px;height:18px;flex:0 0 18px;opacity:.85}
        .afzm-mi.on svg{opacity:1}
        .afzm-mi .afzm-txt{flex:1}
        .afzm-cont{padding:1px 7px;border-radius:999px;background:#dc2626;color:#fff;font-size:11px;font-weight:700}
        .afzm-cont:empty{display:none}
        .afzm-mi[disabled]{opacity:.4;cursor:default;background:none;color:#c3cbd8}
        .afzm-conteudo{flex:1;min-width:0}
        #sec-afaz .afz-abas{display:none !important}
        @media (max-width:860px){.afzm-layout{flex-direction:column}.afzm-menu{width:100%;position:static}}`;
      document.head.appendChild(st);
    }
    const item = (k, txt, extra) => `<button type="button" class="afzm-mi" ${extra}><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">${ICO[k]}</svg><span class="afzm-txt">${txt}</span>${k === 'prio' ? '<span class="afzm-cont" id="afzm-cont"></span>' : ''}</button>`;
    const layout = document.createElement('div'); layout.className = 'afzm-layout';
    const menu = document.createElement('nav'); menu.id = 'afzMenu'; menu.className = 'afzm-menu';
    menu.innerHTML = `<div class="afzm-cab">${SIGMA}<div>Controle de AFAZ<small>ENGEMON</small></div><button type="button" class="sb-x" title="Esconder o menu" aria-label="Esconder o menu" onclick="window.alternarMenu && window.alternarMenu(true)">«</button></div>
      <div class="afzm-sec">Principal</div>
      ${item('inicio', 'Início', 'data-acao="inicio"')}
      <div class="afzm-sec">Acompanhamento</div>
      ${item('geral', 'Visão geral', 'data-aba="geral"')}
      ${item('prio', 'Prioridades em aberto', 'data-aba="prio"')}
      <div class="afzm-sec">Análise</div>
      ${item('analise', 'AFAZ Análise', 'data-aba="analise"')}
      ${item('materiais', 'Materiais solicitados', 'data-aba="analise" data-ir="materiais"')}
      <div class="afzm-sec">Base</div>
      ${item('carregar', 'Carregar base', 'data-acao="carregar"')}
      ${item('exportar', 'Exportar análise (CSV)', 'data-acao="exportar"')}`;
    const conteudo = document.createElement('div'); conteudo.className = 'afzm-conteudo';
    while (sec.firstChild) conteudo.appendChild(sec.firstChild);
    layout.appendChild(menu); layout.appendChild(conteudo);
    sec.appendChild(layout);

    let irPara = '';
    const sincronizar = () => {
      const on = $('button.on', abas);
      const aba = on ? on.dataset.aba : 'geral';
      menu.querySelectorAll('.afzm-mi[data-aba]').forEach(x => x.classList.toggle('on',
        x.dataset.aba === aba && (aba !== 'analise' || (x.dataset.ir || '') === irPara)));
      const c = $('#afz-aba-cont', sec);
      $('#afzm-cont', menu).textContent = c ? c.textContent.trim() : '';
    };
    const abrir = aba => {
      const b = $(`button[data-aba="${aba}"]`, abas);
      if (b && !b.classList.contains('on')) b.click();
    };
    menu.querySelectorAll('.afzm-mi').forEach(it => it.addEventListener('click', () => {
      if (it.dataset.aba) {
        irPara = it.dataset.ir || '';
        abrir(it.dataset.aba);
        sincronizar();
        if (window.afazResize) try { window.afazResize(); } catch (e) {}
        const alvo = irPara === 'materiais' ? $('#afz-v-analise .afza-sec') : null;
        setTimeout(() => (alvo || sec).scrollIntoView({ behavior: 'smooth', block: 'start' }), 60);
      } else if (it.dataset.acao === 'inicio') {
        const n = document.getElementById('nav-inicio'); if (n) n.click();
      } else if (it.dataset.acao === 'carregar') {
        const arq = $('#afza-arq'); if (arq) arq.click();
      } else if (it.dataset.acao === 'exportar') {
        irPara = ''; abrir('analise'); sincronizar();
        setTimeout(() => { const b = $('#afza-exp'); if (b) b.click(); }, 120);
      }
    }));
    new MutationObserver(sincronizar).observe(abas, { subtree: true, attributes: true, childList: true, characterData: true });
    sincronizar();
  }

  // ------------------------------------------------------------ contas
  function filtrados() {
    const b = norm(filtro.busca);
    return ((base && base.itens) || []).filter(i =>
      (!filtro.pr || i.pr === filtro.pr) && (!filtro.ts || i.ts === filtro.ts) && (!filtro.ar || i.ar === filtro.ar) &&
      (!b || norm([i.id, i.s, i.ti, i.co, i.resp, i.st].join(' ')).indexOf(b) >= 0));
  }

  const rotulos = {   // escreve o valor na ponta de cada barra
    id: 'afzaRotulos',
    afterDatasetsDraw(ch) {
      const { ctx } = ch;
      ctx.save();
      ctx.font = 'bold 11px sans-serif'; ctx.fillStyle = '#0f172a';
      const hor = ch.options.indexAxis === 'y';
      ch.data.datasets.forEach((ds, di) => {
        const m = ch.getDatasetMeta(di);
        if (m.hidden) return;
        m.data.forEach((el, k) => {
          const v = ds.data[k];
          if (!v) return;
          if (hor) { ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillText(nf(v), el.x + 6, el.y); }
          else { ctx.textAlign = 'center'; ctx.textBaseline = 'bottom'; ctx.fillText(nf(v), el.x, el.y - 4); }
        });
      });
      ctx.restore();
    }
  };

  function grafico(id, cfg) {
    if (graf[id]) graf[id].destroy();
    const cv = document.getElementById(id);
    if (!cv) return;
    cfg.plugins = (cfg.plugins || []).concat([rotulos]);
    cfg.options = Object.assign({ responsive: true, maintainAspectRatio: false, animation: false }, cfg.options || {});
    graf[id] = new Chart(cv, cfg);
  }

  function desenhar() {
    const v = $('#afz-v-analise');
    if (!v || v.hidden) return;
    const corpo = $('#afza-corpo', v);
    const fonte = $('#afza-fonte', v);
    if (!base || !base.itens || !base.itens.length) {
      fonte.textContent = '';
      corpo.innerHTML = `<div class="afza-vazio"><b>Nenhuma base carregada ainda.</b><br><br>
        Clique em <b>⬆ Carregar base (Analise_Afaz.xlsx)</b> e escolha a planilha (aba qAfaz_Analise).<br>
        Para todo mundo ver, envie a planilha como <b>analise_afaz.xlsx</b> junto com as outras bases.</div>`;
      return;
    }
    const quando = base.geradoEm ? new Date(base.geradoEm).toLocaleString('pt-BR') : '—';
    if (base.local) {
      fonte.className = 'afza-fonte local';
      fonte.innerHTML = `📂 Mostrando a base carregada <b>neste computador</b> (${esc(base.fonte || '')}, ${quando}) — só você vê. ` +
        (baseAr ? '<a href="#" id="afza-voltar">Voltar para a base do painel</a>' : '');
      const vl = $('#afza-voltar', fonte);
      if (vl) vl.onclick = e => { e.preventDefault(); try { localStorage.removeItem(CHAVE_LOCAL); } catch (x) {} base = baseAr; preencherFiltros(); desenhar(); };
    } else {
      fonte.className = 'afza-fonte';
      fonte.textContent = 'Base do painel: ' + (base.fonte || 'Analise_Afaz.xlsx') + ' · atualizada em ' + quando;
    }

    const todos = filtrados();
    const esteira = todos.filter(i => norm(i.ex) === 'em esteira').length;
    const an = todos.filter(aberto);
    const mat = an.filter(ehMat), mo = an.filter(ehMO);
    const bl = an.filter(i => norm(i.ca) === 'backlog'), en = an.filter(i => norm(i.ca) === 'entrante');

    corpo.innerHTML = `
      <div class="afza-kpis">
        <div class="afza-kpi"><small>AFAZ em esteira</small><b class="ver">${nf(esteira)}</b><span>Execução = Em Esteira</span></div>
        <div class="afza-kpi"><small>AFAZ analisados</small><b class="ver">${nf(an.length)}</b><span>Base da análise</span></div>
        <div class="afza-kpi"><small>Material + Mão de Obra</small><b>${nf(mat.length)}</b><span>${pc(mat.length, an.length)} dos AFAZ</span></div>
        <div class="afza-kpi"><small>Mão de Obra</small><b class="mo">${nf(mo.length)}</b><span>${pc(mo.length, an.length)} dos AFAZ</span></div>
        <div class="afza-kpi"><small>Backlog</small><b>${nf(bl.length)}</b><span>${pc(bl.length, an.length)} dos AFAZ</span></div>
        <div class="afza-kpi"><small>Entrante</small><b>${nf(en.length)}</b><span>${pc(en.length, an.length)} dos AFAZ</span></div>
      </div>
      <p class="afza-fonte" style="margin-top:-6px">Fora da análise: Resolvido, Finalizado, Pendência Claro e Devolvido. Classificação automática pela descrição do AFAZ (coluna Demanda).</p>
      <div class="afza-grid">
        <div class="afza-card c3"><h3>Demanda por status do AFAZ</h3><p class="sub">Mão de Obra x Material + Mão de Obra</p>
          <div class="afza-box"><canvas id="afza-g-st"></canvas></div></div>
        <div class="afza-card c2" style="background:#f8fafc"><h3>Demanda por carteira</h3><p class="sub">Backlog x Entrante</p>
          <div class="afza-box" style="height:330px"><canvas id="afza-g-ca"></canvas></div>
          <div class="afza-nota" id="afza-nota-ca"></div></div>
        <div class="afza-card full"><h3>Demanda por área</h3><p class="sub">10 áreas com mais AFAZ analisados · clique numa barra para filtrar</p>
          <div class="afza-box" style="height:340px"><canvas id="afza-g-ar"></canvas></div></div>
        <div class="afza-sec full">
          <h2>Materiais solicitados</h2>
          <p>Peças identificadas na descrição dos AFAZ com Material + Mão de Obra. Um AFAZ pode citar mais de uma peça.</p>
        </div>
        <div class="afza-kpis full" id="afza-co-kpis"></div>
        <div class="afza-card c3"><h3>Top 10 componentes | AFAZ em que aparecem</h3><p class="sub">Clique numa barra para ver os AFAZ na tabela</p>
          <div class="afza-box"><canvas id="afza-g-co"></canvas></div></div>
        <div class="afza-card c2" style="background:#f8fafc"><h3>Instalação | peças ausentes</h3><p class="sub">Peça não existe no site (não possui / faltando)</p>
          <div class="afza-box" style="height:300px"><canvas id="afza-g-ins"></canvas></div>
          <div class="afza-nota" id="afza-nota-ins"></div></div>
        <div class="afza-card full">
          <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap">
            <h3 style="margin:0;text-align:left">AFAZ analisados</h3>
            <span class="sub" style="font-size:12px;color:#64748b" id="afza-tab-sub"></span>
            <button type="button" class="afza-btn pri" id="afza-exp" style="margin-left:auto">⬇ Exportar (CSV)</button>
          </div>
          <div class="afza-tab" style="margin-top:8px"><table>
            <thead><tr><th>id</th><th>Prior.</th><th>Site</th><th>Tipo Site</th><th>Status</th><th>Carteira</th><th>Demanda</th><th>Componentes</th><th>Serviço</th><th>Título</th><th>Responsável</th></tr></thead>
            <tbody id="afza-tbody"></tbody></table></div>
        </div>
      </div>`;

    // status
    const grupoSt = i => ORDEM_ST.find(s => norm(s) === norm(i.st)) || 'Outros';
    const cats = ORDEM_ST.concat(['Outros']).filter(s => an.some(i => grupoSt(i) === s));
    const cont = (lista, f) => cats.map(s => lista.filter(i => grupoSt(i) === s && f(i)).length);
    grafico('afza-g-st', {
      type: 'bar',
      data: { labels: cats, datasets: [
        { label: MO, data: cont(an, ehMO), backgroundColor: COR_MO, barPercentage: .9, categoryPercentage: .8 },
        { label: MAT, data: cont(an, ehMat), backgroundColor: COR_MAT, barPercentage: .9, categoryPercentage: .8 }] },
      options: { indexAxis: 'y', layout: { padding: { right: 40 } },
        plugins: { legend: { position: 'top' } },
        scales: { x: { display: false, grid: { display: false } }, y: { grid: { display: false } } } }
    });

    // carteira
    const carts = ['Backlog', 'Entrante'];
    const porCa = f => carts.map(c => an.filter(i => norm(i.ca) === norm(c) && f(i)).length);
    grafico('afza-g-ca', {
      type: 'bar',
      data: { labels: carts, datasets: [
        { label: MAT, data: porCa(ehMat), backgroundColor: COR_MAT },
        { label: MO, data: porCa(ehMO), backgroundColor: COR_MO }] },
      options: { layout: { padding: { top: 24 } }, plugins: { legend: { position: 'top' } },
        scales: { y: { display: false, grid: { display: false } }, x: { grid: { display: false } } } }
    });
    const enMO = en.filter(ehMO).length, enMat = en.filter(ehMat).length;
    const blMO = bl.filter(ehMO).length, blMat = bl.filter(ehMat).length;
    $('#afza-nota-ca').innerHTML = en.length ? (enMO >= enMat
      ? `Entrante tem mais AFAZ só de mão de obra: <b>${nf(enMO)} de ${nf(en.length)} (${pc(enMO, en.length)})</b>.`
      : `Entrante tem mais AFAZ com material: <b>${nf(enMat)} de ${nf(en.length)} (${pc(enMat, en.length)})</b>.`) +
      (bl.length ? ` Backlog: <b>${nf(blMat)}</b> com material e <b>${nf(blMO)}</b> só mão de obra.` : '') : '';

    // área
    const contAr = {};
    an.forEach(i => { const a = i.ar || 'Sem área'; contAr[a] = (contAr[a] || 0) + 1; });
    const areas = Object.keys(contAr).sort((a, b) => contAr[b] - contAr[a]).slice(0, 10);
    const porAr = f => areas.map(a => an.filter(i => (i.ar || 'Sem área') === a && f(i)).length);
    grafico('afza-g-ar', {
      type: 'bar',
      data: { labels: areas, datasets: [
        { label: MO, data: porAr(ehMO), backgroundColor: COR_MO },
        { label: MAT, data: porAr(ehMat), backgroundColor: COR_MAT }] },
      options: { indexAxis: 'y', layout: { padding: { right: 40 } }, plugins: { legend: { position: 'top' } },
        scales: { x: { display: false }, y: { grid: { display: false } } },
        onClick: (e, els) => { if (els.length) { filtro.ar = areas[els[0].index]; $('#afz-v-analise [data-fa="ar"]').value = filtro.ar; desenhar(); } } }
    });

    // componentes (colunas Componentes + Serviço da qAfaz_Analise: a 1ª peça casa com o 1º serviço, e assim por diante)
    const NAO_ESP = 'nao especificado';
    const pecasDe = i => {
      const cs = String(i.co || '').split(',').map(x => x.trim());
      const sv = String(i.sv || '').split(',').map(x => x.trim());
      const vistos = {};
      return cs.map((c, k) => ({ c: c, sv: sv[k] || '' }))
        .filter(p => p.c && norm(p.c) !== NAO_ESP && !vistos[p.c + '|' + p.sv] && (vistos[p.c + '|' + p.sv] = 1));
    };
    let nPecas = 0, nTroca = 0, nInst = 0, nAfzPeca = 0, nSemPeca = 0;
    const afzCo = {}, afzIns = {};
    mat.forEach(i => {
      const ps = pecasDe(i);
      if (!i.co || norm(i.co).indexOf(NAO_ESP) >= 0) nSemPeca++;   // AFAZ com "Não especificado" (mesmo que cite outra peça)
      if (!ps.length) return;
      nAfzPeca++;
      const jaCo = {}, jaIns = {};
      ps.forEach(p => {
        nPecas++;
        const inst = norm(p.sv) === 'instalacao';
        if (inst) nInst++; else nTroca++;
        if (!jaCo[p.c]) { jaCo[p.c] = 1; afzCo[p.c] = (afzCo[p.c] || 0) + 1; }
        if (inst && !jaIns[p.c]) { jaIns[p.c] = 1; afzIns[p.c] = (afzIns[p.c] || 0) + 1; }
      });
    });
    $('#afza-co-kpis').innerHTML = `
      <div class="afza-kpi"><small>Peças identificadas</small><b class="ver">${nf(nPecas)}</b><span>em ${nf(nAfzPeca)} AFAZ</span></div>
      <div class="afza-kpi"><small>Troca</small><b>${nf(nTroca)}</b><span>${pc(nTroca, nPecas)} · peça existe com avaria</span></div>
      <div class="afza-kpi"><small>Instalação</small><b>${nf(nInst)}</b><span>${pc(nInst, nPecas)} · peça ausente no site</span></div>
      <div class="afza-kpi"><small>Peça não identificada</small><b>${nf(nSemPeca)}</b><span>AFAZ com verbo de troca sem componente</span></div>`;

    const top = Object.keys(afzCo).sort((a, b) => afzCo[b] - afzCo[a]).slice(0, 10);
    grafico('afza-g-co', {
      type: 'bar',
      data: { labels: top, datasets: [{ label: 'AFAZ', data: top.map(c => afzCo[c]),
        backgroundColor: top.map((c, k) => k < 3 ? COR_MAT : '#3f6aa1') }] },
      options: { indexAxis: 'y', layout: { padding: { right: 40 } }, plugins: { legend: { display: false } },
        scales: { x: { display: false }, y: { grid: { display: false } } },
        onClick: (e, els) => { if (els.length) { const c = top[els[0].index]; filtro.busca = c; $('#afz-v-analise [data-fa="busca"]').value = c; desenhar(); } } }
    });

    const topIns = Object.keys(afzIns).sort((a, b) => afzIns[b] - afzIns[a]).slice(0, 5);
    grafico('afza-g-ins', {
      type: 'bar',
      data: { labels: topIns, datasets: [{ label: 'AFAZ', data: topIns.map(c => afzIns[c]), backgroundColor: '#dc2626' }] },
      options: { indexAxis: 'y', layout: { padding: { right: 40 } }, plugins: { legend: { display: false } },
        scales: { x: { display: false }, y: { grid: { display: false } } } }
    });
    const lider = topIns[0];
    $('#afza-nota-ins').innerHTML = lider
      ? `${esc(lider)} lidera a instalação: <b>${nf(afzIns[lider])} dos ${nf(afzCo[lider])} AFAZ de ${esc(lider)}</b> são sites sem o equipamento (não possui / faltando).`
      : '';

    // tabela
    const ord = an.slice().sort((a, b) => String(a.pr).localeCompare(String(b.pr)) || String(a.s).localeCompare(String(b.s)));
    const LIM = 400;
    $('#afza-tab-sub').textContent = nf(ord.length) + ' AFAZ' + (ord.length > LIM ? ' · mostrando os ' + LIM + ' primeiros (o CSV leva todos)' : '');
    $('#afza-tbody').innerHTML = ord.slice(0, LIM).map(i => `<tr>
      <td>${esc(i.id)}</td><td>${esc(i.pr)}</td><td>${esc(i.s)}</td><td>${esc(i.ts)}</td><td>${esc(i.st)}</td><td>${esc(i.ca)}</td>
      <td><span class="afza-tag" style="background:${ehMat(i) ? COR_MAT : COR_MO}">${esc(i.dm || '—')}</span></td>
      <td>${esc(i.co)}</td><td>${esc(i.sv)}</td><td class="ti">${esc(i.ti)}</td><td>${esc(i.resp)}</td></tr>`).join('');
    $('#afza-exp').onclick = () => exportar(ord);
  }

  function exportar(lista) {
    const cab = ['id', 'Prioridade', 'Site', 'Tipo Site', 'Status', 'Carteira', 'Demanda', 'Componentes', 'Serviço', 'Modelo', 'Área', 'Título', 'Responsável', 'Abertura'];
    const q = x => '"' + String(x == null ? '' : x).replace(/"/g, '""') + '"';
    const linhas = [cab.map(q).join(';')].concat(lista.map(i =>
      [i.id, i.pr, i.s, i.ts, i.st, i.ca, i.dm, i.co, i.sv, i.mo, i.ar, i.ti, i.resp, i.ab ? i.ab.split('-').reverse().join('/') : ''].map(q).join(';')));
    const blob = new Blob(['﻿' + linhas.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'AFAZ_Analise_' + new Date().toISOString().slice(0, 10) + '.csv';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }

  // ------------------------------------------------------------ início
  async function iniciar() {
    let n = 0;
    const tentar = async () => {
      const sec = document.getElementById(CONTAINER);
      if (!sec || !$('.afz-abas', sec) || typeof Chart === 'undefined') { if (++n < 120) setTimeout(tentar, 500); return; }
      css();
      if (!montar(sec)) return;
      baseAr = await lerJson();
      const local = lerLocal();
      // a base carregada neste computador vale enquanto for mais nova que a do painel
      base = (local && (!baseAr || String(local.geradoEm) > String(baseAr.geradoEm || ''))) ? local : baseAr;
      preencherFiltros();
      desenhar();
    };
    tentar();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', iniciar);
  else iniciar();
})();
