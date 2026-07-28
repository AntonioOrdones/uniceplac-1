(() => {
  'use strict';

  const DATA_FILE = 'dados.xlsx';
  const PERIOD = '2023/1 a 2025/2';
  const COLORS = ['#02744f','#f07f3d','#41276f','#2f6f9f','#188b8b','#b75263','#7c9a3b','#9a6b35'];
  const nf = new Intl.NumberFormat('pt-BR');
  const df1 = new Intl.NumberFormat('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  const pf1 = new Intl.NumberFormat('pt-BR', { style: 'percent', minimumFractionDigits: 1, maximumFractionDigits: 1 });

  const state = {
    raw: [],
    grouped: [],
    viewMode: 'grouped',
    status: 'all',
    search: '',
    rankingLimit: 15,
    tableSort: { key: 'count', dir: 'desc' },
    sourceName: DATA_FILE,
    declaredTotal: null,
    charts: {}
  };

  const el = id => document.getElementById(id);

  document.addEventListener('DOMContentLoaded', init);

  async function init() {
    registerChartPlugins();
    bindEvents();
    try {
      const response = await fetch(DATA_FILE, { cache: 'no-store' });
      if (!response.ok) throw new Error(`Não foi possível abrir ${DATA_FILE} (${response.status}).`);
      const buffer = await response.arrayBuffer();
      loadWorkbook(buffer, DATA_FILE);
    } catch (error) {
      console.error(error);
      hideLoader();
      showNotice(
        `Não foi possível carregar <strong>${esc(DATA_FILE)}</strong>. Abra o projeto por um servidor local (por exemplo, <code>python -m http.server 8080</code>) ou use o botão “Carregar outra planilha”.`,
        'error'
      );
    }
  }

  function bindEvents() {
    el('view-mode').addEventListener('change', event => {
      state.viewMode = event.target.value;
      render();
    });
    el('status-filter').addEventListener('change', event => {
      state.status = event.target.value;
      render();
    });
    el('course-search').addEventListener('input', event => {
      state.search = event.target.value.trim();
      render();
    });
    el('ranking-limit').addEventListener('change', event => {
      state.rankingLimit = Number(event.target.value) || 15;
      renderCharts(getFilteredData(), computeStats(getFilteredData()));
    });
    el('btn-reset').addEventListener('click', () => {
      state.viewMode = 'grouped';
      state.status = 'all';
      state.search = '';
      state.rankingLimit = 15;
      el('view-mode').value = state.viewMode;
      el('status-filter').value = state.status;
      el('course-search').value = '';
      el('ranking-limit').value = '15';
      render();
    });
    el('btn-load-file').addEventListener('click', () => el('file-input').click());
    el('file-input').addEventListener('change', async event => {
      const file = event.target.files && event.target.files[0];
      if (!file) return;
      showLoader('Lendo a planilha selecionada...');
      try {
        const buffer = await file.arrayBuffer();
        loadWorkbook(buffer, file.name);
        showNotice(`Planilha <strong>${esc(file.name)}</strong> carregada com sucesso. O arquivo não foi enviado para nenhum servidor.`, 'success');
      } catch (error) {
        console.error(error);
        showNotice(`Não foi possível interpretar a planilha: ${esc(error.message)}`, 'error');
        hideLoader();
      } finally {
        event.target.value = '';
      }
    });
    el('btn-export').addEventListener('click', exportCsv);
    document.querySelectorAll('.data-table th[data-sort]').forEach(th => {
      th.addEventListener('click', () => {
        const key = th.dataset.sort;
        if (state.tableSort.key === key) state.tableSort.dir = state.tableSort.dir === 'asc' ? 'desc' : 'asc';
        else state.tableSort = { key, dir: key === 'name' || key === 'codes' || key === 'band' ? 'asc' : 'desc' };
        renderTable(getFilteredData(), computeStats(getFilteredData()));
      });
    });
  }

  function loadWorkbook(buffer, sourceName) {
    if (!window.XLSX) throw new Error('A biblioteca de leitura de planilhas não foi carregada.');
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
    const parsed = parseWorkbook(workbook);
    state.raw = parsed.records;
    state.grouped = consolidateRecords(parsed.records);
    state.declaredTotal = parsed.declaredTotal;
    state.sourceName = sourceName;
    el('source-name').textContent = sourceName;
    el('source-note').textContent = `${nf.format(state.raw.length)} códigos, ${nf.format(state.grouped.length)} cursos consolidados · ${PERIOD}`;
    render();
    hideLoader();

    const summed = state.raw.reduce((sum, row) => sum + row.count, 0);
    if (Number.isFinite(state.declaredTotal) && Math.abs(summed - state.declaredTotal) > 0.5) {
      showNotice(`A soma das linhas (${nf.format(summed)}) difere do total declarado na planilha (${nf.format(state.declaredTotal)}). O painel usa a soma das linhas.`, 'error');
    } else {
      el('notice').hidden = true;
    }
  }

  function parseWorkbook(workbook) {
    if (!workbook.SheetNames.length) throw new Error('A planilha não contém abas.');
    let best = null;

    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null, blankrows: false });
      const parsed = parseRows(rows);
      if (parsed.records.length && (!best || parsed.records.length > best.records.length)) best = parsed;
    }

    if (!best || !best.records.length) {
      throw new Error('Não encontrei linhas com código, nome de curso e quantidade de concluídos.');
    }
    return best;
  }

  function parseRows(rows) {
    let headerIndex = -1;
    let codeIndex = -1;
    let nameIndex = -1;
    let valueIndexes = [];

    for (let i = 0; i < rows.length; i++) {
      const normalized = rows[i].map(normalizeText);
      const hasCode = normalized.some(v => v === 'CODCURSO' || v === 'CODIGO' || v === 'CODIGO DO CURSO');
      const hasName = normalized.some(v => v === 'NOME' || v.includes('NOME DO CURSO') || v === 'CURSO');
      const hasValue = normalized.some(v => v.includes('CONCLUID'));
      if (hasCode && hasName && hasValue) {
        headerIndex = i;
        codeIndex = normalized.findIndex(v => v === 'CODCURSO' || v === 'CODIGO' || v === 'CODIGO DO CURSO');
        nameIndex = normalized.findIndex(v => v === 'NOME' || v.includes('NOME DO CURSO') || v === 'CURSO');
        valueIndexes = normalized.map((v, idx) => v.includes('CONCLUID') ? idx : -1).filter(idx => idx >= 0);
        break;
      }
    }

    if (headerIndex < 0) return { records: [], declaredTotal: null };

    const records = [];
    let declaredTotal = null;
    for (let i = headerIndex + 1; i < rows.length; i++) {
      const row = rows[i];
      const first = normalizeText(row[codeIndex]);
      if (first.includes('TOTAL GERAL')) {
        declaredTotal = lastFinite(row);
        break;
      }

      const name = cleanCourseName(row[nameIndex]);
      if (!name) continue;
      const code = cleanCode(row[codeIndex]);
      const candidates = valueIndexes.map(idx => toNumber(row[idx])).filter(Number.isFinite);
      const count = candidates.length ? candidates[candidates.length - 1] : lastFinite(row);
      if (!Number.isFinite(count)) continue;
      records.push({
        code: code || '—',
        codes: [code || '—'],
        name,
        count: Math.max(0, count)
      });
    }

    return { records, declaredTotal };
  }

  function consolidateRecords(records) {
    const map = new Map();
    for (const record of records) {
      const key = normalizeText(record.name);
      if (!map.has(key)) map.set(key, { name: record.name, count: 0, codes: [] });
      const current = map.get(key);
      current.count += record.count;
      if (!current.codes.includes(record.code)) current.codes.push(record.code);
    }
    return [...map.values()].map(item => ({ ...item, code: item.codes.join(', ') }));
  }

  function getFilteredData() {
    const base = state.viewMode === 'codes' ? state.raw : state.grouped;
    const query = normalizeText(state.search);
    return base.filter(item => {
      const statusOk = state.status === 'all' || (state.status === 'active' && item.count > 0) || (state.status === 'zero' && item.count === 0);
      const searchOk = !query || normalizeText(`${item.name} ${item.codes.join(' ')}`).includes(query);
      return statusOk && searchOk;
    });
  }

  function computeStats(data) {
    const sorted = [...data].sort((a, b) => b.count - a.count || a.name.localeCompare(b.name, 'pt-BR'));
    const counts = data.map(item => item.count);
    const activeCounts = counts.filter(value => value > 0).sort((a, b) => a - b);
    const total = sum(counts);
    const active = activeCounts.length;
    const zero = counts.length - active;
    const meanActive = active ? sum(activeCounts) / active : 0;
    const medianActive = quantile(activeCounts, .5);
    const q1 = quantile(activeCounts, .25);
    const q3 = quantile(activeCounts, .75);
    const sd = standardDeviation(activeCounts);
    const cv = meanActive ? sd / meanActive : 0;
    const top = sorted.find(item => item.count > 0) || null;
    const top5Count = sum(sorted.slice(0, 5).map(item => item.count));
    const top5Share = total ? top5Count / total : 0;
    let cumulative = 0;
    let coursesTo80 = 0;
    let cumulativeAt80 = 0;
    for (const item of sorted) {
      if (item.count <= 0) continue;
      cumulative += item.count;
      coursesTo80++;
      if (total && cumulative / total >= .8) {
        cumulativeAt80 = cumulative / total;
        break;
      }
    }
    return {
      sorted, counts, activeCounts, total, active, zero, meanActive, medianActive,
      q1, q3, sd, cv, top, top5Share, coursesTo80: total ? coursesTo80 : 0,
      cumulativeAt80, gini: gini(counts), giniActive: gini(activeCounts)
    };
  }

  function render() {
    if (!state.raw.length) return;
    const data = getFilteredData();
    const stats = computeStats(data);
    renderFilterResult(data, stats);
    renderKpis(data, stats);
    renderCharts(data, stats);
    renderInsights(data, stats);
    renderTable(data, stats);
  }

  function renderFilterResult(data, stats) {
    const viewLabel = state.viewMode === 'grouped' ? 'cursos consolidados' : 'códigos de curso';
    el('filter-result').innerHTML = `<strong>${nf.format(data.length)}</strong> ${viewLabel} no recorte · <strong>${nf.format(stats.total)}</strong> concluintes. Todos os indicadores refletem os filtros atuais.`;
  }

  function renderKpis(data, stats) {
    el('kpi-total').textContent = nf.format(stats.total);
    el('kpi-active').textContent = nf.format(stats.active);
    el('kpi-active-sub').textContent = `${nf.format(stats.zero)} sem concluintes em ${nf.format(data.length)} registros`;
    el('kpi-median').textContent = stats.active ? nf.format(Math.round(stats.medianActive)) : '—';
    el('kpi-mean-sub').textContent = stats.active ? `Média: ${df1.format(stats.meanActive)}` : 'Sem cursos ativos no recorte';
    el('kpi-top').textContent = stats.top ? nf.format(stats.top.count) : '—';
    el('kpi-top-sub').textContent = stats.top ? shortCourseName(stats.top.name, 36) : 'Sem dados positivos';
    el('kpi-top5').textContent = stats.total ? pf1.format(stats.top5Share) : '—';
    el('kpi-pareto').textContent = stats.coursesTo80 ? nf.format(stats.coursesTo80) : '—';
    el('kpi-pareto-sub').textContent = stats.coursesTo80 ? `${pf1.format(stats.cumulativeAt80)} do total acumulado` : 'Sem dados positivos';
  }

  function renderCharts(data, stats) {
    renderRanking(stats);
    renderShare(stats);
    renderPareto(stats);
    renderDistribution(data);
    renderLorenz(data, stats);
  }

  function renderRanking(stats) {
    const rows = stats.sorted.filter(item => item.count > 0).slice(0, state.rankingLimit);
    replaceChart('ranking', 'ranking-chart', {
      type: 'bar',
      data: {
        labels: rows.map(item => shortCourseName(item.name, 34)),
        datasets: [{ label: 'Concluintes', data: rows.map(item => item.count), backgroundColor: rows.map((_, i) => i === 0 ? '#f07f3d' : '#02744f'), borderRadius: 6, maxBarThickness: 24 }]
      },
      options: {
        indexAxis: 'y',
        maintainAspectRatio: false,
        layout: { padding: { right: 42 } },
        plugins: {
          legend: { display: false },
          valueLabels: { display: true },
          tooltip: { callbacks: { label: ctx => ` ${nf.format(ctx.raw)} concluintes` } }
        },
        scales: {
          x: { beginAtZero: true, grid: { color: '#e8efeb' }, ticks: { precision: 0, color: '#5e7067' } },
          y: { grid: { display: false }, ticks: { color: '#263b31', font: { size: 11, weight: 600 } } }
        }
      }
    });
  }

  function renderShare(stats) {
    const topRows = stats.sorted.filter(item => item.count > 0).slice(0, 5);
    const topSum = sum(topRows.map(item => item.count));
    const others = Math.max(0, stats.total - topSum);
    const labels = topRows.map(item => shortCourseName(item.name, 26));
    const values = topRows.map(item => item.count);
    if (others > 0) { labels.push('Demais cursos'); values.push(others); }

    replaceChart('share', 'share-chart', {
      type: 'doughnut',
      data: { labels, datasets: [{ data: values, backgroundColor: labels.map((_, i) => i < COLORS.length ? COLORS[i] : '#b8c8c0'), borderColor: '#fff', borderWidth: 3, hoverOffset: 8 }] },
      options: {
        maintainAspectRatio: false,
        cutout: '62%',
        plugins: {
          legend: { position: 'bottom', labels: { usePointStyle: true, boxWidth: 8, padding: 13, font: { size: 10 } } },
          tooltip: { callbacks: { label: ctx => ` ${ctx.label}: ${nf.format(ctx.raw)} (${stats.total ? pf1.format(ctx.raw / stats.total) : '0,0%'})` } }
        }
      }
    });

    const top1Share = stats.top && stats.total ? stats.top.count / stats.total : 0;
    el('share-metrics').innerHTML = `<div><span>Maior curso</span><strong>${stats.total ? pf1.format(top1Share) : '—'}</strong></div><div><span>Demais após Top 5</span><strong>${stats.total ? pf1.format(1 - stats.top5Share) : '—'}</strong></div>`;
  }

  function renderPareto(stats) {
    const rows = stats.sorted.filter(item => item.count > 0);
    let cumulative = 0;
    const cumulativeShares = rows.map(item => {
      cumulative += item.count;
      return stats.total ? cumulative / stats.total : 0;
    });
    replaceChart('pareto', 'pareto-chart', {
      type: 'bar',
      data: {
        labels: rows.map(item => shortCourseName(item.name, 23)),
        datasets: [
          { type: 'bar', label: 'Concluintes', data: rows.map(item => item.count), backgroundColor: rows.map((_, i) => cumulativeShares[i] <= .8 ? '#02744f' : '#a6d3c1'), borderRadius: 4, yAxisID: 'y', order: 2 },
          { type: 'line', label: 'Acumulado', data: cumulativeShares, borderColor: '#f07f3d', backgroundColor: '#f07f3d', pointRadius: 3, pointHoverRadius: 5, borderWidth: 3, tension: .25, yAxisID: 'y1', order: 1 },
          { type: 'line', label: 'Referência de 80%', data: rows.map(() => .8), borderColor: '#b75263', borderDash: [7, 6], pointRadius: 0, borderWidth: 1.5, yAxisID: 'y1', order: 0 }
        ]
      },
      options: {
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        plugins: {
          legend: { position: 'bottom', labels: { usePointStyle: true, boxWidth: 8 } },
          tooltip: { callbacks: {
            label: ctx => ctx.dataset.yAxisID === 'y1' ? ` ${ctx.dataset.label}: ${pf1.format(ctx.raw)}` : ` Concluintes: ${nf.format(ctx.raw)}`
          } }
        },
        scales: {
          x: { grid: { display: false }, ticks: { color: '#5e7067', maxRotation: 55, minRotation: 35, autoSkip: false, font: { size: 9 } } },
          y: { beginAtZero: true, title: { display: true, text: 'Concluintes' }, grid: { color: '#e8efeb' }, ticks: { precision: 0 } },
          y1: { beginAtZero: true, max: 1, position: 'right', title: { display: true, text: 'Percentual acumulado' }, grid: { drawOnChartArea: false }, ticks: { callback: value => `${Math.round(value * 100)}%` } }
        }
      }
    });
  }

  function renderDistribution(data) {
    const bins = [
      { label: 'Sem concluintes', test: value => value === 0 },
      { label: '1–49', test: value => value >= 1 && value <= 49 },
      { label: '50–99', test: value => value >= 50 && value <= 99 },
      { label: '100–199', test: value => value >= 100 && value <= 199 },
      { label: '200–299', test: value => value >= 200 && value <= 299 },
      { label: '300 ou mais', test: value => value >= 300 }
    ];
    const counts = bins.map(bin => data.filter(item => bin.test(item.count)).length);
    replaceChart('distribution', 'distribution-chart', {
      type: 'bar',
      data: { labels: bins.map(bin => bin.label), datasets: [{ label: 'Cursos', data: counts, backgroundColor: ['#cfd9d4','#a6d3c1','#6fb99b','#02744f','#f07f3d','#41276f'], borderRadius: 7, maxBarThickness: 52 }] },
      options: {
        maintainAspectRatio: false,
        plugins: { legend: { display: false }, valueLabels: { display: true }, tooltip: { callbacks: { label: ctx => ` ${nf.format(ctx.raw)} curso(s)` } } },
        scales: { x: { grid: { display: false }, ticks: { color: '#44584e' } }, y: { beginAtZero: true, ticks: { precision: 0 }, grid: { color: '#e8efeb' }, title: { display: true, text: 'Número de cursos' } } }
      }
    });
  }

  function renderLorenz(data, stats) {
    const ordered = [...data].sort((a, b) => a.count - b.count);
    const points = [{ x: 0, y: 0 }];
    let cumulative = 0;
    if (stats.total && ordered.length) {
      ordered.forEach((item, index) => {
        cumulative += item.count;
        points.push({ x: (index + 1) / ordered.length, y: cumulative / stats.total });
      });
    }
    replaceChart('lorenz', 'lorenz-chart', {
      type: 'line',
      data: {
        datasets: [
          { label: `Curva observada · Gini ${df1.format(stats.gini)}`, data: points, parsing: false, borderColor: '#02744f', backgroundColor: 'rgba(2,116,79,.12)', fill: true, pointRadius: ordered.length <= 20 ? 3 : 0, borderWidth: 3, tension: .15 },
          { label: 'Igualdade perfeita', data: [{ x: 0, y: 0 }, { x: 1, y: 1 }], parsing: false, borderColor: '#f07f3d', borderDash: [7, 6], pointRadius: 0, borderWidth: 2 }
        ]
      },
      options: {
        maintainAspectRatio: false,
        plugins: { legend: { position: 'bottom', labels: { usePointStyle: true, boxWidth: 8 } }, tooltip: { callbacks: { label: ctx => ` ${ctx.dataset.label}: ${pf1.format(ctx.parsed.y)}` } } },
        scales: {
          x: { type: 'linear', min: 0, max: 1, title: { display: true, text: 'Percentual acumulado de cursos' }, ticks: { callback: value => `${Math.round(value * 100)}%` }, grid: { color: '#e8efeb' } },
          y: { min: 0, max: 1, title: { display: true, text: 'Percentual acumulado de concluintes' }, ticks: { callback: value => `${Math.round(value * 100)}%` }, grid: { color: '#e8efeb' } }
        }
      }
    });
  }

  function renderInsights(data, stats) {
    const skewText = stats.meanActive > stats.medianActive * 1.15 ? 'A média supera a mediana, sinal de uma cauda puxada pelos cursos maiores.' : 'Média e mediana estão relativamente próximas no recorte.';
    const giniLabel = stats.gini < .25 ? 'baixa' : stats.gini < .45 ? 'moderada' : stats.gini < .60 ? 'alta' : 'muito alta';
    const quartileText = stats.active ? `Metade dos cursos ativos está aproximadamente entre ${df1.format(stats.q1)} e ${df1.format(stats.q3)} concluintes.` : 'Não há cursos ativos no recorte.';
    const cards = [
      { number: stats.total ? df1.format(stats.gini) : '—', title: `Concentração ${giniLabel}`, text: 'Índice de Gini adaptado à distribuição de concluintes entre os cursos: 0 indica igualdade e 1 concentração máxima.' },
      { number: stats.active ? pf1.format(stats.cv) : '—', title: 'Coeficiente de variação', text: `${skewText} O indicador compara o desvio-padrão com a média dos cursos ativos.` },
      { number: stats.active ? `${df1.format(stats.q1)}–${df1.format(stats.q3)}` : '—', title: 'Intervalo interquartil', text: quartileText },
      { number: nf.format(stats.zero), title: 'Cursos sem concluintes', text: stats.zero ? `${pf1.format(data.length ? stats.zero / data.length : 0)} dos registros do recorte têm valor zero e permanecem visíveis para análise.` : 'Todos os cursos do recorte possuem concluintes.' }
    ];
    el('insight-grid').innerHTML = cards.map(card => `<article class="insight"><div class="insight-number">${esc(card.number)}</div><h3>${esc(card.title)}</h3><p>${esc(card.text)}</p></article>`).join('');
  }

  function renderTable(data, stats) {
    const total = stats.total;
    let cumulative = 0;
    const baseRows = stats.sorted.map((item, index) => {
      cumulative += item.count;
      return {
        ...item,
        rank: index + 1,
        share: total ? item.count / total : 0,
        cumulative: total ? cumulative / total : 0,
        band: volumeBand(item.count, stats)
      };
    });
    const rows = [...baseRows].sort((a, b) => compareRows(a, b, state.tableSort.key, state.tableSort.dir));

    el('table-summary').innerHTML = `<strong>${nf.format(rows.length)}</strong> registro(s) · total de <strong>${nf.format(total)}</strong> concluintes · ordenação por <strong>${esc(sortLabel(state.tableSort.key))}</strong> (${state.tableSort.dir === 'asc' ? 'crescente' : 'decrescente'}).`;
    el('data-body').innerHTML = rows.length ? rows.map(row => `
      <tr>
        <td class="rank">${nf.format(row.rank)}</td>
        <td class="codes">${esc(row.codes.join(', '))}</td>
        <td class="course-name">${esc(toTitleCase(row.name))}</td>
        <td class="num">${nf.format(row.count)}</td>
        <td class="num">${total ? pf1.format(row.share) : '—'}</td>
        <td class="num">${total ? pf1.format(row.cumulative) : '—'}</td>
        <td><span class="tag ${row.band.className}">${esc(row.band.label)}</span></td>
      </tr>`).join('') : '<tr class="empty-row"><td colspan="7">Nenhum registro corresponde aos filtros atuais.</td></tr>';
  }

  function exportCsv() {
    const data = getFilteredData();
    const stats = computeStats(data);
    let cumulative = 0;
    const rows = stats.sorted.map((item, index) => {
      cumulative += item.count;
      return [
        index + 1,
        item.codes.join(', '),
        toTitleCase(item.name),
        item.count,
        stats.total ? (item.count / stats.total * 100).toFixed(2).replace('.', ',') + '%' : '',
        stats.total ? (cumulative / stats.total * 100).toFixed(2).replace('.', ',') + '%' : '',
        volumeBand(item.count, stats).label
      ];
    });
    const header = ['Posição','Código(s)','Curso','Concluintes','Participação','Acumulado','Faixa'];
    const csv = '\ufeff' + [header, ...rows].map(row => row.map(csvCell).join(';')).join('\r\n');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `concluintes-uniceplac-${new Date().toISOString().slice(0,10)}.csv`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  }

  function replaceChart(key, canvasId, config) {
    if (state.charts[key]) state.charts[key].destroy();
    state.charts[key] = new Chart(el(canvasId), config);
  }

  function registerChartPlugins() {
    if (!window.Chart) return;
    Chart.defaults.font.family = '"Segoe UI", Roboto, Helvetica, Arial, sans-serif';
    Chart.defaults.color = '#5e7067';
    Chart.defaults.animation.duration = 450;
    Chart.register({
      id: 'valueLabels',
      afterDatasetsDraw(chart, _args, options) {
        if (!options || !options.display || !chart.data.datasets.length) return;
        const dataset = chart.data.datasets[0];
        const meta = chart.getDatasetMeta(0);
        const ctx = chart.ctx;
        ctx.save();
        ctx.fillStyle = '#365046';
        ctx.font = '700 11px "Segoe UI", sans-serif';
        ctx.textBaseline = 'middle';
        meta.data.forEach((element, index) => {
          const value = dataset.data[index];
          if (!Number.isFinite(Number(value))) return;
          const pos = element.tooltipPosition();
          const horizontal = chart.options.indexAxis === 'y';
          if (horizontal) {
            ctx.textAlign = 'left';
            ctx.fillText(nf.format(value), pos.x + 7, pos.y);
          } else {
            ctx.textAlign = 'center';
            ctx.textBaseline = 'bottom';
            ctx.fillText(nf.format(value), pos.x, pos.y - 5);
          }
        });
        ctx.restore();
      }
    });
    Chart.register({
      id: 'emptyState',
      afterDraw(chart) {
        const hasData = chart.data.datasets.some(ds => Array.isArray(ds.data) && ds.data.length > 0);
        if (hasData) return;
        const { ctx, chartArea } = chart;
        if (!chartArea) return;
        ctx.save();
        ctx.fillStyle = '#6b7b73';
        ctx.font = '600 13px "Segoe UI", sans-serif';
        ctx.textAlign = 'center';
        ctx.fillText('Sem dados positivos para este recorte', (chartArea.left + chartArea.right) / 2, (chartArea.top + chartArea.bottom) / 2);
        ctx.restore();
      }
    });
  }

  function volumeBand(value, stats) {
    if (value === 0) return { label: 'Sem concluintes', className: 'tag-zero', order: 0 };
    if (stats.active <= 1) return { label: 'Ativo', className: 'tag-medium', order: 2 };
    if (value >= stats.q3) return { label: 'Muito alto', className: 'tag-very-high', order: 4 };
    if (value >= stats.medianActive) return { label: 'Alto', className: 'tag-high', order: 3 };
    if (value >= stats.q1) return { label: 'Moderado', className: 'tag-medium', order: 2 };
    return { label: 'Baixo', className: 'tag-low', order: 1 };
  }

  function compareRows(a, b, key, dir) {
    const factor = dir === 'asc' ? 1 : -1;
    let av = a[key], bv = b[key];
    if (key === 'band') { av = a.band.order; bv = b.band.order; }
    if (key === 'codes') { av = a.codes.join(', '); bv = b.codes.join(', '); }
    if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * factor || a.name.localeCompare(b.name, 'pt-BR');
    return String(av).localeCompare(String(bv), 'pt-BR', { numeric: true }) * factor;
  }

  function sortLabel(key) {
    return ({ rank:'posição', codes:'código', name:'curso', count:'concluintes', share:'participação', cumulative:'acumulado', band:'faixa' })[key] || key;
  }

  function showNotice(message, type = '') {
    const node = el('notice');
    node.hidden = false;
    node.className = `notice ${type}`.trim();
    node.innerHTML = message;
  }

  function showLoader(text) {
    const loader = el('loader');
    loader.classList.remove('hidden');
    const span = loader.querySelector('span');
    if (span) span.textContent = text;
  }

  function hideLoader() { el('loader').classList.add('hidden'); }

  function cleanCourseName(value) {
    if (value === null || value === undefined) return '';
    return String(value).replace(/\s+/g, ' ').trim();
  }

  function cleanCode(value) {
    if (value === null || value === undefined || value === '') return '';
    if (typeof value === 'number' && Number.isInteger(value)) return String(value);
    return String(value).replace(/\.0$/, '').trim();
  }

  function normalizeText(value) {
    return String(value ?? '')
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/\s+/g, ' ').trim().toUpperCase();
  }

  function toNumber(value) {
    if (typeof value === 'number') return value;
    if (value === null || value === undefined || value === '') return NaN;
    const text = String(value).trim().replace(/\./g, '').replace(',', '.');
    return Number(text);
  }

  function lastFinite(row) {
    for (let i = row.length - 1; i >= 0; i--) {
      const value = toNumber(row[i]);
      if (Number.isFinite(value)) return value;
    }
    return NaN;
  }

  function shortCourseName(name, max = 28) {
    const stripped = String(name)
      .replace(/^CURSO SUPERIOR DE TECNOLOGIA EM\s+/i, '')
      .replace(/^CURSO SUPERIOR TECNOL[ÓO]GICO EM\s+/i, '')
      .replace(/^CURSO SUPERIOR TECNOLOGIA EM\s+/i, '')
      .replace(/^CURSO SUPERIOR\s+EM\s+/i, '')
      .replace(/^CURSO DE\s+/i, '')
      .replace(/^CURSO\s+/i, '');
    const titled = toTitleCase(stripped);
    return titled.length > max ? titled.slice(0, max - 1).trimEnd() + '…' : titled;
  }

  function toTitleCase(text) {
    const lowerWords = new Set(['de','da','do','das','dos','e','em']);
    return String(text).toLocaleLowerCase('pt-BR').split(' ').map((word, index) => {
      if (index > 0 && lowerWords.has(word)) return word;
      if (/^(ads|ti)$/i.test(word)) return word.toUpperCase();
      return word.charAt(0).toLocaleUpperCase('pt-BR') + word.slice(1);
    }).join(' ');
  }

  function sum(values) { return values.reduce((total, value) => total + Number(value || 0), 0); }

  function quantile(sortedValues, q) {
    if (!sortedValues.length) return 0;
    const pos = (sortedValues.length - 1) * q;
    const base = Math.floor(pos);
    const rest = pos - base;
    return sortedValues[base + 1] !== undefined ? sortedValues[base] + rest * (sortedValues[base + 1] - sortedValues[base]) : sortedValues[base];
  }

  function standardDeviation(values) {
    if (!values.length) return 0;
    const mean = sum(values) / values.length;
    return Math.sqrt(sum(values.map(value => (value - mean) ** 2)) / values.length);
  }

  function gini(values) {
    const sorted = values.map(Number).filter(value => Number.isFinite(value) && value >= 0).sort((a, b) => a - b);
    const total = sum(sorted);
    if (!sorted.length || total === 0) return 0;
    const weighted = sorted.reduce((acc, value, index) => acc + (index + 1) * value, 0);
    return (2 * weighted) / (sorted.length * total) - (sorted.length + 1) / sorted.length;
  }

  function csvCell(value) {
    const text = String(value ?? '');
    return /[;"\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
  }

  function esc(value) {
    return String(value ?? '').replace(/[&<>'"]/g, char => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', "'":'&#39;', '"':'&quot;' })[char]);
  }
})();
