let A = null;

const $ = selector => document.querySelector(selector);
const esc = value => String(value ?? '').replace(/[&<>"']/g, char => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[char]));
const fmt = value => new Intl.NumberFormat('pt-BR').format(value);
const pct = (value, digits = 1) => new Intl.NumberFormat('pt-BR', { style:'percent', maximumFractionDigits:digits }).format(value);
const numberLabel = number => String(number).padStart(2, '0');

function card(label, value, note) {
  return `<article class="card"><div class="label">${label}</div><div class="value">${value}</div><div class="note">${note}</div></article>`;
}

function panel(title, caption, body, cls = '') {
  return `<article class="panel ${cls}"><div class="panel-head"><h2>${title}</h2><span class="caption">${caption}</span></div>${body}</article>`;
}

function barSvg(items, options = {}) {
  if (!items.length) return '<div class="empty">Nenhum registro.</div>';
  const width = 760, height = Math.max(260, items.length * 28 + 66), left = 150, right = 42, top = 28, bottom = 34;
  const max = Math.max(...items.map(item => Number(item.value)), 1);
  const barHeight = Math.min(22, (height - top - bottom) / items.length - 5);
  const rows = items.map((item, index) => {
    const y = top + index * ((height - top - bottom) / items.length);
    const widthValue = (Number(item.value) / max) * (width - left - right);
    return `<text x="${left - 10}" y="${y + barHeight * .78}" text-anchor="end" class="svg-label">${esc(item.label)}</text><rect x="${left}" y="${y}" width="${Math.max(widthValue, 2)}" height="${barHeight}" rx="5" fill="${options.color || '#158f8b'}"/><text x="${left + widthValue + 8}" y="${y + barHeight * .78}" class="svg-value">${fmt(item.value)}</text>`;
  }).join('');
  return `<svg viewBox="0 0 ${width} ${height}" role="img" aria-label="${esc(options.aria || 'gráfico de barras')}"><style>.svg-label{font:12px Inter,system-ui;fill:#526170}.svg-value{font:12px Inter,system-ui;font-weight:700;fill:#183b56}</style><line x1="${left}" y1="${top - 10}" x2="${left}" y2="${height - bottom}" stroke="#dfe5eb"/>${rows}</svg>`;
}

function lineSvg(rows, valueKey, options = {}) {
  if (!rows.length) return '<div class="empty">Nenhum registro.</div>';
  const width = 760, height = 310, left = 55, right = 25, top = 24, bottom = 46;
  const values = rows.map(row => Number(row[valueKey]));
  const min = Math.min(...values), max = Math.max(...values), span = (max - min) || 1;
  const x = index => left + index * (width - left - right) / Math.max(rows.length - 1, 1);
  const y = value => top + (max - value) / span * (height - top - bottom);
  const points = rows.map((row, index) => `${x(index)},${y(Number(row[valueKey]))}`).join(' ');
  const labels = rows.map((row, index) => index % Math.ceil(rows.length / 8) === 0 ? `<text x="${x(index)}" y="${height - 14}" text-anchor="middle" class="svg-label">${row.year}</text>` : '').join('');
  const dots = rows.map((row, index) => `<circle cx="${x(index)}" cy="${y(Number(row[valueKey]))}" r="3" fill="${options.color || '#158f8b'}"><title>${row.year}: ${Number(row[valueKey]).toLocaleString('pt-BR')}</title></circle>`).join('');
  return `<svg viewBox="0 0 ${width} ${height}" role="img" aria-label="${esc(options.aria || 'gráfico de linha')}"><style>.svg-label{font:11px Inter,system-ui;fill:#687684}</style><line x1="${left}" y1="${top}" x2="${left}" y2="${height - bottom}" stroke="#dfe5eb"/><line x1="${left}" y1="${height - bottom}" x2="${width - right}" y2="${height - bottom}" stroke="#dfe5eb"/><polyline fill="none" stroke="${options.color || '#158f8b'}" stroke-width="3" points="${points}"/>${dots}${labels}</svg>`;
}

function table(headers, rows, numeric = []) {
  if (!rows.length) return '<div class="empty">Nenhum registro.</div>';
  return `<div class="table-wrap"><table><thead><tr>${headers.map((header, index) => `<th class="${numeric.includes(index) ? 'num' : ''}">${esc(header)}</th>`).join('')}</tr></thead><tbody>${rows.map(row => `<tr>${row.map((cell, index) => `<td class="${numeric.includes(index) ? 'num' : ''}">${cell}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
}

function renderOverview(windowSize) {
  const top = A.insights.most_frequent, low = A.insights.least_frequent, gap = A.insights.largest_current_gap, shapes = A.draw_shapes, last = A.last_draw;
  const recent = A.recent[String(windowSize)];
  const topItems = recent.top.map(item => ({ label:numberLabel(item.number), value:item.count }));
  const pairItems = A.top_pairs.slice(0, 10).map(item => ({ label:item.combo, value:item.count }));
  const cards = [
    card('Concursos', fmt(A.contests), `${A.first_date} a ${A.last_date}`),
    card('Média da soma', shapes.sum.mean.toLocaleString('pt-BR'), `mediana ${shapes.sum.median}`),
    card('Mais frequente', numberLabel(top.number), `${fmt(top.count)} aparições`),
    card('Menos frequente', numberLabel(low.number), `${fmt(low.count)} aparições`),
    card('Maior atraso atual', numberLabel(gap.number), `${gap.current} concursos`),
  ].join('');
  const panels = [
    panel('Top 10 · últimos ' + windowSize, 'ocorrências na janela', '<div class="chart">' + barSvg(topItems, { color:'#158f8b', aria:'top dezenas na janela recente' }) + '</div>'),
    panel('Pares mais repetidos', 'subcombinações de 2 dezenas', '<div class="chart">' + barSvg(pairItems, { color:'#e47a44', aria:'pares mais repetidos' }) + '</div>'),
    panel('Progressão da soma média', 'média anual', '<div class="chart">' + lineSvg(A.annual, 'avg_sum', { color:'#183b56', aria:'soma média anual' }) + '</div>', 'wide'),
    panel('Distribuição de ímpares', 'quantidade de ímpares por concurso', '<div class="chart">' + barSvg(shapes.odd_counts.map(item => ({ label:String(item.value), value:item.count })), { color:'#70ad47' }) + '</div>'),
    panel('Combinações repetidas', 'quantidade de combinações distintas repetidas', '<div class="chart">' + barSvg(Object.values(A.combinations).map(item => ({ label:item.size + ' dezenas', value:item.repeated_distinct })), { color:'#5b9bd5' }) + '</div>'),
  ].join('');
  $('#overview').innerHTML = `<div class="cards">${cards}</div><div class="notice">Último concurso: <strong>${last.contest}</strong> · ${last.date} · ${last.balls.map(numberLabel).join(' · ')}.<br />As frequências e atrasos são históricos. Eles ajudam a descrever a base, mas não alteram a probabilidade matemática do próximo sorteio.</div><div class="grid">${panels}</div>`;
}

function renderFrequency(windowSize) {
  const recent = A.recent[String(windowSize)];
  const rows = A.frequency.map(item => [String(item.rank), numberLabel(item.number), fmt(item.count), pct(item.inclusion_rate, 2), `${item.ci_low.toLocaleString('pt-BR')}%–${item.ci_high.toLocaleString('pt-BR')}%`, String(item.last_contest ?? '—'), String(item.current_gap), String(item.longest_gap), item.difference_from_expected.toLocaleString('pt-BR'), item.count >= A.insights.expected_frequency ? '<span class="pill">acima</span>' : '<span class="pill orange">abaixo</span>']);
  const panels = [
    panel('Top 10 · últimos ' + windowSize, 'janela selecionada', '<div class="chart">' + barSvg(recent.top.map(item => ({ label:numberLabel(item.number), value:item.count })), { color:'#158f8b' }) + '</div>'),
    panel('Menos frequentes na janela', 'a mesma janela', '<div class="chart">' + barSvg([...recent.bottom].reverse().map(item => ({ label:numberLabel(item.number), value:item.count })), { color:'#e47a44' }) + '</div>'),
  ].join('');
  $('#frequency').innerHTML = `<div class="grid">${panels}</div>${panel('Ranking histórico completo', 'base teórica: 10% por concurso; intervalo de 95% exibido', table(['Rank','Dezena','Aparições','Taxa por concurso','IC 95%','Último concurso','Atraso atual','Maior intervalo','Diferença da média','Leitura'], rows, [0,2,3,5,6,7,8]))}`;
}

function renderComboSize(size) {
  const item = A.combinations[String(size)];
  const rows = item.top.map((combo, index) => [String(index + 1), `<strong>${esc(combo.combo)}</strong>`, fmt(combo.count), String(combo.first_contest), String(combo.last_contest), combo.first_date, combo.last_date]);
  $('#comboView').innerHTML = `<div class="cards">${card('Tamanho', `${size} dezenas`, 'subcombinação')}${card('Distintas repetidas', fmt(item.repeated_distinct), 'apareceram em mais de um concurso')}${card('Repetições extras', fmt(item.extra_repetitions), 'além da primeira aparição')}${card('Máximo', fmt(item.max_count), 'vezes para uma mesma combinação')}${card('Observações', fmt(item.total_observations), 'combinações contadas')}</div>${size === 6 && item.repeated_distinct === 0 ? '<div class="notice">Nenhum conjunto exato de 6 dezenas se repetiu na base.</div>' : ''}${panel('Top repetições · ' + size + ' dezenas', 'ordenado por ocorrências', table(['Rank','Combinação','Ocorrências','Primeiro concurso','Último concurso','Primeira data','Última data'], rows, [0,2,3,4]))}`;
}

function renderCombos() {
  const buttons = [2,3,4,5,6].map(size => `<button class="combo-tab ${size === 2 ? 'active' : ''}" data-size="${size}">${size} dezenas</button>`).join('');
  const pairPanel = panel('Pares líderes', 'mais frequentes', '<div class="chart">' + barSvg(A.top_pairs.slice(0, 15).map(item => ({ label:item.combo, value:item.count })), { color:'#e47a44' }) + '</div>');
  const triplePanel = panel('Trincas líderes', 'mais frequentes', '<div class="chart">' + barSvg(A.top_triples.slice(0, 15).map(item => ({ label:item.combo, value:item.count })), { color:'#5b9bd5' }) + '</div>');
  $('#combos').innerHTML = `<div class="panel"><div class="panel-head"><h2>Repetições de subcombinações</h2><span class="caption">uma combinação conta quando aparece dentro de concursos diferentes</span></div><div class="controls combo-controls">${buttons}</div><div id="comboView"></div></div><div class="grid"><div class="panel">${pairPanel}</div><div class="panel">${triplePanel}</div></div>`;
  document.querySelectorAll('.combo-tab').forEach(button => button.addEventListener('click', () => { document.querySelectorAll('.combo-tab').forEach(item => item.classList.remove('active')); button.classList.add('active'); renderComboSize(Number(button.dataset.size)); }));
  renderComboSize(2);
}

function renderProgression() {
  const rows = A.annual.map(item => [String(item.year), fmt(item.contests), item.avg_sum.toLocaleString('pt-BR'), String(item.median_sum), item.avg_odd.toLocaleString('pt-BR'), pct(item.pct_consecutive), item.avg_repeat.toLocaleString('pt-BR'), String(item.number_10), String(item.cumulative_10), numberLabel(item.top_number), String(item.top_count)]);
  const panels = [
    panel('Soma média por ano', 'valor médio das seis dezenas', '<div class="chart">' + lineSvg(A.annual, 'avg_sum', { color:'#183b56' }) + '</div>'),
    panel('Aparições da dezena 10', 'por ano', '<div class="chart">' + lineSvg(A.annual, 'number_10', { color:'#e47a44' }) + '</div>'),
    panel('Evolução anual', 'somas, paridade, consecutivos e repetição', table(['Ano','Concursos','Média soma','Mediana soma','Média ímpares','% consecutivos','Média repetição','Aparições 10','Acumulado 10','Líder','Contagem líder'], rows, [0,1,2,3,4,5,6,7,8,9,10]), 'wide'),
  ].join('');
  $('#progression').innerHTML = `<div class="grid">${panels}</div>`;
}

function renderPatterns() {
  const periodHeaders = ['Período', 'Concursos', ...Array.from({ length:60 }, (_, index) => numberLabel(index + 1))];
  const periodRows = A.periods.map(period => [esc(period.period), fmt(period.contests), ...Array.from({ length:60 }, (_, index) => period.rates[String(index + 1)].toLocaleString('pt-BR'))]);
  const firstPanels = [
    panel('Distribuição das somas', 'faixas de soma das seis dezenas', '<div class="chart">' + barSvg(A.draw_shapes.sum_bins.map(item => ({ label:item.label, value:item.count })), { color:'#158f8b' }) + '</div>'),
    panel('Consecutivos entre concursos', 'quantidade de dezenas repetidas com o concurso anterior', '<div class="chart">' + barSvg(A.draw_shapes.previous_repeat_distribution.map(item => ({ label:String(item.value), value:item.count })), { color:'#e47a44' }) + '</div>'),
  ].join('');
  const secondPanels = [
    panel('Faixa 01–30', 'quantidade de dezenas baixas por concurso', '<div class="chart">' + barSvg(A.draw_shapes.low_counts.map(item => ({ label:String(item.value), value:item.count })), { color:'#5b9bd5' }) + '</div>'),
    panel('Consecutivos no mesmo concurso', 'quantidade de pares consecutivos', '<div class="chart">' + barSvg(A.draw_shapes.consecutive_counts.map(item => ({ label:String(item.value), value:item.count })), { color:'#70ad47' }) + '</div>'),
    panel('Finais 0–9', 'distribuição dos algarismos finais', '<div class="chart">' + barSvg(A.draw_shapes.ending_counts.map(item => ({ label:String(item.value), value:item.count })), { color:'#8e7cc3' }) + '</div>'),
    panel('Dezenas por faixa', '01–10 até 51–60', '<div class="chart">' + barSvg(A.draw_shapes.decade_counts.map(item => ({ label:item.label, value:item.count })), { color:'#d65f5f' }) + '</div>'),
  ].join('');
  $('#patterns').innerHTML = `<div class="grid">${firstPanels}</div><div class="grid">${secondPanels}</div>${panel('Taxa por período de 5 anos', 'aparições por 100 concursos; útil para comparar períodos com tamanhos diferentes', table(periodHeaders, periodRows, [1, ...Array.from({ length:60 }, (_, index) => index + 2)]), 'wide')}`;
}

function renderModel() {
  const model = A.model, backtest = model.backtest, frequencyByNumber = Object.fromEntries(A.frequency.map(item => [item.number, item]));
  const featureRows = model.features.slice(0, 20).map(item => { const frequency = frequencyByNumber[item.number]; return [String(item.rank), numberLabel(item.number), item.trend_score.toLocaleString('pt-BR'), `${item.overall_rate.toLocaleString('pt-BR')}%`, `${item.recent100_rate.toLocaleString('pt-BR')}%`, `${item.recent500_rate.toLocaleString('pt-BR')}%`, String(frequency.current_gap), String(frequency.longest_gap)]; });
  const cards = [
    card('Base por dezena', '10%', 'probabilidade matemática de inclusão'),
    card('Combinação exata', '1 em ' + fmt(model.baseline.exact_combo_denominator), 'um conjunto específico de 6 dezenas'),
    card('Média no backtest', backtest.mean_hits.toLocaleString('pt-BR'), 'dezenas compartilhadas por jogo'),
    card('Base aleatória', backtest.random_mean_hits.toLocaleString('pt-BR'), 'média esperada de acertos'),
    card('Diferença observada', `${backtest.difference_from_random >= 0 ? '+' : ''}${backtest.difference_from_random.toLocaleString('pt-BR')}`, 'não é evidência de vantagem futura'),
  ].join('');
  const metrics = `<dl class="metric-list"><div><dt>Concurso inicial</dt><dd>${backtest.first_contest ?? '—'}</dd></div><div><dt>Concurso final</dt><dd>${backtest.last_contest ?? '—'}</dd></div><div><dt>Modelo com 3+ dezenas</dt><dd>${pct(backtest.model_ge3)}</dd></div><div><dt>Acaso com 3+ dezenas</dt><dd>${pct(backtest.random_ge3)}</dd></div></dl><p class="legend">${esc(backtest.note)} A comparação é histórica e pode variar muito com a janela.</p>`;
  const backtestPanel = panel('Backtest walk-forward', `últimos ${fmt(backtest.checkpoints)} pontos avaliados`, metrics);
  const distributionPanel = panel('Distribuição de acertos no backtest', 'interseção entre as 6 sugeridas e o sorteio real', '<div class="chart">' + barSvg(backtest.distribution.map(item => ({ label:String(item.value), value:item.count })), { color:'#183b56' }) + '</div>');
  const rankingPanel = panel('Ranking experimental de dezenas', '20 primeiras posições do índice relativo', table(['Rank','Dezena','Índice','Taxa histórica','Últimos 100','Últimos 500','Atraso atual','Maior intervalo'], featureRows, [0,1,2,3,4,5,6,7]));
  $('#model').innerHTML = `<div class="model-note"><strong>Como ler:</strong> este índice combina frequência histórica (45%), janela recente de 100 concursos (35%) e janela de 500 concursos (20%). Ele é um ranking exploratório, não uma probabilidade nem uma previsão. O backtest usa validação cronológica: cada ranking foi calculado somente com o passado disponível naquele ponto.</div><div class="cards">${cards}</div><div class="grid">${backtestPanel}${distributionPanel}</div>${rankingPanel}<div class="notice"><strong>Importante:</strong> atrasos, pares, trincas e padrões de soma são descrições do passado. Em sorteios independentes, uma dezena atrasada não fica “obrigada” a sair e um par frequente não se torna mais provável.</div>`;
}

function renderRecommendations() {
  const games = A.model.suggestions.games;
  const cards = games.map(game => `<article class="game-card"><h3>${esc(game.label)}</h3><div class="balls">${game.numbers.map(number => `<span class="ball">${numberLabel(number)}</span>`).join('')}</div><div class="game-meta">Índice relativo: <strong>${game.score.toLocaleString('pt-BR')}</strong><br />Soma ${game.profile.sum} · ${game.profile.odd} ímpares · ${game.profile.low} entre 01–30 · ${game.profile.consecutive} par(es) consecutivo(s)<br />${esc(game.explanation)}</div></article>`).join('');
  $('#recommendations').innerHTML = `<article class="panel"><div class="panel-head"><h2>Sugestões de jogos para exploração</h2><span class="caption">geradas automaticamente a partir da base histórica</span></div><div class="notice">Estas combinações são cenários para você explorar, usando frequência, recência, coocorrência e um filtro estrutural. Não existe garantia de que sairão, nem aumento da probabilidade matemática: cada combinação de 6 dezenas continua tendo a mesma chance no próximo sorteio.</div><div class="game-grid">${cards}</div><p class="legend">O “índice relativo” serve apenas para ordenar as sugestões dentro deste dashboard. Não deve ser interpretado como percentual de chance. Use as sugestões com responsabilidade e nunca aposte além do que pode perder.</p></article>`;
}

function activate(section) {
  document.querySelectorAll('.section').forEach(item => item.classList.toggle('active', item.id === section));
  document.querySelectorAll('.tab').forEach(item => item.classList.toggle('active', item.dataset.section === section));
}

function renderAll() {
  const windowSize = Number($('#windowSelect').value);
  $('#sourceInfo').innerHTML = `Fonte: <strong>${esc(A.source)}</strong><br />Concursos ${A.first_contest} a ${A.last_contest} · ${A.first_date} a ${A.last_date}`;
  renderOverview(windowSize); renderFrequency(windowSize); renderCombos(); renderProgression(); renderPatterns(); renderModel(); renderRecommendations();
}

async function loadAnalysis() {
  const response = await fetch('/api/analysis', { cache:'no-store' });
  if (!response.ok) throw new Error('Não foi possível carregar a análise.');
  A = await response.json();
  renderAll();
}

document.querySelectorAll('.tab').forEach(button => button.addEventListener('click', () => activate(button.dataset.section)));
$('#windowSelect').addEventListener('change', event => { const windowSize = Number(event.target.value); renderOverview(windowSize); renderFrequency(windowSize); });
$('#uploadForm').addEventListener('submit', async event => {
  event.preventDefault();
  const input = $('#fileInput'), button = $('#uploadButton'), status = $('#uploadStatus');
  if (!input.files.length) return;
  button.disabled = true; status.textContent = 'Enviando e recalculando…';
  try {
    const response = await fetch('/api/upload', { method:'POST', body:new FormData(event.currentTarget) });
    const result = await response.json();
    if (!response.ok || !result.ok) throw new Error(result.error || 'Falha no upload.');
    A = result.analysis; renderAll(); status.textContent = `Atualizado: ${fmt(A.contests)} concursos analisados.`;
    input.value = '';
  } catch (error) {
    status.textContent = `Erro: ${error.message}`;
  } finally {
    button.disabled = false;
  }
});

loadAnalysis().catch(error => { $('#sourceInfo').textContent = `Erro ao carregar: ${error.message}`; });
