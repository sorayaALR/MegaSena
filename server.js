const fs = require('fs');
const path = require('path');
const http = require('http');
const { exec } = require('child_process');
const XLSX = require('xlsx');

const ROOT = __dirname;
const DEFAULT_SOURCE = path.join(ROOT, 'Mega-Sena.xlsx');
const DATA_DIR = path.join(ROOT, 'data');
const UPLOADED_SOURCE = path.join(DATA_DIR, 'Mega-Sena.xlsx');
const PUBLIC_DIR = path.join(ROOT, 'public');
const MAX_UPLOAD_BYTES = 20 * 1024 * 1024;

function round(value, digits = 3) {
  const factor = 10 ** digits;
  return Math.round(value * factor) / factor;
}

function mean(values) {
  return values.length ? values.reduce((sum, value) => sum + value, 0) / values.length : 0;
}

function median(values) {
  if (!values.length) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  const middle = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2;
}

function populationStd(values) {
  if (!values.length) return 0;
  const average = mean(values);
  return Math.sqrt(mean(values.map(value => (value - average) ** 2)));
}

function combinationCount(n, k) {
  if (k < 0 || k > n) return 0;
  let result = 1;
  for (let i = 1; i <= k; i += 1) result = result * (n - k + i) / i;
  return Math.round(result);
}

function combinations(values, size) {
  const output = [];
  function visit(start, chosen) {
    if (chosen.length === size) {
      output.push([...chosen]);
      return;
    }
    for (let index = start; index <= values.length - (size - chosen.length); index += 1) {
      chosen.push(values[index]);
      visit(index + 1, chosen);
      chosen.pop();
    }
  }
  visit(0, []);
  return output;
}

function comboKey(combo) {
  return combo.map(number => String(number).padStart(2, '0')).join('-');
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value;
  if (typeof value === 'object' && value && value.result instanceof Date) return value.result;
  if (typeof value === 'number') {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed) return new Date(Date.UTC(parsed.y, parsed.m - 1, parsed.d));
  }
  if (typeof value === 'string') {
    const match = value.trim().match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);
    if (match) return new Date(Date.UTC(Number(match[3]), Number(match[2]) - 1, Number(match[1])));
    const iso = new Date(value);
    if (!Number.isNaN(iso.getTime())) return iso;
  }
  return null;
}

function formatDate(date) {
  if (!date) return '—';
  return new Intl.DateTimeFormat('pt-BR', { timeZone: 'UTC' }).format(date);
}

function readDraws(buffer) {
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: true, cellNF: false });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  if (!sheet) throw new Error('A planilha não possui uma aba válida.');
  // Algumas cópias da base declaram um !ref incompleto (A1:T1), mas possuem
  // células reais nas linhas seguintes. Por isso percorremos as células, e
  // não apenas o intervalo declarado pelo XML da aba.
  const rowsByNumber = new Map();
  for (const [address, cell] of Object.entries(sheet)) {
    if (address.startsWith('!')) continue;
    const coordinate = XLSX.utils.decode_cell(address);
    if (coordinate.r < 1 || coordinate.c > 7) continue;
    if (!rowsByNumber.has(coordinate.r)) rowsByNumber.set(coordinate.r, []);
    rowsByNumber.get(coordinate.r)[coordinate.c] = cell.v;
  }
  const draws = [];
  for (const row of [...rowsByNumber.entries()].sort((a, b) => a[0] - b[0]).map(entry => entry[1])) {
    const contest = Number(row[0]);
    const balls = row.slice(2, 8).map(Number);
    if (!Number.isInteger(contest) || balls.length !== 6 || balls.some(number => !Number.isInteger(number) || number < 1 || number > 60)) continue;
    if (new Set(balls).size !== 6) continue;
    draws.push({
      contest,
      date: parseDate(row[1]),
      balls: [...balls].sort((a, b) => a - b),
    });
  }
  draws.sort((a, b) => a.contest - b.contest);
  if (!draws.length) throw new Error('Nenhum concurso válido foi encontrado. Verifique se as seis dezenas estão nas colunas C:H.');
  return draws;
}

function wilsonInterval(successes, trials, z = 1.96) {
  if (!trials) return [0, 0];
  const p = successes / trials;
  const denominator = 1 + z * z / trials;
  const center = (p + z * z / (2 * trials)) / denominator;
  const margin = z * Math.sqrt((p * (1 - p) + z * z / (4 * trials)) / trials) / denominator;
  return [Math.max(0, center - margin), Math.min(1, center + margin)];
}

function gapMetrics(draws) {
  const positions = new Map();
  for (let number = 1; number <= 60; number += 1) positions.set(number, []);
  draws.forEach((draw, index) => draw.balls.forEach(number => positions.get(number).push(index)));
  const metrics = {};
  for (let number = 1; number <= 60; number += 1) {
    const indexes = positions.get(number);
    const current = indexes.length ? draws.length - 1 - indexes[indexes.length - 1] : draws.length;
    let longest = 0;
    let previous = -1;
    for (const position of [...indexes, draws.length]) {
      longest = Math.max(longest, position - previous - 1);
      previous = position;
    }
    metrics[number] = { current, longest, last_contest: draws[indexes[indexes.length - 1]]?.contest || null };
  }
  return metrics;
}

function combinationAnalysis(draws) {
  const result = {};
  for (let size = 2; size <= 6; size += 1) {
    const counter = new Map();
    const locations = new Map();
    for (const [index, draw] of draws.entries()) {
      for (const combo of combinations(draw.balls, size)) {
        const key = comboKey(combo);
        counter.set(key, (counter.get(key) || 0) + 1);
        if (!locations.has(key)) locations.set(key, []);
        locations.get(key).push(index);
      }
    }
    const sorted = [...counter.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
    const repeated = sorted.filter(([, count]) => count > 1);
    const top = repeated.slice(0, 40).map(([key, count]) => {
      const indexes = locations.get(key);
      return {
        combo: key,
        count,
        first_contest: draws[indexes[0]].contest,
        last_contest: draws[indexes[indexes.length - 1]].contest,
        first_date: formatDate(draws[indexes[0]].date),
        last_date: formatDate(draws[indexes[indexes.length - 1]].date),
      };
    });
    result[size] = {
      size,
      total_observations: draws.length * combinationCount(6, size),
      distinct: counter.size,
      repeated_distinct: repeated.length,
      extra_repetitions: repeated.reduce((sum, [, count]) => sum + count - 1, 0),
      max_count: sorted.length ? sorted[0][1] : 0,
      top,
    };
  }
  return result;
}

function numberFeatureScores(draws) {
  const n = draws.length;
  const overall = new Map();
  const recent100Draws = draws.slice(-Math.min(100, n));
  const recent500Draws = draws.slice(-Math.min(500, n));
  const recent100 = new Map();
  const recent500 = new Map();
  for (let number = 1; number <= 60; number += 1) {
    overall.set(number, 0); recent100.set(number, 0); recent500.set(number, 0);
  }
  for (const draw of draws) for (const number of draw.balls) overall.set(number, overall.get(number) + 1);
  for (const draw of recent100Draws) for (const number of draw.balls) recent100.set(number, recent100.get(number) + 1);
  for (const draw of recent500Draws) for (const number of draw.balls) recent500.set(number, recent500.get(number) + 1);
  const rows = [];
  for (let number = 1; number <= 60; number += 1) {
    const overallRate = overall.get(number) / n * 100;
    const recent100Rate = recent100.get(number) / recent100Draws.length * 100;
    const recent500Rate = recent500.get(number) / recent500Draws.length * 100;
    const trendScore = 100 * (0.45 * overallRate / 10 + 0.35 * recent100Rate / 10 + 0.20 * recent500Rate / 10);
    const recentScore = 100 * (0.20 * overallRate / 10 + 0.60 * recent100Rate / 10 + 0.20 * recent500Rate / 10);
    rows.push({ number, overall_rate: round(overallRate), recent100_rate: round(recent100Rate), recent500_rate: round(recent500Rate), trend_score: round(trendScore), recent_score: round(recentScore) });
  }
  rows.sort((a, b) => b.trend_score - a.trend_score || a.number - b.number);
  rows.forEach((row, index) => { row.rank = index + 1; });
  return rows;
}

function walkForwardBacktest(draws) {
  const start = Math.max(200, draws.length - 600);
  const available = [];
  for (let index = start; index < draws.length; index += 1) available.push(index);
  const step = Math.max(1, Math.ceil(available.length / 120));
  const checkpoints = available.filter((_, index) => index % step === 0);
  const distribution = Array(7).fill(0);
  const hits = [];
  for (const index of checkpoints) {
    const ranked = numberFeatureScores(draws.slice(0, index));
    const chosen = new Set(ranked.slice(0, 6).map(row => row.number));
    const actual = new Set(draws[index].balls);
    const hitCount = [...chosen].filter(number => actual.has(number)).length;
    distribution[hitCount] += 1;
    hits.push(hitCount);
  }
  const totalCombinations = combinationCount(60, 6);
  const randomGe3 = [3, 4, 5, 6].reduce((sum, k) => sum + combinationCount(6, k) * combinationCount(54, 6 - k), 0) / totalCombinations;
  return {
    checkpoints: checkpoints.length,
    first_contest: checkpoints.length ? draws[checkpoints[0]].contest : null,
    last_contest: checkpoints.length ? draws[checkpoints[checkpoints.length - 1]].contest : null,
    mean_hits: round(mean(hits), 4),
    random_mean_hits: 0.6,
    difference_from_random: round(mean(hits) - 0.6, 4),
    model_ge3: round(hits.length ? hits.filter(value => value >= 3).length / hits.length : 0, 4),
    random_ge3: round(randomGe3, 4),
    distribution: distribution.map((count, value) => ({ value, count })),
    note: 'Backtest walk-forward: em cada ponto, o ranking usa somente concursos anteriores.',
  };
}

function suggestionProfile(combo, drawShapes, pairStrength, tripleStrength) {
  const odd = combo.filter(number => number % 2).length;
  const low = combo.filter(number => number <= 30).length;
  const total = combo.reduce((sum, number) => sum + number, 0);
  const consecutive = combo.slice(1).filter((number, index) => number === combo[index] + 1).length;
  const sumFit = Math.max(0, 1 - Math.abs(total - drawShapes.sum.mean) / (2.5 * (drawShapes.sum.std || 1)));
  const parityFit = [2, 3, 4].includes(odd) ? 1 : 0.55;
  const lowFit = [2, 3, 4].includes(low) ? 1 : 0.55;
  const structureScore = 100 * (0.45 * sumFit + 0.30 * parityFit + 0.25 * lowFit);
  const pairValues = combinations(combo, 2).map(pair => pairStrength.get(comboKey(pair)) || 1);
  const tripleValues = combinations(combo, 3).map(triple => tripleStrength.get(comboKey(triple)) || 1);
  return { sum: total, odd, low, consecutive, structure_score: round(structureScore, 2), pair_signal: round(mean(pairValues), 3), triple_signal: round(mean(tripleValues), 3) };
}

function buildSuggestions(draws, featureRows, drawShapes, gaps) {
  const scoreByNumber = new Map(featureRows.map(row => [row.number, row]));
  const ordered = featureRows.map(row => row.number);
  const overallOrdered = [...featureRows].sort((a, b) => b.overall_rate - a.overall_rate || a.number - b.number);
  const recentOrdered = [...featureRows].sort((a, b) => b.recent_score - a.recent_score || a.number - b.number);
  const pairExpected = draws.length * combinationCount(6, 2) / combinationCount(60, 2);
  const tripleExpected = draws.length * combinationCount(6, 3) / combinationCount(60, 3);
  const pairCounter = new Map();
  const tripleCounter = new Map();
  for (const draw of draws) {
    for (const pair of combinations(draw.balls, 2)) {
      const key = comboKey(pair); pairCounter.set(key, (pairCounter.get(key) || 0) + 1);
    }
    for (const triple of combinations(draw.balls, 3)) {
      const key = comboKey(triple); tripleCounter.set(key, (tripleCounter.get(key) || 0) + 1);
    }
  }
  const pairStrength = new Map([...pairCounter.entries()].map(([key, count]) => [key, (count + 1) / (pairExpected + 1)]));
  const tripleStrength = new Map([...tripleCounter.entries()].map(([key, count]) => [key, (count + 1) / (tripleExpected + 1)]));
  const candidates = new Map();
  function addCandidate(numbers) {
    const combo = [...new Set(numbers)].sort((a, b) => a - b);
    if (combo.length !== 6) return;
    const profile = suggestionProfile(combo, drawShapes, pairStrength, tripleStrength);
    const numberSignal = mean(combo.map(number => scoreByNumber.get(number).trend_score));
    const pairSignal = Math.min(profile.pair_signal / 3, 1) * 100;
    const tripleSignal = Math.min(profile.triple_signal / 3, 1) * 100;
    const score = round(0.72 * numberSignal + 0.14 * pairSignal + 0.07 * tripleSignal + 0.07 * profile.structure_score);
    candidates.set(comboKey(combo), { combo, score, profile });
  }
  addCandidate(overallOrdered.slice(0, 6).map(row => row.number));
  addCandidate(recentOrdered.slice(0, 6).map(row => row.number));
  addCandidate(ordered.slice(0, 6));
  let seed = (20261023 + draws.length) >>> 0;
  const random = () => { seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed / 4294967296; };
  const pool = ordered.slice(0, 32);
  for (let attempt = 0; attempt < 1600; attempt += 1) {
    const available = [...pool];
    const selected = [];
    for (let index = 0; index < 6; index += 1) {
      const weights = available.map(number => Math.max(scoreByNumber.get(number).trend_score, 1) ** 1.35);
      const total = weights.reduce((sum, weight) => sum + weight, 0);
      let cursor = random() * total;
      let chosenIndex = 0;
      for (let weightIndex = 0; weightIndex < weights.length; weightIndex += 1) {
        cursor -= weights[weightIndex];
        if (cursor <= 0) { chosenIndex = weightIndex; break; }
      }
      selected.push(available[chosenIndex]);
      available.splice(chosenIndex, 1);
    }
    addCandidate(selected);
  }
  const gapOrdered = Array.from({ length: 60 }, (_, index) => index + 1).sort((a, b) => gaps[b].current - gaps[a].current || a - b);
  const gapMix = [...gapOrdered.slice(0, 3), ...ordered.slice(0, 6)];
  addCandidate(gapMix.slice(0, 6));
  const rankedCandidates = [...candidates.values()].sort((a, b) => b.score - a.score || comboKey(a.combo).localeCompare(comboKey(b.combo)));
  const chosen = [];
  for (const candidate of rankedCandidates) {
    if (chosen.every(previous => candidate.combo.filter(number => previous.combo.includes(number)).length <= 4)) chosen.push(candidate);
    if (chosen.length === 5) break;
  }
  const gapCandidate = candidates.get(comboKey([...new Set(gapMix.slice(0, 6))].sort((a, b) => a - b)));
  if (gapCandidate && !chosen.some(item => comboKey(item.combo) === comboKey(gapCandidate.combo))) chosen.push(gapCandidate);
  if (chosen.length < 6) for (const candidate of rankedCandidates) {
    if (!chosen.some(item => comboKey(item.combo) === comboKey(candidate.combo))) chosen.push(candidate);
    if (chosen.length === 6) break;
  }
  const labels = ['Tendência geral', 'Momento recente', 'Pares e trincas', 'Perfil estrutural', 'Diversificação', 'Atrasos + tendência (descritivo)'];
  return chosen.slice(0, 6).map((candidate, index) => {
    const hot = candidate.combo.filter(number => scoreByNumber.get(number).rank <= 15).length;
    const delayed = candidate.combo.filter(number => gaps[number].current >= 20).length;
    return { rank: index + 1, label: labels[index], numbers: candidate.combo, score: candidate.score, profile: candidate.profile, hot_count: hot, delayed_count: delayed, explanation: `${hot} dezenas no top 15 do índice; ${delayed} com atraso atual de 20+ concursos.` };
  });
}

function buildAnalysis(draws, sourceName) {
  const n = draws.length;
  const numbers = Array.from({ length: 60 }, (_, index) => index + 1);
  const gaps = gapMetrics(draws);
  const frequency = new Map(numbers.map(number => [number, 0]));
  draws.forEach(draw => draw.balls.forEach(number => frequency.set(number, frequency.get(number) + 1)));
  const ranking = [...numbers].sort((a, b) => frequency.get(b) - frequency.get(a) || a - b);
  const bottom = [...numbers].sort((a, b) => frequency.get(a) - frequency.get(b) || a - b);
  const sums = draws.map(draw => draw.balls.reduce((sum, number) => sum + number, 0));
  const oddCounts = draws.map(draw => draw.balls.filter(number => number % 2).length);
  const lowCounts = draws.map(draw => draw.balls.filter(number => number <= 30).length);
  const consecutiveCounts = draws.map(draw => draw.balls.slice(1).filter((number, index) => number === draw.balls[index] + 1).length);
  const drawSets = draws.map(draw => new Set(draw.balls));
  const previousRepeats = draws.slice(1).map((_, index) => [...drawSets[index + 1]].filter(number => drawSets[index].has(number)).length);
  const expected = n * 6 / 60;
  const recent = {};
  for (const window of [10, 50, 100, 500]) {
    const windowDraws = draws.slice(-window);
    const counter = new Map(numbers.map(number => [number, 0]));
    windowDraws.forEach(draw => draw.balls.forEach(number => counter.set(number, counter.get(number) + 1)));
    recent[String(window)] = {
      top: [...numbers].sort((a, b) => counter.get(b) - counter.get(a) || a - b).slice(0, 10).map(number => ({ number, count: counter.get(number) })),
      bottom: [...numbers].sort((a, b) => counter.get(a) - counter.get(b) || a - b).slice(0, 10).map(number => ({ number, count: counter.get(number) })),
    };
  }
  const years = [...new Set(draws.map(draw => draw.date ? draw.date.getUTCFullYear() : null).filter(Boolean))].sort((a, b) => a - b);
  const annual = [];
  let cumulative10 = 0;
  for (const year of years) {
    const yearDraws = draws.filter(draw => draw.date && draw.date.getUTCFullYear() === year);
    const counter = new Map(numbers.map(number => [number, 0]));
    yearDraws.forEach(draw => draw.balls.forEach(number => counter.set(number, counter.get(number) + 1)));
    const yearIndexes = draws.map((draw, index) => draw.date && draw.date.getUTCFullYear() === year ? index : -1).filter(index => index >= 0);
    const previousForYear = yearIndexes.filter(index => index > 0).map(index => previousRepeats[index - 1]);
    const topNumber = [...numbers].sort((a, b) => counter.get(b) - counter.get(a) || a - b)[0];
    cumulative10 += counter.get(10);
    annual.push({
      year,
      contests: yearDraws.length,
      avg_sum: round(mean(yearDraws.map(draw => draw.balls.reduce((sum, number) => sum + number, 0)))),
      median_sum: median(yearDraws.map(draw => draw.balls.reduce((sum, number) => sum + number, 0))),
      avg_odd: round(mean(yearDraws.map(draw => draw.balls.filter(number => number % 2).length))),
      pct_consecutive: round(yearDraws.filter(draw => draw.balls.slice(1).some((number, index) => number === draw.balls[index] + 1)).length / yearDraws.length, 4),
      avg_repeat: round(mean(previousForYear), 3),
      number_10: counter.get(10),
      cumulative_10: cumulative10,
      top_number: topNumber,
      top_count: counter.get(topNumber),
    });
  }
  const sumBins = [
    ['< 100', value => value < 100], ['100-129', value => value >= 100 && value <= 129], ['130-159', value => value >= 130 && value <= 159],
    ['160-189', value => value >= 160 && value <= 189], ['190-219', value => value >= 190 && value <= 219], ['220-249', value => value >= 220 && value <= 249], ['250+', value => value >= 250],
  ];
  const firstYear = years[0] || new Date().getUTCFullYear();
  const lastYear = years[years.length - 1] || firstYear;
  const periods = [];
  for (let start = firstYear; start <= lastYear; start += 5) {
    const end = Math.min(start + 4, lastYear);
    const periodDraws = draws.filter(draw => draw.date && draw.date.getUTCFullYear() >= start && draw.date.getUTCFullYear() <= end);
    const counter = new Map(numbers.map(number => [number, 0]));
    periodDraws.forEach(draw => draw.balls.forEach(number => counter.set(number, counter.get(number) + 1)));
    periods.push({ period: `${start}-${end}`, contests: periodDraws.length, rates: Object.fromEntries(numbers.map(number => [number, round(periodDraws.length ? counter.get(number) / periodDraws.length * 100 : 0)])) });
  }
  const drawShapes = {
    sum: { mean: round(mean(sums)), median: median(sums), std: round(populationStd(sums)), min: Math.min(...sums), max: Math.max(...sums) },
    odd_counts: Array.from({ length: 7 }, (_, value) => ({ value, count: oddCounts.filter(item => item === value).length })),
    low_counts: Array.from({ length: 7 }, (_, value) => ({ value, count: lowCounts.filter(item => item === value).length })),
    consecutive_counts: Array.from({ length: Math.max(...consecutiveCounts) + 1 }, (_, value) => ({ value, count: consecutiveCounts.filter(item => item === value).length })),
    sum_bins: sumBins.map(([label, predicate]) => ({ label, count: sums.filter(predicate).length })),
    with_consecutive: consecutiveCounts.filter(value => value > 0).length,
    avg_previous_repeat: round(mean(previousRepeats), 4),
    previous_repeat_distribution: [...new Set(previousRepeats)].sort((a, b) => a - b).map(value => ({ value, count: previousRepeats.filter(item => item === value).length })),
    ending_counts: Array.from({ length: 10 }, (_, value) => ({ value, count: draws.reduce((sum, draw) => sum + draw.balls.filter(number => number % 10 === value).length, 0) })),
    decade_counts: Array.from({ length: 6 }, (_, index) => { const start = index * 10 + 1; return { label: `${String(start).padStart(2, '0')}-${String(start + 9).padStart(2, '0')}`, count: draws.reduce((sum, draw) => sum + draw.balls.filter(number => number >= start && number <= start + 9).length, 0) }; }),
  };
  const combinationsData = combinationAnalysis(draws);
  const featureRows = numberFeatureScores(draws);
  const model = { baseline: { number_inclusion_rate: 0.1, exact_combo_denominator: combinationCount(60, 6), pair_denominator: combinationCount(60, 2), triple_denominator: combinationCount(60, 3) }, features: featureRows, backtest: walkForwardBacktest(draws), suggestions: { games: buildSuggestions(draws, featureRows, drawShapes, gaps) } };
  return {
    source: sourceName,
    contests: n,
    first_contest: draws[0].contest,
    last_contest: draws[n - 1].contest,
    first_date: formatDate(draws[0].date),
    last_date: formatDate(draws[n - 1].date),
    last_draw: { contest: draws[n - 1].contest, date: formatDate(draws[n - 1].date), balls: draws[n - 1].balls },
    frequency: ranking.map((number, index) => { const [ciLow, ciHigh] = wilsonInterval(frequency.get(number), n); return { rank: index + 1, number, count: frequency.get(number), share: round(frequency.get(number) / (n * 6), 6), inclusion_rate: round(frequency.get(number) / n, 6), ci_low: round(ciLow * 100, 3), ci_high: round(ciHigh * 100, 3), last_contest: gaps[number].last_contest, current_gap: gaps[number].current, longest_gap: gaps[number].longest, difference_from_expected: round(frequency.get(number) - expected) }; }),
    top10: ranking.slice(0, 10).map(number => ({ number, count: frequency.get(number) })),
    bottom10: bottom.slice(0, 10).map(number => ({ number, count: frequency.get(number) })),
    recent,
    annual,
    periods,
    combinations: combinationsData,
    top_pairs: combinationsData[2].top.slice(0, 15),
    top_triples: combinationsData[3].top.slice(0, 15),
    draw_shapes: drawShapes,
    model,
    insights: {
      expected_frequency: round(expected),
      most_frequent: { number: ranking[0], count: frequency.get(ranking[0]) },
      least_frequent: { number: bottom[0], count: frequency.get(bottom[0]) },
      largest_current_gap: numbers.map(number => ({ number, ...gaps[number] })).sort((a, b) => b.current - a.current || a.number - b.number)[0],
      largest_historical_gap: numbers.map(number => ({ number, ...gaps[number] })).sort((a, b) => b.longest - a.longest || a.number - b.number)[0],
      exact_combo_repeats: combinationsData[6].repeated_distinct,
    },
  };
}

function loadInitialAnalysis() {
  const source = fs.existsSync(UPLOADED_SOURCE) ? UPLOADED_SOURCE : DEFAULT_SOURCE;
  return buildAnalysis(readDraws(fs.readFileSync(source)), path.basename(source));
}

let analysis;

function sendJson(res, status, value) {
  const body = JSON.stringify(value);
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Content-Length': Buffer.byteLength(body) });
  res.end(body);
}

function serveStatic(res, pathname) {
  const fileName = pathname === '/' ? 'index.html' : pathname.replace(/^\//, '');
  const filePath = path.resolve(PUBLIC_DIR, fileName);
  if (!filePath.startsWith(path.resolve(PUBLIC_DIR) + path.sep) || !fs.existsSync(filePath) || !fs.statSync(filePath).isFile()) {
    res.writeHead(404); res.end('Not found'); return;
  }
  const contentTypes = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8' };
  const content = fs.readFileSync(filePath);
  res.writeHead(200, { 'Content-Type': contentTypes[path.extname(filePath)] || 'application/octet-stream', 'Content-Length': content.length, 'Cache-Control': 'no-cache' });
  res.end(content);
}

function readRequestBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let total = 0;
    req.on('data', chunk => {
      total += chunk.length;
      if (total > MAX_UPLOAD_BYTES) {
        reject(new Error('O arquivo excede o limite de 20 MB.'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

function extractMultipartFile(body, contentType) {
  const boundaryMatch = contentType.match(/boundary=(?:"([^"]+)"|([^;]+))/i);
  if (!boundaryMatch) throw new Error('Upload inválido: boundary multipart ausente.');
  const boundary = Buffer.from(`--${boundaryMatch[1] || boundaryMatch[2]}`);
  const headerEnd = body.indexOf(Buffer.from('\r\n\r\n'));
  if (headerEnd < 0) throw new Error('Upload inválido: cabeçalho do arquivo ausente.');
  const fileStart = headerEnd + 4;
  const fileEnd = body.indexOf(Buffer.concat([Buffer.from('\r\n'), boundary]), fileStart);
  if (fileEnd < 0) throw new Error('Upload inválido: final do arquivo ausente.');
  const file = body.subarray(fileStart, fileEnd);
  if (!file.length) throw new Error('O arquivo enviado está vazio.');
  return file;
}

function parseArgs() {
  const args = process.argv.slice(2);
  const getArg = name => { const index = args.indexOf(name); return index >= 0 ? args[index + 1] : undefined; };
  return { host: getArg('--host') || process.env.HOST || '0.0.0.0', port: Number(getArg('--port') || process.env.PORT || 8765), open: args.includes('--open') };
}

const options = parseArgs();
const server = http.createServer(async (req, res) => {
  const requestUrl = new URL(req.url, `http://${req.headers.host || 'localhost'}`);
  try {
    if (req.method === 'GET' && requestUrl.pathname === '/health') return sendJson(res, 200, { ok: true, contests: analysis.contests, source: analysis.source });
    if (req.method === 'GET' && requestUrl.pathname === '/dashboard-bg.jpeg') {
      const imagePath = path.join(__dirname, 'dashboard-bg.jpeg');
      if (!fs.existsSync(imagePath) || !fs.statSync(imagePath).isFile()) { res.writeHead(404); res.end('Not found'); return; }
      const image = fs.readFileSync(imagePath);
      res.writeHead(200, { 'Content-Type': 'image/jpeg', 'Content-Length': image.length, 'Cache-Control': 'no-cache' });
      res.end(image);
      return;
    }
    if (req.method === 'GET' && requestUrl.pathname === '/api/analysis') return sendJson(res, 200, analysis);
    if (req.method === 'POST' && requestUrl.pathname === '/api/upload') {
      const body = await readRequestBody(req);
      const file = extractMultipartFile(body, req.headers['content-type'] || '');
      const nextAnalysis = buildAnalysis(readDraws(file), 'Mega-Sena.xlsx (upload)');
      fs.mkdirSync(DATA_DIR, { recursive: true });
      const tempPath = path.join(DATA_DIR, `Mega-Sena.${process.pid}.tmp.xlsx`);
      fs.writeFileSync(tempPath, file);
      fs.renameSync(tempPath, UPLOADED_SOURCE);
      analysis = nextAnalysis;
      return sendJson(res, 200, { ok: true, analysis });
    }
    if (req.method === 'GET') return serveStatic(res, requestUrl.pathname);
    return sendJson(res, 405, { error: 'Método não permitido.' });
  } catch (error) {
    return sendJson(res, 400, { ok: false, error: error.message || 'Falha ao processar a solicitação.' });
  }
});

async function start() {
  analysis = await loadInitialAnalysis();
  server.listen(options.port, options.host, () => {
    console.log(`Mega-Sena Dashboard JS disponível em http://${options.host}:${options.port}/`);
    console.log(`Concursos analisados: ${analysis.contests} · base: ${analysis.source}`);
    console.log('Envie um novo XLSX pelo botão de upload da página para recalcular as análises.');
    if (options.open) exec(`start "" "http://127.0.0.1:${options.port}/"`);
  });
}

start().catch(error => {
  console.error(`Falha ao iniciar: ${error.message}`);
  process.exitCode = 1;
});

process.on('SIGINT', () => server.close(() => process.exit(0)));
