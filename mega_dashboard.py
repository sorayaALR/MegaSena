from __future__ import annotations

import argparse
import json
import math
import random
import threading
import webbrowser
from collections import Counter, defaultdict
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from itertools import combinations
from pathlib import Path
from statistics import mean, median, pstdev
import unicodedata
from urllib.parse import urlparse

from openpyxl import load_workbook


DEFAULT_SOURCE = Path(r"E:\megaSena\Mega-Sena.xlsx")
DEFAULT_HOST = "127.0.0.1"
DEFAULT_PORT = 8765


def parse_date(value):
    if isinstance(value, datetime):
        return value
    if isinstance(value, str):
        for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(value, fmt)
            except ValueError:
                pass
    return None


def parse_money(value):
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        value = value.replace("R$", "").replace(".", "").replace(",", ".").strip()
        try:
            return float(value)
        except ValueError:
            return 0.0
    return 0.0


def combo_label(combo):
    return "-".join(f"{int(n):02d}" for n in combo)


def load_draws(source: Path):
    workbook = load_workbook(source, read_only=False, data_only=True)
    sheet = workbook.active
    draws = []
    for row in range(2, sheet.max_row + 1):
        contest = sheet.cell(row, 1).value
        balls = [sheet.cell(row, col).value for col in range(3, 9)]
        if not isinstance(contest, (int, float)):
            continue
        if any(not isinstance(ball, (int, float)) for ball in balls):
            continue
        draws.append(
            {
                "contest": int(contest),
                "date": parse_date(sheet.cell(row, 2).value),
                "balls": tuple(sorted(int(ball) for ball in balls)),
                "winners6": int(sheet.cell(row, 9).value or 0),
                "prize": parse_money(sheet.cell(row, 11).value),
                "winners5": int(sheet.cell(row, 12).value or 0),
                "prize5": parse_money(sheet.cell(row, 13).value),
                "winners4": int(sheet.cell(row, 14).value or 0),
                "prize4": parse_money(sheet.cell(row, 15).value),
                "winner_location": str(sheet.cell(row, 10).value or "").strip(),
                "revenue": parse_money(sheet.cell(row, 17).value),
            }
        )
    draws.sort(key=lambda item: item["contest"])
    if not draws:
        raise ValueError(f"Nenhum concurso válido encontrado em {source}")
    return draws


def gap_metrics(draws):
    sets = [set(draw["balls"]) for draw in draws]
    positions = {number: [i for i, values in enumerate(sets) if number in values] for number in range(1, 61)}
    metrics = {}
    for number, indexes in positions.items():
        current = len(draws) - 1 - indexes[-1] if indexes else len(draws)
        longest = 0
        previous = -1
        for position in indexes + [len(draws)]:
            longest = max(longest, position - previous - 1)
            previous = position
        metrics[number] = {"current": current, "longest": longest, "last_contest": draws[indexes[-1]]["contest"]}
    return sets, metrics


def serial_autocorrelation(values, lag):
    if len(values) <= lag:
        return 0.0
    center = mean(values)
    denominator = sum((value - center) ** 2 for value in values)
    if denominator == 0:
        return 0.0
    return sum((values[index] - center) * (values[index - lag] - center) for index in range(lag, len(values))) / denominator


def runs_test(values):
    values = list(values)
    n = len(values)
    ones = sum(bool(value) for value in values)
    zeros = n - ones
    runs = sum(values[index] != values[index - 1] for index in range(1, n)) + (1 if n else 0)
    if n < 2 or not ones or not zeros:
        return {"n": n, "runs": runs, "expected": 0.0, "z": 0.0, "p_value": 1.0}
    expected = 2 * ones * zeros / n + 1
    variance = (2 * ones * zeros * (2 * ones * zeros - n)) / (n * n * (n - 1))
    z_score = (runs - expected) / math.sqrt(variance) if variance > 0 else 0.0
    return {"n": n, "runs": runs, "expected": round(expected, 3), "z": round(z_score, 4), "p_value": math.erfc(abs(z_score) / math.sqrt(2))}


def temporal_pattern_analysis(draws, gaps, permutations=10_000):
    sums = [sum(draw["balls"]) for draw in draws]
    odd_counts = [sum(number % 2 for number in draw["balls"]) for draw in draws]
    prime_numbers = {2, 3, 5, 7, 11, 13, 17, 19, 23, 29, 31, 37, 41, 43, 47, 53, 59}
    derived = [
        ("Soma", sums),
        ("Pares consecutivos", [sum(right == left + 1 for left, right in zip(draw["balls"], draw["balls"][1:])) for draw in draws]),
        ("Dezenas primas", [sum(number in prime_numbers for number in draw["balls"]) for draw in draws]),
        ("Dezenas acima de 30", [sum(number > 30 for number in draw["balls"]) / 6 for draw in draws]),
    ]
    autocorrelation_band = 1.96 / math.sqrt(len(draws)) if draws else 0.0
    autocorrelation = [
        {
            "series": label,
            "values": [
                {"lag": lag, "correlation": round(serial_autocorrelation(values, lag), 4), "inside_band": abs(serial_autocorrelation(values, lag)) <= autocorrelation_band}
                for lag in (1, 2, 3)
            ],
        }
        for label, values in derived
    ]
    sum_median = median(sums)
    parity_majority = [1 if count > 3 else 0 for count in odd_counts if count != 3]
    runs = {
        "sum": runs_test([value > sum_median for value in sums]),
        "parity": runs_test(parity_majority),
        "sum_median": sum_median,
        "parity_excluded_ties": len(odd_counts) - len(parity_majority),
    }

    masks = [sum(1 << (number - 1) for number in draw["balls"]) for draw in draws]
    adjacent_overlaps = [(masks[index] & masks[index - 1]).bit_count() for index in range(1, len(masks))]
    observed_overlap = mean(adjacent_overlaps) if adjacent_overlaps else 0.0
    observed_jaccard = mean(overlap / (12 - overlap) for overlap in adjacent_overlaps) if adjacent_overlaps else 0.0
    observed_hamming = mean(12 - 2 * overlap for overlap in adjacent_overlaps) if adjacent_overlaps else 0.0
    rng = random.Random(20261231)
    order = list(range(len(masks)))
    null_overlaps = []
    null_jaccards = []
    for _ in range(permutations):
        rng.shuffle(order)
        overlap_total = 0
        jaccard_total = 0.0
        for index in range(1, len(order)):
            overlap = (masks[order[index]] & masks[order[index - 1]]).bit_count()
            overlap_total += overlap
            jaccard_total += overlap / (12 - overlap)
        pair_count = max(1, len(order) - 1)
        null_overlaps.append(overlap_total / pair_count)
        null_jaccards.append(jaccard_total / pair_count)

    def interval(values):
        ordered = sorted(values)
        if not ordered:
            return [0.0, 0.0]
        return [ordered[round((len(ordered) - 1) * 0.025)], ordered[round((len(ordered) - 1) * 0.975)]]

    def two_sided_p(values, observed):
        null_center = mean(values) if values else 0.0
        extreme = sum(abs(value - null_center) >= abs(observed - null_center) for value in values)
        return (extreme + 1) / (len(values) + 1)

    overlap_interval = interval(null_overlaps)
    jaccard_interval = interval(null_jaccards)
    permutation_result = {
        "permutations": permutations,
        "observed_shared": round(observed_overlap, 4),
        "null_shared": round(mean(null_overlaps), 4) if null_overlaps else 0.0,
        "shared_interval": [round(value, 4) for value in overlap_interval],
        "shared_p": two_sided_p(null_overlaps, observed_overlap),
        "observed_jaccard": round(observed_jaccard, 4),
        "null_jaccard": round(mean(null_jaccards), 4) if null_jaccards else 0.0,
        "jaccard_interval": [round(value, 4) for value in jaccard_interval],
        "jaccard_p": two_sided_p(null_jaccards, observed_jaccard),
        "observed_hamming": round(observed_hamming, 4),
    }

    positions = {number: [] for number in range(1, 61)}
    for index, draw in enumerate(draws):
        for number in draw["balls"]:
            positions[number].append(index)
    return_intervals = [right - left for indexes in positions.values() for left, right in zip(indexes, indexes[1:])]
    max_current = max(gaps.items(), key=lambda item: item[1]["current"])
    simulated_max_current = []
    for _ in range(permutations):
        unseen = set(range(60))
        step = 0
        while unseen and step < len(draws):
            step += 1
            unseen.difference_update(rng.sample(range(60), 6))
        simulated_max_current.append(step - 1 if not unseen else len(draws))
    gap_tail_p = (sum(value >= max_current[1]["current"] for value in simulated_max_current) + 1) / (permutations + 1)
    gap_limit = interval(simulated_max_current)[1]
    return {
        "autocorrelation": autocorrelation,
        "autocorrelation_band": round(autocorrelation_band, 4),
        "runs": runs,
        "permutation": permutation_result,
        "gaps": {
            "mean_return": round(mean(return_intervals), 3) if return_intervals else 0.0,
            "expected_return": 10.0,
            "max_current_number": max_current[0],
            "max_current_gap": max_current[1]["current"],
            "simulated_95_limit": gap_limit,
            "tail_p": gap_tail_p,
            "simulations": permutations,
        },
    }


def winning_quadrant_analysis(draws):
    winning_draws = [draw for draw in draws if draw.get("winners6", 0) > 0]
    names = ["Superior esquerdo", "Superior direito", "Inferior esquerdo", "Inferior direito"]
    quadrants = [{"name": name, "numbers": [], "appearances": 0, "contests_with_number": 0} for name in names]
    for number in range(1, 61):
        row, column = divmod(number - 1, 10)
        quadrant_index = (row // 3) * 2 + (column // 5)
        quadrants[quadrant_index]["numbers"].append(number)
    for draw in winning_draws:
        drawn = set(draw["balls"])
        for quadrant in quadrants:
            hits = sum(number in drawn for number in quadrant["numbers"])
            quadrant["appearances"] += hits
            quadrant["contests_with_number"] += hits > 0
    return {"winning_contests": len(winning_draws), "quadrants": quadrants}


def combination_analysis(draws):
    counters = {}
    locations = {}
    for size in range(2, 7):
        counter = Counter()
        where = defaultdict(list)
        for index, draw in enumerate(draws):
            for combo in combinations(draw["balls"], size):
                counter[combo] += 1
                where[combo].append(index)
        counters[size] = counter
        locations[size] = where

    result = {}
    for size, counter in counters.items():
        repeated = [(combo, count) for combo, count in counter.most_common() if count > 1]
        occurrence_distribution = Counter(counter.values())
        least_count = min(counter.values()) if counter else 0
        least_combos = sorted(combo for combo, count in counter.items() if count == least_count)
        top = []
        for combo, count in repeated[:40]:
            indexes = locations[size][combo]
            top.append(
                {
                    "combo": combo_label(combo),
                    "count": count,
                    "first_contest": draws[indexes[0]]["contest"],
                    "last_contest": draws[indexes[-1]]["contest"],
                    "first_date": draws[indexes[0]]["date"].strftime("%d/%m/%Y"),
                    "last_date": draws[indexes[-1]]["date"].strftime("%d/%m/%Y"),
                }
            )
        result[str(size)] = {
            "size": size,
            "total_observations": len(draws) * math.comb(6, size),
            "distinct": len(counter),
            "repeated_distinct": len(repeated),
            "extra_repetitions": sum(count - 1 for _, count in repeated),
            "max_count": max(counter.values()) if counter else 0,
            "least": {"combo": combo_label(least_combos[0]) if least_combos else "—", "count": least_count, "tied": len(least_combos)},
            "frequency_distribution": [{"occurrences": occurrences, "combinations": occurrence_distribution[occurrences]} for occurrences in sorted(occurrence_distribution)],
            "top": top,
        }
    return result


def wilson_interval(successes, trials, z=1.96):
    """Intervalo de Wilson para a taxa de aparição por concurso."""
    if not trials:
        return 0.0, 0.0
    p = successes / trials
    denominator = 1 + z * z / trials
    center = (p + z * z / (2 * trials)) / denominator
    margin = z * math.sqrt((p * (1 - p) + z * z / (4 * trials)) / trials) / denominator
    return max(0.0, center - margin), min(1.0, center + margin)


def number_feature_scores(draws):
    """Calcula um índice descritivo de tendência, sem tratá-lo como probabilidade."""
    numbers = list(range(1, 61))
    n = len(draws)
    overall = Counter(number for draw in draws for number in draw["balls"])
    recent100_draws = draws[-min(100, n):]
    recent500_draws = draws[-min(500, n):]
    recent100 = Counter(number for draw in recent100_draws for number in draw["balls"])
    recent500 = Counter(number for draw in recent500_draws for number in draw["balls"])
    rows = []
    for number in numbers:
        overall_rate = overall[number] / n * 100
        recent100_rate = recent100[number] / len(recent100_draws) * 100
        recent500_rate = recent500[number] / len(recent500_draws) * 100
        trend_score = 100 * (
            0.45 * overall_rate / 10
            + 0.35 * recent100_rate / 10
            + 0.20 * recent500_rate / 10
        )
        recent_score = 100 * (
            0.20 * overall_rate / 10
            + 0.60 * recent100_rate / 10
            + 0.20 * recent500_rate / 10
        )
        rows.append(
            {
                "number": number,
                "overall_rate": round(overall_rate, 3),
                "recent100_rate": round(recent100_rate, 3),
                "recent500_rate": round(recent500_rate, 3),
                "trend_score": round(trend_score, 3),
                "recent_score": round(recent_score, 3),
            }
        )
    rows.sort(key=lambda row: (-row["trend_score"], row["number"]))
    for rank, row in enumerate(rows, 1):
        row["rank"] = rank
    return rows


def walk_forward_backtest(draws):
    """Avalia, em ordem temporal, um ranking de tendência contra o acaso."""
    n = len(draws)
    start = max(200, n - 600)
    available = list(range(start, n))
    step = max(1, math.ceil(len(available) / 120))
    checkpoints = available[::step]
    hit_counts = Counter()
    hits = []
    timeline = []
    for index in checkpoints:
        ranked = number_feature_scores(draws[:index])
        chosen = {row["number"] for row in ranked[:6]}
        actual = set(draws[index]["balls"])
        hit_count = len(chosen & actual)
        hit_counts[hit_count] += 1
        hits.append(hit_count)
        timeline.append({"year": draws[index]["contest"], "hits": hit_count})

    total_combinations = math.comb(60, 6)
    random_ge3 = sum(math.comb(6, k) * math.comb(54, 6 - k) for k in range(3, 7)) / total_combinations
    return {
        "checkpoints": len(checkpoints),
        "first_contest": draws[checkpoints[0]]["contest"] if checkpoints else None,
        "last_contest": draws[checkpoints[-1]]["contest"] if checkpoints else None,
        "mean_hits": round(mean(hits), 4) if hits else 0,
        "random_mean_hits": 0.6,
        "difference_from_random": round((mean(hits) - 0.6), 4) if hits else 0,
        "model_ge3": round(sum(value >= 3 for value in hits) / len(hits), 4) if hits else 0,
        "random_ge3": round(random_ge3, 4),
        "distribution": [{"value": value, "count": hit_counts[value]} for value in range(7)],
        "timeline": timeline,
        "note": "Backtest walk-forward: em cada ponto, o ranking usa somente concursos anteriores.",
    }


def city_winner_ranking(draws):
    """Conta concursos com ganhadores da Sena informados em cada cidade na planilha."""
    counts = Counter()
    display_names = {}
    city_labels = {
        "SAO PAULO": "São Paulo",
        "RIO DE JANEIRO": "Rio de Janeiro",
        "CURITIBA": "Curitiba",
        "BRASILIA": "Brasília",
        "SALVADOR": "Salvador",
        "FORTALEZA": "Fortaleza",
        "BELO HORIZONTE": "Belo Horizonte",
        "GOIANIA": "Goiânia",
        "PORTO ALEGRE": "Porto Alegre",
        "BELEM": "Belém",
    }
    replacements = {
        "S\ufffdO": "SAO",
        "BRAS\ufffdLIA": "BRASILIA",
        "VIT\ufffdRIA": "VITORIA",
        "GOI\ufffdNIA": "GOIANIA",
        "SANTO ANDR\ufffd": "SANTO ANDRE",
        "RIBEIR\ufffdO": "RIBEIRAO",
    }
    for draw in draws:
        if draw.get("winners6", 0) <= 0:
            continue
        raw = draw.get("winner_location", "")
        contest_cities = set()
        for entry in raw.split(";"):
            entry = entry.strip().upper()
            if "/" not in entry or "CANAL ELETR" in entry:
                continue
            city, state = (part.strip() for part in entry.rsplit("/", 1))
            for broken, fixed in replacements.items():
                city = city.replace(broken, fixed)
            city = unicodedata.normalize("NFKD", city).encode("ascii", "ignore").decode("ascii")
            if not city or len(state) != 2:
                continue
            key = f"{city}/{state}"
            contest_cities.add(key)
            display_names[key] = f"{city_labels.get(city, city.title())}/{state}"
        counts.update(contest_cities)
    return [
        {"city": display_names[key], "contests": count}
        for key, count in sorted(counts.items(), key=lambda item: (-item[1], item[0]))[:10]
    ]

def suggestion_profile(combo, draw_shapes, pair_strength, triple_strength):
    odd = sum(number % 2 for number in combo)
    low = sum(number <= 30 for number in combo)
    total = sum(combo)
    consecutive = sum(b == a + 1 for a, b in zip(combo, combo[1:]))
    mean_sum = draw_shapes["sum"]["mean"]
    std_sum = draw_shapes["sum"]["std"] or 1
    sum_fit = max(0.0, 1 - abs(total - mean_sum) / (2.5 * std_sum))
    parity_fit = 1.0 if odd in (2, 3, 4) else 0.55
    low_fit = 1.0 if low in (2, 3, 4) else 0.55
    structure_score = 100 * (0.45 * sum_fit + 0.30 * parity_fit + 0.25 * low_fit)
    pair_signal = mean(min(pair_strength.get(pair, 1.0), 3.0) for pair in combinations(combo, 2))
    triple_signal = mean(min(triple_strength.get(triple, 1.0), 3.0) for triple in combinations(combo, 3))
    return {
        "sum": total,
        "odd": odd,
        "low": low,
        "consecutive": consecutive,
        "structure_score": round(structure_score, 2),
        "pair_signal": round(pair_signal, 3),
        "triple_signal": round(triple_signal, 3),
    }


def build_suggestions(draws, feature_rows, draw_shapes, gaps, combinations_data):
    """Gera jogos reproduzíveis como cenários experimentais, não como promessa de acerto."""
    score_by_number = {row["number"]: row for row in feature_rows}
    ordered = [row["number"] for row in feature_rows]
    overall_ordered = sorted(feature_rows, key=lambda row: (-row["overall_rate"], row["number"]))
    recent_ordered = sorted(feature_rows, key=lambda row: (-row["recent_score"], row["number"]))
    pair_expected = len(draws) * math.comb(6, 2) / math.comb(60, 2)
    triple_expected = len(draws) * math.comb(6, 3) / math.comb(60, 3)
    pair_counter = Counter()
    triple_counter = Counter()
    for draw in draws:
        pair_counter.update(combinations(draw["balls"], 2))
        triple_counter.update(combinations(draw["balls"], 3))
    pair_strength = {combo: (pair_counter[combo] + 1) / (pair_expected + 1) for combo in pair_counter}
    triple_strength = {combo: (triple_counter[combo] + 1) / (triple_expected + 1) for combo in triple_counter}

    def score_combo(combo):
        profile = suggestion_profile(combo, draw_shapes, pair_strength, triple_strength)
        number_signal = mean(score_by_number[number]["trend_score"] for number in combo)
        pair_signal = min(profile["pair_signal"] / 3, 1) * 100
        triple_signal = min(profile["triple_signal"] / 3, 1) * 100
        total = 0.72 * number_signal + 0.14 * pair_signal + 0.07 * triple_signal + 0.07 * profile["structure_score"]
        return round(total, 3), profile

    candidates = {}

    def add_candidate(combo):
        combo = tuple(sorted(set(combo)))
        if len(combo) != 6:
            return
        score, profile = score_combo(combo)
        candidates[combo] = {"combo": combo, "score": score, "profile": profile}

    add_candidate(overall_ordered[:6][i]["number"] for i in range(6))
    add_candidate(recent_ordered[:6][i]["number"] for i in range(6))
    add_candidate(ordered[:6])

    # Amostragem ponderada e determinística para procurar combinações diversas.
    rng = random.Random(20261023 + len(draws))
    pool = ordered[:32]
    for _ in range(1600):
        available = list(pool)
        selected = []
        for _ in range(6):
            weights = [max(score_by_number[number]["trend_score"], 1) ** 1.35 for number in available]
            chosen = rng.choices(available, weights=weights, k=1)[0]
            selected.append(chosen)
            available.remove(chosen)
        add_candidate(selected)

    gap_ordered = sorted(range(1, 61), key=lambda number: (-gaps[number]["current"], number))
    gap_mix = gap_ordered[:3] + ordered[:6]
    add_candidate(gap_mix[:6])

    ranked_candidates = sorted(candidates.values(), key=lambda item: (-item["score"], item["combo"]))
    chosen = []
    for candidate in ranked_candidates:
        if all(len(set(candidate["combo"]) & set(previous["combo"])) <= 4 for previous in chosen):
            chosen.append(candidate)
        if len(chosen) == 5:
            break
    if not chosen and ranked_candidates:
        chosen.append(ranked_candidates[0])
    if len(chosen) < 5:
        chosen.extend(ranked_candidates[:5 - len(chosen)])

    # Mantém o jogo que mistura maiores atrasos explicitamente identificado.
    gap_candidate = candidates.get(tuple(sorted(gap_mix[:6])))
    if gap_candidate and all(gap_candidate["combo"] != item["combo"] for item in chosen):
        chosen.append(gap_candidate)
    elif len(chosen) < 6 and ranked_candidates:
        for candidate in ranked_candidates:
            if candidate["combo"] not in {item["combo"] for item in chosen}:
                chosen.append(candidate)
                break
    labels = ["Tendência geral", "Momento recente", "Pares e trincas", "Perfil estrutural", "Diversificação", "Atrasos + tendência (descritivo)"]
    result = []
    for index, candidate in enumerate(chosen[:6]):
        combo = candidate["combo"]
        profile = candidate["profile"]
        hot = sum(score_by_number[number]["rank"] <= 15 for number in combo)
        delayed = sum(gaps[number]["current"] >= 20 for number in combo)
        result.append(
            {
                "rank": index + 1,
                "label": labels[index],
                "numbers": list(combo),
                "score": candidate["score"],
                "profile": profile,
                "hot_count": hot,
                "delayed_count": delayed,
                "explanation": f"{hot} dezenas no top 15 do índice; {delayed} com atraso atual de 20+ concursos.",
            }
        )
    return {"games": result, "pair_expected": round(pair_expected, 3), "triple_expected": round(triple_expected, 3)}


def build_analysis(draws, source):
    numbers = list(range(1, 61))
    n = len(draws)
    sets, gaps = gap_metrics(draws)
    frequency = Counter(number for draw in draws for number in draw["balls"])
    ranking = sorted(numbers, key=lambda number: (-frequency[number], number))
    bottom = sorted(numbers, key=lambda number: (frequency[number], number))
    sums = [sum(draw["balls"]) for draw in draws]
    odd_counts = [sum(number % 2 for number in draw["balls"]) for draw in draws]
    low_counts = [sum(number <= 30 for number in draw["balls"]) for draw in draws]
    consecutive_counts = [sum(b == a + 1 for a, b in zip(draw["balls"], draw["balls"][1:])) for draw in draws]
    previous_repeats = [len(sets[index] & sets[index - 1]) for index in range(1, n)]
    temporal_patterns = temporal_pattern_analysis(draws, gaps)
    expected = n * 6 / 60
    frequency_chi_square = sum((frequency[number] - expected) ** 2 / expected for number in numbers)
    frequency_chi_square_critical = 77.931  # 95th percentile, chi-square distribution with 59 degrees of freedom
    largest_prize_draw = max(draws, key=lambda draw: draw.get("prize", 0))
    largest_prize5 = max(draws, key=lambda draw: draw.get("prize5", 0))
    largest_prize4 = max(draws, key=lambda draw: draw.get("prize4", 0))
    largest_single_winner = max((draw for draw in draws if draw.get("winners6", 0) == 1), key=lambda draw: draw.get("prize", 0), default=largest_prize_draw)
    contests_with_winner = sum(draw.get("winners6", 0) > 0 for draw in draws)

    recent = {}
    for window in (10, 50, 100, 500):
        window_counter = Counter(number for draw in draws[-window:] for number in draw["balls"])
        recent[str(window)] = {
            "counts": [{"number": number, "count": window_counter[number]} for number in numbers],
            "top": [{"number": number, "count": window_counter[number]} for number in sorted(numbers, key=lambda x: (-window_counter[x], x))[:10]],
            "bottom": [{"number": number, "count": window_counter[number]} for number in sorted(numbers, key=lambda x: (window_counter[x], x))[:10]],
        }

    annual = []
    years = sorted({draw["date"].year for draw in draws if draw["date"]})
    prize_annual = []
    net_annual = []
    cumulative_10 = 0
    for year in years:
        year_draws = [draw for draw in draws if draw["date"] and draw["date"].year == year]
        prize_annual.append({"year": year, "max_prize": max((draw.get("prize", 0) for draw in year_draws), default=0)})
        net_annual.append({"year": year, "max_net": max((draw.get("revenue", 0) - draw.get("prize", 0) - draw.get("prize5", 0) - draw.get("prize4", 0) for draw in year_draws), default=0)})
        year_counter = Counter(number for draw in year_draws for number in draw["balls"])
        top_number = sorted(numbers, key=lambda number: (-year_counter[number], number))[0]
        year_indexes = [i for i, draw in enumerate(draws) if draw["date"] and draw["date"].year == year]
        previous_for_year = [previous_repeats[i - 1] for i in year_indexes if i > 0]
        cumulative_10 += year_counter[10]
        annual.append(
            {
                "year": year,
                "contests": len(year_draws),
                "avg_sum": round(mean(sum(draw["balls"]) for draw in year_draws), 3),
                "median_sum": median(sum(draw["balls"]) for draw in year_draws),
                "avg_odd": round(mean(sum(number % 2 for number in draw["balls"]) for draw in year_draws), 3),
                "pct_consecutive": round(sum(value > 0 for value in [sum(b == a + 1 for a, b in zip(draw["balls"], draw["balls"][1:])) for draw in year_draws]) / len(year_draws), 4),
                "avg_repeat": round(mean(previous_for_year), 3) if previous_for_year else 0,
                "number_10": year_counter[10],
                "cumulative_10": cumulative_10,
                "top_number": top_number,
                "top_count": year_counter[top_number],
            }
        )

    bins = [
        ("< 100", lambda value: value < 100),
        ("100-129", lambda value: 100 <= value <= 129),
        ("130-159", lambda value: 130 <= value <= 159),
        ("160-189", lambda value: 160 <= value <= 189),
        ("190-219", lambda value: 190 <= value <= 219),
        ("220-249", lambda value: 220 <= value <= 249),
        ("250+", lambda value: value >= 250),
    ]

    period_rows = []
    first_year = years[0]
    last_year = years[-1]
    for start in range(first_year, last_year + 1, 5):
        end = min(start + 4, last_year)
        period_draws = [draw for draw in draws if draw["date"] and start <= draw["date"].year <= end]
        counter = Counter(number for draw in period_draws for number in draw["balls"])
        period_rows.append(
            {
                "period": f"{start}-{end}",
                "contests": len(period_draws),
                "rates": {str(number): round(counter[number] / len(period_draws) * 100, 3) for number in numbers},
            }
        )

    combos = combination_analysis(draws)
    pair_recent = {}
    for window in (10, 50, 100):
        counter = Counter(combo for draw in draws[-window:] for combo in combinations(draw["balls"], 2))
        ranked_pairs = sorted(counter.items(), key=lambda item: (-item[1], item[0]))[:10]
        pair_recent[str(window)] = [{"combo": combo_label(combo), "count": count} for combo, count in ranked_pairs]
    draw_shapes = {
        "sum": {"mean": round(mean(sums), 3), "median": median(sums), "std": round(pstdev(sums), 3), "min": min(sums), "max": max(sums)},
        "odd_counts": [{"value": value, "count": odd_counts.count(value)} for value in range(7)],
        "low_counts": [{"value": value, "count": low_counts.count(value)} for value in range(7)],
        "consecutive_counts": [{"value": value, "count": consecutive_counts.count(value)} for value in range(max(consecutive_counts) + 1)],
        "sum_bins": [{"label": label, "count": sum(predicate(value) for value in sums)} for label, predicate in bins],
        "with_consecutive": sum(value > 0 for value in consecutive_counts),
        "avg_previous_repeat": round(mean(previous_repeats), 4),
        "previous_repeat_distribution": [{"value": value, "count": previous_repeats.count(value)} for value in sorted(set(previous_repeats))],
        "ending_counts": [{"value": value, "count": sum(1 for draw in draws for number in draw["balls"] if number % 10 == value)} for value in range(10)],
        "decade_counts": [{"label": f"{start:02d}-{start + 9:02d}", "count": sum(1 for draw in draws for number in draw["balls"] if start <= number <= start + 9)} for start in range(1, 60, 10)],
    }
    feature_rows = number_feature_scores(draws)
    model = {
        "baseline": {
            "number_inclusion_rate": 0.1,
            "exact_combo_denominator": math.comb(60, 6),
            "pair_denominator": math.comb(60, 2),
            "triple_denominator": math.comb(60, 3),
        },
        "features": feature_rows,
        "backtest": walk_forward_backtest(draws),
        "city_ranking": city_winner_ranking(draws),
        "suggestions": build_suggestions(draws, feature_rows, draw_shapes, gaps, combos),
    }
    return {
        "source": str(source),
        "contests": n,
        "first_contest": draws[0]["contest"],
        "last_contest": draws[-1]["contest"],
        "first_date": draws[0]["date"].strftime("%d/%m/%Y"),
        "last_date": draws[-1]["date"].strftime("%d/%m/%Y"),
        "last_draw": {"contest": draws[-1]["contest"], "date": draws[-1]["date"].strftime("%d/%m/%Y"), "balls": list(draws[-1]["balls"])},
        "frequency": [{
            "rank": index + 1,
            "number": number,
            "count": frequency[number],
            "share": round(frequency[number] / (n * 6), 6),
            "inclusion_rate": round(frequency[number] / n, 6),
            "ci_low": round(wilson_interval(frequency[number], n)[0] * 100, 3),
            "ci_high": round(wilson_interval(frequency[number], n)[1] * 100, 3),
            "last_contest": gaps[number]["last_contest"],
            "current_gap": gaps[number]["current"],
            "longest_gap": gaps[number]["longest"],
            "difference_from_expected": round(frequency[number] - expected, 3),
        } for index, number in enumerate(ranking)],
        "top10": [{"number": number, "count": frequency[number]} for number in ranking[:10]],
        "bottom10": [{"number": number, "count": frequency[number]} for number in bottom[:10]],
        "recent": recent,
        "annual": annual,
        "prize_annual": prize_annual,
        "net_annual": net_annual,
        "revenue_top10": [{"contest": draw["contest"], "date": draw["date"].strftime("%d/%m/%Y") if draw["date"] else "—", "revenue": draw.get("revenue", 0), "prize6": draw.get("prize", 0), "prize5": draw.get("prize5", 0), "prize4": draw.get("prize4", 0)} for draw in sorted(draws, key=lambda draw: draw.get("revenue", 0), reverse=True)[:10]],
        "periods": period_rows,
        "combinations": combos,
        "top_pairs": combos["2"]["top"][:15],
        "pair_recent": pair_recent,
        "top_triples": combos["3"]["top"][:15],
        "draw_shapes": draw_shapes,
        "temporal_patterns": temporal_patterns,
        "winning_quadrants": winning_quadrant_analysis(draws),
        "model": model,
        "insights": {
            "expected_frequency": round(expected, 3),
            "frequency_chi_square": {
                "statistic": round(frequency_chi_square, 3),
                "critical_value": frequency_chi_square_critical,
                "degrees_of_freedom": len(numbers) - 1,
                "alpha": 0.05,
                "significant": frequency_chi_square > frequency_chi_square_critical,
            },
            "most_frequent": {"number": ranking[0], "count": frequency[ranking[0]]},
            "least_frequent": {"number": bottom[0], "count": frequency[bottom[0]]},
            "largest_prize": {"value": largest_prize_draw.get("prize", 0), "contest": largest_prize_draw["contest"], "year": largest_prize_draw["date"].year if largest_prize_draw["date"] else "—"},
            "largest_prize5": {"value": largest_prize5.get("prize5", 0), "contest": largest_prize5["contest"]},
            "largest_prize4": {"value": largest_prize4.get("prize4", 0), "contest": largest_prize4["contest"]},
            "largest_single_winner": {"value": largest_single_winner.get("prize", 0), "contest": largest_single_winner["contest"]},
            "contest_highest_rateio": {"contest": largest_prize_draw["contest"], "value": largest_prize_draw.get("prize", 0), "winners": largest_prize_draw.get("winners6", 0)},
            "jackpot_contests": {"with_winner": contests_with_winner, "without_winner": n - contests_with_winner},
            "largest_current_gap": max(({"number": number, **gaps[number]} for number in numbers), key=lambda item: item["current"]),
            "largest_historical_gap": max(({"number": number, **gaps[number]} for number in numbers), key=lambda item: item["longest"]),
            "exact_combo_repeats": combos["6"]["repeated_distinct"],
        },
    }


def esc(value):
    return (str(value).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;"))


def render_page(analysis):
    payload = json.dumps(analysis, ensure_ascii=False).replace("</", "<\\/")
    return f"""<!doctype html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Mega-Sena · Dashboard histórico</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Roboto:wght@300;400;500;600;700;800;900&display=swap" rel="stylesheet" />
  <style>
    :root {{ --ink:#18212b; --muted:#6b7785; --paper:#f7f8fa; --panel:#ffffff; --navy:#183b56; --teal:#158f8b; --orange:#e47a44; --line:#dfe5eb; --shadow:0 12px 30px rgba(24,59,86,.08); }}
    * {{ box-sizing:border-box; }}
    html {{ scrollbar-gutter:stable; }}
    body {{ margin:0; color:var(--ink); background:var(--paper); font:14px/1.45 Roboto, ui-sans-serif, system-ui, -apple-system, Segoe UI, sans-serif; }}
    .shell {{ max-width:1800px; margin:0 auto; padding:24px 32px 48px; }}
    header {{ display:flex; justify-content:space-between; align-items:flex-end; gap:20px; padding:12px 0 22px; }}
    h1 {{ margin:0; font-size:clamp(28px,4vw,44px); line-height:1.05; letter-spacing:-.04em; color:var(--navy); }}
    .brand-title {{ display:flex; align-items:center; gap:10px; }}
    .brand-clover {{ display:inline-block; font-size:1em; line-height:1; letter-spacing:0; }}
    .site-link {{ display:inline-block; margin-top:8px; color:#fff; font-size:14px; text-decoration:underline; text-underline-offset:3px; }}
    h2 {{ margin:0; font-size:19px; letter-spacing:-.02em; color:var(--navy); }}
    h3 {{ margin:0 0 8px; font-size:14px; color:var(--navy); }}
    .eyebrow {{ margin:0 0 8px; text-transform:uppercase; letter-spacing:.13em; font-size:11px; font-weight:800; color:var(--teal); }}
    .sub {{ margin:10px 0 0; color:var(--muted); }}
    .source {{ text-align:right; color:var(--muted); font-size:12px; max-width:420px; }}
    .controls {{ display:flex; gap:12px; align-items:center; flex-wrap:wrap; margin:22px 0; }}
    select, button {{ border:1px solid var(--line); border-radius:9px; background:var(--panel); color:var(--ink); padding:9px 12px; font:inherit; }}
    button {{ cursor:pointer; }}
    button.active {{ background:var(--navy); color:#fff; border-color:var(--navy); }}
    .tabs {{ display:flex; gap:8px; flex-wrap:wrap; }}
    .tab {{ cursor:pointer; }}
    .tabs .tab, .controls button, .top-podium-filter, .pair-podium-filter {{ font-weight:600; }}
    .section {{ display:none; }}
    .section.active {{ display:block; }}
    .cards {{ display:grid; grid-template-columns:repeat(5,minmax(0,1fr)); gap:12px; margin:18px 0; }}
    .card, .panel {{ background:var(--panel); border:1px solid var(--line); border-radius:14px; box-shadow:var(--shadow); }}
    .card {{ padding:18px; min-height:118px; }}
    .card .label {{ color:var(--muted); font-size:12px; text-transform:uppercase; letter-spacing:.07em; font-weight:800; }}
    .card .value {{ margin:12px 0 2px; font-size:29px; font-weight:800; letter-spacing:-.04em; color:var(--navy); }}
    .card .note {{ color:var(--muted); font-size:12px; }}
    .grid {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:16px; margin:16px 0; }}
    .grid.three-up {{ grid-template-columns:repeat(3,minmax(0,1fr)); }}
    #combos .panel-head {{ justify-content:center; }}
    #combos .panel-head h2 {{ width:100%; text-align:center; font-size:21px; }}
    #combos .panel-head .caption {{ display:none; }}
    #combos .cards {{ grid-template-columns:repeat(6,minmax(0,1fr)); }}
    .panel {{ padding:18px; overflow:hidden; }}
    .panel.wide {{ grid-column:1/-1; }}
    .panel-head {{ position:relative; display:flex; justify-content:center; gap:12px; align-items:baseline; margin-bottom:12px; }}
    .panel-head h2 {{ width:100%; text-align:center; }}
    .panel-head .caption {{ position:absolute; top:50%; right:0; max-width:25%; text-align:right; transform:translateY(-50%); }}
    .caption {{ color:var(--muted); font-size:12px; }}
    .chart {{ min-height:300px; width:100%; min-width:0; overflow:hidden; }}
    svg {{ width:100%; min-width:0; max-width:100%; height:300px; display:block; }}
    .table-wrap {{ overflow:auto; max-height:520px; border:1px solid var(--line); border-radius:10px; }}
    .table-no-scroll {{ max-height:none; overflow:visible; }}
    table {{ border-collapse:collapse; width:100%; min-width:620px; background:#fff; }}
    th, td {{ padding:9px 10px; border-bottom:1px solid #edf0f3; text-align:left; white-space:nowrap; }}
    th {{ position:sticky; top:0; z-index:1; background:#eef4f7; color:var(--navy); font-size:12px; text-transform:uppercase; letter-spacing:.04em; }}
    td.num, th.num {{ text-align:right; }}
    tr:hover td {{ background:#fafcfd; }}
    .pill {{ display:inline-block; padding:3px 7px; border-radius:999px; background:#e6f5f3; color:#0c6c69; font-size:11px; font-weight:700; }}
    .pill.orange {{ background:#fff0e8; color:#a94e24; }}
    .notice {{ padding:13px 15px; border-left:4px solid var(--orange); background:#fffaf7; color:#65422f; border-radius:8px; margin:14px 0; }}
    .legend {{ color:var(--muted); font-size:12px; }}
    .empty {{ padding:24px; color:var(--muted); text-align:center; }}
    .final-recommendations {{ margin-top:0; }}
    .game-grid {{ display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); gap:14px; }}
    .game-card {{ border:1px solid #d9e5ea; border-radius:12px; padding:15px; background:linear-gradient(145deg,#fbfdfd,#f3f8f9); }}
    .game-card h3 {{ margin:0 0 10px; color:var(--navy); }}
    .balls {{ display:flex; gap:7px; flex-wrap:wrap; margin:10px 0 12px; }}
    .ball {{ width:34px; height:34px; display:grid; place-items:center; border-radius:50%; background:var(--navy); color:#fff; font-weight:800; }}
    .game-meta {{ color:var(--muted); font-size:12px; line-height:1.6; }}
    .model-note {{ padding:11px 13px; border:1px solid #d8e7ef; background:#f5fafc; color:#31566a; border-radius:9px; font-size:12px; }}
    .metric-list {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:8px; margin:0; }}
    .metric-list div {{ padding:9px 10px; background:#f7fafb; border-radius:8px; }}
    .metric-list dt {{ color:var(--muted); font-size:11px; }}
    .metric-list dd {{ margin:2px 0 0; font-size:18px; font-weight:800; color:var(--navy); }}
    .podium-tooltip {{ position:fixed; z-index:1000; max-width:300px; padding:11px 14px; border:1px solid rgba(255,255,255,.18); border-radius:10px; background:#172b3a; color:#fff; box-shadow:0 10px 28px rgba(12,27,38,.28); font-size:13px; line-height:1.45; font-weight:700; pointer-events:none; opacity:0; transform:translateY(5px); transition:opacity .12s ease,transform .12s ease; }}
    .podium-tooltip.visible {{ opacity:1; transform:translateY(0); }}
    .podium-panel {{ background:#0b1421; border-color:#41566a; color:#edf7ff; box-shadow:0 16px 36px rgba(8,18,29,.2); }}
    .podium-panel h2 {{ color:#f4f8fc; }}
    .podium-panel .top-podium-filter, .podium-panel .pair-podium-filter {{ background:#1c2b3c; border-color:#53677a; color:#e6f1f8; }}
    .podium-panel .top-podium-filter.active, .podium-panel .pair-podium-filter.active {{ background:linear-gradient(115deg,#176d86,#6652a1); border-color:#69d8e7; color:#fff; box-shadow:0 0 13px rgba(87,207,232,.28); }}
    body {{ color:#e5edf5; position:relative; isolation:isolate; background:radial-gradient(ellipse at 50% -20%,#0a1421 0,#07101a 55%,#020710 100%); }}
    body::before {{ content:""; position:fixed; inset:0; z-index:-1; pointer-events:none; background:url('/dashboard-bg.jpeg?v=galaxia') center center / cover no-repeat; opacity:.1; }}
    header {{ border-color:#2a3d50; }}
    h1, h2, h3 {{ color:#f1f6fb; }}
    .eyebrow {{ color:#65d7db; }}
    .sub, .source {{ color:#afbfce; }}
    select, .controls button {{ background:#142333; border-color:#344a5f; color:#e8f0f7; }}
    .controls button.active {{ background:linear-gradient(115deg,#176d86,#6652a1); border-color:#69d8e7; color:#fff; }}
    .card, .panel {{ background:rgba(17,29,43,.88); border-color:#293d51; box-shadow:0 12px 28px rgba(0,0,0,.2); backdrop-filter:blur(3px); }}
    .panel.podium-panel {{ background:rgba(16,28,42,.88); border-color:#344a5d; }}
    #overview .panel-head h2 {{ text-align:center; width:100%; }}
    #overview .panel-head .caption {{ white-space:nowrap; }}
    #overview .cards {{ grid-template-columns:repeat(5,minmax(0,1fr)); }}
    #overview .prize-cards {{ grid-template-columns:repeat(5,minmax(0,1fr)); }}
    .frequency-test-cards {{ grid-template-columns:repeat(4,minmax(0,1fr)); }}
    .frequency-filters {{ justify-content:center; margin:14px 0; }}
    .heatmap-grid {{ display:grid; grid-template-columns:repeat(10,minmax(0,1fr)); gap:0; width:56.25%; margin:0 auto; border:1px solid rgba(151,218,230,.35); border-radius:0; overflow:hidden; }}
    .heatmap-axis-wrap {{ display:grid; grid-template-columns:30px minmax(0,1fr); align-items:center; gap:6px; }}
    .heatmap-axis-y {{ writing-mode:vertical-rl; transform:rotate(180deg); text-align:center; font-size:14px; font-weight:600; }}
    .heatmap-axis-x {{ margin:8px auto 0; text-align:center; font-size:14px; font-weight:600; }}
    button.heatmap-cell {{ display:grid; place-items:center; aspect-ratio:1.18; min-width:0; padding:0; border:0; border-right:1px solid rgba(151,218,230,.28); border-bottom:1px solid rgba(151,218,230,.28); border-radius:0; color:#f3fbff; font-size:clamp(12px,1.4vw,18px); font-weight:750; box-shadow:none; transition:transform .12s ease,filter .12s ease; }}
    button.heatmap-cell:nth-child(10n) {{ border-right:0; }}
    button.heatmap-cell:nth-last-child(-n+10) {{ border-bottom:0; }}
    button.heatmap-cell:hover, button.heatmap-cell:focus-visible {{ filter:brightness(1.2); transform:translateY(-2px); outline:2px solid #7ce5ef; outline-offset:2px; }}
    .heatmap-legend {{ display:flex; justify-content:center; align-items:center; gap:12px; margin:16px auto 0; color:#b7c6d3; font-size:12px; }}
    .heatmap-gradient {{ width:min(240px,35vw); height:10px; border:1px solid rgba(255,194,122,.3); border-radius:999px; background:linear-gradient(90deg,hsl(38,92%,43%),hsl(20,92%,31%),hsl(0,82%,18%)); }}
    .pie-slice {{ cursor:pointer; transition:filter .12s ease; }}
    .pie-slice:hover, .pie-slice:focus-visible {{ filter:brightness(1.2); outline:none; }}
    .pie-analysis-layout {{ display:grid; grid-template-columns:minmax(360px,.9fr) minmax(0,1.1fr); gap:24px; align-items:center; }}
    .pie-chart {{ min-height:0; height:auto; display:grid; place-items:center; }}
    .pie-chart svg {{ width:min(100%,560px); height:auto; max-height:460px; }}
    .decade-ranking {{ width:84%; min-width:0; padding:0; border:0; border-radius:0; background:transparent; }}
    .decade-ranking h3 {{ margin:0 0 12px; text-align:left; font-size:18px; }}
    .decade-ranking-head {{ display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); gap:10px; padding:0 10px 8px; font-size:11px; opacity:.72; text-transform:uppercase; letter-spacing:.04em; }}
    .decade-ranking-head span:last-child {{ justify-self:start; text-align:left; }}
    .decade-rank-list {{ display:grid; gap:6px; }}
    .decade-rank-row {{ display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); align-items:center; gap:10px; min-height:49px; padding:7px 10px; border:1px solid rgba(151,218,230,.11); border-radius:9px; background:rgba(255,255,255,.035); }}
    .decade-rank-range {{ display:flex; align-items:center; gap:9px; font-size:14px; font-weight:600; }}
    .decade-rank-swatch {{ width:10px; height:25px; flex:0 0 auto; border-radius:4px; background:var(--range-color); }}
    .decade-rank-number {{ font-size:18px; font-weight:700; white-space:nowrap; }}
    .decade-rank-metrics {{ display:grid; gap:2px; justify-items:start; text-align:left; }}
    .decade-rank-count {{ font-size:14px; font-weight:700; white-space:nowrap; }}
    .decade-rank-share {{ font-size:11px; opacity:.78; white-space:nowrap; }}
    .table-wrap {{ border-color:#344a5f; }}
    table {{ background:#111d2b; color:#e5edf5; }}
    th {{ background:#1a2a3b; color:#dce8f2; border-color:#344a5f; }}
    td {{ border-color:#263b4f; }}
    tr:hover td {{ background:#1b2d40; }}
    .card .label, .caption {{ color:#a6b8c8; }}
    .card .value {{ color:#ecf6ff; }}
    .card .note {{ color:#b7c6d3; }}
    .exact-combination-summary {{ display:grid; grid-template-columns:minmax(0,1fr) auto minmax(0,1fr); align-items:center; gap:12px; max-width:760px; margin:10px auto 2px; text-align:center; }}
    .exact-combination-summary strong {{ display:block; color:#fff; font-size:clamp(26px,3vw,38px); line-height:1.15; }}
    .exact-combination-summary span {{ display:block; margin-top:5px; color:#d8e5ef; font-size:14px; }}
    .exact-combination-summary .exact-combination-of {{ color:#91a5b7; font-size:15px; }}
    .exact-combination-summary .exact-combination-note {{ grid-column:1/-1; margin:5px 0 0; color:#b7c6d3; font-size:13px; }}
    .temporal-cards-three {{ grid-template-columns:repeat(3,minmax(0,1fr)); }}
    .temporal-cards-four {{ grid-template-columns:repeat(4,minmax(0,1fr)); }}
    .quadrant-ticket {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); max-width:980px; margin:12px auto 4px; border:1px solid #516a80; border-radius:12px; overflow:hidden; }}
    .quadrant-block {{ min-width:0; padding:13px; border:1px solid rgba(151,218,230,.16); background:rgba(255,255,255,.025); }}
    .quadrant-header {{ display:flex; align-items:baseline; justify-content:space-between; gap:10px; margin-bottom:9px; color:var(--qcolor); }}
    .quadrant-header strong {{ font-size:14px; }}
    .quadrant-header b {{ color:#fff; font-size:16px; white-space:nowrap; }}
    .quadrant-number-grid {{ display:grid; grid-template-columns:repeat(5,minmax(0,1fr)); gap:0; }}
    .quadrant-number {{ padding:7px 2px; border:1px solid color-mix(in srgb,var(--qcolor) 40%,transparent); background:color-mix(in srgb,var(--qcolor) 12%,transparent); color:#fff; text-align:center; font-size:14px; font-weight:600; }}
    .quadrant-note {{ display:block; margin-top:8px; color:#c4d1dc; font-size:11px; }}
    .notice {{ background:#162331; border-left-color:#e2b763; color:#d9e5ee; }}
    .notice strong {{ color:#fff; }}
    .model-note {{ border-color:#344a5f; background:#162331; color:#d9e5ee; }}
    #model .model-note, #model .legend, #model .notice, #model .panel-head .caption, #model .card .note {{ display:none !important; }}
    .metric-list div {{ background:#162331; }}
    .metric-list dt {{ color:#a6b8c8; }}
    .metric-list dd {{ color:#ecf6ff; }}
    .game-card {{ border-color:#344a5f; background:linear-gradient(145deg,#142333,#101c2a); }}
    .game-card h3 {{ color:#f1f6fb; }}
    .ball {{ background:#176d86; }}
    .game-meta {{ color:#b7c6d3; }}
    .pill {{ background:#173b43; color:#7fe2d9; }}
    .pill.orange {{ background:#3b2c28; color:#ffc29d; }}
    /* Use pure white for dashboard text across every tab. */
    body, body * {{ color:#FFFFFF !important; text-shadow:none !important; -webkit-text-stroke:0 transparent !important; }}
    body svg text {{ fill:#FFFFFF !important; stroke:none !important; stroke-width:0 !important; filter:none !important; paint-order:normal !important; }}
    body .podium-panel svg text {{ stroke:none !important; paint-order:normal !important; }}
    @media (max-width:1000px) {{ .cards {{ grid-template-columns:repeat(3,minmax(0,1fr)); }} #combos .cards {{ grid-template-columns:repeat(3,minmax(0,1fr)); }} .temporal-cards-four {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} #overview .cards {{ grid-template-columns:repeat(3,minmax(0,1fr)); }} .grid {{ grid-template-columns:1fr; }} .pie-analysis-layout {{ grid-template-columns:1fr; }} .pie-chart svg {{ width:min(100%,520px); }} .decade-ranking {{ width:100%; padding:0; border:0; background:transparent; }} .game-grid {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} .panel.wide {{ grid-column:auto; }} header {{ align-items:flex-start; flex-direction:column; }} .source {{ text-align:left; }} }}
    @media (max-width:620px) {{ .shell {{ padding:16px; }} .cards, .temporal-cards-three, .temporal-cards-four {{ grid-template-columns:1fr; }} #combos .cards {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} .quadrant-ticket {{ grid-template-columns:1fr; }} #overview .cards {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} .decade-ranking-head, .decade-rank-row {{ grid-template-columns:minmax(82px,.9fr) minmax(62px,.7fr) minmax(108px,1fr); gap:5px; padding-left:6px; padding-right:6px; }} .decade-rank-range {{ gap:5px; font-size:12px; }} .decade-rank-number {{ font-size:15px; }} .decade-rank-count {{ font-size:12px; }} .decade-rank-share {{ font-size:10px; }} .game-grid {{ grid-template-columns:1fr; }} .card {{ padding:14px; }} .card .value {{ font-size:24px; }} .panel-head .caption {{ max-width:32%; font-size:10px; }} }}
    @media (max-width:620px) {{ .exact-combination-summary {{ grid-template-columns:1fr; gap:7px; }} .exact-combination-summary .exact-combination-of {{ display:none; }} .exact-combination-summary .exact-combination-note {{ grid-column:auto; }} }}
  </style>
</head>
<body class="overview-active">
  <main class="shell">
    <header>
      <div><p class="eyebrow">Análise histórica</p><h1 class="brand-title">Mega-Sena <span class="brand-clover" aria-hidden="true">🍀</span></h1><a class="site-link" href="https://www.souvirtual.com.br" target="_blank" rel="noopener noreferrer">www.souvirtual.com.br</a></div>

    </header>
    <div class="controls">
      <div class="tabs"><button class="tab active" data-section="overview">Visão geral</button><button class="tab" data-section="frequency">Frequência</button><button class="tab" data-section="combos">Combinações</button><button class="tab" data-section="patterns">Padrões</button><button class="tab" data-section="model">Modelo experimental</button><button class="tab" data-section="recommendations">Sugestões de jogos</button></div>
    </div>
    <section id="overview" class="section active"></section>
    <section id="frequency" class="section"></section>
    <section id="combos" class="section"></section>
    <section id="patterns" class="section"></section>
    <section id="model" class="section"></section>
    <section id="recommendations" class="section final-recommendations"></section>
  </main>
  <div id="podiumTooltip" class="podium-tooltip" role="tooltip" aria-hidden="true"></div>
  <script>
    const A = {payload};
    let topPodiumWindow = 'all';
    let pairPodiumWindow = 'all';
    let frequencyWindows = {{top:'all',bottom:'all',heatmap:'all',decades:'all'}};
    const $ = (selector) => document.querySelector(selector);
    const esc = (value) => String(value).replace(/[&<>\"']/g, (char) => ({{'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',"'":'&#39;'}}[char]));
    const fmt = (value) => new Intl.NumberFormat('pt-BR').format(value);
    const pct = (value, digits=1) => new Intl.NumberFormat('pt-BR', {{style:'percent', maximumFractionDigits:digits}}).format(value);
    const numberLabel = (n) => String(n).padStart(2,'0');
    const podiumTooltip = $('#podiumTooltip');
    function bindPodiumTooltips(root) {{
      root.querySelectorAll('.podium-hit, .chart rect, .chart circle, .chart path.pie-slice, .heatmap-cell').forEach(entry=>{{
        const tooltipText=entry.dataset.tooltip||entry.querySelector('title')?.textContent||'';
        entry.querySelectorAll('title').forEach(title=>title.remove());
        if(!tooltipText)return;
        const show=event=>{{
          podiumTooltip.textContent=tooltipText;
          podiumTooltip.classList.add('visible');
          podiumTooltip.setAttribute('aria-hidden','false');
          const bounds=entry.getBoundingClientRect(),x=event&&event.clientX?event.clientX+14:bounds.left+bounds.width/2+12,y=event&&event.clientY?event.clientY+14:bounds.top+bounds.height/2+12;
          requestAnimationFrame(()=>{{const tip=podiumTooltip.getBoundingClientRect();podiumTooltip.style.left=`${{Math.max(10,Math.min(x,window.innerWidth-tip.width-10))}}px`;podiumTooltip.style.top=`${{Math.max(10,Math.min(y,window.innerHeight-tip.height-10))}}px`;}});
        }};
        const hide=()=>{{podiumTooltip.classList.remove('visible');podiumTooltip.setAttribute('aria-hidden','true');}};
        entry.addEventListener('pointerenter',show);entry.addEventListener('pointermove',show);entry.addEventListener('pointerleave',hide);entry.addEventListener('focus',show);entry.addEventListener('blur',hide);
      }});
    }}
    function card(label, value, note) {{ return `<article class="card"><div class="label">${{label}}</div><div class="value">${{value}}</div><div class="note">${{note}}</div></article>`; }}
    function panel(title, caption, body, cls='') {{ return `<article class="panel ${{cls}}"><div class="panel-head"><h2>${{title}}</h2><span class="caption">${{caption}}</span></div>${{body}}</article>`; }}
    let barGradientSequence=0;
    function barShade(hex,amount) {{
      const raw=String(hex||'#158f8b').replace('#','');
      const normalized=raw.length===3?raw.split('').map(value=>value+value).join(''):raw;
      if (!/^[0-9a-fA-F]{{6}}$/.test(normalized)) return hex||'#158f8b';
      const channels=[0,2,4].map(index=>parseInt(normalized.slice(index,index+2),16));
      const target=amount>=0?255:0,ratio=Math.abs(amount);
      return '#'+channels.map(value=>Math.round(value+(target-value)*ratio).toString(16).padStart(2,'0')).join('');
    }}
    function barSvg(items, options={{}}) {{
      const baseColor=options.color||'#158f8b',gradientId=`bar-gradient-${{++barGradientSequence}}`,gradientDef=`<defs><linearGradient id="${{gradientId}}" x1="0" y1="0" x2="0" y2="1"><stop stop-color="${{barShade(baseColor,.48)}}"/><stop offset=".35" stop-color="${{baseColor}}"/><stop offset="1" stop-color="${{barShade(baseColor,-.28)}}"/></linearGradient></defs>`;
      if (options.vertical !== false) {{
        const rotateLabels=options.rotateLabels??items.length>10;
        const width=760, height=350, left=82, right=20, top=24, bottom=rotateLabels?126:78;
        const plotWidth=width-left-right, plotHeight=height-top-bottom;
        const highest=Math.max(...items.map(item=>Number(item.value)),1), step=Math.max(1,Math.ceil(highest/3.5)), axisMax=step*4;
        const grid=Array.from({{length:5}},(_,index)=>{{const value=index*step,y=top+plotHeight-(value/axisMax)*plotHeight;return `<line x1="${{left}}" y1="${{y}}" x2="${{width-right}}" y2="${{y}}" class="grid"/><text x="${{left-10}}" y="${{y+4}}" text-anchor="end" class="svg-axis">${{fmt(value)}}</text>`;}}).join('');
        const slot=plotWidth/items.length, barWidth=Math.min(options.barWidth||58,slot*(options.barFill||.78));
        const bars=items.map((item,index)=>{{const value=Number(item.value),barHeight=(value/axisMax)*plotHeight,x=left+index*slot+(slot-barWidth)/2,y=top+plotHeight-barHeight,labelX=left+index*slot+slot/2;const tooltip=options.tooltip?`<title>${{esc(item.label)}}: ${{fmt(value)}} ${{esc(options.tooltip)}}</title>`:'';const label=rotateLabels?`<text x="${{labelX}}" y="${{top+plotHeight+20}}" transform="rotate(-38 ${{labelX}} ${{top+plotHeight+20}})" text-anchor="end" class="svg-label">${{esc(item.label)}}</text>`:`<text x="${{labelX}}" y="${{top+plotHeight+22}}" text-anchor="middle" class="svg-label">${{esc(item.label)}}</text>`;return `<rect x="${{x}}" y="${{y}}" width="${{barWidth}}" height="${{Math.max(barHeight,1)}}" rx="6" fill="url(#${{gradientId}})" opacity=".96">${{tooltip}}</rect><text x="${{labelX}}" y="${{Math.max(y-7,top+12)}}" text-anchor="middle" class="svg-value">${{fmt(value)}}</text>${{label}}`;}}).join('');
        const xAxisTitle=esc(options.xLabel||'Categoria'),yAxisTitle=esc(options.yLabel||'Quantidade'),yTitleCenter=top+plotHeight/2;
        return `<svg viewBox="0 0 ${{width}} ${{height}}" style="height:370px" role="img" aria-label="${{esc(options.aria||'gráfico de barras vertical')}}"><style>.svg-label{{font:${{options.labelFontSize||17}}px Roboto,system-ui;font-weight:500;fill:#fff}}.svg-axis{{font:${{options.axisFontSize||17}}px Roboto,system-ui;font-weight:500;fill:#fff}}.svg-axis-title{{font:16px Roboto,system-ui;font-weight:600;fill:#fff}}.svg-value{{font:${{options.valueFontSize||22}}px Roboto,system-ui;font-weight:${{options.valueFontWeight||700}};fill:#fff}}.grid{{stroke:#34495d;stroke-width:1}}</style>${{gradientDef}}${{grid}}<line x1="${{left}}" y1="${{top}}" x2="${{left}}" y2="${{top+plotHeight}}" stroke="#b9c6d0"/><line x1="${{left}}" y1="${{top+plotHeight}}" x2="${{width-right}}" y2="${{top+plotHeight}}" stroke="#b9c6d0"/>${{bars}}<text x="${{left+plotWidth/2}}" y="${{height-5}}" text-anchor="middle" class="svg-axis-title">${{xAxisTitle}}</text><text x="18" y="${{yTitleCenter}}" transform="rotate(-90 18 ${{yTitleCenter}})" text-anchor="middle" class="svg-axis-title">${{yAxisTitle}}</text></svg>`;
      }}
      const width=760, height=Math.max(280, items.length*28+96), left=178, right=42, top=28, bottom=72;
      const max=Math.max(...items.map(item=>Number(item.value)),1); const barH=Math.min(22, (height-top-bottom)/items.length-5);
      const rows=items.map((item,i)=>{{ const y=top+i*((height-top-bottom)/items.length); const w=(Number(item.value)/max)*(width-left-right); const tooltip=options.tooltip?`<title>${{esc(item.label)}}: ${{fmt(item.value)}} ${{esc(options.tooltip)}}</title>`:''; return `<text x="${{left-10}}" y="${{y+barH*.78}}" text-anchor="end" class="svg-label">${{esc(item.label)}}</text><rect x="${{left}}" y="${{y}}" width="${{Math.max(w,2)}}" height="${{barH}}" rx="5" fill="url(#${{gradientId}})">${{tooltip}}</rect><text x="${{left+w+8}}" y="${{y+barH*.78}}" class="svg-value">${{fmt(item.value)}}</text>`; }}).join('');
      const xAxisTitle=esc(options.xLabel||'Quantidade'),yAxisTitle=esc(options.yLabel||'Categoria'),yTitleCenter=top+(height-top-bottom)/2;
      return `<svg viewBox="0 0 ${{width}} ${{height}}" role="img" aria-label="${{esc(options.aria||'gráfico de barras')}}"><style>.svg-label{{font:16px Roboto,system-ui;font-weight:700;fill:#eaf4ff}}.svg-value{{font:16px Roboto,system-ui;font-weight:800;fill:#fff}}.svg-axis-title{{font:16px Roboto,system-ui;font-weight:600;fill:#fff}}.grid{{stroke:#e7edf1;stroke-width:1}}</style>${{gradientDef}}<line x1="${{left}}" y1="${{top-10}}" x2="${{left}}" y2="${{height-bottom}}" stroke="#dfe5eb"/>${{rows}}<text x="${{left+(width-left-right)/2}}" y="${{height-6}}" text-anchor="middle" class="svg-axis-title">${{xAxisTitle}}</text><text x="20" y="${{yTitleCenter}}" transform="rotate(-90 20 ${{yTitleCenter}})" text-anchor="middle" class="svg-axis-title">${{yAxisTitle}}</text></svg>`;
    }}
    function pieSvg(items) {{
      const width=540,height=440,cx=270,cy=220,r=185,total=items.reduce((sum,item)=>sum+item.value,0);
      const colors=['#4fc3d0','#8874dc','#e6b84e','#e47a65','#5ca9e6','#79bb72'];
      let angle=-Math.PI/2;
      const slices=items.map((item,index)=>{{
        const fraction=total?item.value/total:0,span=fraction*Math.PI*2,start=angle,end=angle+span;
        const x1=cx+r*Math.cos(start),y1=cy+r*Math.sin(start),x2=cx+r*Math.cos(end),y2=cy+r*Math.sin(end);
        angle=end;
        if(!item.value)return '';
        const large=span>Math.PI?1:0,description=`Grupo ${{item.label}} · ${{fmt(item.value)}} aparições · ${{pct(fraction,2)}} do total de dezenas sorteadas`;
        return `<path class="pie-slice" d="M ${{cx}} ${{cy}} L ${{x1.toFixed(2)}} ${{y1.toFixed(2)}} A ${{r}} ${{r}} 0 ${{large}} 1 ${{x2.toFixed(2)}} ${{y2.toFixed(2)}} Z" fill="${{colors[index]}}" stroke="rgba(7,16,26,.8)" stroke-width="2" tabindex="0" role="img" aria-label="${{esc(description)}}" data-tooltip="${{esc(description)}}"/>`;
      }}).join('');
      const labels=items.map((item,index)=>{{const fraction=total?item.value/total:0;if(fraction<.075)return '';const middle=-Math.PI/2+items.slice(0,index).reduce((sum,entry)=>sum+(total?entry.value/total:0)*Math.PI*2,0)+fraction*Math.PI;const x=cx+112*Math.cos(middle),y=cy+112*Math.sin(middle);return `<text x="${{x.toFixed(1)}}" y="${{y.toFixed(1)}}" text-anchor="middle" dominant-baseline="middle" font-size="16" font-weight="700" fill="#fff">${{pct(fraction,1)}}</text>`;}}).join('');
      return `<svg viewBox="0 0 540 440" role="img" aria-label="Participação percentual das dezenas sorteadas por faixa de dez números">${{slices}}${{labels}}</svg>`;
    }}
    function podiumSvg(items, scope, options={{}}) {{
      if (!items.length) return '<div class="empty">Nenhum registro.</div>';
      const width=1400,height=500,left=24,right=24,base=402,slot=(width-left-right)/items.length;
      const colors=['#d7a62e','#aebbc5','#c7855b'];
      const entries=items.map((item,index)=>{{
        const rank=index+1,center=left+slot*(index+.5),barWidth=Math.min(92,slot*.68);
        const barHeight=index===0?236:index===1?207:index===2?188:Math.max(112,176-(index-3)*8);
        const top=base-barHeight,medal=colors[index]||'#198f8b',subject=options.cities?'cidade':options.pairs?'par':'dezena',unit=options.cities?'concursos':options.pairs?'ocorrências':'aparições',tooltip=`${{rank}}º lugar · ${{subject}} ${{item.label}} · ${{fmt(item.value)}} ${{unit}} ${{scope}}`;
        const star=index===0?`<path class="podium-star" d="M0,-34 9,-11 33,-10 15,5 21,29 0,16 -21,29 -15,5 -33,-10 -9,-11Z" transform="translate(${{center}} ${{top-102}})"/>`:'';
        const cityParts=String(item.label).split('/'),cityBadge=options.cities?`<rect x="${{center-62}}" y="${{top-51}}" width="124" height="48" rx="12" fill="${{medal}}" stroke="none"/><text x="${{center}}" y="${{top-30}}" text-anchor="middle" class="podium-city">${{esc(cityParts[0])}}</text><text x="${{center}}" y="${{top-12}}" text-anchor="middle" class="podium-city-uf">${{esc(cityParts[1]||'')}}</text>`:'',badge=options.cities?cityBadge:options.pairs?`<rect x="${{center-46}}" y="${{top-50}}" width="92" height="38" rx="19" fill="${{medal}}" stroke="#fff" stroke-width="4"/><text x="${{center}}" y="${{top-25}}" text-anchor="middle" class="podium-pair">${{esc(item.label)}}</text>`:`<circle cx="${{center}}" cy="${{top-31}}" r="35" fill="${{medal}}" stroke="none" filter="url(#sphere-shadow)"/><text x="${{center}}" y="${{top-31}}" text-anchor="middle" dominant-baseline="central" class="podium-number">${{esc(item.label)}}</text>`;
        const medalFill=options.cities?`url(#city-podium-${{index<3?index:'base'}})`:`url(#podium-${{index<3?index:'base'}})`,rankFill=options.cities?`url(#city-rank-${{index<3?index:'base'}})`:`url(#rank-${{index<3?index:'base'}})`;
        return `<g class="podium-hit" tabindex="0" role="img" aria-label="${{esc(tooltip)}}" data-tooltip="${{esc(tooltip)}}">${{star}}<rect x="${{center-barWidth/2}}" y="${{top}}" width="${{barWidth}}" height="${{barHeight}}" rx="12" fill="${{medalFill}}" stroke="${{medal}}" stroke-width="1.5"/><text x="${{center}}" y="${{base-17}}" text-anchor="middle" class="podium-count">${{fmt(item.value)}}x</text>${{badge}}<rect x="${{center-56}}" y="${{base+16}}" width="112" height="32" rx="9" fill="${{rankFill}}" stroke="rgba(255,255,255,.42)"/><text x="${{center}}" y="${{base+39}}" text-anchor="middle" class="podium-rank">${{rank}}º lugar</text></g>`;
      }}).join('');
      const cityDefs=options.cities?`<linearGradient id="city-podium-0" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#fff0a7"/><stop offset=".3" stop-color="#f9d46a"/><stop offset="1" stop-color="#b9821d"/></linearGradient><linearGradient id="city-podium-1" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#f4f8fb"/><stop offset=".32" stop-color="#d5e0e9"/><stop offset="1" stop-color="#778b9d"/></linearGradient><linearGradient id="city-podium-2" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#ffd1ad"/><stop offset=".32" stop-color="#d89267"/><stop offset="1" stop-color="#80513c"/></linearGradient><linearGradient id="city-podium-base" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#66ece5"/><stop offset=".32" stop-color="#29bac2"/><stop offset="1" stop-color="#176172"/></linearGradient><linearGradient id="city-rank-0" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#f8d876"/><stop offset="1" stop-color="#9d6e16"/></linearGradient><linearGradient id="city-rank-1" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#dce6ed"/><stop offset="1" stop-color="#586d81"/></linearGradient><linearGradient id="city-rank-2" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#d18d64"/><stop offset="1" stop-color="#6e4636"/></linearGradient><linearGradient id="city-rank-base" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#317e8c"/><stop offset="1" stop-color="#142c3b"/></linearGradient>`:'';
      return `<svg viewBox="0 0 ${{width}} ${{height}}" style="width:100%;min-width:0;height:500px" role="img" aria-label="Pódio dos dez ${{options.cities?'cidades com ganhadores da Sena':options.pairs?'pares mais repetidos':'números mais frequentes'}} ${{scope}}, em ordem da primeira à décima posição"><defs><linearGradient id="arena" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#13283c"/><stop offset=".56" stop-color="#0b1725"/><stop offset="1" stop-color="#101c28"/></linearGradient><linearGradient id="arena-arc" x1="0" y1="0" x2="1" y2="0"><stop stop-color="#182b3d"/><stop offset=".5" stop-color="#6c91ad"/><stop offset="1" stop-color="#1b2b3b"/></linearGradient><linearGradient id="podium-0" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#fff0a7"/><stop offset=".3" stop-color="#f9d46a"/><stop offset="1" stop-color="#b9821d"/></linearGradient><linearGradient id="podium-1" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#f4f8fb"/><stop offset=".32" stop-color="#d5e0e9"/><stop offset="1" stop-color="#778b9d"/></linearGradient><linearGradient id="podium-2" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#ffd1ad"/><stop offset=".32" stop-color="#d89267"/><stop offset="1" stop-color="#80513c"/></linearGradient><linearGradient id="podium-base" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#66ece5"/><stop offset=".32" stop-color="#29bac2"/><stop offset="1" stop-color="#176172"/></linearGradient><linearGradient id="rank-0" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#f8d876"/><stop offset="1" stop-color="#9d6e16"/></linearGradient><linearGradient id="rank-1" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#dce6ed"/><stop offset="1" stop-color="#586d81"/></linearGradient><linearGradient id="rank-2" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#d18d64"/><stop offset="1" stop-color="#6e4636"/></linearGradient><linearGradient id="rank-base" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#317e8c"/><stop offset="1" stop-color="#142c3b"/></linearGradient><linearGradient id="stage" x1="0" y1="0" x2="0" y2="1"><stop stop-color="#65798a"/><stop offset=".18" stop-color="#34485b"/><stop offset=".55" stop-color="#172637"/><stop offset="1" stop-color="#0c1722"/></linearGradient><filter id="soft-glow" x="-30%" y="-30%" width="160%" height="160%"><feGaussianBlur stdDeviation="5" result="blur"/><feMerge><feMergeNode in="blur"/><feMergeNode in="SourceGraphic"/></feMerge></filter><filter id="sphere-shadow" x="-45%" y="-35%" width="190%" height="190%"><feGaussianBlur in="SourceAlpha" stdDeviation="4" result="blur"/><feOffset in="blur" dx="0" dy="8" result="offsetBlur"/><feComponentTransfer><feFuncA type="linear" slope=".72"/></feComponentTransfer><feMerge><feMergeNode/><feMergeNode in="SourceGraphic"/></feMerge></filter><filter id="star-glow" x="-70%" y="-70%" width="240%" height="240%"><feGaussianBlur stdDeviation="7" result="blur"/><feFlood flood-color="#f6b923" flood-opacity=".8"/><feComposite in2="blur" operator="in"/><feMerge><feMergeNode/><feMergeNode in="SourceGraphic"/></feMerge></filter>${{cityDefs}}</defs><style>.podium-hit{{cursor:help}}.podium-hit:hover rect{{filter:brightness(1.08) drop-shadow(0 3px 4px rgba(20,38,50,.2))}}.podium-star{{fill:#ffd458;stroke:#fff1b4;stroke-width:2;filter:url(#star-glow);paint-order:stroke}}.podium-axis-title{{font:600 15px Roboto,system-ui;fill:#fff}}.podium-number{{font:900 32px Roboto,system-ui;fill:#fff}}.podium-pair{{font:900 21px Roboto,system-ui;fill:#fff}}.podium-city{{font:700 12px Roboto,system-ui;fill:#fff}}.podium-city-uf{{font:600 11px Roboto,system-ui;fill:#fff}}.podium-count{{font:900 28px Roboto,system-ui;fill:#fff}}.podium-rank{{font:600 18px Roboto,system-ui;fill:#fff}}</style><rect width="${{width}}" height="${{height}}" rx="22" fill="url(#arena)" stroke="none" stroke-width="0"/><g fill="#b7e8ff" opacity=".42"><circle cx="88" cy="94" r="2"/><circle cx="309" cy="74" r="1.5"/><circle cx="613" cy="118" r="2"/><circle cx="1044" cy="78" r="1.5"/><circle cx="1283" cy="118" r="2"/></g><ellipse cx="700" cy="414" rx="675" ry="47" fill="#08121c" opacity=".75"/><rect x="18" y="387" width="1364" height="66" rx="32" fill="url(#stage)" stroke="#71879b" stroke-width="2"/><path d="M44 397 C320 411 1090 411 1356 397" fill="none" stroke="#d7e8f2" stroke-width="2" opacity=".54"/><path d="M26 438 C325 463 1080 463 1374 438" fill="none" stroke="#41d5e4" stroke-width="4" opacity=".85" filter="url(#soft-glow)"/><path d="M28 447 C320 474 1080 474 1372 447" fill="none" stroke="#d7ad52" stroke-width="3" opacity=".72"/>${{entries}}<text x="${{width/2}}" y="490" text-anchor="middle" class="podium-axis-title">Posição no ranking</text><text x="16" y="250" transform="rotate(-90 16 250)" text-anchor="middle" class="podium-axis-title">${{options.cities?'Concursos':options.pairs?'Ocorrências':'Aparições'}}</text></svg>`;
    }}
    function topPodiumItems() {{
      if (topPodiumWindow === 'all') return A.frequency.slice(0,10).map(item=>({{label:numberLabel(item.number),value:item.count}}));
      return A.recent[topPodiumWindow].top.map(item=>({{label:numberLabel(item.number),value:item.count}}));
    }}
    function topPodiumScope() {{
      return topPodiumWindow === 'all' ? `em todos os ${{fmt(A.contests)}} concursos` : `nos últimos ${{topPodiumWindow}} concursos`;
    }}
    function pairPodiumItems() {{
      const pairs=pairPodiumWindow==='all'?A.top_pairs:A.pair_recent[pairPodiumWindow];
      return pairs.slice(0,10).map(item=>({{label:item.combo,value:item.count}}));
    }}
    function pairPodiumScope() {{
      return pairPodiumWindow === 'all' ? `em todo o histórico de ${{fmt(A.contests)}} concursos` : `nos últimos ${{pairPodiumWindow}} concursos`;
    }}
    function lineSvg(rows, valueKey, options={{}}) {{
      const width=1600,height=options.height||350,left=options.currency?178:100,right=25,top=32,bottom=78; const values=rows.map(row=>Number(row[valueKey])); const rawMin=Math.min(...values),rawMax=Math.max(...values),tickCount=options.yTickCount||5,tickStep=Math.max(1,Math.ceil((rawMax-rawMin)/Math.max(1,tickCount-1))); const min=options.yAxis?Math.floor(rawMin/tickStep)*tickStep:rawMin,max=options.yAxis?min+tickStep*(tickCount-1):rawMax,span=(max-min)||1; const x=(i)=>left+i*(width-left-right)/Math.max(rows.length-1,1); const y=(v)=>top+(max-v)/span*(height-top-bottom); const points=rows.map((row,i)=>`${{x(i)}},${{y(Number(row[valueKey]))}}`).join(' '); const labels=rows.map((row,i)=>i%Math.ceil(rows.length/16)===0?`<text x="${{x(i)}}" y="${{height-28}}" text-anchor="middle" class="svg-axis">${{row.year}}</text>`:'').join(''); const dots=rows.map((row,i)=>`<circle cx="${{x(i)}}" cy="${{y(Number(row[valueKey]))}}" r="${{options.tooltip?5:3}}" fill="${{options.color||'#158f8b'}}"><title>${{options.tooltip?`${{row.year}} · ${{esc(options.tooltip)}}: ${{Number(row[valueKey]).toLocaleString('pt-BR')}}`:`${{row.year}}: ${{Number(row[valueKey]).toLocaleString('pt-BR')}}`}}</title></circle>`).join(''); const yTicks=options.yAxis?Array.from({{length:tickCount}},(_,index)=>{{const value=min+tickStep*index,yy=y(value);return `<line x1="${{left}}" y1="${{yy}}" x2="${{width-right}}" y2="${{yy}}" class="grid"/><text x="${{left-10}}" y="${{yy+4}}" text-anchor="end" class="svg-axis">${{options.currency?new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL',maximumFractionDigits:0}}).format(value):fmt(value)}}</text>`;}}).join(''):''; const xTitle=esc(options.xLabel||'Ano'),yTitle=esc(options.yLabel||(options.currency?'Valor (R$)':'Valor')),yTitleCenter=top+(height-top-bottom)/2; return `<svg viewBox="0 0 ${{width}} ${{height}}" style="height:${{height}}px" role="img" aria-label="${{esc(options.aria||'gráfico de linha')}}"><style>.svg-axis{{font:15px Roboto,system-ui;fill:#a9bdce}}.svg-axis-title{{font:16px Roboto,system-ui;font-weight:600;fill:#fff}}.grid{{stroke:#34495d;stroke-width:1}}</style>${{yTicks}}<line x1="${{left}}" y1="${{top}}" x2="${{left}}" y2="${{height-bottom}}" stroke="#b9c6d0"/><line x1="${{left}}" y1="${{height-bottom}}" x2="${{width-right}}" y2="${{height-bottom}}" stroke="#b9c6d0"/><polyline fill="none" stroke="${{options.color||'#158f8b'}}" stroke-width="3" points="${{points}}"/>${{dots}}${{labels}}<text x="${{left+(width-left-right)/2}}" y="${{height-5}}" text-anchor="middle" class="svg-axis-title">${{xTitle}}</text><text x="18" y="${{yTitleCenter}}" transform="rotate(-90 18 ${{yTitleCenter}})" text-anchor="middle" class="svg-axis-title">${{yTitle}}</text></svg>`;
    }}
    function table(headers, rows, numeric=[], tableClass='') {{ if(!rows.length) return '<div class="empty">Nenhum registro.</div>'; return `<div class="table-wrap ${{tableClass}}"><table><thead><tr>${{headers.map((h,i)=>`<th class="${{numeric.includes(i)?'num':''}}">${{esc(h)}}</th>`).join('')}}</tr></thead><tbody>${{rows.map(row=>`<tr>${{row.map((cell,i)=>`<td class="${{numeric.includes(i)?'num':''}}">${{cell}}</td>`).join('')}}</tr>`).join('')}}</tbody></table></div>`; }}
    function renderOverview(windowSize) {{
      const top=A.insights.most_frequent, low=A.insights.least_frequent, shapes=A.draw_shapes, prize=A.insights.largest_prize, jackpot=A.insights.jackpot_contests, last=A.last_draw;
      const pairItems=A.top_pairs.slice(0,10).map(item=>({{label:item.combo,value:item.count}}));
      const annualRows=A.annual.map(item=>[String(item.year),fmt(item.contests),item.avg_sum.toLocaleString('pt-BR'),String(item.median_sum),item.avg_odd.toLocaleString('pt-BR'),pct(item.pct_consecutive),item.avg_repeat.toLocaleString('pt-BR'),String(item.number_10),String(item.cumulative_10),numberLabel(item.top_number),String(item.top_count)]);
      $('#overview').innerHTML=`<div class="cards">${{card('Concursos',fmt(A.contests),`${{A.first_date}} a ${{A.last_date}}`)}}${{card('Número mais frequente',numberLabel(top.number),`${{fmt(top.count)}} aparições`)}}${{card('Número menos frequente',numberLabel(low.number),`${{fmt(low.count)}} aparições`)}}${{card('Concursos com ganhador',fmt(jackpot.with_winner),'Ao menos 1 ganhador por concurso')}}${{card('Concursos sem ganhador',fmt(jackpot.without_winner),'Não houve prêmio de 6 dezenas')}}</div><div class="grid">${{panel('Top 10', '', `<div style="display:flex;justify-content:center;gap:8px;flex-wrap:wrap;margin:0 0 12px">${{[['all','Todos os jogos'],['100','Últimos 100'],['50','Últimos 50'],['10','Últimos 10']].map(([value,label])=>`<button type="button" class="top-podium-filter ${{topPodiumWindow===value?'active':''}}" data-window="${{value}}" aria-pressed="${{topPodiumWindow===value}}">${{label}}</button>`).join('')}}</div><div id="topPodiumChart" class="chart">${{podiumSvg(topPodiumItems(),topPodiumScope())}}</div>`, 'wide podium-panel')}}${{panel('Pares mais repetidos', '', `<div style="display:flex;justify-content:center;gap:8px;flex-wrap:wrap;margin:0 0 12px">${{[['all','Todos os jogos'],['100','Últimos 100'],['50','Últimos 50'],['10','Últimos 10']].map(([value,label])=>`<button type="button" class="pair-podium-filter ${{pairPodiumWindow===value?'active':''}}" data-window="${{value}}" aria-pressed="${{pairPodiumWindow===value}}">${{label}}</button>`).join('')}}</div><div id="pairPodiumChart" class="chart">${{podiumSvg(pairPodiumItems(),pairPodiumScope(),{{pairs:true}})}}</div>`, 'wide podium-panel')}}${{panel('Progressão da soma média', '', `<div class="chart">${{lineSvg(A.annual,'avg_sum',{{color:'#a78bfa',aria:'soma média anual',tooltip:'média da soma',xLabel:'Ano',yLabel:'Média da soma',yAxis:true}})}}</div>`, 'wide')}}${{panel('Evolução anual', '', table(['Ano','Concursos','Média soma','Mediana soma','Média ímpares','% consecutivos','Média repetição','Aparições 10','Acumulado 10','Líder','Contagem líder'],annualRows,[0,1,2,3,4,5,6,7,8,9,10],'table-no-scroll'), 'wide')}}${{panel('Distribuição de ímpares', '', `<div class="chart">${{barSvg(shapes.odd_counts.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#29bac2',aria:'distribuição de ímpares',tooltip:'concursos',xLabel:'Ímpares por concurso',yLabel:'Concursos',vertical:true,barWidth:70,barFill:.88,valueFontSize:22,valueFontWeight:300}})}}</div>`)}}${{panel('Combinações repetidas', '', `<div class="chart">${{barSvg(Object.values(A.combinations).map(item=>({{label:`${{item.size}} dezenas`,value:item.repeated_distinct}})),{{color:'#29bac2',aria:'combinações distintas repetidas',tooltip:'combinações repetidas',xLabel:'Tamanho da combinação',yLabel:'Combinações repetidas',vertical:true,barWidth:70,barFill:.88,valueFontSize:22,valueFontWeight:300}})}}</div>`)}}</div><div class="cards prize-cards">${{card('Maior prêmio pago',new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(prize.value),`Concurso ${{fmt(prize.contest)}} · ${{prize.year}}`)}}${{card('Maior valor pago com 5 dezenas',new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(A.insights.largest_prize5.value),`Concurso ${{fmt(A.insights.largest_prize5.contest)}}`)}}${{card('Maior valor pago com 4 dezenas',new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(A.insights.largest_prize4.value),`Concurso ${{fmt(A.insights.largest_prize4.contest)}}`)}}${{card('Concurso com maior rateio',fmt(A.insights.contest_highest_rateio.winners),`${{new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(A.insights.contest_highest_rateio.value)}} por ganhador${{A.insights.contest_highest_rateio.winners===1?'':'es'}} · Concurso ${{fmt(A.insights.contest_highest_rateio.contest)}}`)}}${{card('Maior prêmio com 1 ganhador',new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(A.insights.largest_single_winner.value),`Concurso ${{fmt(A.insights.largest_single_winner.contest)}}`)}}</div><div class="grid">${{panel('Progressão dos prêmios', '', `<div class="chart">${{lineSvg(A.prize_annual,'max_prize',{{color:'#29bac2',aria:'maior rateio pago por ano',tooltip:'maior prêmio pago',xLabel:'Ano',yLabel:'Prêmio máximo (R$)',yAxis:true,currency:true,height:520,yTickCount:9}})}}</div>`, 'wide')}}</div><div class="grid">${{panel('Progressão dos custos operacionais', '', `<div class="chart">${{lineSvg(A.net_annual,'max_net',{{color:'#ef5350',aria:'maior custo operacional estimado por ano',tooltip:'custos operacionais',xLabel:'Ano',yLabel:'Arrecadação - prêmios = Custos operacionais',yAxis:true,currency:true,height:520,yTickCount:9}})}}</div>`, 'wide')}}</div><div class="grid">${{panel('Top 10 concursos por arrecadação', '', table(['Rank','Concurso','Data','Arrecadação total','Prêmio 6 acertos','Prêmio 5 acertos','Prêmio 4 acertos','Total dos prêmios','Custos operacionais'],A.revenue_top10.map((item,index)=>[String(index+1),fmt(item.contest),item.date,new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(item.revenue),new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(item.prize6),new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(item.prize5),new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(item.prize4),new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(item.prize6+item.prize5+item.prize4),new Intl.NumberFormat('pt-BR',{{style:'currency',currency:'BRL'}}).format(item.revenue-item.prize6-item.prize5-item.prize4)]),[0,1,3,4,5,6,7,8]),'wide')}}</div>`;
      bindPodiumTooltips($('#overview'));
      document.querySelectorAll('.top-podium-filter').forEach(button=>button.addEventListener('click',()=>{{
        topPodiumWindow=button.dataset.window;
        document.querySelectorAll('.top-podium-filter').forEach(item=>{{const active=item.dataset.window===topPodiumWindow;item.classList.toggle('active',active);item.setAttribute('aria-pressed',String(active));}});
        $('#topPodiumChart').innerHTML=podiumSvg(topPodiumItems(),topPodiumScope());
        bindPodiumTooltips($('#topPodiumChart'));
      }}));
      document.querySelectorAll('.pair-podium-filter').forEach(button=>button.addEventListener('click',()=>{{
        pairPodiumWindow=button.dataset.window;
        document.querySelectorAll('.pair-podium-filter').forEach(item=>{{const active=item.dataset.window===pairPodiumWindow;item.classList.toggle('active',active);item.setAttribute('aria-pressed',String(active));}});
        $('#pairPodiumChart').innerHTML=podiumSvg(pairPodiumItems(),pairPodiumScope(),{{pairs:true}});
        bindPodiumTooltips($('#pairPodiumChart'));
      }}));
    }}
    function renderFrequency() {{
      const scope=windowSize=>windowSize==='all'?'Todos os jogos':`Últimos ${{windowSize}}`;
      const filterButtons=(target,selected)=>[['all','Todos os jogos'],['100','Últimos 100'],['50','Últimos 50'],['10','Últimos 10']].map(([value,label])=>`<button type="button" class="frequency-filter ${{selected===value?'active':''}}" data-target="${{target}}" data-window="${{value}}" aria-pressed="${{selected===value}}">${{label}}</button>`).join('');
      const allBottom=[...A.frequency].sort((a,b)=>a.count-b.count||a.number-b.number);
      const topWindow=frequencyWindows.top,bottomWindow=frequencyWindows.bottom,heatmapWindow=frequencyWindows.heatmap,decadesWindow=frequencyWindows.decades;
      const top=topWindow==='all'?A.frequency.slice(0,10):A.recent[String(topWindow)].top;
      const bottom=bottomWindow==='all'?allBottom.slice(0,10):A.recent[String(bottomWindow)].bottom;
      const heatmapData=(heatmapWindow==='all'?A.frequency:A.recent[String(heatmapWindow)].counts).slice().sort((a,b)=>a.number-b.number);
      const decadeSource=decadesWindow==='all'?A.frequency:A.recent[String(decadesWindow)].counts;
      const decadeStats=Array.from({{length:6}},(_,index)=>{{const first=index*10+1,last=first+9,numbers=decadeSource.filter(item=>item.number>=first&&item.number<=last),value=numbers.reduce((sum,item)=>sum+item.count,0),maximum=Math.max(...numbers.map(item=>item.count)),leaders=numbers.filter(item=>item.count===maximum);return {{label:`${{numberLabel(first)}}–${{numberLabel(last)}}`,value,leaders,maximum}};}});
      const decadeData=decadeStats.map(({{label,value}})=>({{label,value}}));
      const pieColors=['#4fc3d0','#8874dc','#e6b84e','#e47a65','#5ca9e6','#79bb72'];
      const decadeRanking=decadeStats.map((group,index)=>{{const share=group.value/decadeStats.reduce((sum,item)=>sum+item.value,0);return `<div class="decade-rank-row"><span class="decade-rank-range"><i class="decade-rank-swatch" style="--range-color:${{pieColors[index]}}"></i>${{group.label}}</span><span class="decade-rank-number">${{group.leaders.map(item=>numberLabel(item.number)).join(', ')}}</span><span class="decade-rank-metrics"><strong class="decade-rank-count">${{fmt(group.maximum)}} aparições</strong><small class="decade-rank-share">${{pct(share,2)}} do total</small></span></div>`;}}).join('');
      const heatMin=Math.min(...heatmapData.map(item=>item.count)),heatMax=Math.max(...heatmapData.map(item=>item.count));
      const heatmapCells=heatmapData.map(item=>{{const ratio=heatMax===heatMin?0.5:(item.count-heatMin)/(heatMax-heatMin);const hue=Math.round(38-38*ratio),lightness=Math.round(43-25*ratio),color=`hsl(${{hue}},${{Math.round(92-10*ratio)}}%,${{lightness}}%)`,textColor=ratio<.25?'#21140b':'#fff7f1',label=numberLabel(item.number),tooltip=`Dezena ${{label}} · ${{fmt(item.count)}} aparições`;return `<button type="button" class="heatmap-cell" role="gridcell" aria-label="${{esc(tooltip)}}" data-tooltip="${{esc(tooltip)}}" style="background:${{color}};color:${{textColor}}">${{label}}</button>`;}}).join('');
      const heatLegend=`<span>Menos · ${{fmt(heatMin)}}</span><span class="heatmap-gradient" aria-hidden="true"></span><span>Mais · ${{fmt(heatMax)}} aparições</span>`;
      const combinationCards=[[6,'Senas'],[5,'Quinas'],[4,'Quadras'],[3,'Ternos'],[2,'Duplas']].map(([size,label])=>{{const item=A.combinations[String(size)];return card(`${{label}} repetidas`,fmt(item.repeated_distinct),`${{fmt(item.extra_repetitions)}} repetições extras · pico ${{fmt(item.max_count)}}x`);}}).join('');
      const overallRows=A.frequency.map(item=>[String(item.rank),numberLabel(item.number),fmt(item.count),pct(item.inclusion_rate,2),`${{item.ci_low.toLocaleString('pt-BR')}}%–${{item.ci_high.toLocaleString('pt-BR')}}%`,String(item.last_contest),String(item.current_gap),String(item.longest_gap),item.difference_from_expected.toLocaleString('pt-BR'),item.count>=A.insights.expected_frequency?'<span class="pill">acima</span>':'<span class="pill orange">abaixo</span>']);
      $('#frequency').innerHTML=`${{panel('Frequência de senas, quinas, quadras, ternos e duplas', 'subcombinações que apareceram em mais de um concurso', `<div class="cards">${{combinationCards}}</div>`, 'wide')}}${{panel(`Participação por faixa de dezenas · ${{scope(decadesWindow)}}`, '', `<div class="controls frequency-filters">${{filterButtons('decades',decadesWindow)}}</div><div class="pie-analysis-layout"><div class="chart pie-chart">${{pieSvg(decadeData)}}</div><div class="decade-ranking"><div class="decade-ranking-head"><span>Faixa</span><span>Dezena líder</span><span>Frequência e participação</span></div><div class="decade-rank-list">${{decadeRanking}}</div></div></div><p class="legend">Cada fatia mostra a participação daquela faixa no total de dezenas sorteadas durante o período filtrado. As seis fatias somam 100%. O ranking ao lado usa o mesmo filtro.</p>`, 'wide')}}<div class="grid">${{panel(`Top 10 · ${{scope(topWindow)}}`, '', `<div class="controls frequency-filters">${{filterButtons('top',topWindow)}}</div><div class="chart">${{barSvg(top.map(item=>({{label:numberLabel(item.number),value:item.count}})),{{color:'#158f8b',xLabel:'Dezena',yLabel:'Aparições'}})}}</div>`)}}${{panel(`Menos frequentes · ${{scope(bottomWindow)}}`, '', `<div class="controls frequency-filters">${{filterButtons('bottom',bottomWindow)}}</div><div class="chart">${{barSvg(bottom.map(item=>({{label:numberLabel(item.number),value:item.count}})),{{color:'#e47a44',xLabel:'Dezena',yLabel:'Aparições'}})}}</div>`)}}</div>${{panel('Ranking histórico completo', 'base teórica: 10% por concurso; intervalo de 95% exibido', table(['Rank','Dezena','Aparições','Taxa por concurso','IC 95%','Último concurso','Atraso atual','Maior intervalo','Diferença da média','Leitura'],overallRows,[0,2,3,4,5,6,7,8]))}}${{panel('Mapa de calor · dezenas 1 a 60', '', `<div class="controls frequency-filters">${{filterButtons('heatmap',heatmapWindow)}}</div><div class="heatmap-axis-wrap"><span class="heatmap-axis-y">Faixas de dezenas</span><div class="heatmap-grid" role="grid" aria-label="Mapa de calor em seis linhas e dez colunas, dezenas 1 a 60">${{heatmapCells}}</div></div><div class="heatmap-axis-x">Dezena</div><div class="heatmap-legend">${{heatLegend}}</div>`, 'wide')}}`;
      bindPodiumTooltips($('#frequency'));
      document.querySelectorAll('.frequency-filter').forEach(button=>button.addEventListener('click',()=>{{frequencyWindows[button.dataset.target]=button.dataset.window;renderFrequency();}}));
    }}
    function renderCombos() {{
      const summaries=[[2,'Dupla','repetida'],[3,'Terno','repetido'],[4,'Quadra','repetida'],[5,'Quina','repetida'],[6,'Sena','repetida']].map(([size,label,agreement])=>{{const item=A.combinations[String(size)],leader=item.top[0],extras=leader?leader.count-1:0,countText=leader?`${{fmt(leader.count)}} ${{leader.count===1?'ocorrência':'ocorrências'}}`:'',extraText=`${{fmt(extras)}} ${{extras===1?'repetição extra':'repetições extras'}}`;return card(`${{label}} mais ${{agreement}}`,leader?esc(leader.combo):'Nenhuma repetida',leader?`${{countText}} · ${{extraText}}`:'0 repetições · máximo 1 aparição');}}).join('')+card('Par menos sorteado',esc(A.combinations['2'].least.combo),`${{fmt(A.combinations['2'].least.count)}} aparições · ${{fmt(A.combinations['2'].least.tied)}} pares empatados no mínimo`);
      const exactTotal=A.model.baseline.exact_combo_denominator;
      const exactUnique=A.combinations['6'].distinct;
      const exactRemaining=exactTotal-exactUnique;
      const exactPercent=(exactUnique/exactTotal*100).toLocaleString('pt-BR',{{minimumFractionDigits:4,maximumFractionDigits:4}});
      const exactCoverage=panel('Combinações de 6 dezenas já sorteadas', '', `<div class="exact-combination-summary"><div><strong>${{fmt(exactUnique)}}</strong><span>combinações distintas sorteadas</span></div><span class="exact-combination-of">de</span><div><strong>${{fmt(exactTotal)}}</strong><span>possibilidades de 6 dezenas entre 60</span></div><p class="exact-combination-note">${{exactPercent}}% do total · ${{fmt(exactRemaining)}} combinações ainda não sorteadas</p></div>`, 'wide');
      $('#combos').innerHTML=`${{panel('Dados de todos os concursos', '', `<div class="cards">${{summaries}}</div>`, 'wide')}}<div class="grid"><div class="panel">${{panel('Pares líderes', '', `<div class="chart">${{barSvg(A.top_pairs.slice(0,15).map(item=>({{label:item.combo,value:item.count}})),{{color:'#e47a44',xLabel:'Par de dezenas',yLabel:'Ocorrências',labelFontSize:16,axisFontSize:16,valueFontSize:22,valueFontWeight:700}})}}</div>`)}}</div><div class="panel">${{panel('Ternos líderes', '', `<div class="chart">${{barSvg(A.top_triples.slice(0,15).map(item=>({{label:item.combo,value:item.count}})),{{color:'#5b9bd5',xLabel:'Terno de dezenas',yLabel:'Ocorrências',labelFontSize:16,axisFontSize:16,valueFontSize:22,valueFontWeight:700}})}}</div>`)}}</div></div>${{exactCoverage}}`;
    }}
    function renderPatterns() {{
      const periodHeaders=['Dezena',...A.periods.map(period=>esc(period.period))];
      const periodRows=[['Concursos',...A.periods.map(period=>fmt(period.contests))],...Array.from({{length:60}},(_,i)=>[numberLabel(i+1),...A.periods.map(period=>period.rates[String(i+1)].toLocaleString('pt-BR'))])];
      const dist=A.draw_shapes.sum_bins.map(item=>({{label:item.label,value:item.count}}));
      const test=A.insights.frequency_chi_square;
      const testResult=test.significant?'Significativo':'Não significativo';
      const temporal=A.temporal_patterns, formatP=value=>value<0.0001?'< 0,0001':value.toLocaleString('pt-BR',{{minimumFractionDigits:4,maximumFractionDigits:4}}), fixed=value=>Number(value).toLocaleString('pt-BR',{{minimumFractionDigits:3,maximumFractionDigits:3}});
      const autocorrelationRows=temporal.autocorrelation.map(item=>[item.series,...item.values.map(value=>`${{fixed(value.correlation)}} · ${{value.inside_band?'dentro':'fora'}}`)]);
      const runRows=[['Soma acima/abaixo da mediana',temporal.runs.sum],['Maioria par/ímpar · empates 3/3 excluídos',temporal.runs.parity]].map(([label,item])=>[label,fmt(item.n),fmt(item.runs),fixed(item.expected),fixed(item.z),formatP(item.p_value)]);
      const permutation=temporal.permutation, gapTest=temporal.gaps;
      const overlapCards=`${{card('Dezenas compartilhadas',fixed(permutation.observed_shared),`nulo ${{fixed(permutation.null_shared)}} · IC 95% ${{fixed(permutation.shared_interval[0])}}–${{fixed(permutation.shared_interval[1])}} · p ${{formatP(permutation.shared_p)}}`)}}${{card('Jaccard médio',pct(permutation.observed_jaccard,2),`nulo ${{pct(permutation.null_jaccard,2)}} · IC 95% ${{pct(permutation.jaccard_interval[0],2)}}–${{pct(permutation.jaccard_interval[1],2)}} · p ${{formatP(permutation.jaccard_p)}}`)}}${{card('Distância de Hamming',fixed(permutation.observed_hamming),`nulo ${{fixed(12-2*permutation.null_shared)}} · IC 95% ${{fixed(12-2*permutation.shared_interval[1])}}–${{fixed(12-2*permutation.shared_interval[0])}} · p ${{formatP(permutation.shared_p)}}`)}}`;
      const gapCards=`${{card('Intervalo médio observado',`${{fixed(gapTest.mean_return)}} concursos`,`média geométrica esperada: 10 concursos`)}}${{card('Maior atraso atual',`${{fmt(gapTest.max_current_gap)}} concursos`,`dezena ${{numberLabel(gapTest.max_current_number)}}`)}}${{card('Limite 95% simulado',`${{fmt(gapTest.simulated_95_limit)}} concursos`,`máximo atraso atual em ${{fmt(gapTest.simulations)}} simulações`)}}${{card('Probabilidade de cauda',formatP(gapTest.tail_p),`simulações com máximo igual ou maior que o observado`)}}`;
      const quadrantColors=['#4fc3d0','#8874dc','#e6b84e','#e47a65'];
      const quadrantTicket=A.winning_quadrants.quadrants.map((quadrant,index)=>`<div class="quadrant-block" style="--qcolor:${{quadrantColors[index]}}"><div class="quadrant-header"><strong>Q${{index+1}} · ${{quadrant.name}}</strong><b>${{fmt(quadrant.appearances)}} aparições</b></div><div class="quadrant-number-grid">${{quadrant.numbers.map(number=>`<span class="quadrant-number">${{numberLabel(number)}}</span>`).join('')}}</div><small class="quadrant-note">${{fmt(quadrant.contests_with_number)}} de ${{fmt(A.winning_quadrants.winning_contests)}} concursos tiveram ao menos uma dezena deste quadrante</small></div>`).join('');
      $('#patterns').innerHTML=`${{panel('Teste de aderência qui-quadrado', 'histórico completo · frequências observadas versus 10% esperado', `<div class="cards frequency-test-cards">${{card('Estatística χ²',test.statistic.toLocaleString('pt-BR',{{minimumFractionDigits:3,maximumFractionDigits:3}}),`Σ (observado − esperado)² / esperado`)}}${{card('Valor crítico · 5%',test.critical_value.toLocaleString('pt-BR',{{minimumFractionDigits:3,maximumFractionDigits:3}}),`${{test.degrees_of_freedom}} graus de liberdade`)}}${{card('Esperado por dezena',A.insights.expected_frequency.toLocaleString('pt-BR',{{minimumFractionDigits:1,maximumFractionDigits:1}}),`em cada dezena, por ${{fmt(A.contests)}} concursos`)}}${{card('Resultado',testResult,`nível de significância: 5%`)}}</div><p class="legend">${{test.significant?'Como χ² observado é maior que o valor crítico, rejeita-se a hipótese de frequências iguais neste histórico.':'Como χ² observado não ultrapassa o valor crítico, não há evidência suficiente para rejeitar frequências iguais neste histórico.'}} O teste descreve os concursos passados e não prevê os próximos sorteios.</p>`, 'wide')}}${{panel('Autocorrelação serial · lags 1 a 3', `banda aproximada de 95%: ±${{fixed(temporal.autocorrelation_band)}}`, table(['Série','Lag 1 · r','Lag 2 · r','Lag 3 · r'],autocorrelationRows,[1,2,3]), 'wide')}}${{panel('Runs test · sequências acima/abaixo', 'z e p avaliam se as transições formam blocos incomuns', table(['Série binária','Concursos usados','Sequências observadas','Sequências esperadas','z','p'],runRows,[1,2,3,4,5]), 'wide')}}${{panel('Sobreposição entre concursos · permutação nula', `${{fmt(permutation.permutations)}} embaralhamentos da ordem dos sorteios`, `<div class="cards temporal-cards-three">${{overlapCards}}</div><p class="legend">A sobreposição e o Jaccard comparam concursos vizinhos reais com a ordem embaralhada. A distância de Hamming conta posições diferentes nas duas máscaras de 60 dezenas. Valores de p pequenos indicam distância da permutação nula; não são previsão de sorteios.</p>`, 'wide')}}${{panel('Intervalo de retorno e cauda de atrasos', `${{fmt(gapTest.simulations)}} simulações · cada concurso contém 6 dezenas distintas`, `<div class="cards temporal-cards-four">${{gapCards}}</div><p class="legend">O teste de cauda compara o maior atraso atual entre as 60 dezenas com o máximo obtido em amostras simuladas do mesmo tamanho, sob sorteios independentes e sem reposição.</p>`, 'wide')}}${{panel('Canhoto de 60 dezenas · 4 quadrantes', `${{fmt(A.winning_quadrants.winning_contests)}} concursos com ganhador de 6 dezenas`, `<div class="quadrant-ticket">${{quadrantTicket}}</div>`, 'wide')}}<div class="grid">${{panel('Distribuição das somas','faixas de soma das seis dezenas',`<div class="chart">${{barSvg(dist,{{color:'#158f8b',xLabel:'Faixa da soma',yLabel:'Concursos'}})}}</div>`)}}${{panel('Consecutivos entre concursos','quantidade de dezenas repetidas com o concurso anterior',`<div class="chart">${{barSvg(A.draw_shapes.previous_repeat_distribution.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#e47a44',xLabel:'Dezenas repetidas',yLabel:'Concursos'}})}}</div>`)}}</div><div class="grid">${{panel('Faixa 01–30','quantidade de dezenas baixas por concurso',`<div class="chart">${{barSvg(A.draw_shapes.low_counts.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#5b9bd5',xLabel:'Dezenas de 01 a 30',yLabel:'Concursos'}})}}</div>`)}}${{panel('Consecutivos no mesmo concurso','quantidade de pares consecutivos',`<div class="chart">${{barSvg(A.draw_shapes.consecutive_counts.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#70ad47',xLabel:'Pares consecutivos',yLabel:'Concursos'}})}}</div>`)}}${{panel('Finais 0–9','distribuição dos algarismos finais',`<div class="chart">${{barSvg(A.draw_shapes.ending_counts.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#8e7cc3',xLabel:'Algarismo final',yLabel:'Concursos'}})}}</div>`)}}${{panel('Dezenas por faixa','01–10 até 51–60',`<div class="chart">${{barSvg(A.draw_shapes.decade_counts.map(item=>({{label:item.label,value:item.count}})),{{color:'#d65f5f',xLabel:'Faixa de dezenas',yLabel:'Concursos'}})}}</div>`)}}</div>${{panel('Taxa por período de 5 anos','aparições por 100 concursos; útil para comparar períodos com tamanhos diferentes',table(periodHeaders,periodRows,Array.from({{length:A.periods.length}},(_,i)=>i+1),'table-no-scroll'),'wide')}}`;
    }}
    function gameCard(game) {{
      const profile=game.profile;
      return `<article class="game-card"><h3>${{esc(game.label)}}</h3><div class="balls">${{game.numbers.map(number=>`<span class="ball">${{numberLabel(number)}}</span>`).join('')}}</div><div class="game-meta">Índice relativo: <strong>${{game.score.toLocaleString('pt-BR')}}</strong><br />Soma ${{profile.sum}} · ${{profile.odd}} ímpares · ${{profile.low}} entre 01–30 · ${{profile.consecutive}} par(es) consecutivo(s)<br />${{esc(game.explanation)}}</div></article>`;
    }}
    function renderModel() {{
      const m=A.model, b=m.backtest, freqByNumber=Object.fromEntries(A.frequency.map(item=>[item.number,item]));
      const featureRows=m.features.slice(0,20).map(item=>{{const f=freqByNumber[item.number];return [String(item.rank),numberLabel(item.number),item.trend_score.toLocaleString('pt-BR'),item.overall_rate.toLocaleString('pt-BR')+'%',item.recent100_rate.toLocaleString('pt-BR')+'%',item.recent500_rate.toLocaleString('pt-BR')+'%',String(f.current_gap),String(f.longest_gap)];}});
      const distribution=b.distribution.map(item=>({{label:String(item.value),value:item.count}}));
      const weights=[{{label:'Histórico',value:45}},{{label:'Últimos 100',value:35}},{{label:'Últimos 500',value:20}}];
      const comparison=[{{label:'Modelo',value:b.model_ge3*100}},{{label:'Acaso',value:b.random_ge3*100}}];
      const cityRanking=(m.city_ranking||[]).map(item=>({{label:item.city,value:item.contests}}));
      $('#model').innerHTML=`<div class="model-note"><strong>Como ler:</strong> este índice combina frequência histórica (45%), janela recente de 100 concursos (35%) e janela de 500 concursos (20%). Ele é um ranking exploratório, não uma probabilidade nem uma previsão. O backtest usa validação cronológica: cada ranking foi calculado somente com o passado disponível naquele ponto.</div>${{panel('Composição do índice experimental','peso de cada janela no ranking',`<div class="chart">${{barSvg(weights,{{color:'#8e7cc3',aria:'pesos do índice experimental: histórico 45%, últimos 100 concursos 35%, últimos 500 concursos 20%',xLabel:'Janela histórica',yLabel:'Peso no índice (%)',valueFontWeight:500}})}}</div>`)}}<div class="cards">${{card('Base por dezena','10%', 'probabilidade matemática de inclusão') }}${{card('Combinação exata', '1 em '+fmt(m.baseline.exact_combo_denominator), 'um conjunto específico de 6 dezenas') }}${{card('Média no backtest',b.mean_hits.toLocaleString('pt-BR'),'dezenas compartilhadas por jogo') }}${{card('Base aleatória',b.random_mean_hits.toLocaleString('pt-BR'),'média esperada de acertos') }}${{card('Diferença observada',(b.difference_from_random>=0?'+':'')+b.difference_from_random.toLocaleString('pt-BR'),'não é evidência de vantagem futura') }}</div><div class="grid">${{panel('Backtest walk-forward','últimos '+fmt(b.checkpoints)+' pontos avaliados',`<dl class="metric-list"><div><dt>Concurso inicial</dt><dd>${{b.first_contest??'—'}}</dd></div><div><dt>Concurso final</dt><dd>${{b.last_contest??'—'}}</dd></div><div><dt>Modelo com 3+ dezenas</dt><dd>${{pct(b.model_ge3)}}</dd></div><div><dt>Acaso com 3+ dezenas</dt><dd>${{pct(b.random_ge3)}}</dd></div></dl><p class="legend">${{esc(b.note)}} A comparação é histórica e pode variar muito com a janela.</p>`)}}${{panel('Distribuição de acertos no backtest','interseção entre as 6 sugeridas e o sorteio real',`<div class="chart">${{barSvg(distribution,{{color:'#5b9bd5',aria:'distribuição de acertos no backtest',xLabel:'Dezenas acertadas',yLabel:'Jogos'}})}}</div>`)}}</div><div class="grid">${{panel('Acertos ao longo do backtest','cada ponto usa somente concursos anteriores',`<div class="chart">${{lineSvg(b.timeline,'hits',{{color:'#a78bfa',aria:'acertos do ranking experimental por concurso avaliado',xLabel:'Concurso avaliado',yLabel:'Dezenas acertadas',yAxis:true,yTickCount:5,tooltip:'dezenas acertadas'}})}}</div>`)}}${{panel('Concursos com 3 ou mais acertos','percentual observado versus referência aleatória',`<div class="chart">${{barSvg(comparison,{{color:'#8e7cc3',aria:'percentual de concursos com três ou mais dezenas acertadas, modelo versus acaso',xLabel:'Estratégia',yLabel:'Concursos (%)',valueFontWeight:500}})}}</div><p class="legend">A comparação descreve este backtest; diferenças pequenas podem decorrer da variação natural dos sorteios.</p>`)}}</div>${{panel('Ranking de cidades com mais ganhadores da Sena','',`<div class="chart">${{podiumSvg(cityRanking,'com ganhador de 6 dezenas',{{cities:true}})}}</div>`, 'wide podium-panel')}}${{panel('Ranking experimental de dezenas','20 primeiras posições do índice relativo',table(['Rank','Dezena','Índice','Taxa histórica','Últimos 100','Últimos 500','Atraso atual','Maior intervalo'],featureRows,[0,1,2,3,4,5,6,7],'table-no-scroll'))}}<div class="notice"><strong>Importante:</strong> atrasos, pares, trincas e padrões de soma são descrições do passado. Em sorteios independentes, uma dezena atrasada não fica “obrigada” a sair e um par frequente não se torna mais provável.</div>`;
      bindPodiumTooltips($('#model'));
    }}
    function renderFinalSuggestions() {{
      const games=A.model.suggestions.games;
      $('#recommendations').innerHTML=`<article class="panel"><div class="panel-head"><h2>Sugestões de jogos para exploração</h2><span class="caption">geradas automaticamente a partir da base histórica</span></div><div class="notice">Estas combinações são cenários para você explorar, usando frequência, recência, coocorrência e um filtro estrutural. Não existe garantia de que sairão, nem aumento da probabilidade matemática: cada combinação de 6 dezenas continua tendo a mesma chance no próximo sorteio.</div><div class="game-grid">${{games.map(gameCard).join('')}}</div><p class="legend">O “índice relativo” serve apenas para ordenar as sugestões dentro deste dashboard. Não deve ser interpretado como percentual de chance. Use as sugestões com responsabilidade e nunca aposte além do que pode perder.</p></article>`;
    }}
    function activate(section) {{ if(!document.getElementById(section)) section='overview'; document.querySelectorAll('.section').forEach(item=>item.classList.toggle('active',item.id===section)); document.querySelectorAll('.tab').forEach(item=>item.classList.toggle('active',item.dataset.section===section)); document.body.classList.toggle('overview-active',section==='overview'); localStorage.setItem('megaDashboardActiveSection',section); }}
    document.querySelectorAll('.tab').forEach(button=>button.addEventListener('click',()=>activate(button.dataset.section)));
    renderOverview(100); renderFrequency(); renderCombos(); renderPatterns(); renderModel(); renderFinalSuggestions(); activate(localStorage.getItem('megaDashboardActiveSection')||'overview');
  </script>
</body>
</html>"""


class DashboardHandler(BaseHTTPRequestHandler):
    analysis = None

    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/health":
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.end_headers()
            self.wfile.write(json.dumps({"ok": True, "contests": self.analysis["contests"]}).encode("utf-8"))
            return
        if path == '/dashboard-bg.jpeg':
            image_path = Path(__file__).resolve().parent / 'public' / 'dashboard-bg.jpeg'
            body = image_path.read_bytes()
            self.send_response(200)
            self.send_header('Content-Type', 'image/jpeg')
            self.send_header('Content-Length', str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        if path in ('/', '/index.html'):
            body = render_page(self.analysis).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        self.send_response(404)
        self.end_headers()

    def log_message(self, format, *args):
        return


def main():
    parser = argparse.ArgumentParser(description="Dashboard web da Mega-Sena")
    parser.add_argument("--file", type=Path, default=DEFAULT_SOURCE, help="caminho do arquivo Mega-Sena.xlsx")
    parser.add_argument("--host", default=DEFAULT_HOST)
    parser.add_argument("--port", type=int, default=DEFAULT_PORT)
    parser.add_argument("--open", action="store_true", help="abre o dashboard no navegador padrão")
    args = parser.parse_args()

    analysis = build_analysis(load_draws(args.file), args.file)
    DashboardHandler.analysis = analysis
    server = ThreadingHTTPServer((args.host, args.port), DashboardHandler)
    url = f"http://{args.host}:{args.port}/"
    print(f"Dashboard disponível em {url}")
    print(f"Concursos analisados: {analysis['contests']}")
    print("Pressione Ctrl+C para encerrar.")
    if args.open:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nEncerrando dashboard.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
