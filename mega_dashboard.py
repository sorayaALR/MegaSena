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
    for index in checkpoints:
        ranked = number_feature_scores(draws[:index])
        chosen = {row["number"] for row in ranked[:6]}
        actual = set(draws[index]["balls"])
        hit_count = len(chosen & actual)
        hit_counts[hit_count] += 1
        hits.append(hit_count)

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
        "note": "Backtest walk-forward: em cada ponto, o ranking usa somente concursos anteriores.",
    }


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
    expected = n * 6 / 60

    recent = {}
    for window in (10, 50, 100, 500):
        window_counter = Counter(number for draw in draws[-window:] for number in draw["balls"])
        recent[str(window)] = {
            "top": [{"number": number, "count": window_counter[number]} for number in sorted(numbers, key=lambda x: (-window_counter[x], x))[:10]],
            "bottom": [{"number": number, "count": window_counter[number]} for number in sorted(numbers, key=lambda x: (window_counter[x], x))[:10]],
        }

    annual = []
    years = sorted({draw["date"].year for draw in draws if draw["date"]})
    cumulative_10 = 0
    for year in years:
        year_draws = [draw for draw in draws if draw["date"] and draw["date"].year == year]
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
        "periods": period_rows,
        "combinations": combos,
        "top_pairs": combos["2"]["top"][:15],
        "top_triples": combos["3"]["top"][:15],
        "draw_shapes": draw_shapes,
        "model": model,
        "insights": {
            "expected_frequency": round(expected, 3),
            "most_frequent": {"number": ranking[0], "count": frequency[ranking[0]]},
            "least_frequent": {"number": bottom[0], "count": frequency[bottom[0]]},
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
  <style>
    :root {{ --ink:#18212b; --muted:#6b7785; --paper:#f7f8fa; --panel:#ffffff; --navy:#183b56; --teal:#158f8b; --orange:#e47a44; --line:#dfe5eb; --shadow:0 12px 30px rgba(24,59,86,.08); }}
    * {{ box-sizing:border-box; }}
    body {{ margin:0; color:var(--ink); background:var(--paper); font:14px/1.45 Inter, ui-sans-serif, system-ui, -apple-system, Segoe UI, sans-serif; }}
    .shell {{ max-width:1500px; margin:0 auto; padding:24px 28px 48px; }}
    header {{ display:flex; justify-content:space-between; align-items:flex-end; gap:20px; padding:12px 0 22px; border-bottom:1px solid var(--line); }}
    h1 {{ margin:0; font-size:clamp(28px,4vw,44px); line-height:1.05; letter-spacing:-.04em; color:var(--navy); }}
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
    .section {{ display:none; }}
    .section.active {{ display:block; }}
    .cards {{ display:grid; grid-template-columns:repeat(5,minmax(0,1fr)); gap:12px; margin:18px 0; }}
    .card, .panel {{ background:var(--panel); border:1px solid var(--line); border-radius:14px; box-shadow:var(--shadow); }}
    .card {{ padding:18px; min-height:118px; }}
    .card .label {{ color:var(--muted); font-size:12px; text-transform:uppercase; letter-spacing:.07em; font-weight:800; }}
    .card .value {{ margin:12px 0 2px; font-size:29px; font-weight:800; letter-spacing:-.04em; color:var(--navy); }}
    .card .note {{ color:var(--muted); font-size:12px; }}
    .grid {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:16px; margin:16px 0; }}
    .panel {{ padding:18px; overflow:hidden; }}
    .panel.wide {{ grid-column:1/-1; }}
    .panel-head {{ display:flex; justify-content:space-between; gap:12px; align-items:baseline; margin-bottom:12px; }}
    .caption {{ color:var(--muted); font-size:12px; }}
    .chart {{ min-height:300px; width:100%; overflow:auto; }}
    svg {{ width:100%; min-width:520px; height:300px; display:block; }}
    .table-wrap {{ overflow:auto; max-height:520px; border:1px solid var(--line); border-radius:10px; }}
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
    .final-recommendations {{ margin-top:28px; }}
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
    @media (max-width:1000px) {{ .cards {{ grid-template-columns:repeat(3,minmax(0,1fr)); }} .grid {{ grid-template-columns:1fr; }} .game-grid {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} .panel.wide {{ grid-column:auto; }} header {{ align-items:flex-start; flex-direction:column; }} .source {{ text-align:left; }} }}
    @media (max-width:620px) {{ .shell {{ padding:16px; }} .cards {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} .game-grid {{ grid-template-columns:1fr; }} .card {{ padding:14px; }} .card .value {{ font-size:24px; }} }}
  </style>
</head>
<body>
  <main class="shell">
    <header>
      <div><p class="eyebrow">Análise histórica + modelo experimental</p><h1>Mega-Sena</h1><p class="sub">Frequências, progressão, atrasos, combinações repetidas e cenários de jogos</p></div>
      <div class="source">Fonte: <strong>{esc(analysis['source'])}</strong><br />Concursos {analysis['first_contest']} a {analysis['last_contest']} · {analysis['first_date']} a {analysis['last_date']}</div>
    </header>
    <div class="controls">
      <span class="caption">Janela recente:</span>
      <select id="windowSelect"><option value="10">Últimos 10</option><option value="50">Últimos 50</option><option value="100" selected>Últimos 100</option><option value="500">Últimos 500</option></select>
      <div class="tabs"><button class="tab active" data-section="overview">Visão geral</button><button class="tab" data-section="frequency">Frequência</button><button class="tab" data-section="combos">Combinações</button><button class="tab" data-section="progression">Progressão</button><button class="tab" data-section="patterns">Padrões</button><button class="tab" data-section="model">Modelo experimental</button><button class="tab" data-section="recommendations">Sugestões de jogos</button></div>
    </div>
    <section id="overview" class="section active"></section>
    <section id="frequency" class="section"></section>
    <section id="combos" class="section"></section>
    <section id="progression" class="section"></section>
    <section id="patterns" class="section"></section>
    <section id="model" class="section"></section>
    <section id="recommendations" class="section final-recommendations"></section>
  </main>
  <script>
    const A = {payload};
    const $ = (selector) => document.querySelector(selector);
    const esc = (value) => String(value).replace(/[&<>\"']/g, (char) => ({{'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',"'":'&#39;'}}[char]));
    const fmt = (value) => new Intl.NumberFormat('pt-BR').format(value);
    const pct = (value, digits=1) => new Intl.NumberFormat('pt-BR', {{style:'percent', maximumFractionDigits:digits}}).format(value);
    const numberLabel = (n) => String(n).padStart(2,'0');
    function card(label, value, note) {{ return `<article class="card"><div class="label">${{label}}</div><div class="value">${{value}}</div><div class="note">${{note}}</div></article>`; }}
    function panel(title, caption, body, cls='') {{ return `<article class="panel ${{cls}}"><div class="panel-head"><h2>${{title}}</h2><span class="caption">${{caption}}</span></div>${{body}}</article>`; }}
    function barSvg(items, options={{}}) {{
      const width=760, height=Math.max(260, items.length*28+66), left=150, right=42, top=28, bottom=34;
      const max=Math.max(...items.map(item=>Number(item.value)),1); const barH=Math.min(22, (height-top-bottom)/items.length-5);
      const rows=items.map((item,i)=>{{ const y=top+i*((height-top-bottom)/items.length); const w=(Number(item.value)/max)*(width-left-right); return `<text x="${{left-10}}" y="${{y+barH*.78}}" text-anchor="end" class="svg-label">${{esc(item.label)}}</text><rect x="${{left}}" y="${{y}}" width="${{Math.max(w,2)}}" height="${{barH}}" rx="5" fill="${{options.color||'#158f8b'}}"/><text x="${{left+w+8}}" y="${{y+barH*.78}}" class="svg-value">${{fmt(item.value)}}</text>`; }}).join('');
      return `<svg viewBox="0 0 ${{width}} ${{height}}" role="img" aria-label="${{esc(options.aria||'gráfico de barras')}}"><style>.svg-label{{font:12px Inter,system-ui;fill:#526170}}.svg-value{{font:12px Inter,system-ui;font-weight:700;fill:#183b56}}.grid{{stroke:#e7edf1;stroke-width:1}}</style><line x1="${{left}}" y1="${{top-10}}" x2="${{left}}" y2="${{height-bottom}}" stroke="#dfe5eb"/>${{rows}}</svg>`;
    }}
    function lineSvg(rows, valueKey, options={{}}) {{
      const width=760,height=310,left=55,right=25,top=24,bottom=46; const values=rows.map(row=>Number(row[valueKey])); const min=Math.min(...values), max=Math.max(...values); const span=(max-min)||1; const x=(i)=>left+i*(width-left-right)/Math.max(rows.length-1,1); const y=(v)=>top+(max-v)/span*(height-top-bottom); const points=rows.map((row,i)=>`${{x(i)}},${{y(Number(row[valueKey]))}}`).join(' '); const labels=rows.map((row,i)=>i%Math.ceil(rows.length/8)===0?`<text x="${{x(i)}}" y="${{height-14}}" text-anchor="middle" class="svg-label">${{row.year}}</text>`:'').join(''); const dots=rows.map((row,i)=>`<circle cx="${{x(i)}}" cy="${{y(Number(row[valueKey]))}}" r="3" fill="${{options.color||'#158f8b'}}"><title>${{row.year}}: ${{Number(row[valueKey]).toLocaleString('pt-BR')}}</title></circle>`).join(''); return `<svg viewBox="0 0 ${{width}} ${{height}}" role="img" aria-label="${{esc(options.aria||'gráfico de linha')}}"><style>.svg-label{{font:11px Inter,system-ui;fill:#687684}}.grid{{stroke:#e7edf1;stroke-width:1}}</style><line x1="${{left}}" y1="${{top}}" x2="${{left}}" y2="${{height-bottom}}" stroke="#dfe5eb"/><line x1="${{left}}" y1="${{height-bottom}}" x2="${{width-right}}" y2="${{height-bottom}}" stroke="#dfe5eb"/><polyline fill="none" stroke="${{options.color||'#158f8b'}}" stroke-width="3" points="${{points}}"/>${{dots}}${{labels}}</svg>`;
    }}
    function table(headers, rows, numeric=[]) {{ if(!rows.length) return '<div class="empty">Nenhum registro.</div>'; return `<div class="table-wrap"><table><thead><tr>${{headers.map((h,i)=>`<th class="${{numeric.includes(i)?'num':''}}">${{esc(h)}}</th>`).join('')}}</tr></thead><tbody>${{rows.map(row=>`<tr>${{row.map((cell,i)=>`<td class="${{numeric.includes(i)?'num':''}}">${{cell}}</td>`).join('')}}</tr>`).join('')}}</tbody></table></div>`; }}
    function renderOverview(windowSize) {{
      const top=A.insights.most_frequent, low=A.insights.least_frequent, gap=A.insights.largest_current_gap, shapes=A.draw_shapes, last=A.last_draw;
      const recent=A.recent[String(windowSize)];
      const topItems=recent.top.map(item=>({{label:numberLabel(item.number),value:item.count}}));
      const pairItems=A.top_pairs.slice(0,10).map(item=>({{label:item.combo,value:item.count}}));
      $('#overview').innerHTML=`<div class="cards">${{card('Concursos',fmt(A.contests),`${{A.first_date}} a ${{A.last_date}}`)}}${{card('Média da soma',shapes.sum.mean.toLocaleString('pt-BR'),`mediana ${{shapes.sum.median}}`)}}${{card('Mais frequente',numberLabel(top.number),`${{fmt(top.count)}} aparições`)}}${{card('Menos frequente',numberLabel(low.number),`${{fmt(low.count)}} aparições`)}}${{card('Maior atraso atual',numberLabel(gap.number),`${{gap.current}} concursos`)}}</div><div class="notice">Último concurso: <strong>${{last.contest}}</strong> · ${{last.date}} · ${{last.balls.map(numberLabel).join(' · ')}}.<br />As frequências e atrasos são históricos. Eles ajudam a descrever a base, mas não alteram a probabilidade matemática do próximo sorteio.</div><div class="grid">${{panel(`Top 10 · últimos ${{windowSize}}`, 'ocorrências na janela', `<div class="chart">${{barSvg(topItems,{{color:'#158f8b',aria:'top dezenas na janela recente'}})}}</div>`)}}${{panel('Pares mais repetidos', 'subcombinações de 2 dezenas', `<div class="chart">${{barSvg(pairItems,{{color:'#e47a44',aria:'pares mais repetidos'}})}}</div>`)}}${{panel('Progressão da soma média', 'média anual', `<div class="chart">${{lineSvg(A.annual,'avg_sum',{{color:'#183b56',aria:'soma média anual'}})}}</div>`, 'wide')}}${{panel('Distribuição de ímpares', 'quantidade de ímpares por concurso', `<div class="chart">${{barSvg(shapes.odd_counts.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#70ad47',aria:'distribuição de ímpares'}})}}</div>`)}}${{panel('Combinações repetidas', 'quantidade de combinações distintas repetidas', `<div class="chart">${{barSvg(Object.values(A.combinations).map(item=>({{label:`${{item.size}} dezenas`,value:item.repeated_distinct}})),{{color:'#5b9bd5',aria:'combinações distintas repetidas'}})}}</div>`)}}</div>`;
    }}
    function renderFrequency(windowSize) {{
      const recent=A.recent[String(windowSize)];
      const overallRows=A.frequency.map(item=>[String(item.rank),numberLabel(item.number),fmt(item.count),pct(item.inclusion_rate,2),`${{item.ci_low.toLocaleString('pt-BR')}}%–${{item.ci_high.toLocaleString('pt-BR')}}%`,String(item.last_contest),String(item.current_gap),String(item.longest_gap),item.difference_from_expected.toLocaleString('pt-BR'),item.count>=A.insights.expected_frequency?'<span class="pill">acima</span>':'<span class="pill orange">abaixo</span>']);
      const recentRows=recent.top.map((item,index)=>[String(index+1),numberLabel(item.number),fmt(item.count)])
      $('#frequency').innerHTML=`<div class="grid">${{panel(`Top 10 · últimos ${{windowSize}}`, 'janela selecionada', `<div class="chart">${{barSvg(recent.top.map(item=>({{label:numberLabel(item.number),value:item.count}})),{{color:'#158f8b'}})}}</div>`)}}${{panel('Menos frequentes na janela', 'a mesma janela', `<div class="chart">${{barSvg(recent.bottom.map(item=>({{label:numberLabel(item.number),value:item.count}})).reverse(),{{color:'#e47a44'}})}}</div>`)}}</div>${{panel('Ranking histórico completo', 'base teórica: 10% por concurso; intervalo de 95% exibido', table(['Rank','Dezena','Aparições','Taxa por concurso','IC 95%','Último concurso','Atraso atual','Maior intervalo','Diferença da média','Leitura'],overallRows,[0,2,3,4,5,6,7,8]))}}`;
    }}
    function renderCombos() {{
      const sizes=[2,3,4,5,6]; const buttons=sizes.map(size=>`<button class="combo-tab ${{size===2?'active':''}}" data-size="${{size}}">${{size}} dezenas</button>`).join('');
      $('#combos').innerHTML=`<div class="panel"><div class="panel-head"><h2>Repetições de subcombinações</h2><span class="caption">uma combinação conta quando aparece dentro de concursos diferentes</span></div><div class="controls combo-controls">${{buttons}}</div><div id="comboView"></div></div><div class="grid"><div class="panel">${{panel('Pares lideres', 'mais frequentes', `<div class="chart">${{barSvg(A.top_pairs.slice(0,15).map(item=>({{label:item.combo,value:item.count}})),{{color:'#e47a44'}})}}</div>`)}}</div><div class="panel">${{panel('Trincas líderes', 'mais frequentes', `<div class="chart">${{barSvg(A.top_triples.slice(0,15).map(item=>({{label:item.combo,value:item.count}})),{{color:'#5b9bd5'}})}}</div>`)}}</div></div>`;
      document.querySelectorAll('.combo-tab').forEach(button=>button.addEventListener('click',()=>{{document.querySelectorAll('.combo-tab').forEach(item=>item.classList.remove('active'));button.classList.add('active');renderComboSize(Number(button.dataset.size));}}));
      renderComboSize(2);
    }}
    function renderComboSize(size) {{
      const item=A.combinations[String(size)]; const rows=item.top.map((combo,index)=>[String(index+1),`<strong>${{esc(combo.combo)}}</strong>`,fmt(combo.count),String(combo.first_contest),String(combo.last_contest),combo.first_date,combo.last_date]);
      $('#comboView').innerHTML=`<div class="cards">${{card('Tamanho',`${{size}} dezenas`,'subcombinação') }}${{card('Distintas repetidas',fmt(item.repeated_distinct),'apareceram em mais de um concurso') }}${{card('Repetições extras',fmt(item.extra_repetitions),'além da primeira aparição') }}${{card('Máximo',fmt(item.max_count),'vezes para uma mesma combinação') }}${{card('Observações',fmt(item.total_observations),'combinações contadas') }}</div>${{size===6&&item.repeated_distinct===0?'<div class="notice">Nenhum conjunto exato de 6 dezenas se repetiu na base.</div>':''}}${{panel(`Top repetições · ${{size}} dezenas`, 'ordenado por ocorrências', table(['Rank','Combinação','Ocorrências','Primeiro concurso','Último concurso','Primeira data','Última data'],rows,[0,2,3,4]))}}`;
    }}
    function renderProgression() {{
      const annualRows=A.annual.map(item=>[String(item.year),fmt(item.contests),item.avg_sum.toLocaleString('pt-BR'),String(item.median_sum),item.avg_odd.toLocaleString('pt-BR'),pct(item.pct_consecutive),item.avg_repeat.toLocaleString('pt-BR'),String(item.number_10),String(item.cumulative_10),numberLabel(item.top_number),String(item.top_count)]);
      $('#progression').innerHTML=`<div class="grid">${{panel('Soma média por ano','valor médio das seis dezenas',`<div class="chart">${{lineSvg(A.annual,'avg_sum',{{color:'#183b56'}})}}</div>`)}}${{panel('Aparições da dezena 10','por ano',`<div class="chart">${{lineSvg(A.annual,'number_10',{{color:'#e47a44'}})}}</div>`)}}${{panel('Evolução anual','somas, paridade, consecutivos e repetição',table(['Ano','Concursos','Média soma','Mediana soma','Média ímpares','% consecutivos','Média repetição','Aparições 10','Acumulado 10','Líder','Contagem líder'],annualRows,[0,1,2,3,4,5,6,7,8,9,10]),'wide')}}`;
    }}
    function renderPatterns() {{
      const periodHeaders=['Período','Concursos',...Array.from({{length:60}},(_,i)=>numberLabel(i+1))];
      const periodRows=A.periods.map(period=>[esc(period.period),fmt(period.contests),...Array.from({{length:60}},(_,i)=>period.rates[String(i+1)].toLocaleString('pt-BR'))]);
      const dist=A.draw_shapes.sum_bins.map(item=>({{label:item.label,value:item.count}}));
      $('#patterns').innerHTML=`<div class="grid">${{panel('Distribuição das somas','faixas de soma das seis dezenas',`<div class="chart">${{barSvg(dist,{{color:'#158f8b'}})}}</div>`)}}${{panel('Consecutivos entre concursos','quantidade de dezenas repetidas com o concurso anterior',`<div class="chart">${{barSvg(A.draw_shapes.previous_repeat_distribution.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#e47a44'}})}}</div>`)}}</div><div class="grid">${{panel('Faixa 01–30','quantidade de dezenas baixas por concurso',`<div class="chart">${{barSvg(A.draw_shapes.low_counts.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#5b9bd5'}})}}</div>`)}}${{panel('Consecutivos no mesmo concurso','quantidade de pares consecutivos',`<div class="chart">${{barSvg(A.draw_shapes.consecutive_counts.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#70ad47'}})}}</div>`)}}${{panel('Finais 0–9','distribuição dos algarismos finais',`<div class="chart">${{barSvg(A.draw_shapes.ending_counts.map(item=>({{label:String(item.value),value:item.count}})),{{color:'#8e7cc3'}})}}</div>`)}}${{panel('Dezenas por faixa','01–10 até 51–60',`<div class="chart">${{barSvg(A.draw_shapes.decade_counts.map(item=>({{label:item.label,value:item.count}})),{{color:'#d65f5f'}})}}</div>`)}}</div>${{panel('Taxa por período de 5 anos','aparições por 100 concursos; útil para comparar períodos com tamanhos diferentes',table(periodHeaders,periodRows,[1,...Array.from({{length:60}},(_,i)=>i+2)]),'wide')}}`;
    }}
    function gameCard(game) {{
      const profile=game.profile;
      return `<article class="game-card"><h3>${{esc(game.label)}}</h3><div class="balls">${{game.numbers.map(number=>`<span class="ball">${{numberLabel(number)}}</span>`).join('')}}</div><div class="game-meta">Índice relativo: <strong>${{game.score.toLocaleString('pt-BR')}}</strong><br />Soma ${{profile.sum}} · ${{profile.odd}} ímpares · ${{profile.low}} entre 01–30 · ${{profile.consecutive}} par(es) consecutivo(s)<br />${{esc(game.explanation)}}</div></article>`;
    }}
    function renderModel() {{
      const m=A.model, b=m.backtest, freqByNumber=Object.fromEntries(A.frequency.map(item=>[item.number,item]));
      const featureRows=m.features.slice(0,20).map(item=>{{const f=freqByNumber[item.number];return [String(item.rank),numberLabel(item.number),item.trend_score.toLocaleString('pt-BR'),item.overall_rate.toLocaleString('pt-BR')+'%',item.recent100_rate.toLocaleString('pt-BR')+'%',item.recent500_rate.toLocaleString('pt-BR')+'%',String(f.current_gap),String(f.longest_gap)];}});
      const distribution=b.distribution.map(item=>({{label:String(item.value),value:item.count}}));
      $('#model').innerHTML=`<div class="model-note"><strong>Como ler:</strong> este índice combina frequência histórica (45%), janela recente de 100 concursos (35%) e janela de 500 concursos (20%). Ele é um ranking exploratório, não uma probabilidade nem uma previsão. O backtest usa validação cronológica: cada ranking foi calculado somente com o passado disponível naquele ponto.</div><div class="cards">${{card('Base por dezena','10%', 'probabilidade matemática de inclusão') }}${{card('Combinação exata', '1 em '+fmt(m.baseline.exact_combo_denominator), 'um conjunto específico de 6 dezenas') }}${{card('Média no backtest',b.mean_hits.toLocaleString('pt-BR'),'dezenas compartilhadas por jogo') }}${{card('Base aleatória',b.random_mean_hits.toLocaleString('pt-BR'),'média esperada de acertos') }}${{card('Diferença observada',(b.difference_from_random>=0?'+':'')+b.difference_from_random.toLocaleString('pt-BR'),'não é evidência de vantagem futura') }}</div><div class="grid">${{panel('Backtest walk-forward','últimos '+fmt(b.checkpoints)+' pontos avaliados',`<dl class="metric-list"><div><dt>Concurso inicial</dt><dd>${{b.first_contest??'—'}}</dd></div><div><dt>Concurso final</dt><dd>${{b.last_contest??'—'}}</dd></div><div><dt>Modelo com 3+ dezenas</dt><dd>${{pct(b.model_ge3)}}</dd></div><div><dt>Acaso com 3+ dezenas</dt><dd>${{pct(b.random_ge3)}}</dd></div></dl><p class="legend">${{esc(b.note)}} A comparação é histórica e pode variar muito com a janela.</p>`)}}${{panel('Distribuição de acertos no backtest','interseção entre as 6 sugeridas e o sorteio real',`<div class="chart">${{barSvg(distribution,{{color:'#183b56',aria:'distribuição de acertos no backtest'}})}}</div>`)}}</div>${{panel('Ranking experimental de dezenas','20 primeiras posições do índice relativo',table(['Rank','Dezena','Índice','Taxa histórica','Últimos 100','Últimos 500','Atraso atual','Maior intervalo'],featureRows,[0,1,2,3,4,5,6,7]))}}<div class="notice"><strong>Importante:</strong> atrasos, pares, trincas e padrões de soma são descrições do passado. Em sorteios independentes, uma dezena atrasada não fica “obrigada” a sair e um par frequente não se torna mais provável.</div>`;
    }}
    function renderFinalSuggestions() {{
      const games=A.model.suggestions.games;
      $('#recommendations').innerHTML=`<article class="panel"><div class="panel-head"><h2>Sugestões de jogos para exploração</h2><span class="caption">geradas automaticamente a partir da base histórica</span></div><div class="notice">Estas combinações são cenários para você explorar, usando frequência, recência, coocorrência e um filtro estrutural. Não existe garantia de que sairão, nem aumento da probabilidade matemática: cada combinação de 6 dezenas continua tendo a mesma chance no próximo sorteio.</div><div class="game-grid">${{games.map(gameCard).join('')}}</div><p class="legend">O “índice relativo” serve apenas para ordenar as sugestões dentro deste dashboard. Não deve ser interpretado como percentual de chance. Use as sugestões com responsabilidade e nunca aposte além do que pode perder.</p></article>`;
    }}
    function activate(section) {{ document.querySelectorAll('.section').forEach(item=>item.classList.toggle('active',item.id===section)); document.querySelectorAll('.tab').forEach(item=>item.classList.toggle('active',item.dataset.section===section)); }}
    document.querySelectorAll('.tab').forEach(button=>button.addEventListener('click',()=>activate(button.dataset.section)));
    $('#windowSelect').addEventListener('change',(event)=>{{ const w=Number(event.target.value); renderOverview(w); renderFrequency(w); }});
    renderOverview(100); renderFrequency(100); renderCombos(); renderProgression(); renderPatterns(); renderModel(); renderFinalSuggestions();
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
        if path in ("/", "/index.html"):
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
