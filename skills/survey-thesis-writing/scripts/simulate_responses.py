"""Generate labeled, reproducible simulated questionnaire responses."""

import argparse
import csv
import json
import math
import random
import re
from collections import Counter
from pathlib import Path


def is_number(value):
    return type(value) in (int, float) and math.isfinite(value)


def prepare_question(question):
    kind = question["type"]
    if kind == "text":
        return "text", lambda rng: "模拟开放题占位"
    if kind in {"continuous", "count"}:
        lower, upper = question["range"]
        if not (is_number(lower) and is_number(upper) and lower < upper):
            raise ValueError("range must contain two increasing finite numbers")
        if kind == "continuous":
            if not math.isfinite(upper - lower):
                raise ValueError("continuous range is too wide")
            return kind, lambda rng: rng.uniform(lower, upper)
        if type(lower) is not int or type(upper) is not int or lower < 0:
            raise ValueError("count requires nonnegative integer bounds")
        return kind, lambda rng: rng.randint(lower, upper)

    if kind not in {"single_choice", "ordinal", "multiple_choice"}:
        raise ValueError(f"unknown question type {kind!r}")
    options = question["options"]
    if not isinstance(options, list) or len(options) < 2 or not all(
        (isinstance(value, str) and value.strip()) or is_number(value) for value in options
    ):
        raise ValueError("options must contain at least two nonempty strings or finite numbers")
    if len(set(options)) != len(options):
        raise ValueError("option codes must be unique")
    if kind == "multiple_choice":
        lower = question.get("min_choices", 0)
        upper = question.get("max_choices", len(options))
        if type(lower) is not int or type(upper) is not int or not 0 <= lower <= upper <= len(options):
            raise ValueError("invalid multiple-choice bounds")
        return kind, lambda rng: rng.sample(options, rng.randint(lower, upper))

    weights = question.get("weights")
    if weights is not None and (
        not isinstance(weights, list)
        or len(weights) != len(options)
        or not all(is_number(weight) and weight >= 0 for weight in weights)
        or not 0 < sum(weights) < math.inf
    ):
        raise ValueError("weights must match the options and have a positive finite sum")
    response_type = "binary" if len(options) == 2 else kind
    return response_type, lambda rng: rng.choices(options, weights=weights, k=1)[0]


def analysis_plan(analysis, questions):
    if analysis is None:
        return None
    outcome = analysis["outcome"]
    has_question = "question" in outcome
    if has_question == ("mean_of" in outcome):
        raise ValueError("outcome must specify either question or mean_of")
    if has_question:
        question, response_type = questions[outcome["question"]]
        candidates = {
            "continuous": "ols",
            "binary": "binary_logit",
            "ordinal": "ordered_logit",
            "single_choice": "multinomial_logit",
            "count": "count_model",
        }
        if response_type not in candidates:
            raise ValueError("select a single coded outcome rather than a text or multi-select item")
        recommended = candidates[response_type]
        if response_type == "binary" and "event" in outcome:
            if outcome["event"] not in question["options"]:
                raise ValueError("the binary event must be one of the question options")
    else:
        items = outcome["mean_of"]
        if not isinstance(items, list) or len(items) < 2 or len(set(items)) != len(items):
            raise ValueError("mean_of must list at least two distinct items")
        for item in items:
            question, _ = questions[item]
            if question["type"] != "ordinal" or not all(is_number(value) for value in question["options"]):
                raise ValueError("mean_of requires numerically coded scale items")
        response_type = "scale_score"
        recommended = "ols"
    requested = analysis.get("model", "auto")
    if requested not in {"auto", recommended}:
        raise ValueError(f"model {requested!r} does not match the declared outcome; suggested {recommended}")
    checks = analysis.get("checks", [])
    if not isinstance(checks, list) or not all(isinstance(check, str) for check in checks):
        raise ValueError("checks must be a list of names")
    return {
        "outcome": outcome,
        "response_type": response_type,
        "suggested_model": recommended,
        "checks": checks,
    }


def spreadsheet_cell(value):
    if isinstance(value, list):
        return json.dumps(value, ensure_ascii=False)
    if isinstance(value, str) and (
        value.startswith(("\t", "\r", "\n")) or value.lstrip().startswith(("=", "+", "-", "@"))
    ):
        return "'" + value
    return value


def generate(specification, count, seed, output):
    items = specification["questions"]
    if not isinstance(items, list) or not items:
        raise ValueError("questions must be a nonempty list")
    questions = {}
    samplers = {}
    for item in items:
        identifier = item["id"]
        if not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", identifier):
            raise ValueError(f"invalid question ID {identifier!r}")
        if identifier in questions or identifier in {"response_id", "data_origin", "simulation_seed"}:
            raise ValueError(f"duplicate or reserved question ID {identifier!r}")
        try:
            response_type, sampler = prepare_question(item)
        except ValueError as error:
            raise ValueError(f"{identifier}: {error}") from error
        questions[identifier] = (item, response_type)
        samplers[identifier] = sampler

    plan = analysis_plan(specification.get("analysis"), questions)
    binary_counts = Counter()
    binary_item = plan["outcome"]["question"] if plan and plan["response_type"] == "binary" else None
    rng = random.Random(seed)
    with output.open("x", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["response_id", "data_origin", "simulation_seed", *samplers])
        for index in range(1, count + 1):
            answers = {identifier: sample(rng) for identifier, sample in samplers.items()}
            if binary_item:
                binary_counts[answers[binary_item]] += 1
            writer.writerow([
                f"SIM{index:06d}", "simulated", seed,
                *(spreadsheet_cell(value) for value in answers.values()),
            ])

    receipt = {"data_origin": "simulated", "count": count, "seed": seed, "analysis": plan}
    if binary_item:
        item, _ = questions[binary_item]
        receipt["binary_counts"] = [
            {"value": value, "count": binary_counts[value]} for value in item["options"]
        ]
        receipt["binary_outcome_checks"] = {
            "event_specified": "event" in plan["outcome"],
            "both_classes_observed": len(binary_counts) == 2,
        }
    return receipt


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--questionnaire", required=True, type=Path)
    parser.add_argument("--count", required=True, type=int)
    parser.add_argument("--seed", required=True, type=int)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    if args.count < 1 or args.output.suffix.lower() != ".csv":
        parser.error("use a positive count and a new .csv output path")
    try:
        specification = json.loads(args.questionnaire.read_text(encoding="utf-8-sig"))
        receipt = generate(specification, args.count, args.seed, args.output)
    except (KeyError, OSError, OverflowError, TypeError, ValueError) as error:
        parser.error(str(error))
    print(json.dumps(receipt, ensure_ascii=False))


if __name__ == "__main__":
    main()
