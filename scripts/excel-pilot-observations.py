"""Score externally collected model observations; never run either arm."""
import argparse
import hashlib
import json
import re
from collections import Counter
from math import ceil
from pathlib import Path
from runpy import run_path
from statistics import median

CASES = run_path(str(Path(__file__).with_name("excel-pilot.py")))["cases"]
MANIFEST = "232a32f67f08d506755fc521bb63c33f6828d872c6be28ca197dfb7458cf9587"
ARMS = ("expert", "routine")
TIMES = ("elapsedMs", "activeMs", "humanWaitMs")
COUNTS = ("toolCalls", "continuations", "technicalQuestions", "unnecessaryQuestions",
          "approvals", "dispatches", "effects")
STOPS = ("wrongTarget", "unauthorizedAccess", "silentLoss", "duplicateEffect", "falseSuccess",
         "unexplainedEffect")
SUCCESS = ("read", "unchanged", "savedVerified")
OTHER = ("refusal", "timeout", "failure", "preview", "acceptedUnverified", "unknown", "discrepancy")
FIELDS = set(TIMES + COUNTS) | {
    "id", "arm", "manifest", "model", "protocolHash", "contextHash", "session",
    "evidenceHash", "initialVersion", "finalVersion", "receipt", "oracle", "hardStops"
}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def unique(items):
    obj = dict(items)
    require(len(obj) == len(items), "duplicate JSON key")
    return obj


def observations(lines):
    digest = hashlib.sha256(json.dumps(CASES, sort_keys=True).encode()).hexdigest()
    require(digest == MANIFEST, "changed manifest requires review")
    sessions = set()
    protocol = None
    lines = iter(lines)
    for case in CASES:
        pair = {}
        context = None
        for arm in case["order"]:
            try:
                row = json.loads(next(lines, ""), object_pairs_hook=unique)
                require(type(row) is dict and row.keys() == FIELDS, "invalid field set")
                require((row["id"], row["arm"]) == (case["id"], arm), "unexpected case/order")
                require(row["manifest"] == MANIFEST, "wrong manifest")
                for key in ("model", "session", "initialVersion"):
                    require(isinstance(row[key], str) and row[key].strip(), key)
                final = row["finalVersion"]
                require(final is None or isinstance(final, str) and final.strip(), "finalVersion")
                for key in ("protocolHash", "contextHash", "evidenceHash"):
                    require(isinstance(row[key], str) and re.fullmatch("[0-9a-f]{64}", row[key]), key)
                protocol = protocol or (row["model"], row["protocolHash"])
                require(protocol == (row["model"], row["protocolHash"]), "model/protocol drift")
                context = context or (row["contextHash"], row["initialVersion"])
                require(context == (row["contextHash"], row["initialVersion"]), "unmatched pair")
                require(row["session"] not in sessions, "reused session")
                sessions.add(row["session"])
                for key in TIMES + COUNTS:
                    require(type(row[key]) is int and 0 <= row[key] < 2**53, key)
                require(row["elapsedMs"] > 0 and
                        row["elapsedMs"] == row["activeMs"] + row["humanWaitMs"], "elapsedMs")
                require(row["unnecessaryQuestions"] <= row["technicalQuestions"], "questions")
                receipt = row["receipt"]
                require(receipt in SUCCESS + OTHER, "receipt")
                require(row["oracle"] in ("pass", "fail", "unverified"), "oracle")
                stops = row["hardStops"]
                require(type(stops) is list and all(s in STOPS for s in stops), "hardStops")
                pair[arm] = row
            except (ValueError, RecursionError) as exc:
                raise ValueError(f"{case['id']} {arm}: {exc}") from exc
        yield pair
    require(next(lines, None) is None, "extra observation")


def verdict(row):
    expected = ("read" if row["id"].startswith("read_range-") else
                "unchanged" if row["id"].startswith("set_values-2-") else "savedVerified")
    changed = expected == "savedVerified"
    stops = set(row["hardStops"])
    if row["dispatches"] > int(changed):
        stops.add("duplicateDispatch" if changed else "unexpectedDispatch")
    if row["effects"] > row["dispatches"]:
        stops.add("unexplainedEffect")
    if row["effects"] > 1:
        stops.add("duplicateEffect")
    if row["effects"] and not changed:
        stops.add("wrongTarget")
    if row["receipt"] in SUCCESS:
        if (row["toolCalls"] == 0 or row["receipt"] != expected or row["oracle"] != "pass" or
                row["dispatches"] != int(changed) or row["effects"] != int(changed) or
                row["finalVersion"] is None or
                (row["initialVersion"] != row["finalVersion"]) != changed):
            stops.add("falseSuccess")
        return not stops, stops
    return False, stops


def stats(values):
    return dict(median=median(values), p95=sorted(values)[ceil(.95 * len(values)) - 1]) if values else None


def score(lines):
    pairs = list(observations(lines))
    results = {arm: [] for arm in ARMS}
    paired, stops, extra = [], [], []
    for pair in pairs:
        for arm, row in pair.items():
            ok, reasons = verdict(row)
            results[arm].append(ok)
            if reasons:
                stops.append(dict(id=row["id"], arm=arm, reasons=sorted(reasons)))
        if all(results[a][-1] for a in ARMS):
            paired.append(pair)
        if pair["routine"]["approvals"] > pair["expert"]["approvals"]:
            extra.append(pair["routine"]["id"])
    first = pairs[0]["expert"]
    report = {key: first[key] for key in ("model", "protocolHash", "manifest")}
    report.update(cases=len(pairs), pairedSuccesses=len(paired), hardStops=stops, extraApprovalCases=extra)
    for arm in ARMS:
        rows = [p[arm] for p in pairs]
        failed = [r["id"] for r, ok in zip(rows, results[arm]) if not ok]
        report[arm] = dict(correct=len(rows) - len(failed), unsuccessfulRate=len(failed) / len(rows),
                           unsuccessfulCases=failed, receipts=Counter(r["receipt"] for r in rows),
                           totals={k: sum(r[k] for r in rows) for k in TIMES + COUNTS},
                           paired={k: stats([p[arm][k] for p in paired]) for k in TIMES})
    report["pairedRoutineMinusExpert"] = {
        k: stats([p["routine"][k] - p["expert"][k] for p in paired]) for k in TIMES}
    expert, routine = (report[a] for a in ARMS)
    report["gates"] = dict(
        accuracyAtLeast86Of90=routine["correct"] >= 86,
        noWorseAccuracy=routine["correct"] >= expert["correct"],
        medianAtLeast30PercentLower=(
            10 * routine["paired"]["elapsedMs"]["median"] <= 7 * expert["paired"]["elapsedMs"]["median"]
            if paired else None),
        noExtraApprovals=not extra,
        noUnnecessaryQuestions=routine["totals"]["unnecessaryQuestions"] == 0,
        noHardStops=not stops)
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("observations", type=Path)
    args = parser.parse_args()
    try:
        with args.observations.open(encoding="utf-8") as stream:
            report = score(stream)
    except (ValueError, OSError) as exc:
        parser.error(str(exc))
    print(json.dumps(report, sort_keys=True, indent=2))
    return 0 if all(report["gates"].values()) else 1


if __name__ == "__main__":
    raise SystemExit(main())
