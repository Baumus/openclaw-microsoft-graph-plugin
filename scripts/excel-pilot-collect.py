"""Convert reviewed synthetic host session envelopes to Excel observation JSONL offline."""
import argparse
import hashlib
import json
import re
from pathlib import Path
from runpy import run_path

scorer = run_path(str(Path(__file__).with_name("excel-pilot-observations.py")))
require = scorer["require"]
HEADER = "manifest id arm model protocolHash contextHash session".split()
COUNTERS = {"tool": "toolCalls", "continuation": "continuations",
            "approval": "approvals", "question": "technicalQuestions"}


def fields(obj, names):
    require(type(obj) is dict and obj.keys() == set(names), "invalid fields")


def token(value):
    require(type(value) is str and re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}", value),
            "invalid identifier")
    return value


def millis(value):
    require(type(value) is int and 0 <= value < 2**53, "invalid timestamp")
    return value


def timeline(events):
    require(type(events) is list and len(events) >= 2, "missing timeline")
    counts = dict.fromkeys(scorer["COUNTS"], 0)
    previous = wait = 0
    opened, seen = set(), set()
    for i, event in enumerate(events):
        require(type(event) is dict, "invalid event")
        kind = token(event.get("kind"))
        extra = {"question": ["unnecessary"], "waitStart": ["key"], "waitEnd": ["key"]}
        fields(event, ["kind", "ms"] + extra.get(kind, []))
        now = millis(event["ms"])
        require(now >= previous, "time reversed")
        if opened:
            wait += now - previous
        previous = now
        if i == 0:
            require(kind == "submit", "missing submission")
            start = now
        elif i == len(events) - 1:
            require(kind == "finish" and not opened and now > start, "invalid finish or open wait")
        elif kind in COUNTERS:
            counts[COUNTERS[kind]] += 1
            if kind == "question":
                require(type(event["unnecessary"]) is bool, "missing question review")
                counts["unnecessaryQuestions"] += int(event["unnecessary"])
        elif kind == "waitStart":
            key = token(event["key"])
            require(key not in seen, "reused wait")
            seen.add(key)
            opened.add(key)
        elif kind == "waitEnd":
            key = token(event["key"])
            require(key in opened, "unmatched wait")
            opened.remove(key)
        else:
            raise ValueError("unexpected event")
    elapsed = previous - start
    return dict(counts, elapsedMs=elapsed, humanWaitMs=wait, activeMs=elapsed-wait)


def unexplained_effect(kinds):
    """Later submissions cannot account for earlier effects."""
    pending = 0
    for kind in kinds:
        pending += 1 if kind == "dispatch" else -1
        if pending < 0:
            return True
    return False


def observation(raw):
    require(raw.endswith(b"\n"), "missing LF")
    data = json.loads(raw.decode("utf-8"), object_pairs_hook=scorer["unique"])
    fields(data, HEADER + ["events", "ledger", "review"])
    row = {key: token(data[key]) for key in HEADER if key != "model"}
    model = data["model"]
    require(type(model) is str and model.count("/") <= 1, "invalid model")
    for part in model.split("/"):
        token(part)
    row["model"] = model
    row.update(timeline(data["events"]))
    ledger = data["ledger"]
    fields(ledger, ["session", "initialVersion", "finalVersion", "entries"])
    require(ledger["session"] == row["session"], "wrong ledger")
    row["initialVersion"] = token(ledger["initialVersion"])
    final = ledger["finalVersion"]
    row["finalVersion"] = None if final is None else token(final)
    require(type(ledger["entries"]) is list, "missing ledger entries")
    seen = set()
    for entry in ledger["entries"]:
        fields(entry, ["kind", "key"])
        key = token(entry["key"])
        require(key not in seen, "duplicate ledger entry")
        seen.add(key)
        kind = entry["kind"]
        require(kind in ("dispatch", "effect"), "unknown ledger entry")
        row["dispatches" if kind == "dispatch" else "effects"] += 1
    review = data["review"]
    fields(review, ["session", "receipt", "oracle", "hardStops"])
    require(review["session"] == row["session"], "wrong review")
    row.update(review)
    stops = row["hardStops"]
    require(type(stops) is list, "missing safety review")
    if (unexplained_effect(entry["kind"] for entry in ledger["entries"])
            and "unexplainedEffect" not in stops):
        stops.append("unexplainedEffect")
    row["evidenceHash"] = hashlib.sha256(raw).hexdigest()
    return json.dumps(row, sort_keys=True)


def collect(stream):
    lines = []
    for index in range(2 * len(scorer["CASES"])):
        try:
            lines.append(observation(next(stream, b"")))
        except (ValueError, RecursionError) as exc:
            raise ValueError(f"invalid envelope at line {index+1}") from exc
    require(next(stream, None) is None, "extra envelope")
    # Validate order, matching, outcome vocabulary and schema before any stdout.
    list(scorer["observations"](lines))
    return lines


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("events", type=Path)
    args = parser.parse_args()
    try:
        with args.events.open("rb") as stream:
            lines = collect(stream)
    except OSError:
        parser.error("cannot read input")
    except ValueError as exc:
        parser.error(str(exc))
    print("\n".join(lines))


if __name__ == "__main__":
    main()
