"""Fabricated protocol tests only; no model observations."""
import hashlib
import json
import subprocess
import sys
import unittest
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

script = Path(__file__).with_name("excel-pilot-collect.py")
collector = run_path(str(script))
scorer = collector["scorer"]


def fixture():
    for case in scorer["CASES"]:
        for arm in case["order"]:
            session = case["id"] + "-" + arm
            receipt = ("read" if case["destination"] is None else
                       "unchanged" if case["id"].startswith("set_values-2-") else "savedVerified")
            changed = receipt == "savedVerified"
            yield dict(manifest=scorer["MANIFEST"], id=case["id"], arm=arm,
                       protocolHash="a"*64, contextHash=hashlib.sha256(case["id"].encode()).hexdigest(),
                       model="test/fabricated", session=session,
                       events=[dict(kind="submit", ms=10), dict(kind="tool", ms=11),
                               dict(kind="finish", ms=110 if arm == "expert" else 70)],
                       ledger=dict(session=session, initialVersion="v1", finalVersion="v2" if changed else "v1",
                                   entries=[dict(kind="dispatch", key="d"), dict(kind="effect", key="e")]
                                   if changed else []),
                       review=dict(session=session, receipt=receipt, oracle="pass", hardStops=[]))


def encode(row):
    return (json.dumps(row) + "\n").encode()


def cli(path, source):
    return subprocess.run([sys.executable, "-I", "-S", "-B", str(path), str(source)],
                          capture_output=True)


class Collector(unittest.TestCase):
    def test_pipeline(self):
        rows = list(fixture())
        rows[0]["events"][2:2] = [
            dict(kind="approval", ms=12), dict(kind="waitStart", ms=15, key="a"),
            dict(kind="question", ms=16, unnecessary=True), dict(kind="waitStart", ms=20, key="b"),
            dict(kind="waitEnd", ms=25, key="a"), dict(kind="waitEnd", ms=30, key="b"),
            dict(kind="continuation", ms=30), dict(kind="waitStart", ms=35, key="c"),
            dict(kind="waitEnd", ms=40, key="c")]
        with TemporaryDirectory() as root:
            events = Path(root)/"events"
            events.write_bytes(b"".join(map(encode, rows)))
            result = cli(script, events)
            self.assertEqual(result.returncode, 0, result.stderr)
            lines = result.stdout.splitlines()
            self.assertEqual(len(lines), 180)
            first = json.loads(lines[0])
            self.assertEqual(first["evidenceHash"], hashlib.sha256(encode(rows[0])).hexdigest())
            self.assertEqual([first[k] for k in scorer["TIMES"]], [100, 80, 20])
            self.assertEqual([first[k] for k in scorer["COUNTS"]], [1, 1, 1, 1, 1, 0, 0])
            output = Path(root)/"observations"
            output.write_bytes(result.stdout)
            scored = cli(script.with_name("excel-pilot-observations.py"), output)
            self.assertEqual(scored.returncode, 0, scored.stderr)
            report = json.loads(scored.stdout)
            self.assertEqual(report["pairedSuccesses"], 90)
            self.assertEqual(report["routine"]["totals"]["effects"], 57)
            rows[-1]["review"]["receipt"] = "private-invalid"
            events.write_bytes(b"".join(map(encode, rows)))
            rejected = cli(script, events)
            self.assertEqual((rejected.returncode, rejected.stdout), (2, b""))
            self.assertNotIn(b"private-invalid", rejected.stderr)

    def test_preserves_failure_and_stops(self):
        rows = list(fixture())
        rows[0]["ledger"]["finalVersion"] = None
        rows[0]["review"].update(receipt="timeout", oracle="unverified")
        rows[1]["ledger"]["entries"].append(dict(kind="effect", key="unexpected"))
        rows[1]["review"]["hardStops"] = ["silentLoss"]
        rows[-1]["ledger"]["entries"].append(dict(kind="dispatch", key="retry"))
        report = scorer["score"](collector["collect"](map(encode, rows)))
        self.assertEqual(report["expert"]["receipts"]["timeout"], 1)
        reasons = {s for stop in report["hardStops"] for s in stop["reasons"]}
        self.assertTrue({"unexplainedEffect", "silentLoss", "falseSuccess", "duplicateDispatch"} <= reasons)
        self.assertFalse(report["gates"]["noHardStops"])

    def test_prefix_incident_survives_collection(self):
        rows = list(fixture())
        last = rows[-1]
        entries = last["ledger"]["entries"]
        entries.reverse()
        last["review"].update(receipt="unknown", oracle="unverified", hardStops=["silentLoss"])
        lines = collector["collect"](map(encode, rows))
        row = json.loads(lines[-1])
        self.assertEqual(row["evidenceHash"], hashlib.sha256(encode(last)).hexdigest())
        self.assertEqual(scorer["score"](lines)["hardStops"][0]["reasons"],
                         ["silentLoss", "unexplainedEffect"])
        # A later deficit also matters, even when final counts balance.
        entries.insert(0, dict(kind="dispatch", key="first"))
        entries.insert(2, dict(kind="effect", key="second"))
        self.assertIn("unexplainedEffect", json.loads(collector["observation"](encode(last)))["hardStops"])

    def test_bad_envelopes(self):
        for change in (
                lambda r: r.update(transcript="forbidden"),
                lambda r: r["events"][1].update(ms=True),
                lambda r: r["events"][1].update(ms=9),
                lambda r: r["events"][1].update(kind="waitStart", key="a"),
                lambda r: r["events"][1].update(kind="waitEnd", key="a"),
                lambda r: r["events"][1].update(kind="question", unnecessary=1),
                lambda r: r["events"][1].update(kind="finish"),
                lambda r: r["ledger"].update(session="other"),
                lambda r: r["ledger"].update(entries=[dict(kind="effect", key="dup")]*2),
                lambda r: r["review"].update(session="other"),
                lambda r: r["review"].pop("hardStops")):
            row = next(fixture())
            change(row)
            with self.assertRaises(ValueError):
                collector["observation"](encode(row))
        raw = encode(next(fixture()))
        for invalid in (raw[:-1], b'{"id":"dup",' + raw[1:]):
            with self.assertRaises(ValueError):
                collector["observation"](invalid)

    def test_study_binding(self):
        rows = list(map(encode, fixture()))
        for invalid in (rows[:-1], rows + rows[:1], rows[::-1],
                        [rows[0].replace(b"a"*64, b"b"*64)] + rows[1:]):
            with self.assertRaises(ValueError):
                collector["collect"](iter(invalid))


if __name__ == "__main__":
    unittest.main()
