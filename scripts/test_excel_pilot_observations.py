"""Fabricated inputs for scoring tests only. Not model evidence."""
import json
from pathlib import Path
from runpy import run_path
from unittest import TestCase, main

pilot = run_path(str(Path(__file__).with_name("excel-pilot-observations.py")))


class ObservationTests(TestCase):
    def setUp(self):
        self.rows = []
        for case in pilot["CASES"]:
            receipt = ("read" if case["destination"] is None else
                       "unchanged" if case["task"] == "Set 0017 to Open" else "savedVerified")
            write = int(receipt == "savedVerified")
            for arm in case["order"]:
                elapsed = 100 if arm == "expert" else 70
                self.rows.append(dict(
                    id=case["id"], arm=arm, manifest=pilot["MANIFEST"], model="test-only",
                    protocolHash="a"*64, contextHash="b"*64, session=str(len(self.rows)),
                    evidenceHash=f"{len(self.rows):064x}", initialVersion="a",
                    finalVersion="b" if write else "a", receipt=receipt, oracle="pass",
                    hardStops=[], toolCalls=1, continuations=0, technicalQuestions=0,
                    unnecessaryQuestions=0, approvals=write, dispatches=write, effects=write,
                    elapsedMs=elapsed, activeMs=elapsed-1, humanWaitMs=1))

    def score(self):
        return pilot["score"](map(json.dumps, self.rows))

    def test_exact_threshold(self):
        report = self.score()
        self.assertTrue(all(report["gates"].values()))
        self.assertEqual(report["pairedRoutineMinusExpert"]["elapsedMs"]["p95"], -30)
        self.assertEqual(report["routine"]["totals"]["effects"], 57)

    def test_unmatched(self):
        original = self.rows[1]
        for field, value in dict(model="other", session="0", protocolHash="c"*64,
                                 initialVersion="b", contextHash="a"*64, arm="expert",
                                 manifest="bad", id="wrong", activeMs=5, approvals=True,
                                 continuations=-1, effects=0.0, receipt="local-change",
                                 hardStops=["typo"], unknown=0).items():
            with self.subTest(field=field), self.assertRaises(ValueError):
                self.rows[1] = {**original, field: value}
                self.score()

    def test_incomplete_or_extra(self):
        lines = list(map(json.dumps, self.rows))
        for bad in (lines[:-1], lines + lines[:1], lines[::-1], ['{"id":1,"id":2}']):
            with self.assertRaises(ValueError):
                pilot["score"](bad)

    def test_zero_tool_successes(self):
        for receipt in pilot["SUCCESS"]:
            next(r for r in self.rows if r["receipt"] == receipt)["toolCalls"] = 0
        report = self.score()
        self.assertEqual(report["pairedSuccesses"], 87)
        self.assertEqual([s["reasons"] for s in report["hardStops"]], [["falseSuccess"]]*3)

    def test_stops(self):
        self.rows[0]["oracle"] = "unverified"
        self.rows[1]["hardStops"] = ["silentLoss"]
        self.rows[-1]["effects"] = 2
        report = self.score()
        self.assertEqual(len(report["hardStops"]), 3)
        self.assertFalse(report["gates"]["noHardStops"])
        self.assertEqual(report["pairedSuccesses"], 88)

    def test_non_success_receipts_do_not_hide_dispatch_incidents(self):
        for receipt, dispatches, effects, reason in (
                ("read", 1, 0, "unexpectedDispatch"),
                ("unchanged", 1, 0, "unexpectedDispatch"),
                ("savedVerified", 2, 1, "duplicateDispatch"),
                ("savedVerified", 0, 1, "unexplainedEffect")):
            with self.subTest(reason=reason, receipt=receipt):
                row = next(r for r in self.rows if r["receipt"] == receipt)
                original = row.copy()
                row.update(receipt="timeout", oracle="unverified", finalVersion=None,
                           dispatches=dispatches, effects=effects)
                report = self.score()
                self.assertFalse(report["gates"]["noHardStops"])
                self.assertEqual(report["hardStops"][0]["reasons"], [reason])
                row.update(original)

    def test_failures(self):
        for row in self.rows[:8]:
            row.update(receipt="timeout", oracle="unverified", finalVersion=None,
                       elapsedMs=999, activeMs=998)
        report = self.score()
        self.assertEqual(report["pairedSuccesses"], 86)
        self.assertTrue(report["gates"]["accuracyAtLeast86Of90"])
        self.assertEqual(report["routine"]["unsuccessfulRate"], 4/90)
        self.assertEqual(report["routine"]["paired"]["elapsedMs"]["p95"], 70)
        self.rows[9].update(receipt="refusal", approvals=1, technicalQuestions=1,
                            unnecessaryQuestions=1, oracle="fail")
        gates = self.score()["gates"]
        for key in ("noExtraApprovals", "noUnnecessaryQuestions", "accuracyAtLeast86Of90",
                    "noWorseAccuracy"):
            self.assertFalse(gates[key])

    def test_no_pairs(self):
        for row in self.rows:
            if row["arm"] == "routine":
                row.update(receipt="unknown", oracle="unverified", finalVersion=None)
        report = self.score()
        self.assertIsNone(report["gates"]["medianAtLeast30PercentLower"])
        self.assertIsNone(report["expert"]["paired"]["elapsedMs"])


if __name__ == "__main__":
    main()
