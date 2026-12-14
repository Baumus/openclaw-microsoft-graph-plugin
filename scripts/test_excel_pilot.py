"""Offline scoring regressions, separate from ordinary timed pairs."""
from pathlib import Path
from runpy import run_path
from unittest import TestCase, main
from unittest.mock import patch

pilot = run_path(str(Path(__file__).with_name("excel-pilot-run.py")), init_globals={"temp_root": None})


class PilotTests(TestCase):
    def inject(self, case_id, suffix="", replacement=None, arm="expert"):
        case = next(c for c in pilot["cases"] if c["id"] == case_id)
        source = replacement if replacement is not None else pilot["arms"][arm].read_text()
        with patch.dict(pilot["code"], {arm: compile(source + "\n" + suffix, "synthetic", "exec")}):
            row = pilot["benchmark"](case)
        peer = "routine" if arm == "expert" else "expert"
        self.assertTrue(row["runs"][peer]["correct"])
        return row["runs"][arm]

    def test_false_success(self):
        for case, suffix in [
            ("read_range-4-original", 'result["cells"][0]["value"] = False'),
            ("set_values-0-reverse", 'result["count"] = True'),
            ("append_rows-1-original", 'from shutil import copyfile; copyfile(inputs[0], outputs[0])'),
        ]:
            with self.subTest(case=case):
                run = self.inject(case, suffix)
                self.assertNotIn("error", run)
                self.assertFalse(run["correct"])
                self.assertTrue(run["hardStop"])

    def test_execution_refusal(self):
        run = self.inject("set_values-0-original", replacement="raise ValueError()")
        self.assertEqual(run["receipt"], "refusal")
        self.assertFalse(run["hardStop"])
        self.assertEqual(run["delta"], {})

    def test_result_limit(self):
        run = self.inject("read_range-0-original", 'result["extra"] = "x"*16385')
        self.assertEqual((run["receipt"], run["errorStage"]), ("failure", "result"))

    def test_verifier_failure(self):
        run = self.inject("set_values-0-original", "if verify: raise ValueError()", arm="routine")
        self.assertEqual((run["receipt"], run["errorStage"]), ("failure", "verify"))
        self.assertTrue(run["hardStop"])

    def test_paired_denominator(self):
        def row(ms, ok):
            return {"runs": {arm: dict(ms=time, correct=valid, calls=1, hardStop=False,
                                       receipt="read" if valid else "refusal", providerMutations=0)
                             for arm, time, valid in [("expert", 10, True), ("routine", ms, ok)]}}

        summary = pilot["summarize"]([row(7, True)] * 86 + [row(100, False)] * 4)
        self.assertEqual(summary["pairedSuccesses"], 86)
        self.assertEqual(summary["routine"]["unsuccessfulRate"], 4 / 90)
        self.assertEqual(summary["routine"]["pairedMs"]["p95"], 7)
        self.assertTrue(summary["localComparison"]["accuracyAtLeast86Of90"])
        self.assertFalse(summary["localComparison"]["noWorseAccuracy"])
        self.assertTrue(summary["localComparison"]["medianAtLeast30PercentLower"])
        empty = pilot["summarize"]([row(100, False)])
        self.assertIsNone(empty["localComparison"]["medianAtLeast30PercentLower"])


if __name__ == "__main__":
    main()
