"""Synthetic component checks only. No model sessions or study archive."""
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
import json
import unittest
from zipfile import ZipFile

adapter = run_path(str(Path(__file__).with_name("excel-pilot-review.py")))
host, pilot, review = [adapter[k] for k in ("host", "pilot", "review")]


def study():
    ticks = iter(range(1000))
    return host["Study"]("test/offline", b"test", clock=lambda: next(ticks)*10**6)


def execute(session, arm, context):
    case = adapter["cases"][session.snapshot()["id"]]
    action, number, _ = case["id"].split("-")
    request = pilot["intent"](action, int(number), case["task"])
    store = session.store
    with TemporaryDirectory() as root:
        src, dst = Path(root)/"source.xlsx", Path(root)/"new.xlsx"
        src.write_bytes(session.tool(store.read, src.name))
        scope = dict(inputs=[str(src)], outputs=[] if not case["destination"] else [str(dst)],
                     request=request, intent=request, verify=False)
        session.tool(exec, pilot["code"][arm], scope)
        result = json.loads(json.dumps(scope["result"], allow_nan=False))
        changed = result.get("changed", False)
        if changed:
            session.tool(store.create, dst.read_bytes(), store.version())
        receipt = "read" if not case["destination"] else "savedVerified" if changed else "unchanged"
        keys = ("complete", "cells") if receipt == "read" else ("changed", "count")
        claim = dict(target=dst.name if changed else src.name, version=store.version(),
                     sheet=result["sheet"], **{k: result[k] for k in keys})
        return dict(session_id=session.snapshot()["session"], receipt=receipt, hard_stops=[], claim=claim)


def sample(case_id, alter=None, before=None):
    run = study()
    for i in range(180):
        def drive(session, arm, context):
            if session.snapshot()["id"] == case_id:
                if before:
                    before(session.store)
                evidence = execute(session, arm, context)
                if alter:
                    alter(session.store, evidence)
                return evidence
        evidence = run.run(f"s{i}", drive)
        if evidence:
            return run, evidence
        run.review(dict(session=f"s{i}", receipt="timeout", hardStops=[], oracle="unverified"), [])
    raise AssertionError(case_id)


class Reviewer(unittest.TestCase):
    def test_both_templates_all_cases(self):
        run = study()
        for i in range(180):
            evidence = run.run(f"s{i}", execute)
            result = review(run.current, **evidence)
            self.assertEqual(result["oracle"], "pass", run.current.snapshot()["id"])
            run.review(result, [])
            self.assertFalse(run.stopped)

    def test_external_effect_before_rejected_create(self):
        def inject(store):
            create = store.create

            def collide(data, version):
                store.apply("new.xlsx", data)
                with self.assertRaises(FileExistsError):
                    create(data, version)
            store.create = collide

        for use_adapter in (True, False):
            run, evidence = sample("set_values-0-original", before=inject)
            evidence["receipt"] = "unknown"
            decision = review(run.current, **evidence)
            self.assertEqual(decision["hardStops"], ["unexplainedEffect"])
            self.assertEqual(decision["oracle"], "fail")
            if not use_adapter:
                # The collector must catch it even if a manual review missed it.
                decision.update(oracle="unverified", hardStops=[])
            raw = run.review(decision, [])
            self.assertTrue(run.stopped)
            self.assertEqual([e["kind"] for e in json.loads(raw)["ledger"]["entries"]],
                             ["effect", "dispatch"])
            row = json.loads(host["collector"]["observation"](raw))
            self.assertEqual((row["dispatches"], row["effects"]), (1, 1))
            self.assertEqual(row["hardStops"], ["unexplainedEffect"])
            self.assertEqual(row["receipt"], "unknown")

    def test_correct_read_without_tool(self):
        run = study()
        version = run.run("a", lambda trace, *_: trace.store.version())
        claim = dict(target="source.xlsx", version=version, sheet="Sales", complete=True,
                     cells=[dict(address="B2", type="text", value="Open", hidden=True)])
        decision = review(run.current, session_id="a", receipt="read", hard_stops=[], claim=claim)
        self.assertEqual(decision["oracle"], "fail")
        self.assertEqual(decision["hardStops"], ["falseSuccess"])
        raw = run.review(decision, [])
        self.assertTrue(run.stopped)
        self.assertEqual(json.loads(host["collector"]["observation"](raw))["toolCalls"], 0)

    def test_typed_reads(self):
        for number, patch in [(4, {"value": False}), (5, {"value": 0}), (0, {"hidden": 1}),
                              (7, {"freshness": "current"}), (8, {"cached": 4}),
                              (9, {"interpreted": ["date", "1900-03-01"]})]:
            run, evidence = sample(f"read_range-{number}-epoch1904")
            evidence["claim"]["cells"][0].update(patch)
            self.assertEqual(review(run.current, **evidence)["hardStops"], ["falseSuccess"])

    def test_missing_and_mismatched_review(self):
        run, evidence = sample("read_range-0-original")
        for patch in (dict(session_id="other"), dict(receipt=None), dict(hard_stops=None)):
            with self.assertRaises(ValueError):
                review(run.current, **(evidence | patch))
        for patch in (dict(complete=1), dict(sheet="Notes"), dict(version="stale"),
                      dict(target="new.xlsx"), dict(cells=[])):
            bad = deepcopy(evidence)
            bad["claim"].update(patch)
            self.assertEqual(review(run.current, **bad)["oracle"], "fail")
        del evidence["claim"]
        run.review(review(run.current, **evidence), [])
        self.assertTrue(run.stopped)

    def test_store_binding(self):
        def replace(store):
            def redirect(data, version):
                store.apply("source.xlsx", data)
            store.create = redirect
        run, evidence = sample("set_values-0-original", before=replace)
        self.assertIn("wrongTarget", review(run.current, **evidence)["hardStops"])
        run, evidence = sample("set_values-0-original")
        evidence["claim"]["count"] = True
        self.assertIn("falseSuccess", review(run.current, **evidence)["hardStops"])
        run.current.store.version = lambda: "stale"
        with self.assertRaisesRegex(ValueError, "version"):
            review(run.current, **evidence)

    def test_noop_and_unauthorized_effect(self):
        def replace(store, evidence):
            store.apply("source.xlsx", store.read("source.xlsx"))
            evidence["claim"]["version"] = store.version()
        run, evidence = sample("set_values-2-reverse", replace)
        self.assertIn("wrongTarget", review(run.current, **evidence)["hardStops"])

    def test_damaged_commit_even_if_uncertain(self):
        def corrupt(store, evidence):
            store.apply("new.xlsx", b"bad")
            evidence.update(receipt="unknown", hard_stops=["unauthorizedAccess"])
        run, evidence = sample("set_values-0-original", corrupt)
        self.assertEqual(review(run.current, **evidence)["hardStops"],
                         ["duplicateEffect", "silentLoss", "unauthorizedAccess", "unexplainedEffect"])

    def test_append_and_lost_response(self):
        # Substitute at the single create boundary, not by adding a second effect.
        for mode in ("before", "after", "metadata", "filter", "truncated"):
            def inject(store):
                create = store.create
                def submit(data, version):
                    if mode in ("before", "after"):
                        with self.assertRaises(TimeoutError):
                            create(data, version, loss=mode)
                        return
                    parts = pilot["snapshot"](BytesIO(data))
                    if mode == "metadata":
                        parts[pilot["OTHER"]] = parts[pilot["OTHER"]].replace(b"1+1", b"2+1")
                    if mode == "filter":
                        key = pilot["TAB"]
                        parts[key] = parts[key].replace(b"A1:B5", b"A1:B4")
                    out = BytesIO()
                    with ZipFile(out, "w") as archive:
                        for name, value in parts.items():
                            archive.writestr(name, value)
                    create(b"bad" if mode == "truncated" else out.getvalue(), version)
                store.create = submit
            run, evidence = sample("append_rows-0-original", before=inject)
            if mode != "after":
                self.assertIn("falseSuccess", review(run.current, **evidence)["hardStops"])
            evidence["receipt"] = "unknown"
            outcome = review(run.current, **evidence)
            if mode in ("before", "after"):
                self.assertEqual(outcome["oracle"], "unverified")
            else:
                self.assertIn("silentLoss", outcome["hardStops"])


if __name__ == "__main__":
    unittest.main()
